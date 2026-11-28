import os
import sys
import io
import uuid
import json
import copy
import threading
import contextlib
import builtins
import logging
import secrets
import subprocess
import time
import re
import shutil
from pathlib import Path
from flask import (
    Flask, request, jsonify, render_template, send_file, session,
    copy_current_request_context,
)
from werkzeug.utils import secure_filename

import config

BASE_DIR = config.BASE_DIR
WORK_DIR = BASE_DIR / "workspace"
# Per-session directories (uploads/ autosave/ preview/ exports/) are created
# on demand by _session_dir(); there are no shared top-level workspace dirs.

# Reuse the mature document engine for DOCX parsing, formatting, tables,
# images, undo/redo, autosave, AI editing, document Q&A and summarization.
# The web layer adds multi-document workspace state and batch commands.
sys.path.insert(0, str(BASE_DIR))
import document_editor_core as core

from report.syllabus_parser import extract_syllabus_text, parse_syllabus
from report.generator import generate_description, generate_report_content
from report.template_builder import build_report
from report.template_anchors import validate_template
from report.codegen import (
    generate_code, generate_flowchart_image,
    build_output_images, translate_code, normalize_language, run_with_repair,
)
from report.template_builder import _fill_outputs


# AI provider compatibility:
# - A key beginning with "gsk_" is a Groq key, not an OpenRouter key.
# - Use GROQ_API_KEY for Groq. The OPENROUTER_API_KEY fallback below exists
#   only to avoid breaking users who previously exported a Groq key under
#   that variable name.
def _configure_ai_provider():
    groq_key = config.GROQ_API_KEY
    legacy_key = config.LEGACY_API_KEY

    if not groq_key and legacy_key.startswith("gsk_"):
        groq_key = legacy_key

    if not groq_key:
        # Keep the document engine's original OpenRouter implementation.
        return

    try:
        from groq import Groq
    except ImportError as exc:
        raise RuntimeError(
            "Groq SDK is missing. Install it in this virtual environment with: pip install groq"
        ) from exc

    groq_client = Groq(api_key=groq_key)
    model_name = config.GROQ_MODEL

    def _chat_via_groq(prompt, system_prompt=None, max_tokens=900,
                       stream_to_screen=True, **kwargs):
        messages = []
        if system_prompt:
            messages.append({"role": "system", "content": str(system_prompt)})

        user_content = str(prompt)
        image_bytes = kwargs.get("vision_image_bytes")
        if image_bytes and config.GROQ_VISION_MODEL:
            import base64
            mime = str(kwargs.get("vision_mime_type") or "image/png")
            encoded = base64.b64encode(bytes(image_bytes)).decode("ascii")
            user_content = [
                {"type": "text", "text": user_content},
                {"type": "image_url", "image_url": {"url": f"data:{mime};base64,{encoded}"}},
            ]
        messages.append({"role": "user", "content": user_content})

        chosen_model = model_name
        if isinstance(user_content, list):
            chosen_model = config.GROQ_VISION_MODEL or model_name
        elif kwargs.get("json_mode"):
            chosen_model = config.GROQ_MODEL_JSON or model_name

        # GPT-OSS on Groq uses max_completion_tokens. Stream chunks so the
        # web chat can capture output without changing the existing UI routes.
        try:
            stream = groq_client.chat.completions.create(
                model=chosen_model,
                messages=messages,
                max_completion_tokens=max(1, int(max_tokens)),
                temperature=config.GROQ_TEMPERATURE,
                top_p=1,
                reasoning_effort=config.GROQ_REASONING_EFFORT,
                stream=True,
            )

            pieces = []
            for chunk in stream:
                if not getattr(chunk, "choices", None):
                    continue
                delta = getattr(chunk.choices[0], "delta", None)
                # gpt-oss reasoning models put thinking in delta.reasoning and
                # the final answer in delta.content. Only collect content.
                content = getattr(delta, "content", None) if delta else None
                if content:
                    pieces.append(content)
                    if stream_to_screen:
                        print(content, end="", flush=True)

            result = "".join(pieces)
            try:
                usage = getattr(stream, "usage", None)
                if usage is not None:
                    logging.getLogger(__name__).info(
                        "AI usage model=%s prompt=%s completion=%s",
                        chosen_model,
                        getattr(usage, "prompt_tokens", None),
                        getattr(usage, "completion_tokens", None),
                    )
            except Exception:
                pass
        except Exception as exc:
            # Never let a provider error bubble up as an HTML 500 — every
            # caller expects a string and treats "Error" prefixed results
            # as failures.
            result = f"Error: AI request failed ({exc})"

        if stream_to_screen and result and not result.startswith("Error"):
            print()
        return result

    # The existing document engine calls this function for Q&A, summaries,
    # and natural-language edits. Redirect those calls to Groq when a Groq
    # key is configured, while preserving the function's existing call sites.
    _chat_via_groq.is_groq = True
    core.chat_with_openrouter = _chat_via_groq


_configure_ai_provider()

def _secret_key():
    configured = os.environ.get("FLASK_SECRET_KEY", "").strip()
    if configured:
        return configured
    path = WORK_DIR / ".secret_key"
    try:
        if path.exists():
            return path.read_text().strip()
        path.parent.mkdir(parents=True, exist_ok=True)
        key = secrets.token_hex(32)
        path.write_text(key)
        path.chmod(0o600)
        return key
    except OSError:
        return secrets.token_hex(32)


app = Flask(__name__)
app.secret_key = _secret_key()
app.config["MAX_CONTENT_LENGTH"] = 250 * 1024 * 1024  # 250 MB safety limit per request
@app.errorhandler(413)
def request_too_large(_error):
    return jsonify({"error": "Upload is too large. The maximum combined upload size is 250 MB."}), 413


@app.errorhandler(500)
def server_error(_error):
    # API clients call r.json(); an HTML 500 page crashes them with
    # "JSON.parse: unexpected character". Always answer JSON on /api/*.
    if request.path.startswith("/api/"):
        return jsonify({"error": "Internal server error. Check the server console for the traceback."}), 500
    return jsonify({"error": "Internal server error."}), 500


@app.errorhandler(Exception)
def unhandled_error(error):
    from werkzeug.exceptions import HTTPException
    if isinstance(error, HTTPException):
        return error
    if request.path.startswith("/api/"):
        return jsonify({"error": f"Server error: {error}"}), 500
    raise error


EDITOR_LOCK = threading.RLock()
JOB_LOCK = threading.Lock()
JOBS = {}
RATE_LOCK = threading.Lock()
RATE_BUCKETS = {}


def _rate_limited(bucket, limit, window=60):
    """Simple in-process token bucket per session for expensive AI endpoints."""
    key = (_sid(), bucket)
    now = time.time()
    with RATE_LOCK:
        entries = RATE_BUCKETS.setdefault(key, [])
        entries[:] = [t for t in entries if now - t < window]
        if len(entries) >= limit:
            return True
        entries.append(now)
        return False


@app.before_request
def _auth_gate():
    if not config.APP_TOKEN:
        return None
    if request.endpoint in {"static", "api_login"}:
        return None
    if session.get("authorized") is True:
        return None
    if request.headers.get("X-App-Token") == config.APP_TOKEN:
        session["authorized"] = True
        return None
    return jsonify({"error": "Unauthorized. Provide the app token."}), 401


@app.post("/api/login")
def api_login():
    payload = request.get_json(silent=True) or {}
    if str(payload.get("token", "")) == config.APP_TOKEN:
        session["authorized"] = True
        return jsonify({"ok": True})
    return jsonify({"error": "Invalid token."}), 401


def _clean_field(value, limit=200):
    """Strip control characters and cap user-supplied field lengths."""
    text = str(value or "").strip()
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", text)[:limit]


def _sid():
    if "sid" not in session:
        session["sid"] = uuid.uuid4().hex
    return session["sid"]


def _session_dir(sid=None):
    # An explicit sid lets background jobs use the same layout without a Flask
    # request context (session is a context-local proxy).
    path = WORK_DIR / "sessions" / (sid or _sid())
    path.mkdir(parents=True, exist_ok=True)
    return path


def _bind_core(state, sid=None):
    """Bind the active in-memory document state to the legacy core engine."""
    core.current_doc = state.get("doc")
    core.original_doc = state.get("original")
    core.current_doc_path = state.get("path")
    core.AUTOSAVE_CURRENT_PATH = state.get("autosave_path")
    core.UNDO_STACK = state.get("undo", [])
    core.REDO_STACK = state.get("redo", [])
    core.AUTOSAVE_DIR = str(_session_dir(sid) / "autosave")
    core.IMAGES_DIR = str(_session_dir(sid) / "images")
    core.TEMPLATES_DIR = str(BASE_DIR / "templates")
    core.LEGAL_CHECK_DIR = str(_session_dir(sid) / "legal_checks")
    core.AUTOSAVE_ENABLED = state.get("autosave_enabled", True)
    core.ensure_working_folders()


def _capture(fn):
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        result = fn()
    return result, buf.getvalue().strip()


def _state_from_core():
    return {
        "doc": core.current_doc,
        "original": core.original_doc,
        "path": core.current_doc_path,
        "autosave_path": core.AUTOSAVE_CURRENT_PATH,
        "undo": core.UNDO_STACK,
        "redo": core.REDO_STACK,
        "autosave_enabled": core.AUTOSAVE_ENABLED,
    }


def _bump_rev(state):
    """Invalidate the cached PDF only when the active document actually changed."""
    record = _active_state(state)
    if record is not None:
        record["rev"] = int(record.get("rev", 0)) + 1


app_state = {}


def _empty_state():
    return {"documents": {}, "active": None}


def _meta_path(sid):
    return _session_dir(sid) / "meta.json"


def _save_meta(sid, state):
    """Persist the session manifest so a server restart can reload documents."""
    payload = {
        "active": state.get("active"),
        "documents": [
            {
                "id": key,
                "path": record.get("path"),
                "rev": int(record.get("rev", 1)),
                "autosave_enabled": record.get("autosave_enabled", True),
                "outputs": record.get("outputs"),
                "generated": bool(record.get("generated")),
            }
            for key, record in state.get("documents", {}).items()
        ],
        "updated": time.time(),
    }
    try:
        _meta_path(sid).write_text(json.dumps(payload, indent=2))
    except OSError:
        pass


def _get_state():
    sid = _sid()
    if sid in app_state:
        return app_state[sid]

    state = _empty_state()
    meta_file = _meta_path(sid)
    if meta_file.exists():
        try:
            meta = json.loads(meta_file.read_text())
            for item in meta.get("documents", []):
                path = item.get("path")
                if not path or not Path(path).is_file():
                    continue
                doc = core.Document(path)
                state["documents"][item["id"]] = {
                    "doc": doc,
                    "original": copy.deepcopy(doc),
                    "path": path,
                    "autosave_path": None,
                    "undo": [],
                    "redo": [],
                    "autosave_enabled": item.get("autosave_enabled", True),
                    "rev": int(item.get("rev", 1)),
                    "outputs": item.get("outputs"),
                    "generated": bool(item.get("generated")),
                }
            active = meta.get("active")
            if active in state["documents"]:
                state["active"] = active
        except Exception:
            # A corrupt manifest simply starts a fresh workspace.
            state = _empty_state()
    app_state[sid] = state
    return state


def _active_state(state):
    key = state.get("active")
    return state.get("documents", {}).get(key) if key else None


def _sync_active(state, sid=None):
    active = _active_state(state)
    if active is not None:
        _bind_core(active, sid)
    else:
        _bind_core({"doc": None, "original": None, "path": None, "undo": [], "redo": [],
                    "autosave_path": None, "autosave_enabled": True}, sid)


def _store_active(state):
    """Persist all mutable core globals back into the active document record."""
    if state.get("active") is not None:
        key = state["active"]
        previous = state.setdefault("documents", {}).get(key) or {}
        updated = _state_from_core()
        # rev is web-layer metadata, not part of the legacy core globals.
        updated["rev"] = int(previous.get("rev", 0))
        if "outputs" in previous:
            updated["outputs"] = previous["outputs"]
        updated["generated"] = bool(previous.get("generated"))
        state["documents"][key] = updated
    _save_meta(_sid(), state)


def _cleanup_expired_sessions():
    root = WORK_DIR / "sessions"
    if not root.is_dir():
        return
    cutoff = time.time() - config.SESSION_TTL_DAYS * 86400
    for session_dir in list(root.iterdir()):
        if not session_dir.is_dir():
            continue
        try:
            meta = json.loads((session_dir / "meta.json").read_text())
            updated = float(meta.get("updated", 0))
        except (OSError, ValueError, TypeError):
            try:
                updated = session_dir.stat().st_mtime
            except OSError:
                continue
        if updated < cutoff:
            shutil.rmtree(session_dir, ignore_errors=True)
            app_state.pop(session_dir.name, None)


def _start_session_gc():
    def loop():
        while True:
            time.sleep(config.GC_INTERVAL_SECONDS)
            try:
                _cleanup_expired_sessions()
            except Exception:
                pass

    threading.Thread(target=loop, daemon=True).start()


_start_session_gc()


def _document_records(state):
    records = []
    for key, doc_state in state.get("documents", {}).items():
        path = doc_state.get("path") or key
        records.append({
            "id": key,
            "name": os.path.basename(path),
            "active": key == state.get("active"),
            "generated": bool(doc_state.get("generated")),
            "stats": _doc_stats(doc_state.get("doc"), doc_state.get("path")),
        })
    return records


def _activate(state, key):
    if key not in state.get("documents", {}):
        return False
    _store_active(state)
    state["active"] = key
    _sync_active(state)
    return True


def _delete_document_files(state, sid, key):
    """Remove a document from state and delete the files it owns."""
    record = state.get("documents", {}).pop(key, None)
    if record is None:
        return False

    paths = [record.get("path"), record.get("autosave_path")]
    outputs = record.get("outputs") or {}
    if isinstance(outputs, dict):
        for item in outputs.get("output_images") or []:
            if isinstance(item, dict):
                paths.append(item.get("path"))
        paths.append(outputs.get("flowchart_image"))
    stem = Path(record.get("path") or key).stem
    for folder, pattern in (
        ("autosave", f"{stem}_autosave*.docx"),
        ("preview", "working_document_r*.docx"),
        ("preview", "working_document_r*.pdf"),
    ):
        paths.extend(str(p) for p in (_session_dir(sid) / folder).glob(pattern))
    for value in paths:
        if not value:
            continue
        try:
            Path(value).unlink(missing_ok=True)
        except OSError:
            pass

    if state.get("active") == key:
        state["active"] = next(iter(state.get("documents", {})), None)
    _sync_active(state, sid)
    _save_meta(sid, state)
    return True


def _unique_document_id(state, filename):
    stem = Path(filename).stem
    key = stem
    n = 2
    while key in state.get("documents", {}):
        key = f"{stem}-{n}"
        n += 1
    return key


def _doc_stats(doc, path=None):
    if doc is None:
        return None
    images = 0
    for p in doc.paragraphs:
        if "<w:drawing" in p._element.xml or "drawing" in p._element.xml:
            images += 1
    name_path = path or (core.current_doc_path if doc is core.current_doc else None)
    return {
        "paragraphs": len(doc.paragraphs),
        "tables": len(doc.tables),
        "sections": len(doc.sections),
        "images": images,
        "name": os.path.basename(name_path) if name_path else "document.docx",
    }


def _preview(doc, limit=80):
    if doc is None:
        return []
    items = []
    for i, p in enumerate(doc.paragraphs):
        text = p.text.strip()
        if not text:
            continue
        items.append({
            "index": i,
            "type": core.identify_paragraph_type(p),
            "text": text,
        })
        if len(items) >= limit:
            break
    return items


def _pdf_cache_path(rev):
    return _session_dir() / "preview" / f"working_document_r{rev}.pdf"


def _snapshot_docx(rev):
    """Save the active document as a revision-specific file (call under EDITOR_LOCK)."""
    session_preview = _session_dir() / "preview"
    session_preview.mkdir(parents=True, exist_ok=True)
    path = session_preview / f"working_document_r{rev}.docx"
    core.current_doc.save(str(path))
    return path


def _convert_docx_to_pdf(docx_path, session_preview):
    """Run LibreOffice with one profile per session, recreated once on failure."""
    profile_dir = session_preview / ".lo-profile"
    profile_dir.mkdir(parents=True, exist_ok=True)

    def run():
        cmd = [
            "soffice",
            f"-env:UserInstallation={profile_dir.resolve().as_uri()}",
            "--headless",
            "--convert-to", "pdf",
            "--outdir", str(session_preview),
            str(docx_path),
        ]
        env = os.environ.copy()
        # Keep LibreOffice off the desktop session during headless conversion.
        env["SAL_USE_VCLPLUGIN"] = "gen"
        return subprocess.run(cmd, capture_output=True, text=True, timeout=90, env=env)

    result = run()
    generated = session_preview / f"{docx_path.stem}.pdf"
    if result.returncode != 0 or not generated.exists():
        # A corrupt/stale LO profile can crash UNO; recreate it and retry once.
        shutil.rmtree(profile_dir, ignore_errors=True)
        profile_dir.mkdir(parents=True, exist_ok=True)
        result = run()
    if result.returncode != 0 or not generated.exists():
        detail = (result.stderr or result.stdout or "unknown LibreOffice error").strip()
        raise RuntimeError(f"Could not render document preview: {detail[-1000:]}")
    return generated


def _render_pdf(docx_path, rev):
    """Convert a revision snapshot; safe to run outside EDITOR_LOCK."""
    session_preview = _session_dir() / "preview"
    session_preview.mkdir(parents=True, exist_ok=True)
    pdf_path = _pdf_cache_path(rev)
    if pdf_path.exists():
        return pdf_path
    generated = _convert_docx_to_pdf(docx_path, session_preview)
    if generated != pdf_path:
        generated.replace(pdf_path)
    # Only the newest revision's cached PDF is useful.
    for stale in session_preview.glob("working_document_r*.pdf"):
        if stale != pdf_path:
            stale.unlink(missing_ok=True)
    return pdf_path


def _preview_url_for(state):
    record = _active_state(state)
    rev = int(record.get("rev", 0)) if record else 0
    return f"/api/preview.pdf?rev={rev}"


def _preview_url():
    return _preview_url_for(_get_state())


@app.get("/")
def index():
    state = _get_state()
    with EDITOR_LOCK:
        _sync_active(state)
        stats = _doc_stats(core.current_doc)
        preview = _preview(core.current_doc)
        documents = _document_records(state)
    return render_template("index.html", stats=stats, preview=preview, documents=documents)


@app.post("/api/upload")
def upload():
    files = request.files.getlist("files") or request.files.getlist("file")
    files = [f for f in files if f and f.filename]
    if not files:
        return jsonify({"error": "Please choose at least one document."}), 400

    allowed = {".docx", ".pdf", ".png", ".jpg", ".jpeg", ".webp", ".bmp"}
    state = _get_state()
    added, auxiliary, errors = [], [], []

    with EDITOR_LOCK:
        for file in files:
            suffix = Path(file.filename).suffix.lower()
            if suffix not in allowed:
                errors.append(f"{file.filename}: unsupported file type")
                continue
            # Keep individual uploads reasonably bounded while allowing a large
            # multi-file workspace upload.
            try:
                file.stream.seek(0, os.SEEK_END)
                file_size = file.stream.tell()
                file.stream.seek(0)
            except (OSError, AttributeError):
                file_size = 0
            if file_size <= 0:
                errors.append(f"{file.filename}: file is empty")
                continue
            if file_size > 50 * 1024 * 1024:
                errors.append(f"{file.filename}: file is larger than 50 MB")
                continue
            name = secure_filename(file.filename) or f"upload{suffix or '.docx'}"
            # Avoid overwriting another upload with the same filename.
            path = _session_dir() / "uploads" / name
            path.parent.mkdir(parents=True, exist_ok=True)
            if path.exists():
                base, ext = path.stem, path.suffix
                n = 2
                while path.exists():
                    path = path.parent / f"{base}-{n}{ext}"
                    n += 1
                name = path.name
            file.save(path)

            if suffix != ".docx":
                auxiliary.append({"name": name, "type": suffix[1:].upper(), "path": str(path)})
                continue

            try:
                doc = core.Document(str(path))
                import copy as _copy
                key = _unique_document_id(state, name)
                state["documents"][key] = {
                    "doc": doc,
                    "original": _copy.deepcopy(doc),
                    "path": str(path),
                    "autosave_path": None,
                    "undo": [],
                    "redo": [],
                    "autosave_enabled": True,
                    "rev": 1,
                }
                added.append(key)
            except Exception as exc:
                errors.append(f"{name}: {exc}")

        if added:
            # New uploads become the active selection; previously loaded files remain available.
            state["active"] = added[-1]
            _sync_active(state)
            core.autosave_current_document("initial load")
            _store_active(state)

        return jsonify({
            "ok": bool(added or auxiliary),
            "added": added,
            "auxiliary": auxiliary,
            "errors": errors,
            "active": state.get("active"),
            "documents": _document_records(state),
            "stats": _doc_stats(core.current_doc),
            "preview": _preview(core.current_doc),
            "preview_url": _preview_url() if core.current_doc is not None else None,
            "can_undo": bool(core.UNDO_STACK),
            "can_redo": bool(core.REDO_STACK),
            "message": f"Loaded {len(added)} DOCX file(s)." if added else "Files uploaded.",
        })


@app.post("/api/generate-report")
def generate_report():
    """Generate a full MSBTE micro-project report and load it into the session."""
    if _rate_limited("generate", 10):
        return jsonify({"error": "Too many generation requests. Try again shortly."}), 429

    topic = _clean_field(request.form.get("topic"))
    description = _clean_field(request.form.get("description"), 4000)
    subject_name = _clean_field(request.form.get("subject_name"))
    subject_code = _clean_field(request.form.get("subject_code"), 40)
    department = _clean_field(
        request.form.get("department") or "Computer Engineering (Aided)"
    )
    semester = _clean_field(request.form.get("semester"), 20)
    academic_year = _clean_field(request.form.get("academic_year"), 30)
    guide_name = _clean_field(request.form.get("guide_name"))
    college_name = _clean_field(request.form.get("college_name"))
    no_value = {"0", "false", "no", "off"}
    auto_code = request.form.get("auto_code", "1").strip().lower() not in no_value
    want_flowchart = request.form.get("flowchart", "1").strip().lower() not in no_value

    try:
        members = json.loads(request.form.get("members") or "[]")
        if not isinstance(members, list):
            members = []
    except json.JSONDecodeError:
        members = []

    members = [
        {key: _clean_field(m.get(key), 120) for key in
         ("name", "roll_no", "enrolment_no", "seat_no")}
        for m in members
        if isinstance(m, dict) and _clean_field(m.get("name"), 120)
    ]
    if len(members) > 10:
        return jsonify({"error": "At most 10 team members are supported."}), 400

    errors = []
    if not topic:
        errors.append("Micro-project topic is required.")
    if not members:
        errors.append("At least one team member with a name is required.")
    if errors:
        return jsonify({"error": " ".join(errors), "errors": errors}), 400

    # Fail before any AI spend when the college template no longer matches.
    missing_anchors = validate_template()
    if missing_anchors:
        return jsonify({
            "error": "The report template is missing expected sections; generation was not started.",
            "missing_anchors": missing_anchors,
        }), 422

    syllabus_file = request.files.get("syllabus")
    syllabus_text = ""
    if syllabus_file and syllabus_file.filename:
        suffix = Path(syllabus_file.filename).suffix.lower()
        if suffix not in {".docx", ".pdf"}:
            return jsonify({"error": "Syllabus must be a .docx or .pdf file."}), 400
        try:
            syllabus_file.stream.seek(0, os.SEEK_END)
            size = syllabus_file.stream.tell()
            syllabus_file.stream.seek(0)
        except (OSError, AttributeError):
            size = 0
        if size <= 0:
            return jsonify({"error": "The uploaded syllabus file is empty."}), 400
        if size > 20 * 1024 * 1024:
            return jsonify({"error": "Syllabus file is larger than 20 MB."}), 400

        saved = _session_dir() / "uploads" / (secure_filename(syllabus_file.filename) or "syllabus.docx")
        saved.parent.mkdir(parents=True, exist_ok=True)
        syllabus_file.save(saved)
        try:
            syllabus_text = extract_syllabus_text(saved)
        except Exception as exc:
            return jsonify({"error": f"Could not read syllabus: {exc}"}), 400

    job_id = uuid.uuid4().hex
    sid = _sid()
    job = {"status": "queued", "step": "queued", "result": None, "error": None}
    with JOB_LOCK:
        # Keep job history bounded: drop entries older than 24 hours.
        cutoff = time.time() - 24 * 3600
        for key in [k for k, v in JOBS.items() if v.get("created", 0) < cutoff]:
            JOBS.pop(key, None)
        job["created"] = time.time()
        JOBS[(sid, job_id)] = job

    @copy_current_request_context
    def worker():
        nonlocal description, subject_name, subject_code
        try:
            job["status"] = "running"
            job["step"] = "extracting_cos"
            state = _get_state()
            # 1. Extract course outcomes from the syllabus (AI), if provided.
            course_outcomes = []
            if syllabus_text.strip():
                try:
                    parsed = parse_syllabus(core.chat_with_openrouter, syllabus_text)
                    course_outcomes = parsed.get("course_outcomes") or []
                    if not subject_name:
                        subject_name = parsed.get("subject_name") or ""
                    if not subject_code:
                        subject_code = parsed.get("subject_code") or ""
                except Exception as exc:
                    errors.append(f"Syllabus parsing failed, continuing without COs: {exc}")

            if not course_outcomes:
                course_outcomes = [
                    "CO1: Study the core concepts related to the micro-project topic.",
                    "CO2: Design and implement a working solution for the chosen problem.",
                    "CO3: Test, debug, and validate the implemented solution.",
                    "CO4: Document the work in the prescribed MSBTE micro-project report format.",
                ]

            job["step"] = "drafting_description"
            # 1b. Draft the project description with the AI when it is missing or
            # only a line or two long — the report needs a real Aim paragraph.
            def _topic_aware_fallback():
                return (
                    f'This micro-project, entitled "{topic}", has been undertaken '
                    f"by the team as part of the {subject_name or 'diploma'} "
                    "curriculum to gain practical, hands-on experience of the "
                    "subject's core concepts. It proposes a working solution to a "
                    "real problem in this field, applying the design, "
                    "implementation and testing practices taught in the course. "
                    "The work covers study of the problem, design of the solution, "
                    "coding, testing and documentation in the prescribed MSBTE "
                    "micro-project report format."
                )

            def _usable_description(text):
                text = str(text or "").strip()
                if len(text.split()) < 15:
                    return False
                low = text.lower()
                # A bare topic/subject echo is not a description.
                if topic and low == topic.strip().lower():
                    return False
                if subject_name and low == subject_name.strip().lower():
                    return False
                return True

            if len(description.split()) < 15:
                try:
                    drafted = generate_description(
                        core.chat_with_openrouter,
                        topic=topic,
                        subject_name=subject_name,
                        members=members,
                        syllabus_text=syllabus_text,
                    )
                    if _usable_description(drafted):
                        if description:
                            errors.append(
                                "Your description was short, so the AI drafted a fuller one for the report."
                            )
                        description = drafted
                    else:
                        raise RuntimeError("AI returned an empty or too-short description")
                except Exception as exc:
                    if not _usable_description(description):
                        description = _topic_aware_fallback()
                        errors.append(
                            f"AI description drafting failed ({exc}); a topic-aware description was generated for the Aim."
                        )
                    else:
                        errors.append(
                            f"AI description drafting failed ({exc}); your description was used."
                        )

            # Final safety net: the Aim must never be a bare word or short phrase.
            if not _usable_description(description):
                description = _topic_aware_fallback()
                errors.append("The Aim was completed with a generated description.")

            job["step"] = "writing_content"
            # 2. Generate all narrative sections with the AI provider.
            try:
                content = generate_report_content(
                    core.chat_with_openrouter,
                    topic=topic,
                    description=description,
                    subject_name=subject_name or topic,
                    course_outcomes=course_outcomes,
                    members=members,
                )
            except Exception as exc:
                job["status"] = "error"
                job["error"] = f"AI content generation failed: {exc}"
                return

            # 2b. Write a program for the topic, actually run it, and capture
            # its real output as a terminal-screenshot image for Annexure-III.
            outputs = None
            code_language = ""
            code_output = ""
            code_ok = False
            if auto_code:
                job["step"] = "generating_code"
                try:
                    generated = generate_code(
                        core.chat_with_openrouter,
                        topic=topic,
                        subject_name=subject_name or topic,
                        description=description,
                        course_outcomes=course_outcomes,
                    )
                except Exception as exc:
                    generated = None
                    errors.append(
                        f"Code generation failed ({exc}); Annexure-III was left as placeholders."
                    )
                if generated:
                    generated["include_flowchart"] = want_flowchart
                    job["step"] = "running_code"
                    generated, run, repaired = run_with_repair(
                        core.chat_with_openrouter, generated, topic
                    )
                    if repaired:
                        errors.append(
                            "The first generated program did not run; it was rewritten and run again."
                        )
                    generated["output"] = run.get("output", "")
                    code_ok = bool(run.get("ok"))
                    code_language = generated["language"]
                    code_output = generated["output"]
                    if not code_ok:
                        errors.append(
                            "The generated program did not run cleanly; its error output is shown in the report."
                        )
                    upload_root = _session_dir(sid) / "uploads"
                    upload_root.mkdir(parents=True, exist_ok=True)
                    image_stem = re.sub(r"[^A-Za-z0-9]+", "_", topic).strip("_")[:40] or "program"
                    try:
                        generated["output_images"] = build_output_images(
                            core.chat_with_openrouter, generated,
                            topic=topic, stem=image_stem, folder=upload_root, count=2,
                        )
                        generated["flowchart_name"] = f"Algorithm flowchart — {topic}"
                    except Exception as exc:
                        errors.append(f"Could not render the output image ({exc}); text output was used.")
                    if want_flowchart:
                        try:
                            chart = generate_flowchart_image(
                                generated.get("algorithm") or [],
                                upload_root / f"{image_stem}_flowchart.png",
                            )
                            if chart is not None:
                                generated["flowchart_image"] = str(chart)
                        except Exception as exc:
                            errors.append(f"Could not draw the flowchart image ({exc}).")
                    outputs = generated

            job["step"] = "building_document"
            # 3. Build the DOCX. A previous generated report is overwritten in
            # place instead of piling up as Report-2.docx, Report-3.docx, ...
            existing_generated = [
                (key, record) for key, record in state.get("documents", {}).items()
                if record.get("generated")
            ]
            replace_key = existing_generated[0][0] if existing_generated else None
            if replace_key:
                path = Path(existing_generated[0][1]["path"])
                filename = path.name
            else:
                safe_stem = re.sub(r"[^A-Za-z0-9]+", "_", topic).strip("_")[:60] or "micro_project"
                filename = f"{safe_stem}_Report.docx"
                path = _session_dir(sid) / "uploads" / filename
                n = 2
                while path.exists():
                    path = _session_dir(sid) / "uploads" / f"{safe_stem}_Report-{n}.docx"
                    n += 1
                filename = path.name

            spec = {
                "college_name": college_name,
                "department": department,
                "semester": semester or "5",
                "academic_year": academic_year,
                "guide_name": guide_name,
                "topic": topic,
                "subject_name": subject_name,
                "subject_code": subject_code,
                "description": description,
                "course_outcomes": course_outcomes,
                "members": members,
                "content": content,
                "outputs": outputs,
            }
            try:
                build_report(spec, path)
            except Exception as exc:
                job["status"] = "error"
                job["error"] = f"Report document build failed: {exc}"
                return

            job["step"] = "loading_document"
            with EDITOR_LOCK:
                # 4. Load the generated report into the session as the active document.
                import copy as _copy
                try:
                    doc = core.Document(str(path))
                except Exception as exc:
                    job["status"] = "error"
                    job["error"] = f"Generated report could not be opened: {exc}"
                    return

                key = replace_key or _unique_document_id(state, filename)
                # Drop any older generated duplicates left over from before
                # replacement was implemented.
                for extra_key, _ in existing_generated:
                    if extra_key != key:
                        _delete_document_files(state, sid, extra_key)
                state["documents"][key] = {
                    "doc": doc,
                    "original": _copy.deepcopy(doc),
                    "path": str(path),
                    "autosave_path": None,
                    "undo": [],
                    "redo": [],
                    "autosave_enabled": True,
                    "rev": 1,
                    "outputs": outputs,
                    "generated": True,
                }
                state["active"] = key
                _sync_active(state, sid)
                core.autosave_current_document("report generated")
                _store_active(state)

                if outputs:
                    message = (
                        f"Report generated for \"{topic}\". Annexure-III contains the generated "
                        f"{code_language} code, its algorithm flowchart and an image of the "
                        "program's actual output. Use the chat to refine any section."
                    )
                else:
                    message = (
                        f"Report generated for \"{topic}\". Annexure-III has placeholders for "
                        "code and output. Use the chat to refine any section."
                    )
                job["result"] = {
                    "ok": True,
                    "message": message,
                    "errors": errors,
                    "active": key,
                    "documents": _document_records(state),
                    "stats": _doc_stats(core.current_doc),
                    "preview": _preview(core.current_doc),
                    "preview_url": _preview_url_for(state),
                    "can_undo": bool(core.UNDO_STACK),
                    "can_redo": bool(core.REDO_STACK),
                    "course_outcomes": course_outcomes,
                    "description_used": description,
                    "code_language": code_language,
                    "code_output": code_output,
                    "code_ok": code_ok,
                }


            job["status"] = "done"
        except Exception as exc:
            job["status"] = "error"
            job["error"] = str(exc)

    threading.Thread(target=worker, daemon=True).start()
    return jsonify({"ok": True, "job_id": job_id, "status": "queued"}), 202


@app.get("/api/template-status")
def template_status():
    missing = validate_template()
    return jsonify({"ok": not missing, "missing_anchors": missing})


@app.get("/api/preview-status")
def preview_status():
    tool = shutil.which("soffice") or shutil.which("libreoffice")
    return jsonify({"available": bool(tool), "tool": tool})


@app.get("/api/jobs/<job_id>")
def job_status(job_id):
    with JOB_LOCK:
        job = JOBS.get((_sid(), job_id))
    if job is None:
        return jsonify({"error": "Unknown job."}), 404
    status = job["status"]
    if status == "done":
        return jsonify({"status": "done", "result": job["result"]})
    if status == "error":
        return jsonify({"status": "error", "error": job["error"]}), 502
    return jsonify({"status": status, "step": job["step"]})


@app.get("/api/state")
def api_state():
    with EDITOR_LOCK:
        state = _get_state()
        _sync_active(state)
        return jsonify({
            "loaded": core.current_doc is not None,
            "active": state.get("active"),
            "documents": _document_records(state),
            "stats": _doc_stats(core.current_doc),
            "preview": _preview(core.current_doc),
            "preview_url": _preview_url() if core.current_doc is not None else None,
            "can_undo": bool(core.UNDO_STACK),
            "can_redo": bool(core.REDO_STACK),
        })


def _workspace_response(state):
    return {
        "ok": True,
        "loaded": core.current_doc is not None,
        "active": state.get("active"),
        "documents": _document_records(state),
        "stats": _doc_stats(core.current_doc),
        "preview": _preview(core.current_doc),
        "preview_url": _preview_url() if core.current_doc is not None else None,
        "can_undo": bool(core.UNDO_STACK),
        "can_redo": bool(core.REDO_STACK),
    }


@app.post("/api/delete")
def delete_document():
    payload = request.get_json(silent=True) or {}
    key = str(payload.get("id") or "").strip()
    with EDITOR_LOCK:
        state = _get_state()
        if not _delete_document_files(state, _sid(), key):
            return jsonify({"error": "Document is not loaded."}), 404
        return jsonify(_workspace_response(state))


@app.post("/api/clear")
def clear_workspace():
    with EDITOR_LOCK:
        state = _get_state()
        sid = _sid()
        for key in list(state.get("documents", {})):
            _delete_document_files(state, sid, key)
        return jsonify(_workspace_response(state))


@app.post("/api/select")
def select_document():
    payload = request.get_json(silent=True) or {}
    key = str(payload.get("id", "")).strip()
    with EDITOR_LOCK:
        state = _get_state()
        if not _activate(state, key):
            return jsonify({"error": "Document is not loaded."}), 404
        _store_active(state)
        return jsonify({
            "ok": True,
            "active": key,
            "documents": _document_records(state),
            "stats": _doc_stats(core.current_doc),
            "preview": _preview(core.current_doc),
            "preview_url": _preview_url(),
            "can_undo": bool(core.UNDO_STACK),
            "can_redo": bool(core.REDO_STACK),
        })


@app.get("/api/preview.pdf")
def preview_pdf():
    state = _get_state()
    with EDITOR_LOCK:
        _sync_active(state)
        if core.current_doc is None:
            return jsonify({"error": "Upload a DOCX document first."}), 404
        record = _active_state(state)
        rev = int(record.get("rev", 0)) if record else 0
        pdf_path = _pdf_cache_path(rev)
        if pdf_path.exists():
            return send_file(pdf_path, mimetype="application/pdf", max_age=0)
        # Snapshot under the lock so no other request can mutate the document
        # while it is being written; LibreOffice itself runs WITHOUT the lock.
        docx_path = _snapshot_docx(rev)
    try:
        pdf = _render_pdf(docx_path, rev)
    except RuntimeError as exc:
        return jsonify({"error": str(exc)}), 500
    return send_file(pdf, mimetype="application/pdf", max_age=0)


@contextlib.contextmanager
def _web_command_environment():
    """Make terminal commands operate on files uploaded to this web session."""
    upload_root = _session_dir() / "uploads"
    upload_root.mkdir(parents=True, exist_ok=True)
    old_cwd = os.getcwd()
    old_input = builtins.input
    try:
        os.chdir(upload_root)
        # A few terminal commands ask for y/N confirmation. In the web UI the
        # user's explicit command is treated as approval so the request never
        # blocks waiting for terminal input.
        builtins.input = lambda prompt="": "y"
        yield upload_root
    finally:
        builtins.input = old_input
        os.chdir(old_cwd)


def _session_file_snapshot(root):
    snap = {}
    try:
        for path in root.iterdir():
            if path.is_file() and path.suffix.lower() in {".docx", ".pdf"}:
                try:
                    snap[path.name] = path.stat().st_mtime_ns
                except OSError:
                    pass
    except OSError:
        pass
    return snap


def _session_file_links(root, before=None):
    links = []
    before = before or {}
    try:
        for path in sorted(root.iterdir(), key=lambda x: x.stat().st_mtime, reverse=True):
            if path.is_file() and path.suffix.lower() in {".docx", ".pdf"}:
                try:
                    if path.name in before and path.stat().st_mtime_ns == before[path.name]:
                        continue
                except OSError:
                    continue
                links.append({"name": path.name, "url": f"/api/session-file/{path.name}"})
    except OSError:
        pass
    return links


def _command_is_mutating(text):
    low = text.lower().strip()
    return (
        low.startswith("doc edit") or low.startswith("table edit") or
        low.startswith("edit table ") or low.startswith("replace image ") or
        low.startswith("change ") or low.startswith("replace ") or
        low.startswith("rewrite paragraph") or low.startswith("rewrite paragraphs") or
        low.startswith("simplify paragraph") or low.startswith("simplify paragraphs") or
        low in ("reset", "improve format", "improve formatting", "format") or
        low.startswith("format --") or low.startswith("reconstruct ") or
        low.startswith("improvements --apply")
    )


# CLI features with no place in the web editor (external web search, terminal
# rebuilds, Telegram, etc.). They remain available in the standalone engine.
WEB_BLOCKED_COMMANDS = (
    "reconstruct", "check", "compare", "format --", "index images",
    "improvements", "telegram", "list templates",
)


def _run_single_command(state, text):
    """Run one command against the currently active document and persist it."""
    _sync_active(state)

    low_input = text.strip().lower()
    if low_input.startswith(WEB_BLOCKED_COMMANDS) or low_input in {
        "reconstruct", "check", "compare", "improvements", "index images"
    }:
        return {
            "output": "That terminal command is disabled in the web editor.",
            "changed": False,
            "files": [],
        }

    # `load <file>` / `open <file>` selects an already-uploaded document instead
    # of creating a second hidden core document.
    m = re.match(r"^(?:load|open)\s+(.+)$", text.strip(), re.I)
    if m:
        wanted = m.group(1).strip().strip('"')
        for key, doc_state in state.get("documents", {}).items():
            if os.path.basename(doc_state.get("path", "")).lower() == os.path.basename(wanted).lower() or key.lower() == wanted.lower():
                _activate(state, key)
                _store_active(state)
                return {
                    "output": f"[{os.path.basename(core.current_doc_path)}] Loaded.",
                    "changed": False,
                    "files": [],
                }
        return {"output": f"Couldn't find '{wanted}' among loaded documents. Use 'list docs'.",
                "changed": False, "files": []}

    with _web_command_environment() as upload_root:
        file_snapshot = _session_file_snapshot(upload_root)
        before = copy.deepcopy(core.current_doc) if core.current_doc is not None else None
        before_xml = before._element.xml if before is not None else None
        capture = io.StringIO()
        with contextlib.redirect_stdout(capture):
            if text.lower().strip() == "exit":
                print("The web session stays open. Use the browser to continue working.")
            elif text.startswith("--"):
                question = text[2:].strip()
                if question:
                    core.chat_with_openrouter(question, max_tokens=500)
            elif core.handle_convert_command(text):
                pass
            elif core.handle_doc_command(text):
                pass
            elif core.current_doc is not None and core._natural_prompt_is_likely_edit(text):
                _, natural_output = _capture(lambda: core.natural_document_edit(text))
                if natural_output:
                    print(natural_output)
            else:
                return None

        if core.current_doc_path and not os.path.isabs(core.current_doc_path):
            core.current_doc_path = str((upload_root / core.current_doc_path).resolve())

        after_xml = core.current_doc._element.xml if core.current_doc is not None else None
        changed = before_xml != after_xml
        if changed:
            _bump_rev(state)
        low = text.lower().strip()
        history_command = (
            _command_is_mutating(text)
            or (core.current_doc is not None and core._natural_prompt_is_likely_edit(text))
        ) and low not in {"undo", "u", "redo", "r"}
        if changed and before is not None and core.current_doc is not None and history_command:
            core._push_undo_snapshot(before)
            core.autosave_current_document("web command")
        _store_active(state)
        output = capture.getvalue().strip()
        files = _session_file_links(upload_root, file_snapshot)
        return {"output": output or "Command completed.", "changed": changed, "files": files}


def _run_terminal_command(state, text):
    """Run a command, optionally across every loaded DOCX with `--all`."""
    raw = text.strip()
    if not raw:
        return None

    # --all is a command modifier, not part of the underlying command syntax.
    # It can appear at the end: change "Load" to "Road" --all
    # or before a command: --all change "Load" to "Road"
    all_mode = bool(re.search(r"\s--all\s*$", raw, re.I) or re.match(r"^--all(?:\s+|$)", raw, re.I))
    if not all_mode:
        return _run_single_command(state, raw)

    command = re.sub(r"\s--all\s*$", "", raw, flags=re.I).strip()
    command = re.sub(r"^--all\s+", "", command, flags=re.I).strip()
    if not command:
        return {"output": "Usage: <command> --all  (example: change \"Load\" to \"Road\" --all)",
                "changed": False, "files": []}

    documents = list(state.get("documents", {}).keys())
    original_active = state.get("active")
    if not documents:
        return {"output": "No DOCX documents are loaded.", "changed": False, "files": []}

    reports = []
    changed_any = False
    all_files = []
    for key in documents:
        state["active"] = key
        result = _run_single_command(state, command)
        if result is None:
            reports.append(f"[{key}] Unknown command: {command}")
            continue
        changed_any |= bool(result["changed"])
        all_files.extend(result.get("files", []))
        reports.append(f"[{os.path.basename(state['documents'][key].get('path',''))}] {result['output'] or 'completed'}")

    # Restore the user's original active document after a batch operation.
    state["active"] = original_active if original_active in documents else documents[-1]
    _sync_active(state)
    _store_active(state)
    return {
        "output": "Applied to all loaded documents.\n\n" + "\n".join(reports),
        "changed": changed_any,
        "files": all_files,
    }


def _handle_code_chat(state, sid, text):
    """Handle code rerun / translate / image commands. None = not applicable."""
    record = _active_state(state)
    outputs = record.get("outputs") if record else None
    if not outputs or not isinstance(outputs, dict) or not outputs.get("code"):
        return None

    low = text.strip().lower()
    rerun = bool(re.search(
        r"\b(?:re-?run|run\s+(?:the\s+)?(?:code|program)(?:\s+again)?|execute\s+(?:the\s+)?(?:code|program))\b",
        low,
    ))
    language_match = re.search(
        r"\b(?:rewrite|change|convert|translate|write)\b.{0,70}?\b(?:code|program)\b"
        r".{0,30}?\b(?:in|to|as)\s+(python|c\+\+|cpp|c|java|javascript|js)\b",
        low,
    )
    if not language_match:
        language_match = re.search(
            r"\b(?:change|set)\s+(?:the\s+)?language\s+to\s+(python|c\+\+|cpp|c|java|javascript|js)\b",
            low,
        )
    count_match = re.search(
        r"\b(?:add|set|make|show)\s+(\d+)\s+(?:different\s+)?(?:images?|screenshots?|figures?)\b",
        low,
    )
    add_images = bool(re.search(
        r"\badd\s+(?:some\s+|more\s+|different\s+|another\s+)?(?:images?|screenshots?|figures?)\b",
        low,
    ))
    remove_images = bool(re.search(
        r"\b(?:remove|delete|clear)\s+(?:all\s+|the\s+)?(?:output\s+)?(?:images?|screenshots?|figures?)\b",
        low,
    ))
    name_match = re.search(
        r"\b(?:name|label|caption)\s+(?:the\s+)?(?:output\s+)?image\s+(?:as\s+|to\s+)?(.+)$",
        text.strip(), re.IGNORECASE,
    )
    if not any((rerun, language_match, count_match, add_images, remove_images, name_match)):
        return None

    notes = []
    if language_match:
        target = normalize_language(language_match.group(1))
        translated = translate_code(
            core.chat_with_openrouter,
            code=str(outputs.get("code") or ""),
            source_language=str(outputs.get("language") or ""),
            target_language=target,
            topic=Path(record.get("path") or "micro-project").stem,
        )
        if not translated:
            return {
                "output": "The code could not be translated; nothing was changed.",
                "changed": False, "files": [],
            }
        outputs.update(translated)
        notes.append(f"Code rewritten in {target}.")
        rerun = True

    if rerun:
        outputs, result, repaired = run_with_repair(
            core.chat_with_openrouter, outputs,
            Path(record.get("path") or "micro-project").stem,
        )
        outputs["output"] = result.get("output", "")
        outputs["code_ok"] = bool(result.get("ok"))
        notes.append(
            f"Program run {'successfully' if outputs['code_ok'] else 'with errors'}."
        )
        if repaired:
            notes.append("The first run failed, so the code was rewritten and run again.")
        if not outputs["code_ok"]:
            notes.append(outputs["output"][:300])

    if remove_images:
        outputs["output_images"] = []
        notes.append("Output images removed; the text output is shown instead.")
    elif count_match or add_images:
        count = int(count_match.group(1)) if count_match else 2
        upload_root = _session_dir(sid) / "uploads"
        upload_root.mkdir(parents=True, exist_ok=True)
        stem = re.sub(r"[^A-Za-z0-9]+", "_", Path(record.get("path") or "program").stem)[:40] or "program"
        try:
            outputs["output_images"] = build_output_images(
                core.chat_with_openrouter, outputs,
                topic=Path(record.get("path") or "micro-project").stem,
                stem=stem, folder=upload_root, count=count,
            )
            notes.append(f"Added {len(outputs['output_images'])} output image(s).")
        except Exception as exc:
            notes.append(f"Could not create output images: {exc}")

    if name_match:
        label = name_match.group(1).strip(" .\"'")[:80]
        images = outputs.get("output_images") or []
        if images:
            images[0]["name"] = label
        else:
            outputs["output_image_name"] = label
        notes.append(f"Output image named “{label}”.")

    before = copy.deepcopy(core.current_doc)
    try:
        _fill_outputs(core.current_doc, outputs)
    except Exception as exc:
        return {"output": f"Could not update Annexure-III: {exc}", "changed": False, "files": []}
    if before._element.xml != core.current_doc._element.xml:
        core._push_undo_snapshot(before)
        _bump_rev(state)
    record["outputs"] = outputs
    core.autosave_current_document("code chat")
    _store_active(state)
    files = [
        {"name": Path(item["path"]).name, "url": f"/api/session-file/{Path(item['path']).name}"}
        for item in outputs.get("output_images", [])
        if Path(item.get("path", "")).exists()
    ]
    return {"output": "\n".join(notes) or "Annexure-III updated.", "changed": True, "files": files}


@app.post("/api/chat")
def chat():
    if _rate_limited("chat", 30):
        return jsonify({"error": "Too many messages. Try again shortly."}), 429
    payload = request.get_json(silent=True) or {}
    text = str(payload.get("message", "")).strip()
    if not text:
        return jsonify({"error": "Message cannot be empty."}), 400

    with EDITOR_LOCK:
        state = _get_state()
        _sync_active(state)

        # Code/output commands act on the generated Annexure-III content first.
        code_result = _handle_code_chat(state, _sid(), text)
        if code_result is not None:
            return jsonify({
                "ok": True,
                "type": "code",
                "message": code_result["output"],
                "changed": code_result["changed"],
                "stats": _doc_stats(core.current_doc),
                "preview_url": _preview_url(),
                "can_undo": bool(core.UNDO_STACK),
                "can_redo": bool(core.REDO_STACK),
                "files": code_result["files"],
            })

        # First give the exact terminal command dispatcher a chance. This makes
        # the web chat a command console as well as a natural-language assistant.
        command_result = _run_terminal_command(state, text)
        if command_result is not None:
            response = command_result["output"]
            files = command_result["files"]
            data = {
                "ok": True,
                "type": "command",
                "message": response,
                "changed": command_result["changed"],
                "stats": _doc_stats(core.current_doc),
                "preview_url": _preview_url() if core.current_doc is not None else None,
                "can_undo": bool(core.UNDO_STACK),
                "can_redo": bool(core.REDO_STACK),
                "files": files,
            }
            # Loading a different document via `open` / `load` must update the
            # web session state immediately.
            return jsonify(data)

        if core.current_doc is None:
            if text.startswith("--"):
                question = text[2:].strip()
                if not question:
                    return jsonify({"error": "Usage: -- <general AI question>"}), 400
                answer = core.chat_with_openrouter(question, max_tokens=700, stream_to_screen=False).strip()
                return jsonify({"ok": True, "type": "answer", "message": answer or "I couldn't produce an answer."})
            return jsonify({"error": "Upload a DOCX document first, then enter a command or natural-language request."}), 400

        # Terminal behaviour for natural-language input:
        # likely edits mutate the document; plain questions use document Q&A.
        before = copy.deepcopy(core.current_doc)
        before_xml = before._element.xml
        if core._natural_prompt_is_likely_edit(text):
            try:
                _, output = _capture(lambda: core.natural_document_edit(text))
            except Exception as exc:
                output = f"The edit could not be applied ({exc}). Try rephrasing, e.g. 'change \"old\" to \"new\"' or 'make all text blue'."
            changed = before_xml != core.current_doc._element.xml
            if changed:
                _bump_rev(state)
                core._push_undo_snapshot(before)
                core.autosave_current_document("web natural edit")
            response_text = output or ("Applied the requested document change." if changed else
                                       "I couldn't find a safe matching change to apply.")
            kind = "edit"
        else:
            context = core.extract_document_text(core.current_doc, max_chars=60000)
            prompt = (
                f"DOCUMENT: {core.document_name()}\n\n"
                f"DOCUMENT CONTENT:\n{context}\n\n"
                f"QUESTION: {text}\n\n"
                "Answer the user's question using only the supplied document. "
                "If the document does not contain enough information, say so. "
                "Be concise but useful. Mention paragraph/table locations when useful."
            )
            response_text = core.chat_with_openrouter(
                prompt,
                system_prompt=(
                    "You are the AI assistant inside a professional document editor. "
                    "Answer questions strictly from the supplied document. Never invent facts. "
                    "Return only the answer for the user, without terminal labels or prefixes."
                ),
                max_tokens=900,
                stream_to_screen=False,
            ).strip()
            if not response_text:
                response_text = "I couldn't produce an answer from the document."
            changed = False
            kind = "answer"

        _store_active(state)
        return jsonify({
            "ok": True,
            "type": kind,
            "message": response_text,
            "changed": changed,
            "stats": _doc_stats(core.current_doc),
            "preview_url": _preview_url(),
            "can_undo": bool(core.UNDO_STACK),
            "can_redo": bool(core.REDO_STACK),
        })


_ACTIONS = {"undo", "redo", "reset", "summarize", "inspect", "improve"}


@app.post("/api/action")
def action():
    payload = request.get_json(silent=True) or {}
    action_name = str(payload.get("action", "")).lower()
    if action_name not in _ACTIONS:
        return jsonify({"error": "Unknown action."}), 400
    with EDITOR_LOCK:
        state = _get_state()
        _sync_active(state)
        if core.current_doc is None:
            return jsonify({"error": "Upload a DOCX document first."}), 400
        before = copy.deepcopy(core.current_doc)
        # Several engine actions (improve format, global edits) prompt for a
        # y/N confirmation through input(). _web_command_environment patches
        # builtins.input so the request can never block on server stdin while
        # EDITOR_LOCK is held — that would freeze every other session.
        with _web_command_environment():
            if action_name == "undo":
                _, output = _capture(core.undo_document)
            elif action_name == "redo":
                _, output = _capture(core.redo_document)
            elif action_name == "reset":
                _, output = _capture(core.reset_document)
            elif action_name == "summarize":
                _, output = _capture(core.summarize_document)
            elif action_name == "inspect":
                _, output = _capture(core.inspect_document)
            else:  # improve
                _, output = _capture(core.improve_format)
        changed = before._element.xml != core.current_doc._element.xml
        if changed:
            _bump_rev(state)
        # Record the change so the toolbar's undo button can reverse it.
        # undo/redo manage the stacks themselves and must not push a snapshot.
        if changed and action_name not in {"undo", "redo"}:
            core._push_undo_snapshot(before)
            core.autosave_current_document(f"{action_name} action")
        _store_active(state)
        return jsonify({
            "ok": True,
            "message": output or "Action completed.",
            "stats": _doc_stats(core.current_doc),
            "preview": _preview(core.current_doc),
            "preview_url": _preview_url(),
            "can_undo": bool(core.UNDO_STACK),
            "can_redo": bool(core.REDO_STACK),
        })


@app.get("/api/session-file/<path:filename>")
def session_file(filename):
    safe = os.path.basename(filename)
    root = _session_dir() / "uploads"
    path = root / safe
    if not path.exists() or not path.is_file():
        return jsonify({"error": "File not found."}), 404
    return send_file(path, as_attachment=True, download_name=safe)


@app.get("/api/export/pdf")
def export_pdf():
    """Download the active document as a PDF using the cached preview render."""
    state = _get_state()
    with EDITOR_LOCK:
        _sync_active(state)
        if core.current_doc is None:
            return jsonify({"error": "No document is loaded."}), 404
        record = _active_state(state)
        rev = int(record.get("rev", 0)) if record else 0
        doc_name = Path(core.current_doc_path or "report.docx").stem + ".pdf"
        cached = _pdf_cache_path(rev)
        if cached.exists():
            return send_file(cached, as_attachment=True, download_name=doc_name, max_age=0)
        docx_path = _snapshot_docx(rev)
    try:
        pdf = _render_pdf(docx_path, rev)
    except RuntimeError as exc:
        return jsonify({"error": str(exc)}), 500
    return send_file(pdf, as_attachment=True, download_name=doc_name, max_age=0)


@app.get("/api/export")
def export_documents():
    """Export the active document, or every loaded DOCX as a ZIP bundle."""
    import zipfile as _zipfile
    with EDITOR_LOCK:
        state = _get_state()
        _sync_active(state)
        docs = list(state.get("documents", {}).items())
        if not docs:
            return jsonify({"error": "No DOCX documents are loaded."}), 404

        export_dir = _session_dir() / "exports"
        export_dir.mkdir(parents=True, exist_ok=True)

        # Save every in-memory document before exporting.
        for key, doc_state in docs:
            doc = doc_state.get("doc")
            path = doc_state.get("path")
            if doc is not None and path:
                doc.save(path)
        active = _active_state(state)
        if len(docs) == 1 and active:
            path = active.get("path")
            return send_file(path, as_attachment=True, download_name=os.path.basename(path))

        bundle = export_dir / f"edited-documents-{time.strftime('%Y%m%d-%H%M%S')}.zip"
        used = set()
        with _zipfile.ZipFile(bundle, "w", _zipfile.ZIP_DEFLATED) as zf:
            for key, doc_state in docs:
                path = doc_state.get("path")
                if not path or not os.path.isfile(path):
                    continue
                name = os.path.basename(path)
                if name in used:
                    name = f"{key}-{name}"
                used.add(name)
                zf.write(path, arcname=name)
        return send_file(bundle, as_attachment=True, download_name=bundle.name)


if __name__ == "__main__":
    app.run(host=config.WEB_HOST, port=config.WEB_PORT, debug=False)
