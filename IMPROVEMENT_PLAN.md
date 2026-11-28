# prj2 — Report Editor: Improvement Plan

Full remediation + hardening of the MSBTE micro-project report generator.
All file references are relative to the project root:

```
/home/sahil/Documents/projects/prj2 - Report Editor/
```

Scope agreed: Phases 1–6 (bugs, performance, robustness, persistence, security/UX, cleanup).

---

## Current state (verified)

| File | Lines | Role |
|---|---|---|
| `app.py` | 1,136 | Flask routes, session state, Groq shim, report generation |
| `document_editor_core.py` | 4,146 | Inherited "ED" engine: commands, NL edits, undo, LibreOffice |
| `report/template_builder.py` | 1,058 | Fills `OSY_MP.docx` by literal text anchors |
| `report/generator.py` | 344 | Single AI call → all narrative sections as JSON |
| `report/syllabus_parser.py` | 128 | CO extraction from uploaded syllabus |
| `templates/index.html` | 246 | Sidebar, PDF iframe, chat, 4-step wizard |
| `static/app.js` / `app.css` | 420 / 623 | Frontend logic / styling |

No git repo. No tests. No lint/typecheck. Requirements omit `groq`.
State is memory-only; a global `EDITOR_LOCK` serializes every request,
including AI calls and 90-second LibreOffice runs.

---

# Phase 1 — Bug fixes, version control, tests

## 1.1 Fix the server-freeze bug in `/api/action`

- **Problem:** `app.py:1058` calls `core.improve_format`, which calls
  `input(...)` at `document_editor_core.py:2544`. The chat path is protected
  by `_web_command_environment` (`app.py:762`) which patches `builtins.input`;
  `/api/action` is not → with a TTY the request blocks on server stdin **while
  holding `EDITOR_LOCK`**, freezing every session. Same latent risk for
  `smart_global_edit` (`document_editor_core.py:2356`).
- **Change:** wrap the body of `action()` (`app.py:1042-1071`) in
  `with _web_command_environment():` in addition to `EDITOR_LOCK`.
- **Verify:** run `python app.py` in a terminal (TTY), click *Improve* in the
  UI — must return a result, never hang.

## 1.2 Missing undo entry for toolbar actions

- **Problem:** `app.py:1047` deep-copies `before` but never pushes it, so
  `reset` / `improve` mutate with no undo history.
- **Change:** after the action, if `action_name not in {"undo", "redo"}` and
  `before._element.xml != core.current_doc._element.xml`, call
  `core._push_undo_snapshot(before)`.

## 1.3 Requirements correctness

- **Change `requirements.txt`:** add `groq>=1.7,<2`; pin the rest
  (`Flask~=3.1`, `python-docx~=1.2`, `Pillow~=13`, `requests~=2.32`,
  `pypdf~=6` — matching what is installed in `.venv`, Python 3.14).
- **Change:** add `requirements-dev.txt` with `pytest`, `ruff`, `mypy`.

## 1.4 Surface AI failures instead of shipping filler reports

- **Problem:** `app.py:97-101` converts provider exceptions into the string
  `"Error: AI request failed (...)"`, which flows through
  `_json_from_response → {} → normalize_content` and produces a report full
  of generic fallback text with only a small `errors[]` note.
- **Change:**
  - Introduce `AIError(Exception)` in a new `report/ai.py`.
  - In `/api/generate-report` (`app.py:627-638`), if
    `generate_report_content` yields an error/empty payload, return **502**
    with a human-readable message instead of building the document.
  - Keep graceful fallbacks only for the *description* field
    (`generate_description` → `_topic_aware_fallback`), where partial output
    is genuinely acceptable.

## 1.5 Dead code removal

| Item | Location |
|---|---|
| `_looks_done` (never called) | `app.py:373-379` |
| `/download/` route + `OUTPUT_DIR` (never written) | `app.py:1124-1130`, `20` |
| Unused `UPLOAD_DIR`, `PREVIEW_DIR` + their `mkdir`s | `app.py:19-24` |
| `before_natural` (computed, unused) | `app.py:864` |
| No-op `if ...: pass` branch | `app.py:859-862` |
| `#allHint` handler (element doesn't exist) | `static/app.js:260-261` |

- Keep `workspace/outputs` only if Phase 6 repurposes it; otherwise delete the
  directory creation too.

## 1.6 Git init

- `git init`; create `.gitignore`:
  `.venv/`, `__pycache__/`, `workspace/`, `*.zip`, `*.pyc`,
  `.ruff_cache/`, `.mypy_cache/`, `.pytest_cache/`.
- Decide whether `OSY_MP.docx` (2 MB, contains a real completed report with
  real names) is committed — recommend **gitignoring it** and documenting
  that users must drop their own template beside `app.py`.
- Consolidate the duplicate copies in `~/Downloads/` (3 divergent copies) —
  archive them after confirming `Documents/projects` is canonical.
- Initial commit, then one commit per phase/feature below.

## 1.7 Test suite (pytest)

`chat_fn` is already injected as a parameter everywhere in `report/`, so tests
need no mocking framework.

| File | Coverage |
|---|---|
| `tests/test_template_builder.py` | Build against real `OSY_MP.docx`; assert every section filled; member-block resizing for 1/3/5 members; no `TemplateError`; outputs annexure blanked |
| `tests/test_template_anchors.py` | Regression: every anchor `build_report` depends on exists in `OSY_MP.docx` (catches Tier 2.2 breakage before any code changes) |
| `tests/test_generator.py` | `normalize_content` on `{}`/partial/oversized input; `_strip_manual_numbering`; `generate_report_content` with stub `chat_fn` (valid JSON, fenced JSON, garbage, error string) |
| `tests/test_syllabus_parser.py` | `extract_syllabus_text` DOCX+PDF; JSON extraction from fenced/malformed responses; CO re-prefixing |
| `tests/test_api.py` | Flask `test_client` + stub `chat_fn`: upload → `/api/generate-report` → `/api/chat` → `/api/action` → `/api/export`; JSON-only error bodies; undo/redo history |
| `tests/conftest.py` | App fixture, stub `chat_fn` returning canned JSON, tmp session dir |

- Note: `app.py` runs `_configure_ai_provider()` at **import time** — tests
  must not require `GROQ_API_KEY`; ensure importing with no key is safe
  (it currently is: early return at `app.py:49-51`).

## 1.8 Lint/typecheck baseline

- `ruff check .` — fix or inline-ignore; start with a permissive config, add
  `report/` + `app.py` first, exclude `document_editor_core.py` initially.
- `mypy` on `report/` only at first (it is the cleanest, most-modified code).

**Phase 1 exit criteria:** `pytest` green, `ruff` clean, freeze bug gone,
`git log` shows structured history, AI failure returns 502 not filler.

---

# Phase 2 — Performance & concurrency

## 2.1 Move slow I/O out of `EDITOR_LOCK`

- **`GET /api/preview.pdf` (`app.py:748-759`)** runs `soffice` (≤90 s) inside
  the global lock, blocking every session.
  - **Change:** under lock → save `working_document.docx` + read revision;
    **release lock**; run `soffice`; return the file.
- **`POST /api/generate-report` (`app.py:543`)** holds the lock across two
  AI calls (potentially 40 s+).
  - **Change:** run `parse_syllabus`, `generate_description`,
    `generate_report_content` **before** acquiring `EDITOR_LOCK`; acquire it
    only for `build_report()` + `core.Document(path)` + state insertion.
  - Validation (`app.py:492-516`) happens before any lock.

## 2.2 Preview revision caching (biggest single win)

- **Problem:** `_preview_url()` (`app.py:369-370`) returns a fresh
  `time.time_ns()` on *every* response → every chat reply, upload and state
  fetch forces a new LibreOffice conversion (each up to 90 s, under lock).
- **Change:**
  - Add `rev` (int) to each document record; increment **only** when the XML
    actually changes (reuse the `before_xml != after_xml` comparison at
    `app.py:874-875`, and the same check for upload/generate/action).
  - `preview_url` → `/api/preview.pdf?rev=<doc.rev>`.
  - Cache the render at `sessions/<sid>/preview/working_document_r<rev>.pdf`;
    `/api/preview.pdf` serves from cache when `rev` matches and the file
    exists, otherwise renders once and stores it.
  - `app.js` already skips iframe reloads when the URL is unchanged
    (`app.js:104`) — confirm and keep.

## 2.3 Asynchronous report generation

- **Change:** `POST /api/generate-report` returns `202 {job_id}` immediately;
  a worker thread runs the pipeline; frontend polls
  `GET /api/jobs/<job_id>` (or SSE) for step status:
  `extracting_cos → drafting_description → writing_content → building_document → done`.
- Frontend: replace the frozen spinner with a step progress indicator;
  on `done`, run the existing `updateView(d)` + wizard close path
  (`app.js:373-412`).
- Job records stored in `app_state[sid]["jobs"]`, cleaned up with the session.

## 2.4 LibreOffice profile pooling

- **Change:** replace per-run `tempfile.mkdtemp` (`app.py:316-321`) with
  **one reusable profile directory per session**
  (`sessions/<sid>/preview/.lo-profile`), created on demand; keep the 90 s
  timeout and `SAL_USE_VCLPLUGIN=gen`. If a conversion fails, delete and
  recreate the profile once, then retry — preserves crash resilience while
  removing ~1–2 s of per-render startup.

**Phase 2 exit criteria:** two concurrent sessions can generate/preview
simultaneously; a no-op chat reply does zero LibreOffice work; `time`d
preview of an unchanged doc is served from cache.

---

# Phase 3 — Template & AI robustness

## 3.1 Template preflight validation

- **Problem:** `template_builder._find_p` (`template_builder.py:69`) raises
  `TemplateError` on a missed anchor — and anchors are only exercised
  **after** two paid AI calls. `_fill_outputs` even depends on leftover
  content from the previous project: `"import random"`, `"C Code"`,
  `"#include <stdio.h>"` (`template_builder.py:786-788`).
- **Change:**
  - Add `report/template_anchors.py`: a declarative registry of every anchor
    the builder needs — `{section: {anchor, end, mode, required, fallbacks}}`.
  - Add `validate_template(path) -> list[str]` returning **all** missing
    anchors (not just the first).
  - `POST /api/generate-report` calls it first and returns **422 with the
    missing-anchor list** before any AI call. Also expose
    `GET /api/template-status` so the UI can show "template OK / broken".
  - Convert `_find_p` call sites to read from the registry over time; at
    minimum, wire the registry's `required` anchors into preflight in this
    phase.

## 3.2 De-brittle `_fill_outputs`

- Replace exact-string sample hunting with: scan for any paragraph containing
  `def `/`#include`/`import ` or a monospace run property; if none found, use
  the first body paragraph as the deepcopy sample.
- Anchors like `"C Code"` get fallbacks in the registry so a cleaned template
  still builds (section headings are stable; sample *content* need not be).

## 3.3 Consolidate the AI JSON layer

- New `report/ai.py`:
  - `AIError` exception.
  - `extract_json(raw) -> dict` — single implementation replacing
    `core._json_from_ai` (`document_editor_core.py:287`),
    `syllabus_parser._json_from_response:108`, `generator._json_from_response:327`.
  - `chat_json(chat_fn, *, prompt, system, schema, max_tokens)` — validates
    against a lightweight schema, one automatic "REMINDER: return only valid
    JSON" repair retry, raises `AIError` on failure.
  - Retry-with-backoff on rate-limit/transient errors (2 retries, 1s/4s).
- Rewire `generator.generate_report_content` and
  `syllabus_parser.parse_syllabus` to `chat_json`.

## 3.4 Provider seam fixes

- **Vision:** `_chat_via_groq` (`app.py:63-64`) silently drops
  `vision_image_path/bytes` → `_index_document_images_with_ai` labels images
  with no image. Either forward image content to a Groq vision-capable model
  or explicitly skip image indexing when unavailable (emit a clear notice).
- **`check` (legal)** reads `core.API_KEY` directly
  (`document_editor_core.py:3169`) → always fails with only `GROQ_API_KEY`.
  Route it through the same `chat_with_openrouter` seam, or (simpler, and
  paired with 3.3 below) blocklist it in web mode.
- **Per-task models:** allow `GROQ_MODEL_JSON` (or explicit overrides) so CO
  extraction can use a cheaper model than content writing; log token usage
  per request (Groq responses carry `usage`).

## 3.5 Logging instead of stringly-typed errors

- Configure Python `logging` for `app`/`report` modules; replace ad-hoc
  `print` in *new* code. Keep `redirect_stdout` capture for the legacy engine
  until Phase 6.

**Phase 3 exit criteria:** swapping in a foreign `OSY_MP.docx` fails fast
with a readable anchor report before any AI spend; a Groq outage returns a
clear 502; all JSON parsing lives in one tested function.

---

# Phase 4 — State persistence & lifecycle

## 4.1 `meta.json` per session

- Write `sessions/<sid>/meta.json` on every state mutation
  (`app.py:180-220` `_store_active`, upload, generate, select): document
  list (id, path, order), `active`, `rev` per doc, timestamps.
- Load: on `_get_state()` when `sid not in app_state` but `meta.json`
  exists → **rehydrate** lazily: `core.Document(path)` for each doc,
  rebuild `original` via `deepcopy`, empty undo/redo (or persist undo stacks
  — acceptable to start empty), restore `active` + `rev`.

## 4.2 Session GC

- Background cleanup (start-of-app sweep + hourly timer): delete
  `sessions/<sid>` older than `SESSION_TTL_DAYS` (default 14, env-configured)
  and evict its `app_state` entry — fixes unbounded `app_state` growth and
  orphaned `workspace/sessions/*`.
- Also delete `.lo-profile` and stale `preview/*_r<old>.pdf` caches with the
  session.

## 4.3 Config consolidation

- New `config.py` reading all env vars once (`GROQ_*`, `FLASK_SECRET_KEY`,
  `WEB_HOST/PORT`, `SESSION_TTL_DAYS`, `APP_TOKEN`) with defaults and
  validation; `app.py` imports from it. Removes ~15 scattered
  `os.environ.get` calls.

**Phase 4 exit criteria:** restart the server mid-workflow → reload the URL
→ the same documents, active selection and preview reappear; `sessions/`
never grows without bound.

---

# Phase 5 — Security, UX

## 5.1 Secrets & exposure

- `FLASK_SECRET_KEY`: if unset, generate `secrets.token_hex(32)` and persist to
  `workspace/.secret_key` (mode 0600); never fall back to
  `"change-this-in-production"` (`app.py:116`).
- If `WEB_HOST` is not loopback and `APP_TOKEN` is set, require
  `X-App-Token` (or a simple login gate) on all routes; document in README.
- Rate-limit `/api/chat` and `/api/generate-report` (simple in-process
  token bucket per sid — avoids new dependencies).

## 5.2 Web command allowlist

- In `_run_single_command` (`app.py:826`), reject commands outside a
  `WEB_SAFE_COMMANDS` set: block `reconstruct`, `check`, `format --*`,
  `compare`, `smart_global_edit`-style freeform global replaces that shell
  out to `input()`, plus anything touching `--telegram` paths.
- Closes the ~1,300-line irrelevant blast surface reachable over HTTP.

## 5.3 Input hardening

- `members` JSON (`app.py:492-508`): cap at 10 entries, max field lengths,
  strip control characters, reject non-str types.
- Keep existing basename sanitization on `/api/session-file` and `/download`.

## 5.4 UX improvements

- **Generation progress UI** (ties to 2.3): step-by-step status in the
  wizard instead of a frozen spinner.
- **Streaming chat** (`POST /api/chat` → SSE) so long answers appear
  incrementally; falls back to the current block response if the client
  disconnects.
- **Markdown rendering** in chat bubbles (code blocks especially — `ask:`
  answers currently render raw).
- **Surface `errors[]`** from generation as dismissible warning banners, not
  chat notes.
- **Undo/redo button state** wired to `can_undo`/`can_redo`
  (already returned by `/api/state`, `/api/action`, `/api/chat` — check
  `renderDocuments`/`updateView` at `app.js:62-110` and disable buttons).
- **Preview fallback**: friendly message when `soffice` is missing instead of
  a raw JSON error; add page count / zoom controls to the preview toolbar.
- **Wizard polish**: persist draft fields to `localStorage`, per-field error
  messages, allow re-generating over an existing report.

**Phase 5 exit criteria:** no unauthenticated exposure when `WEB_HOST=0.0.0.0`
with a token set; destructive/irrelevant CLI commands unreachable from the
chat box; generation shows progress; undo/redo buttons reflect state.

---

# Phase 6 — Structural cleanup

## 6.1 Strip dead engine features (~1,300 lines)

- Move to `legacy/` (or delete): Telegram bot
  (`document_editor_core.py:3840-4043`), legal web search (`2779-3281`),
  `reconstruct` (`1790-1994`), terminal autocomplete (`3776-3837`),
  image indexing if vision stays disabled.
- Removes unreachable-from-product code and shrinks review/maintenance burden.

## 6.2 Replace global module state (the root architectural issue)

- **Problem:** `core.current_doc`, `UNDO_STACK`, `REDO_STACK`, `AUTOSAVE_DIR`
  etc. are module globals swapped per request by `_bind_core`/`_store_active`
  (`app.py:157-220`) — this is *why* a single global lock is required.
- **Change:** introduce `class DocumentSession` (doc, original, path, undo,
  redo, rev, autosave_dir) and thread it explicitly through the engine
  functions the web layer uses. Keep a module-level default instance for CLI
  compatibility.
- **Payoff:** enables a **per-session lock**, letting different users run
  generation/preview fully in parallel. Largest refactor — do this *after*
  Phases 1–4's tests exist, in small vertical slices (start with
  preview/autosave/undo, then chat commands).

## 6.3 Communication seam

- Replace the engine's `print()`-based output (captured by `_capture`,
  `app.py:173-177`) with a `core.emit(kind, message)` hook the web layer
  subscribes to; keep `print` as the default sink so the CLI still works.
  Removes stdout-capture fragility (accidental prints polluting responses,
  not thread-safe).

## 6.4 Packaging & ops

- `flask --app app run` entrypoint; optional `gunicorn` note (careful: the
  lock design means one worker until 6.2 lands).
- Dockerfile with LibreOffice baked in (`libreoffice-writer` + fonts) for
  reproducible previews.
- README updates: new env vars, testing, template-swap instructions,
  security notes.

**Phase 6 exit criteria:** `document_editor_core.py` shrunk meaningfully;
per-session locks working; no `redirect_stdout` in the request path;
`ruff`+`mypy` green on `app.py` and `report/`.

---

# Commit sequence

```
chore: init git, gitignore, consolidated requirements
fix:   prevent /api/action input() hang, add missing undo push
fix:   502 on AI generation failure instead of filler report
chore: remove dead code (_looks_done, /download, #allHint, unused dirs)
test:  pytest suite (template anchors, generator, syllabus, API)
perf:  move soffice + AI calls outside EDITOR_LOCK
perf:  revision-cached PDF preview (no re-render on unchanged docs)
feat:  async report generation with job progress + wizard UI
perf:  reusable per-session LibreOffice profile
feat:  template preflight validation + anchor registry
fix:   generic code-sample lookup in _fill_outputs
refai: consolidated report/ai.py (single JSON parser, retries, AIError)
feat:  session meta.json persistence, lazy rehydration, TTL GC
chore: config.py consolidation
sec:   secret key persistence, optional app token, rate limits, cmd allowlist
ux:    streaming chat, markdown, error banners, undo/redo state, preview fallback
refac: strip legacy engine features (telegram/legal/reconstruct)
refac: DocumentSession class + per-session locks (root fix)
ops:   Dockerfile, README overhaul
```

---

# Priority summary (if time is limited)

The three highest-leverage changes:

1. **Preview revision caching (2.2)** — eliminates the vast majority of
   90-second LibreOffice runs currently triggered by *every* response.
2. **Slow I/O out of `EDITOR_LOCK` (2.1)** — makes the app usable by more
   than one person at a time.
3. **Template preflight (3.1)** — fails fast with a readable error instead
   of crashing after paid AI calls.

Everything else builds on these.
