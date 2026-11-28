# prj2 — Micro-Project Report Editor

AI-powered editor that generates **MSBTE micro-project reports** (Annexure I–IV) from a short
student form, then drops you into a document workspace (PDF preview + chat editing) to refine
and download the report.

Built on the **ED — AI Document Editor** engine (Flask + python-docx + LibreOffice) with
**Groq** as the AI provider.

## What it generates

Reports are built by **copying the college's own template** (`OSY_MP.docx`, a real completed
micro-project report) and rewriting its variable fields — every page keeps the exact layout
the college expects:

- Cover page (college, subject, department, semester, year, title, team, guide)
- Per-member MSBTE certificates (blocks resized to the team size)
- Acknowledgement + team member list
- **Annexure-I** — Micro-Project Proposal (aims, COs, proposed methodology, action plan, resources)
- **Annexure-II** — Micro-Project Report (Rationale → Actual Resources Used)
- **Annexure-III** — generated algorithm steps, an optional flowchart image, language-appropriate
  code, and a **terminal-screenshot image of the program's real output** (the code is actually
  run; placeholders are used only if generation/execution is disabled or fails)
- **Annexure-IV** — per-member evaluation sheets (blank 8×7 assessment grid)

### The template file (required)

`OSY_MP.docx` must sit next to `app.py`. It is validated **before any AI call**: if a required
heading is missing, generation returns `422` with the exact list of missing anchors instead of
spending tokens and failing later. Check health any time with `GET /api/template-status`.

You can replace it with your own completed report (keep the same section headings); the builder
substitutes the template's guide name automatically. `_fill_outputs` no longer depends on the
previous project's code samples, so a cleaned template still builds.

## Quick start

```bash
cd "prj2 - Report Editor"
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt

export GROQ_API_KEY="your-groq-key"       # required for AI generation
python app.py
```

Open `http://127.0.0.1:5000`. `soffice` must be on PATH for the PDF preview; if it is not, the
editor still works and the preview pane explains why (`GET /api/preview-status`).

**Docker:** `docker build -t prj2 . && docker run -p 5000:5000 -e GROQ_API_KEY=... prj2`

## Workflow

1. On first load (empty workspace) the report wizard opens automatically;
   **＋ New Micro-Project Report** reopens it any time. Wizard entries are saved in
   `localStorage` (the header shows a "Draft saved locally" badge), so a reload does not lose
   them. Steps are clickable and show a progress bar; required fields validate inline.
2. **Step 1 — Topic**: topic, quick-fill chips for common subjects, subject name/code,
   department, semester, academic year (pre-filled), guide and college.
3. **Step 2 — Syllabus**: choose a syllabus file and see its name/size with a remove button.
   The optional description has a live character count and a "Let AI write it" shortcut.
4. **Step 3 — Team**: numbered member rows with a live count; names are required,
   roll/enrolment/seat are optional, up to 10 members. **Keyboard entry works like a
   spreadsheet**: `Tab`/`Enter`/arrow keys move between cells, `↑`/`↓` move down a column,
   `Enter` on the last cell adds a member, and pasting tab-separated rows fills several
   members at once.
5. **Step 4 — Review**: every detail has an **Edit** link that jumps back to its step.
   Choose whether to auto-write & run code and whether to include the flowchart image, then
   press **Generate report** (or Ctrl/Cmd+Enter). While it runs, a **real-step progress panel**
   shows a filling bar, an elapsed timer and a seven-item checklist (`Reading the syllabus`,
   `Drafting the Aim`, `Writing report sections`, `Writing the program`, `Running the program`,
   `Filling the MSBTE template`, `Opening the report`) that ticks off as each backend stage
   completes — no fake percentage. The button/status bar also shows the current stage. The
   result includes `code_language`, `code_output` and `code_ok`.
6. Refine any section with chat commands (`rewrite paragraph 5: simpler language`,
   `change "X" to "Y"`, `ask: …`, section rewrites such as `simplify the rationale`).
7. Control Annexure-III from chat: `rerun the program`, `rewrite the code in Python and rerun`,
   `add 2 images in output`, `remove the output images`, `name the output image as My result`.
   Added images are visually different (dark/light/printout styles), clearly named in the image
   header and captioned in the report, with a larger font for readability.
8. **Download PDF** uses the cached LibreOffice render; **Finish & Download** exports the DOCX
   (or a ZIP when several documents are loaded).
9. Generating again **replaces the existing generated report** instead of stacking up
   `Report-2.docx`, `Report-3.docx`, … Each document row has a ✕ to remove it, and
   **Clear workspace** removes everything in the current session.

## Interface

The workspace has three panes — sidebar, document preview and AI chat. Drag the thin divider
beside the sidebar or between the preview and chat to resize them; `⇄` in the top bar swaps
preview and chat, and `⇥` moves the sidebar to the other side. Sizes and order are saved in
`localStorage`. The light/dark theme toggle is also in the top bar. The old ED logo was
replaced by the prj2 mark (`static/assets/prj2-mark.svg`).

Section spacing in the generated report follows the college template; no forced page breaks
are added between sections.

## API

| Method | Path | Purpose |
|---|---|---|
| GET | `/api/state` | Workspace snapshot (documents, stats, preview, `can_undo`/`can_redo`) |
| POST | `/api/upload` | Multi-file upload (DOCX + auxiliary PDF/images) |
| POST | `/api/generate-report` | `202 {job_id}` — starts generation in a background thread |
| GET | `/api/jobs/<job_id>` | `{status, step}` or `{status:"done", result}`; `502` on failure |
| GET | `/api/template-status` | `{ok, missing_anchors}` |
| GET | `/api/preview-status` | Whether LibreOffice is available |
| GET | `/api/preview.pdf?rev=N` | Cached PDF for that document revision |
| POST | `/api/select` | Switch active document |
| POST | `/api/delete` | Remove one document (and its files) |
| POST | `/api/clear` | Empty the session workspace |
| POST | `/api/chat` | Terminal command / natural-language edit / grounded Q&A |
| POST | `/api/action` | `undo`, `redo`, `reset`, `summarize`, `inspect`, `improve` |
| GET | `/api/export/pdf` | Download the active report as PDF (cached render) |
| GET | `/api/export` | Download DOCX or ZIP |
| GET | `/api/session-file/<name>` | Download a chat-produced file |
| POST | `/api/login` | Authenticate when `APP_TOKEN` is set |

## Project structure

```
├── OSY_MP.docx                 # required report template (copy-and-fill)
├── app.py                      # Flask routes, sessions, Groq provider seam, generation job
├── config.py                   # central env configuration
├── document_editor_core.py      # document engine (commands, NL edits, undo, DOCX I/O)
├── report/
│   ├── ai.py                   # AIError, single JSON extractor, validated chat_json
│   ├── codegen.py              # AI code, sandboxed execution, flowchart + output-screenshot PNGs
│   ├── template_anchors.py     # declarative anchor registry + preflight validation
│   ├── generator.py            # one JSON call → all narrative sections
│   ├── syllabus_parser.py      # CO extraction from uploaded syllabus
│   └── template_builder.py     # fills OSY_MP.docx with the form + generated content
├── templates/index.html
├── static/app.js, app.css
├── tests/                      # pytest suite (106 tests)
├── requirements.txt / requirements-dev.txt
├── ruff.toml / Dockerfile
```

## Environment variables

| Variable | Default | Purpose |
|---|---|---|
| `GROQ_API_KEY` | — | Required for generation (`gsk_…`). Legacy `OPENROUTER_API_KEY` with a `gsk_` prefix also works |
| `GROQ_MODEL` | `openai/gpt-oss-120b` | Main model |
| `GROQ_MODEL_JSON` | `GROQ_MODEL` | Model for structured/JSON calls |
| `GROQ_VISION_MODEL` | — | Enables image input when set (e.g. image labeling) |
| `GROQ_TEMPERATURE` | `0.3` | Sampling temperature |
| `GROQ_REASONING_EFFORT` | `low` | GPT-OSS reasoning effort |
| `FLASK_SECRET_KEY` | generated | Session signing; persisted to `workspace/.secret_key` (0600) when unset |
| `APP_TOKEN` | — | Optional shared token; when set, all API calls need `/api/login` or `X-App-Token` |
| `WEB_HOST` / `WEB_PORT` | `127.0.0.1` / `5000` | Bind address/port |
| `SESSION_TTL_DAYS` | `14` | Session directory GC age |
| `GC_INTERVAL_SECONDS` | `3600` | How often the GC sweeps old sessions |

Without a Groq key the editor still supports uploading/editing DOCX files via the engine's
OpenRouter fallback; report generation needs a working AI provider.

## Development

```bash
pip install -r requirements-dev.txt
python -m pytest -q        # 106 tests
python -m ruff check .
```

State is cookie-scoped (`workspace/sessions/<sid>/`) with a `meta.json` manifest, so a server
restart reloads your documents and revisions. AI calls and LibreOffice conversions run outside
the editor lock; PDF previews are cached per document revision, so an unchanged document is
never re-rendered.

Annexure-III code is AI-generated and executed locally: C/C++/Python/Java/JavaScript are chosen
from the subject and run in a temporary directory with a 5s CPU / 8s wall-clock timeout, a
512 MB memory limit, and a minimal environment (no API keys). Execution uses a **pseudo-terminal**,
so `input()`/`scanf()` prompts and typed answers appear exactly as in a real terminal. If the
first run fails, the AI is asked once to repair the program and it is run again.

The transcript is drawn as a **terminal-window PNG**: dark chrome with window dots, a green
`$ command` prompt, large clean white monospace text (rendered at 2x and downsampled), and a
cursor block. **Two output images are generated by default**: the AI supplies different sample
runs (varied input answers, or a program with different sample data when the program takes no
input), each is actually executed, and the images show **`$ command`, an `Input:` block and an
`Output:` block** with distinct colour themes and captions. Long transcripts switch to a
smaller font and are cropped so **both images and the whole Output section fit on one page**.

A language named in the topic/description (for example "LRU implementation **in C**") is
enforced — the AI is re-prompted if it tries to write Python for a C request. If the flowchart
checkbox is off, no `Flowchart:` heading or placeholder is written at all. If everything
fails, italic placeholders and a warning note are used instead of breaking generation.

Team member names are set to at least 12 pt wherever they appear in the report. The
**Skills Developed** list is now properly bulleted and its wording is constrained to concrete,
topic-specific abilities (algorithm, data structure, measured metric) instead of generic
project-management filler.

Certificate and evaluation-sheet pages keep the college template's original formatting:
**every table inside those blocks** (including signature and marks tables) is left untouched —
no added borders, shading or bold headers. Every certificate page carries the institute logo,
including pages added by resizing the team-size blocks, and no blank page is inserted before
the acknowledgement.

Section spacing follows the original template. Every action-plan row lists **all team
members**.

Annexure-III is typeset for readability: algorithm steps are cleanly numbered without the
template's automatic numbering, the program appears in a **shaded two-column monospace code
table**, image captions sit directly above their figures, and **Skills Developed starts on a
new page** after the output images. Report tables use subtle borders, shaded bold header rows
and non-splitting rows throughout.

Out-of-scope CLI features (Telegram bot, external legal search, document reconstruction,
terminal autocomplete) were removed from the engine; their command names still respond with a
"not available" message, and the web chat allowlist blocks them.
