"""AI code generation, sandboxed execution and result images for Annexure-III.

The generated program is executed locally (time + resource limited) and its
real output is rendered as a terminal-screenshot image, so the report shows
exactly what a student would paste after running the code.
"""

from __future__ import annotations

import os
import re
import sys
import time
import subprocess
import tempfile
from pathlib import Path

from .ai import extract_json

CODE_SYSTEM_PROMPT = """\
You are the MICROPROJECT CODE GENERATOR for MSBTE diploma reports. Given the
micro-project topic, subject and description, return ONLY a JSON object:

{
  "language": "C" | "C++" | "Python" | "Java" | "JavaScript",
  "algorithm": ["short step 1", "short step 2", ... 4 to 8 steps],
  "code": "complete self-contained program as one string",
  "stdin": "optional fixed input text, usually empty"
}

STRICT RULES:
- Pick the language from the SUBJECT: Operating Systems / OSY / systems /
  C-programming -> C; Data Structures -> C++; Data Analytics / AI / ML /
  Python / statistics -> Python; Web Technology / JavaScript -> JavaScript;
  Database -> Python using sqlite3; anything else -> C.
- The program MUST be self-contained: no external packages, no network and no
  file access. It MAY prompt for input with input()/scanf(); supply the exact
  newline-separated answers in "stdin" so the run is deterministic.
- It MUST compile/run offline and PRINT a clear, deterministic result.
- Java classes must be named Main.
- Keep algorithm steps under 90 characters each and free of numbering prefixes.
- Return valid JSON only. No markdown fences, no commentary.
"""

_LANGUAGE_ALIASES = {
    "c": "C",
    "c++": "C++",
    "cpp": "C++",
    "python": "Python",
    "py": "Python",
    "java": "Java",
    "javascript": "JavaScript",
    "js": "JavaScript",
}
_MAX_CODE_CHARS = 8000
_MAX_STDIN_CHARS = 2000
_MAX_OUTPUT_CHARS = 6000


def normalize_language(value) -> str:
    key = str(value or "").strip().lower().replace(" ", "")
    return _LANGUAGE_ALIASES.get(key, "C")


def detect_requested_language(*texts) -> str | None:
    """Honour a language explicitly named in the topic/description/subject."""
    joined = " ".join(str(item or "") for item in texts).lower()
    if re.search(r"\bc\+\+|\bcpp\b", joined):
        return "C++"
    if re.search(r"\bjavascript\b|\bjs\b", joined):
        return "JavaScript"
    if re.search(r"\bpython\b", joined):
        return "Python"
    if re.search(r"\bjava\b", joined):
        return "Java"
    if re.search(r"\bc\b(?!\+\+)", joined):
        return "C"
    return None


def _code_matches_language(code: str, language: str) -> bool:
    low = code.lower()
    if language in {"C", "C++"}:
        return any(token in low for token in ("#include", "printf(", "int main"))
    if language == "Python":
        return any(token in low for token in ("def ", "print(", "import "))
    if language == "Java":
        return "class main" in low and "main(" in low
    if language == "JavaScript":
        return any(token in low for token in ("console.log", "function ", "let ", "const "))
    return True


def generate_code(
    chat_fn,
    *,
    topic: str,
    subject_name: str,
    description: str,
    course_outcomes: list[str] | None = None,
) -> dict | None:
    """Ask the AI for algorithm steps and a runnable program. None on failure."""
    forced = detect_requested_language(topic, subject_name, description)
    prompt = (
        f"Micro-project topic: {topic}\n"
        f"Subject: {subject_name or 'not specified'}\n"
        f"Project description: {description}\n"
        f"Course outcomes: {', '.join(course_outcomes or [])}\n\n"
        + (f"The language MUST be {forced}.\n" if forced else "")
        + "Write the complete program, its algorithm steps and any fixed input."
    )
    data = {}
    for attempt in range(2):
        raw = chat_fn(
            prompt,
            system_prompt=CODE_SYSTEM_PROMPT,
            max_tokens=2500,
            stream_to_screen=False,
        )
        data = extract_json(raw)
        code = str(data.get("code") or "").strip()
        if code and (not forced or _code_matches_language(code, forced)):
            break
        if attempt == 0 and forced:
            prompt = (
                f"{prompt}\n\nCORRECTION: the previous program was not valid {forced}. "
                f"Return a complete, compilable {forced} program only."
            )
    code = str(data.get("code") or "").strip()
    if not code:
        return None
    language = forced or normalize_language(data.get("language"))
    steps = [
        str(step).strip().lstrip("0123456789.)- ")
        for step in (data.get("algorithm") or [])
        if str(step).strip()
    ][:8]
    return {
        "language": language,
        "algorithm": steps,
        "code": code[:_MAX_CODE_CHARS],
        "stdin": str(data.get("stdin") or "")[:_MAX_STDIN_CHARS],
    }


def _resource_limits():
    """Bound CPU, memory and file size of the executed program (POSIX)."""
    try:
        import resource
    except ImportError:
        return None

    def apply():
        resource.setrlimit(resource.RLIMIT_CPU, (5, 5))
        memory = 512 * 1024 * 1024
        resource.setrlimit(resource.RLIMIT_AS, (memory, memory))
        resource.setrlimit(resource.RLIMIT_FSIZE, (2 * 1024 * 1024, 2 * 1024 * 1024))

    return apply


_ANSI_RE = re.compile(r"\x1b(?:\[[0-?]*[ -/]*[@-~]|\][^\x07]*(?:\x07|\x1b\\))")


def _clean_terminal(raw: bytes) -> str:
    text = _ANSI_RE.sub("", raw.decode("utf-8", "replace"))
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    lines = [line.rstrip() for line in text.split("\n")]
    while lines and not lines[-1].strip():
        lines.pop()
    return "\n".join(lines)


def _run_pty(run_cmd, cwd, env, stdin_text, limits, timeout):
    """Run on a pseudo-terminal so prompts and typed input look real."""
    import fcntl
    import pty
    import select
    import struct
    import termios

    master, slave = pty.openpty()
    fcntl.ioctl(slave, termios.TIOCSWINSZ, struct.pack("HHHH", 60, 140, 0, 0))
    try:
        process = subprocess.Popen(
            run_cmd, cwd=cwd, env=env, stdin=slave, stdout=slave, stderr=slave,
            preexec_fn=limits, close_fds=True,
        )
    finally:
        os.close(slave)

    chunks = []
    deadline = time.time() + timeout
    started = time.time()
    sent = False
    timed_out = False
    try:
        while True:
            readable, _, _ = select.select([master], [], [], 0.05)
            if readable:
                try:
                    data = os.read(master, 65536)
                except OSError:
                    break
                if not data:
                    break
                chunks.append(data)
            if not sent and (chunks or time.time() - started > 0.2):
                if stdin_text:
                    try:
                        os.write(master, stdin_text.encode())
                    except OSError:
                        pass
                sent = True
            if readable:
                continue
            if process.poll() is not None:
                break
            if time.time() > deadline:
                timed_out = True
                process.kill()
                break
        try:
            process.wait(timeout=2)
        except subprocess.TimeoutExpired:
            process.kill()
            process.wait()
        while True:
            readable, _, _ = select.select([master], [], [], 0.05)
            if not readable:
                break
            try:
                data = os.read(master, 65536)
            except OSError:
                break
            if not data:
                break
            chunks.append(data)
        return _clean_terminal(b"".join(chunks)), process.returncode, timed_out
    finally:
        os.close(master)


def run_code(spec: dict) -> dict:
    """Execute generated code in a temp dir, returning a terminal transcript."""
    language = normalize_language(spec.get("language"))
    code = str(spec.get("code") or "")
    stdin_text = str(spec.get("stdin") or "")
    extensions = {
        "C": ".c", "C++": ".cpp", "Python": ".py",
        "Java": ".java", "JavaScript": ".js",
    }
    filename = "Main.java" if language == "Java" else f"program{extensions[language]}"

    with tempfile.TemporaryDirectory(prefix="prj2-code-") as workdir:
        root = Path(workdir)
        (root / filename).write_text(code)
        # Never expose API keys or the user's session to generated code.
        env = {
            "PATH": os.environ.get("PATH", ""),
            "HOME": workdir,
            "TMPDIR": workdir,
            "LANG": "C.UTF-8",
        }
        limits = _resource_limits()
        if language == "C":
            compile_cmd = ["gcc", filename, "-o", "program", "-lm"]
            run_cmd = ["./program"]
        elif language == "C++":
            compile_cmd = ["g++", filename, "-o", "program"]
            run_cmd = ["./program"]
        elif language == "Java":
            compile_cmd = ["javac", filename]
            run_cmd = ["java", "Main"]
        elif language == "Python":
            compile_cmd = None
            run_cmd = [sys.executable, filename]
        else:
            compile_cmd = None
            run_cmd = ["node", filename]
        display_commands = {
            "C": "gcc program.c -o program -lm && ./program",
            "C++": "g++ program.cpp -o program && ./program",
            "Java": "javac Main.java && java Main",
            "Python": "python program.py",
            "JavaScript": "node program.js",
        }
        command = display_commands[language]
        started = time.time()

        try:
            if compile_cmd:
                compiled = subprocess.run(
                    compile_cmd, cwd=workdir, env=env, capture_output=True,
                    text=True, timeout=20,
                )
                if compiled.returncode != 0:
                    detail = (compiled.stderr or compiled.stdout).strip()
                    return {
                        "ok": False, "language": language, "command": command,
                        "output": f"$ {command}\nCompilation failed:\n{detail}"[:_MAX_OUTPUT_CHARS],
                        "exit_code": compiled.returncode,
                    }
            try:
                output, exit_code, timed_out = _run_pty(
                    run_cmd, workdir, env, stdin_text, limits, 8
                )
            except (OSError, ImportError, ValueError):
                result = subprocess.run(
                    run_cmd, input=stdin_text, cwd=workdir, env=env,
                    capture_output=True, text=True, timeout=8, preexec_fn=limits,
                )
                combined = (result.stdout or "") + (
                    "\n" + result.stderr if result.returncode else ""
                )
                output, exit_code, timed_out = _clean_terminal(combined.encode()), result.returncode, False
            transcript = f"$ {command}\n{output}".strip()
            if timed_out:
                transcript += "\n[execution timed out after 8 seconds]"
            return {
                "ok": exit_code == 0 and not timed_out,
                "language": language,
                "command": command,
                "exit_code": exit_code,
                "duration_ms": int((time.time() - started) * 1000),
                "output": (transcript or "(program produced no output)")[:_MAX_OUTPUT_CHARS],
            }
        except subprocess.TimeoutExpired:
            return {
                "ok": False, "language": language, "command": command,
                "output": f"$ {command}\nProgram execution timed out (8 second limit).",
            }
        except (OSError, ValueError) as exc:
            return {
                "ok": False, "language": language, "command": command,
                "output": f"Could not run {language} code: {exc}",
            }


REPAIR_SYSTEM_PROMPT = """\
You are the MICROPROJECT CODE FIXER for MSBTE reports. The previous program
failed to compile or run. Return ONLY a JSON object:

{"code": "corrected complete program", "algorithm": ["steps"], "stdin": "answers"}

Fix the exact reported error, keep the topic and language, stay self-contained
and offline, and keep prompts compatible with the supplied stdin answers.
No markdown fences or commentary.
"""


def repair_code(chat_fn, *, spec: dict, error: str, topic: str) -> dict | None:
    prompt = (
        f"Topic: {topic}\n"
        f"Language: {spec.get('language')}\n"
        f"Stdin answers: {spec.get('stdin') or '(none)'}\n\n"
        f"Program:\n{spec.get('code')}\n\n"
        f"Execution error:\n{error}\n\n"
        "Return the corrected complete program."
    )
    raw = chat_fn(
        prompt,
        system_prompt=REPAIR_SYSTEM_PROMPT,
        max_tokens=2500,
        stream_to_screen=False,
    )
    data = extract_json(raw)
    code = str(data.get("code") or "").strip()
    if not code:
        return None
    return {
        "language": spec.get("language"),
        "algorithm": data.get("algorithm") or spec.get("algorithm") or [],
        "code": code[:_MAX_CODE_CHARS],
        "stdin": str(data.get("stdin") or spec.get("stdin") or "")[:_MAX_STDIN_CHARS],
    }


def run_with_repair(chat_fn, spec: dict, topic: str) -> tuple[dict, dict, bool]:
    """Run code; on failure ask the AI once to fix it and run again."""
    result = run_code(spec)
    if result.get("ok"):
        return spec, result, False
    fixed = repair_code(
        chat_fn, spec=spec,
        error=str(result.get("output") or "")[:1500], topic=topic,
    )
    if not fixed:
        return spec, result, False
    return fixed, run_code(fixed), True


TRANSLATE_SYSTEM_PROMPT = """\
You are the MICROPROJECT CODE TRANSLATOR for MSBTE reports. Convert the given
program to the requested language. Return ONLY a JSON object:

{"code": "complete translated program", "algorithm": ["steps"], "stdin": ""}

Rules: keep the same logic and printed result; the program must be
self-contained, offline, deterministic and use no external packages. A Java
program must use a public class named Main. No markdown fences or commentary.
"""


def translate_code(chat_fn, *, code: str, source_language: str,
                   target_language: str, topic: str) -> dict | None:
    """Ask the AI to rewrite existing code in another language."""
    prompt = (
        f"Topic: {topic}\n"
        f"Current language: {source_language}\n"
        f"Target language: {target_language}\n\n"
        f"Program to translate:\n{code}"
    )
    raw = chat_fn(
        prompt,
        system_prompt=TRANSLATE_SYSTEM_PROMPT,
        max_tokens=2500,
        stream_to_screen=False,
    )
    data = extract_json(raw)
    translated = str(data.get("code") or "").strip()
    if not translated:
        return None
    return {
        "language": normalize_language(target_language),
        "algorithm": [str(s).strip() for s in (data.get("algorithm") or []) if str(s).strip()][:8],
        "code": translated[:_MAX_CODE_CHARS],
        "stdin": str(data.get("stdin") or "")[:_MAX_STDIN_CHARS],
    }


def _load_font(size: int, bold: bool = False):
    from PIL import ImageFont

    names = (
        ("JetBrainsMonoNerdFontMono-Bold.ttf" if bold else "JetBrainsMonoNerdFontMono-Regular.ttf",
         "JetBrainsMonoNerdFont-Bold.ttf" if bold else "JetBrainsMonoNerdFont-Regular.ttf"),
        ("FiraCodeNerdFontMono-Bold.ttf" if bold else "FiraCodeNerdFontMono-Regular.ttf",
         "FiraCodeNerdFont-Bold.ttf" if bold else "FiraCodeNerdFont-Regular.ttf"),
        ("DejaVuSansMono-Bold.ttf" if bold else "DejaVuSansMono.ttf",),
        ("NimbusMonoPS-Bold.otf" if bold else "NimbusMonoPS-Regular.otf",),
    )
    folders = (
        "/usr/share/fonts/TTF",
        "/usr/local/share/fonts",
        "/usr/share/fonts/truetype/dejavu",
        "/usr/share/fonts/truetype/liberation2",
        "/usr/share/fonts/gsfonts",
    )
    for group in names:
        for name in group:
            for folder in folders:
                path = Path(folder) / name
                if path.exists():
                    try:
                        return ImageFont.truetype(str(path), size)
                    except OSError:
                        continue
    try:
        return ImageFont.load_default(size=size)
    except TypeError:
        return ImageFont.load_default()


def _wrap(text: str, limit: int) -> list[str]:
    lines = []
    for line in str(text or "").splitlines() or [""]:
        while len(line) > limit:
            cut = line.rfind(" ", 0, limit)
            if cut < 1:
                cut = limit
            lines.append(line[:cut])
            line = "  " + line[cut:].lstrip()
        lines.append(line)
    return lines


# Every style is a terminal window with large, clean text; the variants only
# change the chrome colours so "add 2 images" yields clearly different figures.
_OUTPUT_THEMES = (
    {"key": "dark", "label": "terminal", "bg": "#0b0f14", "bar": "#161b22",
     "text": "#ffffff", "prompt": "#7ee787", "muted": "#8b949e"},
    {"key": "blue", "label": "blue terminal", "bg": "#071426", "bar": "#10243e",
     "text": "#ffffff", "prompt": "#79c0ff", "muted": "#9fb6cf"},
    {"key": "green", "label": "green terminal", "bg": "#08160f", "bar": "#12271b",
     "text": "#ffffff", "prompt": "#9be28c", "muted": "#9bb8a3"},
    {"key": "light", "label": "light terminal", "bg": "#f7f8fa", "bar": "#e6e8eb",
     "text": "#14181f", "prompt": "#0a6b3d", "muted": "#5c6673"},
    {"key": "print", "label": "printout", "bg": "#fffdf7", "bar": "#f1e7cf",
     "text": "#1c1710", "prompt": "#8a5a12", "muted": "#7a6a54"},
)


def render_output_image(
    output_text: str,
    path: str | Path,
    language: str = "",
    *,
    name: str | None = None,
    theme: str = "dark",
    show_lines: bool = False,
    input_text: str = "",
    command: str = "",
) -> Path:
    """Draw a crisp terminal-window image of a real program run.

    Text is 26px (rendered at 2x and downsampled), white against a dark window,
    with a title bar, window dots, a coloured prompt line and a cursor block.
    """
    from PIL import Image, ImageDraw

    style = next((t for t in _OUTPUT_THEMES if t["key"] == theme), _OUTPUT_THEMES[0])
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)

    width = 780
    padding, title_height, scale = 28, 66, 2

    output = str(output_text or "").strip()
    if output.startswith("$ "):
        output = "\n".join(output.splitlines()[1:])
    input_lines = [line.strip() for line in str(input_text or "").splitlines() if line.strip()]
    shown_input = [line for line in output.splitlines() if line.strip() not in input_lines]

    raw_lines = []
    if command:
        raw_lines.append(f"$ {command}")
    if input_lines:
        raw_lines.append("Input:")
        raw_lines.extend(f"  {line}" for line in input_lines[:5])
    raw_lines.append("Output:")
    for line in (shown_input or ["(no output)"]):
        raw_lines.extend(_wrap(line, 56))

    if len(raw_lines) <= 10:
        font_size, line_height, max_lines = 24, 35, 10
    else:
        font_size, line_height, max_lines = 17, 24, 13
    truncated = len(raw_lines) > max_lines
    body = raw_lines[:max_lines]
    if truncated:
        body.append("... (output continues)")
    if show_lines:
        body = [f"{i:>2} │ {line}" for i, line in enumerate(body, start=1)]
    height = title_height + padding * 2 + line_height * (len(body) + 1) + 12

    image = Image.new("RGB", (width * scale, height * scale), style["bg"])
    draw = ImageDraw.Draw(image)
    font = _load_font(font_size * scale)
    title_font = _load_font(24 * scale, bold=True)

    draw.rectangle([0, 0, width * scale, title_height * scale], fill=style["bar"])
    for i, color in enumerate(("#ff5f56", "#ffbd2e", "#27c93f")):
        x = (24 + i * 24) * scale
        y = (title_height // 2 - 6) * scale
        draw.ellipse([x, y, x + 12 * scale, y + 12 * scale], fill=color)
    label = name or (f"Program output — {language}" if language else "Program output")
    draw.text((112 * scale, (title_height // 2 - 16) * scale), label,
              font=title_font, fill=style["text"])

    y = (title_height + padding) * scale
    for line in body:
        stripped = line.strip()
        if stripped.startswith("$ "):
            color = style["prompt"]
        elif stripped in {"Input:", "Output:"}:
            color = style.get("muted", style["text"])
        else:
            color = style["text"]
        draw.text((padding * scale, y), line, font=font, fill=color)
        y += line_height * scale

    last = body[-1] if body else ""
    try:
        text_width = draw.textlength(last, font=font)
    except Exception:
        text_width = len(last) * font_size * scale * 0.6
    cursor_x = padding * scale + text_width + 4 * scale
    cursor_y = y - line_height * scale
    draw.rectangle(
        [cursor_x, cursor_y + 8 * scale, cursor_x + 11 * scale, cursor_y + 33 * scale],
        fill=style["text"],
    )
    draw.rectangle([0, 0, width * scale - 1, height * scale - 1],
                   outline="#30363d", width=2 * scale)

    image = image.resize((width, height), Image.LANCZOS)
    image.save(path, "PNG")
    return path


def make_output_images(
    outputs: str | list[dict],
    stem: str,
    language: str,
    folder: str | Path,
    count: int = 1,
) -> list[dict]:
    """Create terminal-window images of one or more distinct sample runs."""
    count = max(0, min(int(count or 1), 5))
    if isinstance(outputs, str):
        outputs = [{"text": outputs} for _ in range(count)]
    outputs = [item for item in (outputs or []) if isinstance(item, dict)][:5]
    count = min(count, len(outputs))
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    images = []
    for index, item in enumerate(outputs[:count], start=1):
        style = _OUTPUT_THEMES[(index - 1) % len(_OUTPUT_THEMES)]
        label = str(item.get("name") or "").strip() or (
            f"Program output — {language}" if index == 1
            else f"Program output ({style['label']})"
        )
        path = render_output_image(
            str(item.get("text") or ""),
            folder / f"{stem}_output_{index}.png",
            language,
            name=label,
            theme=style["key"],
            show_lines=index > 1,
            input_text=str(item.get("input") or ""),
            command=str(item.get("command") or ""),
        )
        images.append({"path": str(path), "name": label})
    return images


VARIANT_SYSTEM_PROMPT = """\
You are the MICROPROJECT RUN VARIANT GENERATOR. Given a program, provide distinct
sample runs that will print DIFFERENT, realistic results. Return ONLY JSON:

{"variants": [{"label": "short label", "stdin": "answers, one per line", "code": ""}]}

Rules:
- Give exactly the requested number of variants.
- If the program reads input with input()/scanf(), leave "code" empty and put
  different newline-separated answers in "stdin".
- If the program has no input, leave "stdin" empty and put a COMPLETE modified
  program with different sample data in "code" for each variant.
- Keep the same language and logic. No markdown fences or commentary.
"""


def generate_output_variants(chat_fn, *, spec: dict, topic: str, count: int) -> list[dict]:
    """Ask the AI for sample runs that produce visibly different outputs."""
    prompt = (
        f"Topic: {topic}\n"
        f"Language: {spec.get('language')}\n"
        f"Original stdin: {spec.get('stdin') or '(none)'}\n\n"
        f"Program:\n{spec.get('code')}\n\n"
        f"Provide {count} different sample runs with different printed results."
    )
    raw = chat_fn(
        prompt,
        system_prompt=VARIANT_SYSTEM_PROMPT,
        max_tokens=2500,
        stream_to_screen=False,
    )
    data = extract_json(raw)
    variants = []
    for item in (data.get("variants") or [])[:count]:
        if isinstance(item, dict):
            variants.append({
                "label": str(item.get("label") or "").strip()[:60],
                "stdin": str(item.get("stdin") or ""),
                "code": str(item.get("code") or "").strip()[:_MAX_CODE_CHARS],
            })
    return variants


def build_output_images(
    chat_fn,
    spec: dict,
    *,
    topic: str,
    stem: str,
    folder: str | Path,
    count: int = 2,
) -> list[dict]:
    """Run distinct sample cases and render each as a named terminal image."""
    count = max(1, min(int(count or 1), 5))
    runs = []
    variants = generate_output_variants(chat_fn, spec=spec, topic=topic, count=count) if count > 1 else []
    for index, variant in enumerate(variants, start=1):
        trial = dict(spec)
        if variant["stdin"]:
            trial["stdin"] = variant["stdin"]
        if variant["code"]:
            trial["code"] = variant["code"]
        result = run_code(trial)
        runs.append({
            "text": result.get("output", ""),
            "name": f"Program output — {variant['label'] or f'sample run {index}'}",
            "input": variant["stdin"],
            "command": result.get("command", ""),
        })
    fallback_command = (
        "python program.py" if spec.get("language") == "Python" else "program"
    )
    while len(runs) < count:
        runs.append({
            "text": str(spec.get("output") or "(program produced no output)"),
            "name": "Program output — sample run",
            "input": str(spec.get("stdin") or ""),
            "command": fallback_command,
        })
    return make_output_images(runs, stem, str(spec.get("language") or ""), folder, count)


def generate_flowchart_image(steps: list[str], path: str | Path) -> Path | None:
    """Draw a simple vertical flowchart of the algorithm steps as a PNG."""
    if not steps:
        return None
    from PIL import Image, ImageDraw

    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    font = _load_font(20)
    width, max_chars, gap = 900, 58, 26
    boxes = []
    for step in steps:
        boxes.append(_wrap(step, max_chars)[:3])
    height = 70 + sum(max(1, len(b)) * 22 + 20 + gap for b in boxes)
    image = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(image)
    draw.text((20, 16), "Algorithm flowchart", font=_load_font(18, bold=True), fill="#3b2b18")

    y = 58
    for i, lines in enumerate(boxes):
        box_height = max(1, len(lines)) * 22 + 18
        draw.rounded_rectangle(
            [140, y, width - 140, y + box_height],
            radius=10, outline="#7a5c2e", width=2, fill="#fff7e8",
        )
        ty = y + 9
        for line in lines:
            bbox = draw.textbbox((0, 0), line, font=font)
            x = (width - (bbox[2] - bbox[0])) // 2
            draw.text((x, ty), line, font=font, fill="#3b2b18")
            ty += 22
        y += box_height
        if i < len(boxes) - 1:
            draw.line([width // 2, y, width // 2, y + gap - 6], fill="#7a5c2e", width=2)
            draw.polygon(
                [(width // 2, y + gap), (width // 2 - 6, y + gap - 8),
                 (width // 2 + 6, y + gap - 8)],
                fill="#7a5c2e",
            )
            y += gap
    image.save(path, "PNG")
    return path
