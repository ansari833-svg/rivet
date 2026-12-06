"""Batch mode: point it at a folder; every file goes through the whole pipeline.

    PDF → page images → Arabic OCR → Arabic .docx → translation → formatted book

Each input is one job, named after the file or subfolder, and starts at the
stage its type allows:

    .pdf (scanned)          1 screenshots   (pdf-screenshots, a subprocess)
    subfolder of images     2 ocr           (arabic-ocr, a subprocess)
    .txt (OCR output)       3 docx          (built here: arabic_docx.py)
    .docx (Arabic)          4 translate     (translate_core.translate_document)
                            5 format        (cloud agent, or --local)

Jobs run one at a time. Each job keeps <job>/batch_state.json with its finished
stages, so a rerun skips them; the translate stage also keeps its chunk-level
checkpoint, so Ctrl+C is always safe. A failed job is logged and the batch
moves on to the next one.
"""

from __future__ import annotations

import csv
import json
import math
import os
import shutil
import subprocess
import time
import tomllib
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Callable, Optional

import natsort

from . import arabic_docx, cloud_formatter, formatter, navigator, pdf_export
from .parser import parse
from .translate_core import translate_document
from .translator import MAX_PARAGRAPHS_PER_CHUNK, is_page_marker

STAGES = ["screenshots", "ocr", "docx", "translate", "format"]
STAGE_TITLES = {
    "screenshots": "Screenshots (pdf-screenshots)",
    "ocr": "OCR (arabic-ocr)",
    "docx": "Build Arabic .docx",
    "translate": "Translate",
    "format": "Format",
}
KIND_START = {"pdf": "screenshots", "images": "ocr", "txt": "docx", "docx": "translate"}
IMAGE_EXTS = {".jpg", ".jpeg", ".png"}
OUTPUT_DIR_NAME = "batch_output"
STATE_FILE = "batch_state.json"
SUMMARY_FILE = "batch_summary.csv"
LOG_FILE = "batch_log.txt"
SKIP_DOCX_SUFFIXES = ("_translated", "_bilingual", "_formatted")

DEFAULT_CONFIG = """\
# translate-doc Batch mode settings. Edit this file and rerun.
#
# Commands are lists of arguments, so paths with spaces need no extra quoting.
# Use single-quoted 'literal strings' for Windows paths (backslashes are kept).
# If Windows Smart App Control blocks the installed .exe shims, run the tools
# through uv from their project folders instead, for example:
#   pdf_screenshots = ["uv", "run", "--directory", 'C:\\Tools\\pdf-screenshots', "pdf-screenshots"]
#   arabic_ocr      = ["uv", "run", "--directory", 'C:\\Tools\\arabic-ocr', "arabic-ocr"]
[commands]
pdf_screenshots = ["pdf-screenshots"]
arabic_ocr = ["arabic-ocr"]

[ocr]
verify = true               # Claude verification pass (needs ANTHROPIC_API_KEY)
separate_footnotes = true
seconds_per_page = 45       # Surya on CPU; only used for time estimates
lines_per_page = 28         # only used to estimate translation calls

[api]
wait_seconds = 65           # pause between Claude API calls (OCR verify + translate)

[format]
mode = "cloud"              # "cloud" (Claude agent) or "local" (offline, needs Pandoc)
budget_usd = 15             # hard cap per book for the cloud agent
model = "claude-opus-5-5"
estimated_minutes = 20      # only used for time estimates

[estimates]
ocr_verify_usd_per_page = 0.01
translate_usd_per_page = 0.01
"""


class BatchError(RuntimeError):
    """A batch-level problem (bad folder, bad config, bad options)."""


class StageError(RuntimeError):
    """One stage of one job failed; the batch moves on to the next job."""


# ---------------------------------------------------------------------------
# Config
# ---------------------------------------------------------------------------


@dataclass
class BatchConfig:
    path: Path
    pdf_screenshots: list[str]
    arabic_ocr: list[str]
    ocr_verify: bool
    separate_footnotes: bool
    ocr_seconds_per_page: float
    lines_per_page: int
    api_wait: float
    format_mode: str
    format_budget: float
    format_model: str
    format_minutes: float
    ocr_verify_usd_per_page: float
    translate_usd_per_page: float


def default_config_path() -> Path:
    appdata = os.environ.get("APPDATA")
    if not appdata:
        raise BatchError("%APPDATA% is not set, so the batch config location is unknown.")
    return Path(appdata) / "translate-doc" / "batch_config.toml"


def load_config(path: Optional[Path], say: Callable[[str], None]) -> BatchConfig:
    path = path or default_config_path()
    if not path.exists():
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(DEFAULT_CONFIG, encoding="utf-8")
        say(f"Created the batch config with default settings: {path}")
    try:
        # utf-8-sig: Notepad and PowerShell may save the file with a BOM.
        data = tomllib.loads(path.read_text(encoding="utf-8-sig"))
    except tomllib.TOMLDecodeError as exc:
        raise BatchError(f"Cannot read {path}: {exc}") from exc

    def get(section: str, key: str, default):
        return data.get(section, {}).get(key, default)

    def command(key: str, default: str) -> list[str]:
        value = get("commands", key, [default])
        if isinstance(value, str):
            value = [value]
        if not value or not all(isinstance(part, str) for part in value):
            raise BatchError(f"[commands] {key} in {path} must be a list of strings.")
        return value

    cfg = BatchConfig(
        path=path,
        pdf_screenshots=command("pdf_screenshots", "pdf-screenshots"),
        arabic_ocr=command("arabic_ocr", "arabic-ocr"),
        ocr_verify=bool(get("ocr", "verify", True)),
        separate_footnotes=bool(get("ocr", "separate_footnotes", True)),
        ocr_seconds_per_page=float(get("ocr", "seconds_per_page", 45)),
        lines_per_page=int(get("ocr", "lines_per_page", 28)),
        api_wait=float(get("api", "wait_seconds", 65)),
        format_mode=str(get("format", "mode", "cloud")).lower(),
        format_budget=float(get("format", "budget_usd", cloud_formatter.DEFAULT_BUDGET_USD)),
        format_model=str(get("format", "model", cloud_formatter.DEFAULT_MODEL)),
        format_minutes=float(get("format", "estimated_minutes", 20)),
        ocr_verify_usd_per_page=float(get("estimates", "ocr_verify_usd_per_page", 0.01)),
        translate_usd_per_page=float(get("estimates", "translate_usd_per_page", 0.01)),
    )
    if cfg.format_mode not in ("cloud", "local"):
        raise BatchError(f'[format] mode in {path} must be "cloud" or "local".')
    return cfg


# ---------------------------------------------------------------------------
# Jobs and their saved state
# ---------------------------------------------------------------------------


@dataclass
class Job:
    name: str
    source: Path
    kind: str  # pdf | images | txt | docx
    dir: Path

    @property
    def start_stage(self) -> str:
        return KIND_START[self.kind]

    @property
    def state_path(self) -> Path:
        return self.dir / STATE_FILE

    @property
    def arabic_docx(self) -> Path:
        return self.dir / "03_arabic.docx"

    @property
    def translated_docx(self) -> Path:
        return self.dir / "04_translation" / f"{self.name}_translated.docx"


def _has_images(folder: Path) -> bool:
    return any(
        child.is_file() and child.suffix.lower() in IMAGE_EXTS for child in folder.iterdir()
    )


def discover_jobs(folder: Path, output_dir: Path) -> list[Job]:
    """One job per PDF, image subfolder, .txt or Arabic .docx, naturally sorted."""
    found: list[tuple[str, Path, str]] = []
    for entry in natsort.natsorted(folder.iterdir(), key=lambda p: p.name.lower()):
        if entry.name.startswith(("~$", ".")):
            continue
        if entry.is_dir():
            if entry.resolve() == output_dir.resolve() or not _has_images(entry):
                continue
            found.append((entry.name, entry, "images"))
            continue
        suffix = entry.suffix.lower()
        if suffix == ".pdf":
            found.append((entry.stem, entry, "pdf"))
        elif suffix == ".txt":
            found.append((entry.stem, entry, "txt"))
        elif suffix == ".docx" and not entry.stem.lower().endswith(SKIP_DOCX_SUFFIXES):
            found.append((entry.stem, entry, "docx"))

    names = [name for name, _, _ in found]
    jobs = []
    for name, source, kind in found:
        if names.count(name) > 1:  # "book.pdf" and "book.txt" → "book (pdf)", "book (txt)"
            name = f"{name} ({kind})"
        jobs.append(Job(name=name, source=source, kind=kind, dir=output_dir / name))
    return jobs


def new_state(job: Job) -> dict:
    start = STAGES.index(job.start_stage)
    return {
        "job": job.name,
        "source": str(job.source),
        "kind": job.kind,
        "start_stage": job.start_stage,
        "stages": {
            stage: {"status": "n/a" if i < start else "pending"}
            for i, stage in enumerate(STAGES)
        },
        "pages": None,
        "ocr_flags": None,
        "ocr_flagged_pages": None,
        "difficulty_flags": None,
        "est_cost_usd": None,
        "format_cost": "",
        "elapsed_seconds": 0.0,
        "error": "",
    }


def load_state(job: Job) -> dict:
    try:
        state = json.loads(job.state_path.read_text(encoding="utf-8"))
    except (FileNotFoundError, json.JSONDecodeError):
        return new_state(job)
    fresh = new_state(job)
    fresh.update(state)
    for stage in STAGES:
        fresh["stages"].setdefault(stage, {"status": "pending"})
    return fresh


def save_state(job: Job, state: dict) -> None:
    job.dir.mkdir(parents=True, exist_ok=True)
    state["updated"] = datetime.now().isoformat(timespec="seconds")
    job.state_path.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")


def planned_stages(job: Job, state: dict, from_stage: str, to_stage: str, restart: bool) -> list[str]:
    lo = max(STAGES.index(job.start_stage), STAGES.index(from_stage))
    hi = STAGES.index(to_stage)
    return [
        stage for stage in STAGES[lo : hi + 1]
        if restart or state["stages"][stage]["status"] != "done"
    ]


# ---------------------------------------------------------------------------
# Page counts and estimates (pre-flight)
# ---------------------------------------------------------------------------


def _count_images(folder: Path) -> int:
    if not folder.is_dir():
        return 0
    return sum(1 for p in folder.iterdir() if p.is_file() and p.suffix.lower() in IMAGE_EXTS)


def _docx_stats(path: Path) -> tuple[int, int]:
    """(pages, paragraphs) of an Arabic .docx: pages from [[page N]] markers."""
    parsed = parse(path)
    texts = [block.text for block in parsed.blocks.values() if block.text.strip()]
    markers = sum(1 for text in texts if is_page_marker(text))
    return (markers or parsed.page_count), len(texts) - markers


def count_pages(job: Job, cfg: BatchConfig, state: dict) -> Optional[int]:
    if state.get("pages"):
        return state["pages"]
    try:
        if job.kind == "pdf":
            images = _count_images(job.dir / "01_pages")
            if images:
                return images
            out = subprocess.run(
                [*cfg.pdf_screenshots, str(job.source), "--page-count"],
                capture_output=True, text=True, encoding="utf-8", errors="replace",
                stdin=subprocess.DEVNULL, env=_child_env(), timeout=300,
            )
            return int(out.stdout.strip().splitlines()[-1]) if out.returncode == 0 else None
        if job.kind == "images":
            return _count_images(job.source)
        if job.kind == "txt":
            return arabic_docx.count_pages(job.source.read_text(encoding="utf-8", errors="replace"))
        return _docx_stats(job.source)[0]
    except (OSError, ValueError, IndexError, subprocess.SubprocessError):
        return None


def _paragraph_estimate(job: Job, cfg: BatchConfig, pages: Optional[int]) -> int:
    try:
        if job.arabic_docx.exists():
            return _docx_stats(job.arabic_docx)[1]
        if job.kind == "docx":
            return _docx_stats(job.source)[1]
        if job.kind == "txt":
            return sum(1 for line in job.source.read_text(encoding="utf-8", errors="replace").splitlines()
                       if line.strip() and not is_page_marker(line))
    except OSError:
        pass
    return (pages or 1) * cfg.lines_per_page


@dataclass
class Estimate:
    seconds: float = 0.0
    usd: float = 0.0
    usd_cap_part: float = 0.0  # the Format budget (a cap, not a forecast)


def estimate(job: Job, stages: list[str], pages: Optional[int], cfg: BatchConfig,
             format_mode: str, format_budget: float) -> Estimate:
    n = pages or 0
    est = Estimate()
    if "screenshots" in stages:
        est.seconds += n * 0.5
    if "ocr" in stages:
        est.seconds += n * cfg.ocr_seconds_per_page
        if cfg.ocr_verify:
            est.seconds += max(0, n - 1) * cfg.api_wait + n * 10
            est.usd += n * cfg.ocr_verify_usd_per_page
    if "docx" in stages:
        est.seconds += 5
    if "translate" in stages:
        calls = math.ceil(_paragraph_estimate(job, cfg, pages) / MAX_PARAGRAPHS_PER_CHUNK)
        est.seconds += max(0, calls - 1) * cfg.api_wait + calls * 40
        est.usd += n * cfg.translate_usd_per_page
    if "format" in stages:
        est.seconds += cfg.format_minutes * 60
        if format_mode == "cloud":
            est.usd += format_budget
            est.usd_cap_part += format_budget
    return est


def _hms(seconds: float) -> str:
    seconds = int(seconds)
    return f"{seconds // 3600}h {seconds % 3600 // 60:02d}m" if seconds >= 3600 else f"{seconds // 60}m {seconds % 60:02d}s"


# ---------------------------------------------------------------------------
# Running one job
# ---------------------------------------------------------------------------


def _child_env() -> dict:
    return dict(os.environ, PYTHONUTF8="1", PYTHONIOENCODING="utf-8")


@dataclass
class RunContext:
    cfg: BatchConfig
    restart: bool
    format_mode: str
    format_budget: float
    format_model: str
    build_client: Callable[[], object]
    retry_on_permission_error: Callable[[Callable[[], None], str], None]
    say: Callable[[str], None]
    _client: object = field(default=None, repr=False)

    def client(self):
        if self._client is None:
            self._client = self.build_client()
        return self._client


class JobLog:
    """Prints to the terminal and appends the same lines to <job>/batch_log.txt."""

    def __init__(self, job: Job, say: Callable[[str], None]) -> None:
        job.dir.mkdir(parents=True, exist_ok=True)
        self._fh = open(job.dir / LOG_FILE, "a", encoding="utf-8")
        self._say = say
        self.line(f"===== {datetime.now().isoformat(timespec='seconds')} =====", quiet=True)

    def line(self, text: str, quiet: bool = False) -> None:
        self._fh.write(text + "\n")
        self._fh.flush()
        if not quiet:
            self._say(text)

    def close(self) -> None:
        self._fh.close()


def _run_tool(cmd: list[str], log: JobLog, cfg: BatchConfig) -> None:
    log.line("      $ " + subprocess.list2cmdline(cmd))
    try:
        proc = subprocess.Popen(
            cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
            stdin=subprocess.DEVNULL,  # a stray prompt fails fast instead of hanging
            text=True, encoding="utf-8", errors="replace", env=_child_env(),
        )
    except FileNotFoundError as exc:
        raise StageError(
            f"command not found: {cmd[0]!r}. Fix [commands] in {cfg.path}."
        ) from exc
    try:
        for raw in proc.stdout:
            log.line("      " + raw.rstrip("\r\n"))
        code = proc.wait()
    except KeyboardInterrupt:
        proc.terminate()
        raise
    if code != 0:
        raise StageError(f"{Path(cmd[0]).name} exited with code {code}")


def _read_ocr_flags(review_csv: Path) -> tuple[int, int]:
    """(flags, flagged pages) from arabic-ocr's _review.csv."""
    if not review_csv.exists():
        return 0, 0
    with open(review_csv, encoding="utf-8-sig", newline="") as fh:
        rows = list(csv.DictReader(fh))
    return len(rows), len({row.get("page") for row in rows})


def stage_screenshots(job: Job, state: dict, ctx: RunContext, log: JobLog) -> None:
    pages_dir = job.dir / "01_pages"
    _run_tool([*ctx.cfg.pdf_screenshots, str(job.source), "--output", str(pages_dir), "--yes"], log, ctx.cfg)
    state["pages"] = _count_images(pages_dir) or state.get("pages")
    if not state["pages"]:
        raise StageError("pdf-screenshots produced no page images")


def stage_ocr(job: Job, state: dict, ctx: RunContext, log: JobLog) -> None:
    images = job.dir / "01_pages" if job.kind == "pdf" else job.source
    if not _count_images(images):
        raise StageError(f"no page images in {images}; run the screenshots stage first")
    out = job.dir / "02_ocr"
    cmd = [*ctx.cfg.arabic_ocr, str(images), "--output", str(out),
           "--api-wait", f"{ctx.cfg.api_wait:g}"]
    if not ctx.cfg.ocr_verify:
        cmd.append("--offline")
    if not ctx.cfg.separate_footnotes:
        cmd.append("--no-footnotes")
    if ctx.restart:
        cmd.append("--restart")
    _run_tool(cmd, log, ctx.cfg)
    if not (out / "_full_body.txt").exists():
        raise StageError(f"arabic-ocr did not write {out / '_full_body.txt'}")
    state["pages"] = state.get("pages") or _count_images(images)
    state["ocr_flags"], state["ocr_flagged_pages"] = _read_ocr_flags(out / "_review.csv")
    log.line(f"      OCR flags: {state['ocr_flags']} across {state['ocr_flagged_pages']} pages")


def stage_docx(job: Job, state: dict, ctx: RunContext, log: JobLog) -> None:
    out = job.arabic_docx
    if job.kind == "docx":
        ctx.retry_on_permission_error(lambda: shutil.copy2(job.source, out), out.name)
        state["pages"] = state.get("pages") or _docx_stats(out)[0]
        log.line(f"      Copied {job.source.name} → {out.name}")
        return
    if job.kind == "txt":
        body = job.source.read_text(encoding="utf-8", errors="replace")
        notes = None
    else:
        ocr = job.dir / "02_ocr"
        body_path = ocr / "_full_body.txt"
        if not body_path.exists():
            raise StageError(f"{body_path} is missing; run the OCR stage first")
        body = body_path.read_text(encoding="utf-8", errors="replace")
        notes_path = ocr / "_full_notes.txt"
        notes = notes_path.read_text(encoding="utf-8", errors="replace") if notes_path.exists() else None

    pages = 0

    def _build() -> None:
        nonlocal pages
        pages = arabic_docx.build_arabic_docx(body, out, notes)

    ctx.retry_on_permission_error(_build, out.name)
    state["pages"] = state.get("pages") or pages
    log.line(f"      Built {out.name}: {pages} pages")


def stage_translate(job: Job, state: dict, ctx: RunContext, log: JobLog) -> None:
    if job.kind == "docx" and (ctx.restart or not job.arabic_docx.exists()):
        # An Arabic .docx job starts here: bring the source into the job folder.
        ctx.retry_on_permission_error(lambda: shutil.copy2(job.source, job.arabic_docx), job.arabic_docx.name)
        log.line(f"      Copied {job.source.name} → {job.arabic_docx.name}")
    if not job.arabic_docx.exists():
        raise StageError(f"{job.arabic_docx} is missing; run the earlier stages first")
    state["pages"] = state.get("pages") or _docx_stats(job.arabic_docx)[0]
    result = translate_document(
        job.arabic_docx,
        client=ctx.client(),
        retry_on_permission_error=ctx.retry_on_permission_error,
        output_dir=job.dir / "04_translation",
        stem=job.name,
        restart=ctx.restart,
        api_wait=ctx.cfg.api_wait,
        say=lambda text: log.line("      " + text),
    )
    state["difficulty_flags"] = result.flagged
    if result.missing:
        log.line(f"      {result.missing} blocks were missing from the API response (kept in Arabic)")


def stage_format(job: Job, state: dict, ctx: RunContext, log: JobLog) -> None:
    translated = job.translated_docx
    if not translated.exists():
        raise StageError(f"{translated} is missing; run the translate stage first")
    out_dir = job.dir / "05_formatted"
    say = lambda text: log.line("      " + text)  # noqa: E731

    if ctx.format_mode == "cloud":
        result = cloud_formatter.format_with_agent(
            translated,
            model=ctx.format_model,
            budget_usd=ctx.format_budget,
            retry_on_permission_error=ctx.retry_on_permission_error,
            client=ctx.client(),
            say=say,
            output_dir=out_dir,
            stem=job.name,
        )
        formatted = result.formatted_path
        state["format_cost"] = result.cost
    else:
        if not formatter.pandoc_available():
            raise StageError(formatter.PANDOC_INSTALL_HINT)
        formatted = out_dir / f"{job.name}_formatted.docx"
        formatter.format_document(translated, client=None, output_path=formatted)

    say("Exporting the formatted PDF...")
    if not pdf_export.export_pdf(formatted, formatted.with_suffix(".pdf")):
        say("(PDF export skipped; the formatted .docx is complete.)")


STAGE_FUNCS = {
    "screenshots": stage_screenshots,
    "ocr": stage_ocr,
    "docx": stage_docx,
    "translate": stage_translate,
    "format": stage_format,
}


def run_job(job: Job, stages: list[str], ctx: RunContext, est: Estimate) -> bool:
    """Run ``stages`` for one job. Never raises except on Ctrl+C."""
    state = load_state(job)
    if ctx.restart:
        # --restart redoes the selected stages only; others keep their status.
        for stage in stages:
            state["stages"][stage] = {"status": "pending"}
        state["error"] = ""
    state["est_cost_usd"] = round(est.usd, 2)
    log = JobLog(job, ctx.say)
    started = time.monotonic()
    ok = True
    try:
        for stage in stages:
            number = STAGES.index(stage) + 1
            log.line(f"  [{number}/5] {STAGE_TITLES[stage]}")
            t0 = time.monotonic()
            try:
                STAGE_FUNCS[stage](job, state, ctx, log)
            except KeyboardInterrupt:
                state["stages"][stage] = {"status": "interrupted"}
                raise
            except Exception as exc:  # noqa: BLE001 - one job never stops the batch
                state["stages"][stage] = {
                    "status": "failed",
                    "seconds": round(time.monotonic() - t0, 1),
                    "error": str(exc),
                }
                state["error"] = f"{stage}: {exc}"
                log.line(f"  ✗ {STAGE_TITLES[stage]} failed: {exc}")
                ok = False
                break
            state["stages"][stage] = {
                "status": "done",
                "seconds": round(time.monotonic() - t0, 1),
                "finished": datetime.now().isoformat(timespec="seconds"),
            }
            log.line(f"  ✓ {STAGE_TITLES[stage]} ({_hms(time.monotonic() - t0)})")
            save_state(job, state)
        if ok:
            state["error"] = ""
        return ok
    finally:
        state["elapsed_seconds"] = round(state.get("elapsed_seconds", 0) + time.monotonic() - started, 1)
        save_state(job, state)
        log.close()


# ---------------------------------------------------------------------------
# Summary CSV and table
# ---------------------------------------------------------------------------

SUMMARY_COLUMNS = [
    "job", "source", "start_stage", *STAGES, "pages", "ocr_flags", "ocr_flagged_pages",
    "difficulty_flags", "est_cost_usd", "format_cost", "elapsed", "error",
]


def _all_states(output_dir: Path) -> list[dict]:
    states = []
    if output_dir.is_dir():
        for state_path in natsort.natsorted(output_dir.glob(f"*/{STATE_FILE}"), key=lambda p: p.parent.name.lower()):
            try:
                states.append(json.loads(state_path.read_text(encoding="utf-8")))
            except (OSError, json.JSONDecodeError):
                continue
    return states


def write_summary(output_dir: Path, retry_on_permission_error) -> Path:
    path = output_dir / SUMMARY_FILE
    rows = []
    for state in _all_states(output_dir):
        row = {key: state.get(key, "") for key in SUMMARY_COLUMNS}
        for stage in STAGES:
            row[stage] = state.get("stages", {}).get(stage, {}).get("status", "")
        row["elapsed"] = _hms(state.get("elapsed_seconds") or 0)
        rows.append(row)

    def _write() -> None:
        with open(path, "w", encoding="utf-8-sig", newline="") as fh:  # BOM for Excel
            writer = csv.DictWriter(fh, fieldnames=SUMMARY_COLUMNS)
            writer.writeheader()
            writer.writerows(rows)

    retry_on_permission_error(_write, path.name)
    return path


_MARK = {"done": "✓", "failed": "✗", "interrupted": "…", "pending": "·", "n/a": "-"}


def print_summary_table(output_dir: Path, names: set[str], say) -> None:
    states = [s for s in _all_states(output_dir) if s.get("job") in names]
    if not states:
        return
    width = max(12, *(len(s["job"]) for s in states))
    say("")
    say(f"{'Job'.ljust(width)}  1 2 3 4 5  Pages  OCR flags  Diff flags  Time     Error")
    for s in states:
        marks = " ".join(_MARK.get(s["stages"].get(st, {}).get("status", ""), "?") for st in STAGES)
        error = s.get("error") or ""
        say(
            f"{s['job'][:width].ljust(width)}  {marks}  "
            f"{str(s.get('pages') or '?'):>5}  {str(s.get('ocr_flags') if s.get('ocr_flags') is not None else '-'):>9}  "
            f"{str(s.get('difficulty_flags') if s.get('difficulty_flags') is not None else '-'):>10}  "
            f"{_hms(s.get('elapsed_seconds') or 0):<7}  {error[:60]}"
        )
    say("Stages: 1 screenshots · 2 OCR · 3 Arabic .docx · 4 translate · 5 format   (✓ done ✗ failed · not run - n/a)")


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------


def _resolve_stage(value: Optional[str], default: str) -> str:
    if value is None:
        return default
    value = value.strip().lower()
    if value.isdigit() and 1 <= int(value) <= len(STAGES):
        return STAGES[int(value) - 1]
    aliases = {"pages": "screenshots", "screenshot": "screenshots", "arabic": "docx", "build": "docx"}
    value = aliases.get(value, value)
    if value not in STAGES:
        raise BatchError(f"Unknown stage {value!r}; use one of {', '.join(STAGES)} (or 1-5).")
    return value


def _pick_folder() -> Optional[Path]:
    import tkinter as tk
    from tkinter import filedialog

    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)  # otherwise the dialog opens behind the terminal
    folder = filedialog.askdirectory(title="Select the folder of books to process")
    root.destroy()
    return Path(folder) if folder else None


def run_batch(
    folder: Optional[Path],
    args,
    *,
    require_api_key: Callable[[], str],
    build_client: Callable[[str], object],
    retry_on_permission_error,
    say: Callable[[str], None] = print,
    ask: Callable[[str], str] = input,
) -> int:
    cfg = load_config(getattr(args, "config", None), say)

    if folder is None:
        folder = _pick_folder()
        if folder is None:
            say("No folder selected — exiting.")
            return 0
    folder = folder.resolve()
    if not folder.is_dir():
        raise BatchError(f"Not a folder: {folder}")
    output_dir = (args.output or folder / OUTPUT_DIR_NAME).resolve()
    say(f"Folder: {folder}")
    say(f"Output: {output_dir}")

    jobs = discover_jobs(folder, output_dir)
    if not jobs:
        say("No .pdf, .txt or .docx files, and no subfolders of page images, found.")
        return 0

    # Which jobs.
    if not args.all:
        picked = navigator.multiselect(
            [f"{job.name}  ({job.kind})" for job in jobs],
            f"Found {len(jobs)} jobs — pick the ones to run:",
        )
        if picked is None:
            say("Cancelled.")
            return 0
        jobs = [jobs[i] for i in picked]

    # Which stages.
    from_stage = _resolve_stage(args.from_stage, STAGES[0])
    to_stage = _resolve_stage(args.to_stage, STAGES[-1])
    if args.review:
        to_stage = STAGES[min(STAGES.index(to_stage), STAGES.index("docx"))]
    if args.no_format:
        to_stage = STAGES[min(STAGES.index(to_stage), STAGES.index("translate"))]
    if STAGES.index(from_stage) > STAGES.index(to_stage):
        raise BatchError(f"--from {from_stage} comes after --to {to_stage}.")
    format_mode = "local" if args.local else cfg.format_mode
    format_budget = args.format_budget if args.format_budget is not None else cfg.format_budget
    if format_budget <= 0:
        raise BatchError("--format-budget must be a positive number of US dollars.")
    format_model = args.model or cfg.format_model

    # Pre-flight.
    plans = []
    for job in jobs:
        state = load_state(job)
        stages = planned_stages(job, state, from_stage, to_stage, args.restart)
        pages = count_pages(job, cfg, state)
        plans.append((job, stages, pages, estimate(job, stages, pages, cfg, format_mode, format_budget)))

    say("")
    say("Batch pre-flight" + ("  (dry run)" if args.dry_run else ""))
    width = max(10, *(len(job.name) for job, *_ in plans))
    say(f"  {'Job'.ljust(width)}  {'Type':<6}  {'Starts at':<11}  {'Pages':>5}  {'Est. time':>9}  {'Est. cost':>9}  Stages to run")
    for job, stages, pages, est in plans:
        to_run = " → ".join(stages) if stages else "nothing (all done)"
        say(
            f"  {job.name[:width].ljust(width)}  {job.kind:<6}  {job.start_stage:<11}  "
            f"{str(pages or '?'):>5}  {_hms(est.seconds):>9}  {'$%.2f' % est.usd:>9}  {to_run}"
        )
    total_secs = sum(est.seconds for *_, est in plans)
    total_usd = sum(est.usd for *_, est in plans)
    cap_part = sum(est.usd_cap_part for *_, est in plans)
    total_pages = sum(pages or 0 for _, _, pages, _ in plans)
    say(f"  Total: {len(plans)} jobs · {total_pages} pages · ~{_hms(total_secs)} · ~${total_usd:,.2f}")
    if cap_part:
        say(f"  (includes the Format budget cap of ${format_budget:,.2f} per book; "
            "the agent usually spends less)")
    say(f"  OCR verification: {'on' if cfg.ocr_verify else 'off'} · wait between API calls: {cfg.api_wait:g}s · "
        f"Format: {'skipped' if STAGES.index(to_stage) < STAGES.index('format') else format_mode}")
    if args.review:
        say("  --review: stages 1-3 only; correct each 03_arabic.docx, then rerun without --review.")

    if args.dry_run:
        return 0
    if not any(stages for _, stages, _, _ in plans):
        say("Nothing to do: every selected job has finished the selected stages.")
        return 0

    needs_api = any(
        (s == "ocr" and cfg.ocr_verify) or s == "translate" or (s == "format" and format_mode == "cloud")
        for _, stages, _, _ in plans for s in stages
    )
    api_key = require_api_key() if needs_api else None

    if not args.yes and ask("\nStart the batch? (y/N): ").strip().lower() not in ("y", "yes"):
        say("Cancelled.")
        return 0

    ctx = RunContext(
        cfg=cfg, restart=args.restart, format_mode=format_mode, format_budget=format_budget,
        format_model=format_model, build_client=lambda: build_client(api_key),
        retry_on_permission_error=retry_on_permission_error, say=say,
    )
    failures = 0
    try:
        for n, (job, stages, _, est) in enumerate(plans, start=1):
            say("")
            say(f"[{n}/{len(plans)}] {job.name}  ({job.kind})")
            if not stages:
                say("  Already finished — skipping.")
                continue
            if not run_job(job, stages, ctx, est):
                failures += 1
    except KeyboardInterrupt:
        say("\nInterrupted. Progress is saved; rerun the same command to resume.")
        write_summary(output_dir, retry_on_permission_error)
        return 130

    summary_path = write_summary(output_dir, retry_on_permission_error)
    print_summary_table(output_dir, {job.name for job, *_ in plans}, say)
    say(f"\nSummary: {summary_path}")

    if args.review:
        say("\nOCR review — correct these files, then rerun without --review to continue at translation:")
        for job, *_ in plans:
            state = load_state(job)
            if job.kind in ("pdf", "images"):
                say(f"  {job.name}: {state.get('ocr_flagged_pages') or 0} flagged pages "
                    f"({state.get('ocr_flags') or 0} flags, see 02_ocr\\_review.csv) → {job.arabic_docx}")
            elif job.kind == "txt":
                say(f"  {job.name}: built from your .txt (no OCR flags) → {job.arabic_docx}")
            else:
                say(f"  {job.name}: already a transcribed .docx; translation uses {job.source}")

    if failures:
        say(f"{failures} job(s) failed; see the error column and each job's {LOG_FILE}.")
    return 1 if failures else 0
