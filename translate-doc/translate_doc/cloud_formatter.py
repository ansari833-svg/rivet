"""Format mode (cloud): send the book to a Claude Managed Agents session.

This module is a thin client. It uploads the translated ``.docx`` to a Managed
Agents session; a Claude agent then works on the book in Anthropic's cloud
sandbox (inspecting it, writing and running its own cleaning code, building
the document with pandoc and rendering pages to check them). When the session
goes idle, this client downloads ``formatted.docx`` and ``report.md``, prints
the session's cost, and deletes the uploaded book and the session.

The agent's playbook is the bundled ``assets/format_agent_system_prompt.md``;
``assets/reference_formatter.py`` is mounted in the sandbox as a worked example.
Both are package data loaded with importlib.resources.
"""

from __future__ import annotations

import hashlib
import json
import os
import time
from dataclasses import dataclass, field
from datetime import datetime
from importlib import resources
from pathlib import Path, PurePosixPath
from typing import Callable, Optional

import anthropic
import httpx2  # the anthropic 1.x SDK's HTTP client

BETA = "managed-agents-2026-04-01"
AGENT_NAME = "translate-doc formatter"
ENVIRONMENT_NAME = "translate-doc formatter"
DEFAULT_MODEL = "claude-opus-5-5"
DEFAULT_BUDGET_USD = 15.0

SYSTEM_PROMPT_ASSET = "format_agent_system_prompt.md"
REFERENCE_ASSET = "reference_formatter.py"
INPUT_MOUNT = "/input.docx"
REFERENCE_MOUNT = "/reference/reference_formatter.py"
KICKOFF_MESSAGE = (
    "Format the book at /mnt/session/uploads/input.docx following your "
    "instructions. Save formatted.docx and report.md to /mnt/session/outputs/."
)
OUTPUT_DOCX = "formatted.docx"
OUTPUT_REPORT = "report.md"

# Output files can appear a few seconds after the session goes idle.
OUTPUT_WAIT_SECONDS = 60
OUTPUT_POLL_SECONDS = 3
# After this many consecutive stream failures, fall back to polling.
MAX_STREAM_FAILURES = 3
POLL_SECONDS = 10
SUMMARY_WIDTH = 120

_TRANSIENT_ERRORS = (
    anthropic.APIConnectionError,  # includes APITimeoutError
    anthropic.InternalServerError,
    httpx2.HTTPError,  # a raw transport error while iterating the stream
)


class CloudFormatError(RuntimeError):
    """Format mode (cloud) could not finish; the message says why."""


class AssetMissingError(CloudFormatError):
    """A bundled asset is missing from the installed package."""


class BudgetReachedError(CloudFormatError):
    """The session paused at its spending cap before finishing."""


# ---------------------------------------------------------------------------
# Bundled assets
# ---------------------------------------------------------------------------


def _asset(name: str):
    resource = resources.files("translate_doc").joinpath("assets").joinpath(name)
    if not resource.is_file():
        raise AssetMissingError(
            f"Format mode's bundled asset translate_doc/assets/{name} was not found "
            f"in the installed package (looked for: {resource}). The install is "
            "incomplete — reinstall translate-doc."
        )
    return resource


def load_system_prompt() -> str:
    text = _asset(SYSTEM_PROMPT_ASSET).read_text(encoding="utf-8")
    if not text.strip():
        raise AssetMissingError(
            f"The bundled agent system prompt ({SYSTEM_PROMPT_ASSET}) is empty."
        )
    return text


# ---------------------------------------------------------------------------
# Agent + environment cache (%APPDATA%\translate-doc\managed_agent.json)
# ---------------------------------------------------------------------------


def cache_path() -> Path:
    appdata = os.environ.get("APPDATA")
    if not appdata:
        raise CloudFormatError(
            "%APPDATA% is not set, so the agent cache location is unknown."
        )
    return Path(appdata) / "translate-doc" / "managed_agent.json"


def _sha256(text: str) -> str:
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def _read_cache(path: Path) -> dict:
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return {}


def _write_cache(path: Path, data: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, indent=2), encoding="utf-8")


def _usable(fetch: Callable[[], object]) -> bool:
    """True if the resource exists and is not archived."""
    try:
        resource = fetch()
    except anthropic.NotFoundError:
        return False
    return getattr(resource, "archived_at", None) is None


def ensure_agent_and_environment(
    client: anthropic.Anthropic,
    model: str,
    system_prompt: str,
    say: Callable[[str], None] = print,
) -> tuple[str, str]:
    """Return (agent_id, environment_id), creating them only when needed.

    The environment is reused while it exists. The agent is reused only while
    the cached system-prompt hash and model both match; otherwise a new agent
    is created and the cache is updated.
    """
    path = cache_path()
    cache = _read_cache(path)
    prompt_hash = _sha256(system_prompt)

    environment_id = cache.get("environment_id")
    if environment_id and not _usable(
        lambda: client.beta.environments.retrieve(environment_id)
    ):
        environment_id = None
    if environment_id:
        say(f"Using environment {environment_id}")
    else:
        environment = client.beta.environments.create(
            name=ENVIRONMENT_NAME,
            # The agent needs no internet; limited networking with no hosts.
            config={"type": "cloud", "networking": {"type": "limited"}},
        )
        environment_id = environment.id
        say(f"Created environment {environment_id}")

    agent_id = cache.get("agent_id")
    reusable = (
        agent_id
        and cache.get("system_prompt_sha256") == prompt_hash
        and cache.get("model") == model
        and _usable(lambda: client.beta.agents.retrieve(agent_id))
    )
    if reusable:
        say(f"Using agent {agent_id} ({model})")
    else:
        agent = client.beta.agents.create(
            name=AGENT_NAME,
            model=model,
            system=system_prompt,
            tools=[{"type": "agent_toolset_20260401"}],
        )
        agent_id = agent.id
        say(f"Created agent {agent_id} ({model})")

    _write_cache(
        path,
        {
            "agent_id": agent_id,
            "environment_id": environment_id,
            "model": model,
            "system_prompt_sha256": prompt_hash,
        },
    )
    return agent_id, environment_id


# ---------------------------------------------------------------------------
# Event transcript + one-line terminal progress
# ---------------------------------------------------------------------------


def _trim(text: str, width: int = SUMMARY_WIDTH) -> str:
    flat = " ".join(text.split())
    return flat if len(flat) <= width else flat[: width - 1] + "…"


def _dollars(cents: str | int | None) -> str:
    try:
        return f"${int(cents) / 100:,.2f}"
    except (TypeError, ValueError):
        return "unknown"


class EventLog:
    """Writes the full event transcript to a file and a short line per event
    to the terminal."""

    def __init__(self, log_path: Path, say: Callable[[str], None] = print) -> None:
        self.path = log_path
        self.say = say
        self._fh = open(log_path, "w", encoding="utf-8")
        self.last_agent_message = ""
        self.last_usage = None

    def close(self) -> None:
        self._fh.close()

    def note(self, text: str) -> None:
        stamp = datetime.now().isoformat(timespec="seconds")
        self._fh.write(f"# {stamp} {text}\n")
        self._fh.flush()
        self.say(f"  {text}")

    def record(self, event, show: bool = True) -> None:
        try:
            payload = json.dumps(event.model_dump(mode="json"), ensure_ascii=False)
        except Exception:  # noqa: BLE001 - never lose an event over formatting
            payload = repr(event)
        self._fh.write(f"{payload}\n")
        self._fh.flush()

        if event.type == "agent.message":
            text = " ".join(
                block.text for block in event.content if getattr(block, "type", "") == "text"
            )
            if text.strip():
                self.last_agent_message = text
        elif event.type == "session.usage":
            self.last_usage = getattr(event, "usage", None)

        line = self._summary(event) if show else None
        if line:
            self.say(f"  {line}")

    @staticmethod
    def _summary(event) -> Optional[str]:
        kind = event.type
        if kind == "agent.message":
            text = " ".join(
                block.text for block in event.content if getattr(block, "type", "") == "text"
            )
            return _trim(text) if text.strip() else None
        if kind in ("agent.tool_use", "agent.mcp_tool_use", "agent.custom_tool_use"):
            return f"[tool: {event.name}]"
        if kind == "agent.thread_context_compacted":
            return "[context compacted]"
        if kind == "session.status_running":
            return "[running]"
        if kind == "session.status_rescheduled":
            return "[retrying after a transient error]"
        if kind == "session.status_idle":
            return f"[idle: {event.stop_reason.type}]"
        if kind == "session.status_terminated":
            return "[terminated]"
        if kind == "session.error":
            return _trim(f"[error: {getattr(event, 'error', '')}]")
        if kind == "session.usage":
            usage = getattr(event, "usage", None)
            cost = getattr(getattr(usage, "list_cost", None), "amount", None)
            return f"[cost so far: {_dollars(cost)}]"
        return None  # spans, tool results, thinking, user echoes: log only


# ---------------------------------------------------------------------------
# Running the session (stream, reconnect, poll backstop)
# ---------------------------------------------------------------------------


@dataclass
class _RunState:
    seen: set = field(default_factory=set)
    kickoff_sent: bool = False
    kickoff_seen: bool = False


def _process(client, session_id: str, event, state: _RunState, log: EventLog) -> Optional[str]:
    """Record one event; return the final stop reason if the run is over."""
    event_id = getattr(event, "id", None)
    if event_id:
        if event_id in state.seen:
            return None
        state.seen.add(event_id)
    if event.type == "user.message":
        state.kickoff_seen = True
    # Events from before the kickoff (session creation) go to the log only.
    log.record(event, show=state.kickoff_seen)

    if (
        event.type in ("agent.tool_use", "agent.mcp_tool_use")
        and getattr(event, "evaluated_permission", None) == "ask"
    ):
        # The agent toolset defaults to always_allow, so this should not happen.
        # Nobody is watching the run, so never approve blindly: deny it.
        client.beta.sessions.events.send(
            session_id,
            events=[{
                "type": "user.tool_confirmation",
                "tool_use_id": event.id,
                "result": "deny",
                "deny_message": "This run is unattended; approvals are not available.",
            }],
        )
        log.note(f"[denied a tool call that asked for approval: {event.name}]")

    # Idle events before the kickoff (e.g. the freshly created session) don't count.
    if not state.kickoff_seen:
        return None
    if event.type == "session.status_terminated":
        return "terminated"
    if event.type == "session.status_idle" and event.stop_reason.type != "requires_action":
        return event.stop_reason.type
    return None


def _send_kickoff(client, session_id: str, state: _RunState) -> bool:
    """Send the kickoff message once; return True if it was sent just now."""
    if state.kickoff_sent:
        return False
    client.beta.sessions.events.send(
        session_id,
        events=[{"type": "user.message", "content": [{"type": "text", "text": KICKOFF_MESSAGE}]}],
    )
    state.kickoff_sent = True
    return True


def _replay_history(client, session_id: str, state: _RunState, log: EventLog) -> Optional[str]:
    for event in client.beta.sessions.events.list(session_id):
        stop = _process(client, session_id, event, state, log)
        if stop:
            return stop
    return None


def run_session(client, session_id: str, log: EventLog) -> str:
    """Kick off the work and follow it to the end; return the stop reason.

    Opens the stream first, replays the server-side history (deduplicated by
    event id) so a reconnect never misses events, then tails the live stream.
    If the stream keeps failing, falls back to polling until the session idles.
    """
    state = _RunState()
    failures = 0
    while True:
        if failures >= MAX_STREAM_FAILURES:
            return _poll_until_done(client, session_id, state, log)
        try:
            with client.beta.sessions.events.stream(session_id) as stream:
                stop = _replay_history(client, session_id, state, log)
                if stop:
                    return stop
                # History has been replayed, so everything the open stream
                # delivers from here on comes after the kickoff.
                if _send_kickoff(client, session_id, state):
                    state.kickoff_seen = True
                failures = 0
                for event in stream:
                    if event.type in ("event_start", "event_delta"):
                        continue
                    stop = _process(client, session_id, event, state, log)
                    if stop:
                        return stop
            log.note("[stream closed; reconnecting]")
        except _TRANSIENT_ERRORS as exc:
            failures += 1
            log.note(f"[connection lost ({type(exc).__name__}); reconnecting]")
            time.sleep(min(2 ** failures, 30))


def _poll_until_done(client, session_id: str, state: _RunState, log: EventLog) -> str:
    log.note("[stream unavailable; polling the session status instead]")
    while True:
        try:
            # Here the kickoff counts as seen only once its user.message shows up
            # in the ordered history, so a pre-kickoff idle is never mistaken
            # for the end of the run.
            _send_kickoff(client, session_id, state)
            stop = _replay_history(client, session_id, state, log)
            if stop:
                return stop
            status = client.beta.sessions.retrieve(session_id).status
            if status == "terminated":
                return "terminated"
        except _TRANSIENT_ERRORS as exc:
            log.note(f"[poll failed ({type(exc).__name__}); retrying]")
        time.sleep(POLL_SECONDS)


# ---------------------------------------------------------------------------
# Outputs, cost, cleanup
# ---------------------------------------------------------------------------


def _list_outputs(client, session_id: str) -> dict:
    """Session-scoped files by base name (newest wins on duplicates)."""
    found: dict = {}
    for f in client.beta.files.list(scope_id=session_id, betas=[BETA]):
        name = PurePosixPath(f.filename).name
        prev = found.get(name)
        if prev is None or (
            getattr(f, "created_at", None) and getattr(prev, "created_at", None)
            and f.created_at >= prev.created_at
        ):
            found[name] = f
    return found


def wait_for_outputs(client, session_id: str, log: EventLog) -> dict:
    deadline = time.monotonic() + OUTPUT_WAIT_SECONDS
    while True:
        outputs = _list_outputs(client, session_id)
        if OUTPUT_DOCX in outputs and OUTPUT_REPORT in outputs:
            return outputs
        if time.monotonic() >= deadline:
            return outputs
        log.note("[waiting for output files to appear…]")
        time.sleep(OUTPUT_POLL_SECONDS)


def cost_summary(client, session_id: str, log: EventLog) -> str:
    try:
        usage = client.beta.sessions.retrieve(session_id).usage
    except anthropic.APIError:
        usage = log.last_usage
    if usage is None:
        return "Cost: not reported"
    parts = [f"Cost: {_dollars(getattr(getattr(usage, 'list_cost', None), 'amount', None))} at list price"]
    tokens_in = getattr(usage, "input_tokens", None)
    tokens_out = getattr(usage, "output_tokens", None)
    cached = getattr(usage, "cache_read_input_tokens", None)
    if tokens_in is not None and tokens_out is not None:
        parts.append(f"{tokens_in:,} input / {tokens_out:,} output tokens")
    if cached:
        parts.append(f"{cached:,} cache-read tokens")
    seconds = getattr(usage, "active_seconds", None)
    if seconds:
        parts.append(f"{int(seconds // 60)}m {int(seconds % 60)}s active")
    return " · ".join(parts)


def _delete_session(client, session_id: str, say: Callable[[str], None]) -> None:
    """Delete the session; a running session is interrupted first."""
    try:
        status = client.beta.sessions.retrieve(session_id).status
        if status in ("running", "rescheduling"):
            client.beta.sessions.events.send(session_id, events=[{"type": "user.interrupt"}])
            for _ in range(60):
                time.sleep(0.5)
                if client.beta.sessions.retrieve(session_id).status not in ("running", "rescheduling"):
                    break
        # The idle status can lag the stream briefly; retry a "still running" 400.
        for attempt in range(10):
            try:
                client.beta.sessions.delete(session_id)
                say(f"Deleted session {session_id}")
                return
            except anthropic.BadRequestError:
                if attempt == 9:
                    raise
                time.sleep(0.5)
    except anthropic.NotFoundError:
        return
    except anthropic.APIError as exc:
        say(f"Warning: could not delete session {session_id}: {exc}")


def _delete_file(client, file_id: str, label: str, say: Callable[[str], None]) -> None:
    try:
        client.files.delete(file_id)
        say(f"Deleted uploaded {label} ({file_id})")
    except anthropic.NotFoundError:
        pass
    except anthropic.APIError as exc:
        say(f"Warning: could not delete uploaded {label} {file_id}: {exc}")


# ---------------------------------------------------------------------------
# Orchestration
# ---------------------------------------------------------------------------


@dataclass
class CloudFormatResult:
    formatted_path: Path
    report_path: Optional[Path]
    log_path: Path
    cost: str
    session_id: str


def format_with_agent(
    input_path: Path,
    *,
    model: str = DEFAULT_MODEL,
    budget_usd: float = DEFAULT_BUDGET_USD,
    keep_session: bool = False,
    retry_on_permission_error: Callable[[Callable[[], None], str], None],
    client: Optional[anthropic.Anthropic] = None,
    say: Callable[[str], None] = print,
    output_dir: Optional[Path] = None,
    stem: Optional[str] = None,
) -> CloudFormatResult:
    """Format ``input_path`` with the cloud agent.

    Outputs go next to the input, named after it, unless Batch mode passes
    ``output_dir`` and ``stem``.
    """
    input_path = input_path.resolve()
    stem = stem or input_path.stem
    out_dir = output_dir or input_path.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    formatted_path = out_dir / f"{stem}_formatted.docx"
    report_path = out_dir / f"{stem}_format_report.md"
    log_path = out_dir / f"{stem}_format_log.txt"

    cents = round(budget_usd * 100)
    if cents < 1:
        raise CloudFormatError("--budget must be at least $0.01.")

    system_prompt = load_system_prompt()
    _asset(REFERENCE_ASSET)  # fail before any upload if it is missing
    client = client or anthropic.Anthropic()

    agent_id, environment_id = ensure_agent_and_environment(client, model, system_prompt, say)

    uploads: list[tuple[str, str]] = []
    session_id: Optional[str] = None
    log: Optional[EventLog] = None

    def _open_log() -> None:
        nonlocal log
        log = EventLog(log_path, say)

    retry_on_permission_error(_open_log, log_path.name)
    try:
        say(f"Uploading {input_path.name}…")
        input_file = client.files.upload(file=input_path)
        uploads.append((input_file.id, "book"))
        with resources.as_file(_asset(REFERENCE_ASSET)) as reference_file_path:
            reference_file = client.files.upload(file=reference_file_path)
        uploads.append((reference_file.id, "reference script"))

        session = client.beta.sessions.create(
            agent=agent_id,
            environment_id=environment_id,
            title=input_path.name,
            resources=[
                {"type": "file", "file_id": input_file.id, "mount_path": INPUT_MOUNT},
                {"type": "file", "file_id": reference_file.id, "mount_path": REFERENCE_MOUNT},
            ],
            budget={"type": "limit", "max_list_cost": {"amount": str(cents), "currency": "USD"}},
        )
        session_id = session.id
        log.note(f"[session {session_id} · model {model} · budget ${cents / 100:,.2f}]")
        say("Working (this can take many minutes for a full book)…")

        stop_reason = run_session(client, session_id, log)
        cost = cost_summary(client, session_id, log)
        say(cost)

        if stop_reason == "budget_reached":
            raise BudgetReachedError(
                f"Stopped at the ${cents / 100:,.2f} budget before finishing; "
                "rerun with a higher --budget."
            )
        if stop_reason != "end_turn":
            raise CloudFormatError(
                f"The session ended without finishing (stop reason: {stop_reason}).\n"
                f"Last agent message: {log.last_agent_message or '(none)'}\n"
                f"Full transcript: {log_path}"
            )

        outputs = wait_for_outputs(client, session_id, log)
        if OUTPUT_DOCX not in outputs:
            raise CloudFormatError(
                f"The agent finished but {OUTPUT_DOCX} never appeared in "
                "/mnt/session/outputs/.\n"
                f"Last agent message: {log.last_agent_message or '(none)'}\n"
                f"Full transcript: {log_path}"
            )

        def _download(file_id: str, dest: Path) -> Callable[[], None]:
            return lambda: client.files.download(file_id).write_to_file(dest)

        retry_on_permission_error(_download(outputs[OUTPUT_DOCX].id, formatted_path), formatted_path.name)
        got_report: Optional[Path] = None
        if OUTPUT_REPORT in outputs:
            retry_on_permission_error(_download(outputs[OUTPUT_REPORT].id, report_path), report_path.name)
            got_report = report_path
        else:
            say(f"Warning: the agent did not write {OUTPUT_REPORT}.")

        return CloudFormatResult(formatted_path, got_report, log_path, cost, session_id)
    finally:
        if keep_session:
            if session_id:
                say(f"Kept session {session_id} (--keep-session); the uploaded book stays on the server.")
                say("Inspect it on the Console's Sessions page: https://platform.claude.com/sessions")
        else:
            if session_id:
                _delete_session(client, session_id, say)
            for file_id, label in uploads:
                _delete_file(client, file_id, label, say)
        if log is not None:
            log.close()
