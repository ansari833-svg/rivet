"""Translate one .docx end to end, with no prompts.

Shared by interactive Translate mode (which asks for the page range and a
confirmation first) and Batch mode (all pages, unattended). Produces the
English .docx, the bilingual .docx and PDF, and the difficulty CSV, using the
chunk-level checkpoint so an interrupted run resumes where it stopped.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Callable, Optional

from . import builder, logger, pdf_export
from .parser import parse
from .translator import API_WAIT_SECONDS, Checkpoint, Translator

RetryFn = Callable[[Callable[[], None], str], None]


@dataclass
class TranslateResult:
    outputs: dict[str, Path]
    blocks_translated: int
    flagged: int
    missing: int
    pdf_ok: bool


def translate_document(
    input_path: Path,
    *,
    client,
    retry_on_permission_error: RetryFn,
    start_page: int = 1,
    end_page: Optional[int] = None,
    range_suffix: str = "",
    output_dir: Optional[Path] = None,
    stem: Optional[str] = None,
    restart: bool = False,
    api_wait: float = API_WAIT_SECONDS,
    say: Callable[[str], None] = print,
) -> TranslateResult:
    """Translate pages ``start_page``..``end_page`` (default: all) of ``input_path``.

    Raises translator.TranslationError if the API fails twice in a row; the
    checkpoint keeps every finished chunk, so a rerun resumes.
    """
    input_path = input_path.resolve()
    checkpoint_path = Checkpoint.checkpoint_path_for(input_path)
    if restart and checkpoint_path.exists():
        checkpoint_path.unlink()
        say("Ignoring previous checkpoint (--restart).")

    parsed = parse(input_path)
    end_page = end_page or parsed.page_count
    selected_ids = set(parsed.block_ids_for_pages(start_page, end_page))
    outputs = builder.output_paths(input_path, range_suffix, output_dir=output_dir, stem=stem)
    for path in outputs.values():
        path.parent.mkdir(parents=True, exist_ok=True)

    checkpoint = None if restart else Checkpoint.load(input_path)
    if checkpoint is not None:
        summary = checkpoint.remaining_summary()
        if summary:
            say(f"Resuming previous translation ({summary})...")
    else:
        checkpoint = Checkpoint.start(input_path)

    translator = Translator(client=client, api_wait=api_wait, say=say)

    def _progress(current: int, total: int) -> None:
        say(f"Translating... chunk {current} of {total}")

    result = translator.translate(
        sorted(selected_ids), parsed.blocks, checkpoint, progress=_progress
    )
    for bid in result.missing_ids:
        say(f"Warning: block {bid} missing from response — keeping original.")

    translations = checkpoint.all_translations()

    say("Building translated document...")
    retry_on_permission_error(
        lambda: builder.build_translated_docx(
            parsed, translations, selected_ids, outputs["translated"]
        ),
        outputs["translated"].name,
    )

    say("Building bilingual parallel-text document...")
    retry_on_permission_error(
        lambda: builder.build_bilingual_docx(
            parsed,
            translations,
            selected_ids,
            outputs["bilingual_docx"],
            title=f"{stem}.docx" if stem else input_path.name,
            translation_date=date.today().isoformat(),
        ),
        outputs["bilingual_docx"].name,
    )

    say("Writing translation log...")
    flagged = 0

    def _write_log() -> None:
        nonlocal flagged
        flagged = logger.write_log(parsed, translations, selected_ids, outputs["log"])

    retry_on_permission_error(_write_log, outputs["log"].name)

    say("Exporting PDF...")
    pdf_ok = pdf_export.export_pdf(outputs["bilingual_docx"], outputs["bilingual_pdf"])

    # The checkpoint is no longer needed once every output is written.
    checkpoint.delete()

    return TranslateResult(
        outputs=outputs,
        blocks_translated=len(selected_ids),
        flagged=flagged,
        missing=len(result.missing_ids),
        pdf_ok=pdf_ok,
    )
