"""CLI entry point for pdf-screenshots.

A simple prompt-based terminal UI (no frameworks) that converts each page of a
PDF into a JPEG image. Windows-only.
"""

import argparse
import sys
from pathlib import Path

import colorama

from pdf_screenshots import __version__
from pdf_screenshots.render import get_page_count, render_pdf_to_jpegs

DEFAULT_WIDTH = 900
DEFAULT_HEIGHT = 1300
DEFAULT_QUALITY = 85


def _box(lines):
    """Render a list of text lines inside a single ASCII/box-drawing frame."""
    inner_width = max(len(line) for line in lines)
    top = "┌" + "─" * (inner_width + 2) + "┐"
    bottom = "└" + "─" * (inner_width + 2) + "┘"
    body = ["│ " + line.ljust(inner_width) + " │" for line in lines]
    return "\n".join([top, *body, bottom])


def _print_header():
    print(
        _box(
            [
                "pdf-screenshots",
                "Convert PDF pages to JPEG images",
            ]
        )
    )
    print()


def _select_pdf():
    """Open the native Windows file picker and return the chosen Path, or None."""
    import tkinter as tk
    from tkinter import filedialog

    root = tk.Tk()
    root.withdraw()
    # Required on Windows, otherwise the dialog often opens behind the terminal
    # and the program appears to hang.
    root.attributes("-topmost", True)
    file_path = filedialog.askopenfilename(
        title="Select a PDF file",
        filetypes=[("PDF files", "*.pdf")],
    )
    root.destroy()

    if not file_path:
        return None
    return Path(file_path)


def _prompt_output_dir(pdf_path: Path) -> Path:
    """Prompt for an output folder; Enter accepts the auto-resolved default."""
    default = pdf_path.parent / pdf_path.stem
    raw = input("Output folder (press Enter for auto): ").strip()
    if not raw:
        return default
    return Path(raw)


def _prompt_int(prompt: str, default: int, minimum=None, maximum=None) -> int:
    """Prompt for an integer, re-prompting on invalid input."""
    while True:
        raw = input(prompt).strip()
        if not raw:
            return default
        try:
            value = int(raw)
        except ValueError:
            print("  Please enter a whole number.")
            continue
        if minimum is not None and value < minimum:
            print(f"  Please enter a number >= {minimum}.")
            continue
        if maximum is not None and value > maximum:
            print(f"  Please enter a number <= {maximum}.")
            continue
        return value


def _confirm_overwrite(output_dir: Path) -> bool:
    """If prior page_*.jpg files exist, ask before overwriting. Returns proceed."""
    existing = list(output_dir.glob("page_*.jpg"))
    if not existing:
        return True
    while True:
        raw = input(
            f"Output folder already contains {len(existing)} images — "
            f"overwrite? (y/n) "
        ).strip().lower()
        if raw in ("y", "yes"):
            return True
        if raw in ("n", "no"):
            return False
        print("  Please answer y or n.")


def _parse_args(argv=None):
    parser = argparse.ArgumentParser(
        prog="pdf-screenshots",
        description=(
            "Convert each page of a PDF into a consistently sized JPEG image. "
            "Run with no arguments for the interactive prompt-based UI: a native "
            "file picker opens, then you're asked for the output folder, width, "
            "height, and JPEG quality before converting. Pass a PDF path to run "
            "without any prompts (for scripts such as translate-doc's Batch mode)."
        ),
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"%(prog)s {__version__}",
    )
    parser.add_argument(
        "pdf",
        nargs="?",
        type=Path,
        help="PDF to convert. Giving it runs without prompts.",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        help="Output folder (default: a folder named after the PDF, next to it).",
    )
    parser.add_argument("--width", type=int, default=DEFAULT_WIDTH, help=f"Width in pixels (default {DEFAULT_WIDTH}).")
    parser.add_argument("--height", type=int, default=DEFAULT_HEIGHT, help=f"Height in pixels (default {DEFAULT_HEIGHT}).")
    parser.add_argument("--quality", type=int, default=DEFAULT_QUALITY, help=f"JPEG quality 1-95 (default {DEFAULT_QUALITY}).")
    parser.add_argument(
        "-y",
        "--yes",
        action="store_true",
        help="Overwrite existing page images without asking.",
    )
    parser.add_argument(
        "--page-count",
        action="store_true",
        help="Print the PDF's page count and exit.",
    )
    return parser.parse_args(argv)


def _run_unattended(args) -> int:
    """Non-interactive conversion: no picker, no prompts. Returns an exit code."""
    pdf_path = args.pdf
    if not pdf_path.exists():
        print(f"File does not exist: {pdf_path}", file=sys.stderr)
        return 1
    if pdf_path.suffix.lower() != ".pdf":
        print(f"Not a PDF file: {pdf_path}", file=sys.stderr)
        return 1
    try:
        n_pages = get_page_count(pdf_path)
    except Exception as exc:  # noqa: BLE001 - surface a friendly message
        print(f"Could not read the PDF: {exc}", file=sys.stderr)
        return 1
    if args.page_count:
        print(n_pages)
        return 0
    if args.width < 1 or args.height < 1 or not 1 <= args.quality <= 95:
        print("Width and height must be >= 1 and quality 1-95.", file=sys.stderr)
        return 2

    output_dir = args.output or (pdf_path.parent / pdf_path.stem)
    output_dir.mkdir(parents=True, exist_ok=True)
    existing = list(output_dir.glob("page_*.jpg"))
    if existing and not args.yes:
        print(
            f"{output_dir} already contains {len(existing)} page images; "
            "pass --yes to overwrite them.",
            file=sys.stderr,
        )
        return 2

    print(f"Converting {n_pages} pages of {pdf_path.name} → {output_dir}")

    def _progress(page_number, total, filename):
        print(f"  ✓ Saved page {page_number}/{total} → {filename}", flush=True)

    render_pdf_to_jpegs(
        pdf_path=pdf_path,
        output_dir=output_dir,
        width=args.width,
        height=args.height,
        quality=args.quality,
        progress_callback=_progress,
    )
    print(f"✓ Done — {n_pages} images saved to {output_dir}")
    return 0


def main():
    # Parse args first so `--help`/`--version` respond without opening the
    # picker. With no arguments this simply proceeds to the interactive UI.
    args = _parse_args()

    # Windows terminals default to a legacy code page that mangles box-drawing
    # characters and the check mark. Do this before printing anything.
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    # Enable ANSI/VT processing in both Windows Terminal and legacy cmd.exe.
    colorama.just_fix_windows_console()

    if args.pdf is not None:
        sys.exit(_run_unattended(args))

    _print_header()

    pdf_path = _select_pdf()
    if pdf_path is None:
        print("No file selected — exiting.")
        return

    print(f"Selected: {pdf_path}")
    print()

    # Validate the selected file before going further.
    if not pdf_path.exists():
        print(f"File does not exist: {pdf_path}")
        return
    if pdf_path.suffix.lower() != ".pdf":
        print(f"Not a PDF file: {pdf_path}")
        return

    output_dir = _prompt_output_dir(pdf_path)
    width = _prompt_int(
        f"Width in pixels (press Enter for {DEFAULT_WIDTH}): ",
        DEFAULT_WIDTH,
        minimum=1,
    )
    height = _prompt_int(
        f"Height in pixels (press Enter for {DEFAULT_HEIGHT}): ",
        DEFAULT_HEIGHT,
        minimum=1,
    )
    quality = _prompt_int(
        f"JPEG quality 1-95 (press Enter for {DEFAULT_QUALITY}): ",
        DEFAULT_QUALITY,
        minimum=1,
        maximum=95,
    )

    try:
        n_pages = get_page_count(pdf_path)
    except Exception as exc:  # noqa: BLE001 - surface a friendly message
        print(f"Could not read the PDF: {exc}")
        return

    print()
    print(
        _box(
            [
                "Ready",
                "",
                f"PDF:     {pdf_path.name}",
                f"Pages:   {n_pages}",
                f"Output:  {output_dir}",
                f"Size:    {width} × {height} px",
                f"Quality: {quality}",
            ]
        )
    )
    print()

    answer = input("Convert? (press Enter to confirm, Q to quit): ").strip().lower()
    if answer in ("q", "quit"):
        print("Cancelled.")
        return

    output_dir.mkdir(parents=True, exist_ok=True)
    if not _confirm_overwrite(output_dir):
        print("Cancelled.")
        return

    print()
    print(f"Converting {n_pages} pages...")

    def _progress(page_number, total, filename):
        print(f"  ✓ Saved page {page_number}/{total} → {filename}")

    render_pdf_to_jpegs(
        pdf_path=pdf_path,
        output_dir=output_dir,
        width=width,
        height=height,
        quality=quality,
        progress_callback=_progress,
    )

    print()
    print(f"✓ Done — {n_pages} images saved to {output_dir}")


if __name__ == "__main__":
    main()
