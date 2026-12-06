"""Arrow-key multiselect for the Windows console.

Up/Down move, Space ticks the highlighted item, the "Select all" row (or the A
key) ticks or clears everything, Enter confirms, Esc cancels. Long lists
scroll. Rendering uses ANSI escapes, which colorama.just_fix_windows_console()
enables in Windows Terminal and the legacy console alike.
"""

from __future__ import annotations

from typing import Callable, Optional

SELECT_ALL_LABEL = "Select all"
VISIBLE_ROWS = 15

# Windows console scan codes that follow a 0x00 / 0xE0 prefix.
_SPECIAL_KEYS = {"H": "up", "P": "down", "G": "home", "O": "end", "I": "pgup", "Q": "pgdn"}


def read_key_windows() -> str:
    """Read one key press and normalise it to a token."""
    import msvcrt  # Windows console API

    ch = msvcrt.getwch()
    if ch in ("\x00", "\xe0"):
        return _SPECIAL_KEYS.get(msvcrt.getwch(), "")
    if ch == " ":
        return "space"
    if ch == "\r":
        return "enter"
    if ch == "\x1b":
        return "esc"
    if ch == "\x03":
        raise KeyboardInterrupt
    if ch in ("a", "A"):
        return "all"
    return ""


def multiselect(
    items: list[str],
    title: str,
    *,
    preselect: bool = False,
    min_selected: int = 1,
    read_key: Optional[Callable[[], str]] = None,
    write: Optional[Callable[[str], None]] = None,
) -> Optional[list[int]]:
    """Let the user tick items; return the chosen indices in list order, or
    None if they cancelled. Row 0 is the "Select all" toggle."""
    import sys

    read_key = read_key or read_key_windows
    write = write or (lambda text: (sys.stdout.write(text), sys.stdout.flush()))
    if not items:
        return []

    chosen = [preselect] * len(items)
    cursor = 0  # 0 = "Select all" row; item i is row i + 1
    top = 0
    rows = len(items) + 1
    visible = min(VISIBLE_ROWS, rows)
    drawn = 0
    message = ""

    def render() -> None:
        nonlocal drawn, top
        if cursor < top:
            top = cursor
        elif cursor >= top + visible:
            top = cursor - visible + 1
        lines = [
            title,
            "  ↑/↓ move · Space select · A select all · Enter confirm · Esc cancel",
        ]
        for row in range(top, top + visible):
            pointer = ">" if row == cursor else " "
            if row == 0:
                mark = "x" if all(chosen) else ("-" if any(chosen) else " ")
                lines.append(f" {pointer} [{mark}] {SELECT_ALL_LABEL}")
            else:
                mark = "x" if chosen[row - 1] else " "
                lines.append(f" {pointer} [{mark}] {items[row - 1]}")
        lines.append(
            f"  {sum(chosen)} of {len(items)} selected"
            + (f"  ({top + 1}-{top + visible} of {rows})" if visible < rows else "")
        )
        lines.append(f"  {message}" if message else "")
        out = []
        if drawn:
            out.append(f"\x1b[{drawn}A")  # back to the top of the last frame
        for line in lines:
            out.append("\x1b[2K" + line + "\n")
        write("".join(out))
        drawn = len(lines)

    render()
    while True:
        key = read_key()
        message = ""
        if key == "up":
            cursor = (cursor - 1) % rows
        elif key == "down":
            cursor = (cursor + 1) % rows
        elif key == "home":
            cursor = 0
        elif key == "end":
            cursor = rows - 1
        elif key == "pgup":
            cursor = max(0, cursor - visible)
        elif key == "pgdn":
            cursor = min(rows - 1, cursor + visible)
        elif key == "all" or (key == "space" and cursor == 0):
            value = not all(chosen)
            chosen = [value] * len(items)
        elif key == "space":
            chosen[cursor - 1] = not chosen[cursor - 1]
        elif key == "enter":
            if sum(chosen) >= min_selected:
                render()
                return [i for i, on in enumerate(chosen) if on]
            message = f"Select at least {min_selected}."
        elif key == "esc":
            return None
        render()
