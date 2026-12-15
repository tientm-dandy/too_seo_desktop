"""Stable seven-column Redirect output ordering for Chrome HTTP Helper."""
from __future__ import annotations


def sort_output_rows(ws) -> None:
    rows = [tuple(ws.cell(r, c).value for c in range(1, 8))
            for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value is not None]
    rows.sort(key=lambda values: int(values[0]))
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)
    from .engine import write_row
    for values in rows:
        write_row(ws, list(values))
    ws.auto_filter.ref = f"A1:G{ws.max_row}"
