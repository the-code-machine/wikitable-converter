"""
Wikitext table ⇄ CSV/XLSX conversion.

Strategy:
- For wikitext → tables: use mwparserfromhell to find {| ... |} blocks, then
  walk rows/cells. We strip styles and inline templates from cell text.
- For tables → wikitext: emit a `class="wikitable"` table with `! header` rows
  and `| cell` rows. Sortable class added by default.
"""

from __future__ import annotations
import csv
import io
import re
from typing import List, Tuple

import mwparserfromhell as mwp
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


# ─── WIKITEXT  →  TABLES ─────────────────────────────────────────────

# Strip {{template}}, [[File:...]], <ref>...</ref>, HTML comments, style attrs
_TPL_RE       = re.compile(r"\{\{[^{}]*\}\}", flags=re.S)
_FILE_RE      = re.compile(r"\[\[(File|Image):.*?\]\]", flags=re.I | re.S)
_REF_RE       = re.compile(r"<ref[^>]*?(/>|>.*?</ref>)", flags=re.I | re.S)
_COMMENT_RE   = re.compile(r"<!--.*?-->", flags=re.S)
_HTML_TAG_RE  = re.compile(r"<[^>]+>")


def _clean_cell(text: str) -> str:
    """Reduce wikitext-ish cell content to a plain string for CSV/XLSX."""
    if text is None:
        return ""

    # Strip nested templates iteratively (handles double-wrap like {{a|{{b}}}})
    prev = None
    while prev != text:
        prev = text
        text = _TPL_RE.sub("", text)

    text = _FILE_RE.sub("", text)
    text = _REF_RE.sub("", text)
    text = _COMMENT_RE.sub("", text)

    # Convert wiki links: [[Target|Display]] → Display ; [[Target]] → Target
    text = re.sub(r"\[\[([^\[\]\|]+)\|([^\[\]]+)\]\]", r"\2", text)
    text = re.sub(r"\[\[([^\[\]]+)\]\]", r"\1", text)

    # External link: [http://x label] → label ; [http://x] → http://x
    text = re.sub(r"\[(https?://\S+)\s+([^\]]+)\]", r"\2", text)
    text = re.sub(r"\[(https?://\S+)\]", r"\1", text)

    # Bold/italic markers
    text = text.replace("'''", "").replace("''", "")

    # Strip HTML tags (e.g. <br />, <small>)
    text = _HTML_TAG_RE.sub(" ", text)

    # Collapse whitespace
    text = re.sub(r"\s+", " ", text).strip()
    return text


def _split_cells_on_pipe(line: str) -> List[str]:
    """
    A wikitable row can pack multiple cells on one line separated by `||`.
    But pipes inside [[link|name]] must NOT split. Same for {{tpl|x}}.
    """
    out, buf, depth_link, depth_tpl = [], [], 0, 0
    i = 0
    while i < len(line):
        ch = line[i]
        nxt = line[i + 1] if i + 1 < len(line) else ""

        if ch == "[" and nxt == "[":
            depth_link += 1
            buf.append("[["); i += 2; continue
        if ch == "]" and nxt == "]":
            depth_link = max(0, depth_link - 1)
            buf.append("]]"); i += 2; continue
        if ch == "{" and nxt == "{":
            depth_tpl += 1
            buf.append("{{"); i += 2; continue
        if ch == "}" and nxt == "}":
            depth_tpl = max(0, depth_tpl - 1)
            buf.append("}}"); i += 2; continue

        if ch == "|" and nxt == "|" and depth_link == 0 and depth_tpl == 0:
            out.append("".join(buf))
            buf = []
            i += 2
            continue

        buf.append(ch)
        i += 1

    out.append("".join(buf))
    return out


def _strip_cell_attrs(cell: str) -> str:
    """
    A cell like ` style="color:red" | foo bar ` keeps `foo bar`.
    Heuristic: if a single ` | ` exists, take the part after it.
    But we must NOT strip in `[[link|name]]` — _split_cells_on_pipe already
    accounted for that, so any `|` left here is the attribute separator.
    """
    # Split only on the FIRST top-level pipe
    depth_link = depth_tpl = 0
    for i, ch in enumerate(cell):
        nxt = cell[i + 1] if i + 1 < len(cell) else ""
        if ch == "[" and nxt == "[": depth_link += 1
        elif ch == "]" and nxt == "]": depth_link = max(0, depth_link - 1)
        elif ch == "{" and nxt == "{": depth_tpl += 1
        elif ch == "}" and nxt == "}": depth_tpl = max(0, depth_tpl - 1)
        elif ch == "|" and depth_link == 0 and depth_tpl == 0:
            return cell[i + 1:]
    return cell


def parse_wikitext_tables(wikitext: str) -> List[List[List[str]]]:
    """
    Extract every wikitable as a list of rows. Each row is a list of cell strings.
    First row is treated as headers if it uses `!` markers; otherwise no header
    promotion happens (we just return raw rows).
    Returns a list of tables. Empty list if none found.
    """
    code = mwp.parse(wikitext)
    tables = []

    # mwparserfromhell doesn't expose a Table node directly in all versions,
    # so we do a string-level pass on each top-level segment that starts with {|
    raw = str(code)
    table_blocks = re.findall(r"\{\|.*?\|\}", raw, flags=re.S)
    if not table_blocks:
        return []

    for block in table_blocks:
        rows: List[List[str]] = []
        current_row: List[str] = []
        in_caption = False

        # Strip leading {| ...attrs and trailing |}
        inner = block.strip()
        inner = re.sub(r"^\{\|[^\n]*\n?", "", inner)
        inner = re.sub(r"\n?\|\}\s*$", "", inner)

        # Walk lines
        lines = inner.split("\n")
        for line in lines:
            stripped = line.strip()
            if not stripped:
                continue

            if stripped.startswith("|+"):  # caption — skip
                in_caption = True
                continue

            if stripped.startswith("|-"):  # row separator
                if current_row:
                    rows.append(current_row)
                    current_row = []
                continue

            if stripped.startswith("!"):
                # Header line — strip leading !, then split on `!!` or `||`
                content = stripped[1:]
                cells = re.split(r"!!|\|\|", content)
                for c in cells:
                    current_row.append(_clean_cell(_strip_cell_attrs(c.strip())))
                continue

            if stripped.startswith("|"):
                content = stripped[1:]
                cells = _split_cells_on_pipe(content)
                for c in cells:
                    current_row.append(_clean_cell(_strip_cell_attrs(c.strip())))
                continue

            # Continuation of previous cell (rare) — append to last cell
            if current_row:
                current_row[-1] = (current_row[-1] + " " + _clean_cell(stripped)).strip()

        if current_row:
            rows.append(current_row)

        # Drop empty rows
        rows = [r for r in rows if any(c.strip() for c in r)]
        if rows:
            tables.append(rows)

    return tables


# ─── TABLES  →  WIKITEXT ─────────────────────────────────────────────

def rows_to_wikitext(
    rows: List[List[str]],
    sortable: bool = True,
    caption: str | None = None,
) -> str:
    """Render a 2-D list of strings as a `class="wikitable"` block."""
    if not rows:
        return ""

    classes = ["wikitable"]
    if sortable:
        classes.append("sortable")
    cls_attr = " ".join(classes)

    out = [f'{{| class="{cls_attr}"']
    if caption:
        out.append(f"|+ {caption}")

    # First row → headers
    out.append("|-")
    out.append("! " + " !! ".join(_escape_pipe(c) for c in rows[0]))

    for row in rows[1:]:
        out.append("|-")
        out.append("| " + " || ".join(_escape_pipe(c) for c in row))

    out.append("|}")
    return "\n".join(out)


def _escape_pipe(s: str) -> str:
    """Bare `|` inside a cell breaks wikitable. Replace with HTML entity."""
    return (s or "").replace("|", "&#124;")


# ─── CSV ─────────────────────────────────────────────────────────────

def csv_to_rows(csv_text: str) -> List[List[str]]:
    reader = csv.reader(io.StringIO(csv_text))
    return [row for row in reader if any(c.strip() for c in row)]


def rows_to_csv(rows: List[List[str]]) -> str:
    out = io.StringIO()
    writer = csv.writer(out, quoting=csv.QUOTE_MINIMAL, lineterminator="\n")
    writer.writerows(rows)
    return out.getvalue()


# ─── XLSX ────────────────────────────────────────────────────────────

def xlsx_to_rows(xlsx_bytes: bytes, sheet: str | int = 0) -> List[List[str]]:
    wb = load_workbook(io.BytesIO(xlsx_bytes), data_only=True, read_only=True)
    ws = wb.worksheets[sheet] if isinstance(sheet, int) else wb[sheet]
    rows = []
    for r in ws.iter_rows(values_only=True):
        rows.append(["" if v is None else str(v) for v in r])
    # Trim trailing all-empty rows
    while rows and all(c == "" for c in rows[-1]):
        rows.pop()
    return rows


def rows_to_xlsx(tables: List[List[List[str]]]) -> bytes:
    wb = Workbook()
    wb.remove(wb.active)

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="3366CC")
    border = Border(
        left=Side(style="thin", color="C8CCD1"),
        right=Side(style="thin", color="C8CCD1"),
        top=Side(style="thin", color="C8CCD1"),
        bottom=Side(style="thin", color="C8CCD1"),
    )

    for idx, rows in enumerate(tables, 1):
        ws = wb.create_sheet(title=f"Table {idx}")

        # Determine max width per column for auto-fit
        widths: List[int] = [0] * (max((len(r) for r in rows), default=0))

        for r_i, row in enumerate(rows, 1):
            for c_i, val in enumerate(row, 1):
                cell = ws.cell(row=r_i, column=c_i, value=val)
                cell.border = border
                cell.alignment = Alignment(vertical="center", wrap_text=True)
                if r_i == 1:
                    cell.font = header_font
                    cell.fill = header_fill
                widths[c_i - 1] = max(widths[c_i - 1], min(60, len(str(val)) + 2))

        for c_i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(c_i)].width = max(10, w)

        ws.freeze_panes = "A2"

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()