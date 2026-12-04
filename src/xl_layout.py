"""Layout pass shared by the English and Vietnamese workbooks.

Wraps text that would be cut off, sets row heights from measured text width (Liberation Sans has
Arial's metrics), keeps short labels overflowing into empty cells, and sets A4 landscape printing.
"""
import os
from math import ceil

from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter as L
from PIL import ImageFont

FONTS = {   # Arial or a metric-compatible font; a rough estimate is used if none is found
    (False, False): ["/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf", "C:/Windows/Fonts/arial.ttf", "/Library/Fonts/Arial.ttf"],
    (True, False): ["/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf", "C:/Windows/Fonts/arialbd.ttf", "/Library/Fonts/Arial Bold.ttf"],
    (False, True): ["/usr/share/fonts/truetype/liberation/LiberationSans-Italic.ttf", "C:/Windows/Fonts/ariali.ttf", "/Library/Fonts/Arial Italic.ttf"],
    (True, True): ["/usr/share/fonts/truetype/liberation/LiberationSans-BoldItalic.ttf", "C:/Windows/Fonts/arialbi.ttf", "/Library/Fonts/Arial Bold Italic.ttf"],
}
_cache = {}
PT = 96 / 72          # pixels per point
MDW = 7               # max digit width of the workbook's default font, in pixels
MAX_SPAN_PX = 900      # widest merged text block, about 8 inches on screen
SAFETY = 1.15         # Excel on Windows draws Arial wider than the metric font; leave room


class _Rough:
    """Fallback when no Arial-compatible font file exists: average Arial glyph width."""
    def __init__(self, px, bold):
        self.w = px * (0.53 if bold else 0.5)

    def getlength(self, text):
        return len(text) * self.w


def _font(size, bold, italic):
    key = (size, bold, italic)
    if key not in _cache:
        px = round(size * PT)
        for path in FONTS[(bold, italic)]:
            if os.path.exists(path):
                _cache[key] = ImageFont.truetype(path, px)
                break
        else:
            _cache[key] = _Rough(px, bold)
    return _cache[key]


def _wide(ch):
    return ord(ch) >= 0x2E80          # CJK, kana, full-width forms: about one em wide


def _length(fnt, text, size):
    """Width in pixels; the metric font has no CJK glyphs, so count those as full-width."""
    narrow = "".join(ch for ch in text if not _wide(ch))
    wide = len(text) - len(narrow)
    return fnt.getlength(narrow) + wide * size * PT


def text_px(text, f):
    size = f.sz or 10
    fnt = _font(size, bool(f.b), bool(f.i))
    return max(_length(fnt, line, size) for line in str(text).split("\n")) * SAFETY


def col_px(ws, col):
    w = ws.column_dimensions[L(col)].width or 8.43
    return w * MDW + 5 - 6          # minus cell padding


def lines_needed(text, f, avail):
    fnt = _font(f.sz or 10, bool(f.b), bool(f.i))
    n = 0
    for para in str(text).split("\n"):
        line, count = "", 1
        words = []
        for w in para.split(" "):
            words += list(w) if sum(_wide(ch) for ch in w) > 3 else [w]
        for word in words:
            trial = (line + ("" if _wide(word[:1] or "a") else " ") + word).strip()
            if _length(fnt, trial, f.sz or 10) * SAFETY <= avail or not line:
                line = trial
            else:
                count += 1
                line = word
        n += count
    return n


def line_height(f):
    return (f.sz or 10) * 1.32


def is_header(c):
    if c.fill is None or c.fill.fgColor is None:
        return False
    rgb = str(c.fill.fgColor.rgb)
    return rgb.endswith("DDE5F0") or rgb.endswith("1F3A5F")


def _frozen_col(ws):
    fp = ws.freeze_panes
    if not fp:
        return 1
    letters = "".join(ch for ch in fp if ch.isalpha())
    return ws[letters + "1"].column if letters else 1


def polish(wb, footer="Page &P of &N"):
    for ws in wb.worksheets:
        maxc = ws.max_column
        fcol = _frozen_col(ws)                     # first scrolling column; never merge across it
        merged_cells = {c.coordinate for m in ws.merged_cells.ranges for row in ws[str(m)] for c in row} - {str(m).split(":")[0] for m in ws.merged_cells.ranges}
        span_px = {}
        for m in ws.merged_cells.ranges:
            span_px[f"{L(m.min_col)}{m.min_row}"] = sum(col_px(ws, k) for k in range(m.min_col, m.max_col + 1))
        heights = {}
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not isinstance(v, str) or v.startswith("=") or c.coordinate in merged_cells:
                    continue
                r, col = c.row, c.column
                need = text_px(v, c.font)
                own = span_px.get(c.coordinate, col_px(ws, col))
                if is_header(c):
                    c.alignment = Alignment(horizontal=c.alignment.horizontal, vertical="center", wrap_text=True)
                    heights[r] = max(heights.get(r, 0), lines_needed(v, c.font, own) * line_height(c.font) + 8, 30)
                    continue
                rest_empty = all(ws.cell(row=r, column=k).value in (None, "") for k in range(col + 1, maxc + 1))
                if r == 1 and c.coordinate not in span_px and rest_empty and (maxc > col or need <= own):
                    # sheet title: keep on one line across empty cells
                    c.alignment = Alignment(horizontal=c.alignment.horizontal, vertical="center", wrap_text=False)
                    if (c.font.sz or 10) > 11:
                        heights[r] = max(heights.get(r, 0), line_height(c.font) + 6)
                    continue
                if r == 2 and c.coordinate not in span_px and rest_empty and need <= MAX_SPAN_PX and \
                        not (col < fcol <= maxc) and (maxc > col or need <= own):
                    # one-line subtitle/note: let it run across empty cells unless blocked by freeze pane or last column
                    c.alignment = Alignment(horizontal=c.alignment.horizontal, vertical="center", wrap_text=False)
                    if (c.font.sz or 10) > 11:
                        heights[r] = max(heights.get(r, 0), line_height(c.font) + 6)
                    continue
                if need <= own:
                    if (c.font.sz or 10) > 11:
                        heights[r] = max(heights.get(r, 0), line_height(c.font) + 6)
                    continue
                # long text: if the rest of the row is empty, merge across it and wrap; otherwise wrap in its own cell
                if c.coordinate not in span_px:
                    limit = fcol - 1 if col < fcol <= maxc else maxc
                    last, span = col, own
                    target = min(need, MAX_SPAN_PX)          # a readable line length, not the whole sheet
                    while span < target and last + 1 <= limit and ws.cell(row=r, column=last + 1).value in (None, "") and \
                            f"{L(last + 1)}{r}" not in merged_cells:
                        last += 1
                        span += col_px(ws, last)
                    if rest_empty and last > col:
                        ws.merge_cells(start_row=r, start_column=col, end_row=r, end_column=last)
                        own = sum(col_px(ws, k) for k in range(col, last + 1))
                        span_px[c.coordinate] = own
                        merged_cells |= {f"{L(k)}{r}" for k in range(col + 1, last + 1)}
                c.alignment = Alignment(horizontal=c.alignment.horizontal, vertical="top", wrap_text=True, indent=c.alignment.indent)
                n = lines_needed(v, c.font, own)
                if n > 1 or (c.font.sz or 10) > 11:
                    heights[r] = max(heights.get(r, 0), n * line_height(c.font) + (6 if (c.font.sz or 10) > 11 else 4))
        for r, h in heights.items():
            if h > 15.5:
                ws.row_dimensions[r].height = round(h, 1)
                if not any(is_header(x) for x in ws[r]):
                    for x in ws[r]:
                        if x.coordinate not in merged_cells and x.value is not None and not (x.alignment.wrap_text and x.alignment.vertical == "top"):
                            x.alignment = Alignment(horizontal=x.alignment.horizontal, vertical="top", wrap_text=x.alignment.wrap_text, indent=x.alignment.indent)
        total_px = sum(col_px(ws, k) for k in range(1, maxc + 1))
        # printing: A4 landscape, at most a few pages wide, header rows repeated
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        usable_px = 10.9 * 96          # A4 landscape minus 0.4" margins
        ws.page_setup.fitToWidth = max(1, ceil(total_px / (usable_px / 0.62)))
        ws.page_setup.fitToHeight = 0
        ws.page_margins.left = ws.page_margins.right = 0.4
        ws.page_margins.top = ws.page_margins.bottom = 0.5
        ws.oddFooter.center.text = footer
        ws.oddFooter.center.size = 8
        if ws.freeze_panes:
            frow = int("".join(ch for ch in ws.freeze_panes if ch.isdigit()))
            fcol = "".join(ch for ch in ws.freeze_panes if ch.isalpha())
            if 1 < frow <= 6:
                ws.print_title_rows = f"{frow - 1}:{frow - 1}"
            if fcol and fcol != "A" and ws.page_setup.fitToWidth > 1:
                ws.print_title_cols = f"A:{L(ws[fcol + '1'].column - 1)}"
