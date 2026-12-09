"""Shared openpyxl styling for the financial model workbook: the standard
sell-side color-coding convention (blue = hardcoded input, black = formula,
green = link to another sheet in the same workbook, red = external link),
applied consistently across every tab.

This convention was checked against the user's own existing model
(github.com/Nnd1106/anup-engineering-model): that model consistently uses
blue for hardcoded inputs and leaves formulas in the default (black) theme
color, including cross-sheet formulas -- it does NOT actually use a
separate green/red distinction for cross-sheet vs. external links. The
green/red split here is implemented because this round's brief explicitly
asked for it; it is a deliberate addition on top of the author's own
observed convention, not a replication of it. Noted plainly so it can be
overridden if the author would rather match their existing model exactly
(blue inputs / black everything else).
"""
from __future__ import annotations

from openpyxl.comments import Comment
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# Color-coding convention
INPUT_COLOR = "0000FF"      # blue -- hardcoded input, edit freely
FORMULA_COLOR = "000000"    # black -- computed, same-sheet formula
LINK_COLOR = "008000"       # green -- formula referencing another sheet in this workbook
EXTERNAL_COLOR = "FF0000"   # red -- external/cross-workbook link (not expected to be used here)
CHECK_COLOR = "C00000"      # dark red -- balance-check / validation rows (matches Anup model's own convention)
PLACEHOLDER_NOTE_COLOR = "9C5700"  # amber text for "generic placeholder, verify" notes

# Fills -- TITLE_FILL and STATEMENT_HEADER_FILL match the author's own
# branding exactly, read directly (openpyxl, not a guess) off the Cover
# Page of their own Anup Engineering model: #8E1C2F maroon title band,
# #F3DCE0 pale-pink section header. PREPARED_BY_COLOR matches that same
# model's muted-gray disclaimer text.
TITLE_FILL = PatternFill(start_color="8E1C2F", end_color="8E1C2F", fill_type="solid")
SECTION_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
STATEMENT_HEADER_FILL = PatternFill(start_color="F3DCE0", end_color="F3DCE0", fill_type="solid")  # Anup's pink header fill
PREPARED_BY_COLOR = "808080"
AUTHOR_HIGHLIGHT_FILL = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")  # author byline highlight, every tab
AUTHOR_HIGHLIGHT_TEXT_COLOR = "006100"
HISTORICAL_FILL = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
PROJECTED_FILL = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
PLACEHOLDER_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")  # pale amber
FLAG_COLOR = "ED7D31"  # orange -- marks a historical figure with a large YoY swing, verify against source
FLAG_BORDER = Border(bottom=Side(style="thick", color=FLAG_COLOR), top=Side(style="thick", color=FLAG_COLOR),
                      left=Side(style="thick", color=FLAG_COLOR), right=Side(style="thick", color=FLAG_COLOR))

ACCOUNTING_FMT = '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)'
PERCENT_FMT = '0.0%'
MULTIPLE_FMT = '0.00"x"'
PRICE_FMT = '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)'

THIN_BORDER = Border(bottom=Side(style="thin", color="BFBFBF"))


def input_font(bold: bool = False) -> Font:
    return Font(color=INPUT_COLOR, bold=bold)


def formula_font(bold: bool = False) -> Font:
    return Font(color=FORMULA_COLOR, bold=bold)


def link_font(bold: bool = False) -> Font:
    return Font(color=LINK_COLOR, bold=bold)


def external_font(bold: bool = False) -> Font:
    return Font(color=EXTERNAL_COLOR, bold=bold)


def check_font(bold: bool = True) -> Font:
    return Font(color=CHECK_COLOR, bold=bold)


HYPERLINK_COLOR = "0563C1"  # Excel's own default hyperlink blue


def hyperlink_font(bold: bool = False) -> Font:
    return Font(color=HYPERLINK_COLOR, underline="single", bold=bold)


def placeholder_note_font(italic: bool = True) -> Font:
    return Font(color=PLACEHOLDER_NOTE_COLOR, italic=italic, size=9)


def style_title(ws, text: str, row: int, span: int, author: str = "Niranjan Desai"):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = Font(bold=True, size=14, color="FFFFFF")
    cell.fill = TITLE_FILL
    cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 22
    # One shared helper, called at the top of every tab -- this byline lands
    # on every sheet in the workbook without each tab's own build function
    # having to remember to add it. Placed in the title row itself, just
    # past the merged title band (not its own row), so it never collides
    # with the row-2 explanatory notes several tabs already write.
    byline = ws.cell(row=row, column=span + 2, value=f"Prepared by {author}")
    byline.font = Font(italic=False, bold=True, size=9, color=AUTHOR_HIGHLIGHT_TEXT_COLOR)
    byline.fill = AUTHOR_HIGHLIGHT_FILL
    byline.alignment = Alignment(horizontal="right", vertical="center")


def style_section(ws, text: str, row: int, col: int, span: int, fill=STATEMENT_HEADER_FILL):
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + span - 1)
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = Font(bold=True, size=11)
    cell.fill = fill
    ws.row_dimensions[row].height = 18


def write_input(ws, row: int, col: int, value, number_format: str = None, bold: bool = False, note: str = None):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = input_font(bold=bold)
    if number_format:
        cell.number_format = number_format
    if note:
        ws.cell(row=row, column=col + 1, value=note).font = placeholder_note_font()
    return cell


def write_formula(ws, row: int, col: int, formula: str, number_format: str = None, bold: bool = False, cross_sheet: bool = False):
    cell = ws.cell(row=row, column=col, value=formula)
    cell.font = link_font(bold=bold) if cross_sheet else formula_font(bold=bold)
    if number_format:
        cell.number_format = number_format
    return cell


def write_label(ws, row: int, col: int, text: str, bold: bool = False, indent: int = 0):
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = Font(bold=bold)
    if indent:
        cell.alignment = Alignment(indent=indent)
    return cell


def flag_large_change(cell, pct_change: float, prev_value: float, cur_value: float, prev_year: int, cur_year: int):
    """Generic 'verify against source' signal, not tied to any one company or
    line item: attached to a historical (extracted, not projected) cell
    whenever it swings by more than the caller's threshold year-on-year.
    A thick orange border plus a hover comment -- visible at a glance on the
    cell itself, with the explanation one hover away -- flags the row
    without disturbing the normal blue-input styling or number format.
    A swing this large is sometimes a genuine business event, sometimes a
    PDF-table-extraction misread (e.g. a note reference picked up as a
    value); either way it is worth checking against the source filing
    before relying on it."""
    direction = "up" if pct_change > 0 else "down"
    cell.comment = Comment(
        f"Flagged: {direction} {pct_change:+.0%} year-on-year "
        f"(FY{prev_year}: {prev_value:,.1f} -> FY{cur_year}: {cur_value:,.1f}). "
        f"A swing this large can be a genuine business change or a PDF-extraction "
        f"misread -- verify against the source annual report before relying on it.",
        "Equity Research Copilot",
    )
    cell.border = FLAG_BORDER


def sensitivity_heatmap_rule() -> ColorScaleRule:
    """Green-yellow-red 3-color scale, used on the WACC/terminal-growth (or
    WACC/exit-multiple) sensitivity grid so higher implied values read as
    greener at a glance."""
    return ColorScaleRule(
        start_type="min", start_color="F8696B",
        mid_type="percentile", mid_value=50, mid_color="FFEB84",
        end_type="max", end_color="63BE7B",
    )
