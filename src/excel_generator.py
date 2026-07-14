import os
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import (
    Alignment, Border, Font, PatternFill, Side
)
from openpyxl.utils import get_column_letter


class ExcelGenerator:
    """
    Writes end-to-end integration rows produced by ServiceScanner to a
    styled Excel (.xlsx) file matching the wm_integration_register reference format.

    Sheet layout:
      Row 1  – Title banner (merged)
      Row 2  – Subtitle / timestamp
      Row 3  – Column headers (frozen, auto-filter)
      Row 4+ – Data rows, colour-coded by Integration Pattern

    Extra sheets:
      Legend  – Pattern colour key
      Summary – Compact view (Package / Service / Source System / Pattern / Protocol / Target)
    """

    # ── Column definitions: (name, width) ─────────────────────────────────────
    # Widths match the reference wm_register_final.xlsx for optimal readability.
    COLUMNS = [
        ("Interface ID",               12),
        ("Source Package",              34),
        ("Source Service",              36),
        ("Source System",               44),
        ("FQN (Top-Level Service)",     52),
        ("Protocol(s)",                 44),
        ("Integration Pattern",         24),
        ("Pattern Description",         52),
        ("HTTP Methods",                20),
        ("Internal Call Chain",         80),
        ("End-to-End Flow Description", 90),
        ("Target / End Service",        52),
        ("Target System",               36),
        ("Target Endpoint",             56),
        ("Dependent Package(s)",        40),
        ("Token Count",                 12),
    ]

    # ── Colour palette ─────────────────────────────────────────────────────────
    _COLOR = {
        "title_bg":    "2E4057",   # dark blue-grey  (title banner)
        "header_bg":   "1F3864",   # dark navy        (column headers)
        "header_fg":   "FFFFFF",   # white text
        "pubsub":      "E2F0D9",   # green            – Publish-Subscribe
        "reqres":      "DAEEF3",   # light blue       – Request-Response
        "fireforget":  "FCE4D6",   # light orange     – Fire-and-Forget
        "scheduler":   "EAD1DC",   # light pink       – Scheduler
        "alt_odd":     "F5F5F5",   # very light grey  – alternating odd (unknown pattern)
        "alt_even":    "FFFFFF",   # white            – alternating even
    }

    # Pattern name → fill colour
    _PATTERN_COLORS = {
        "Publish-Subscribe": "E2F0D9",
        "Request-Response":  "DAEEF3",
        "Fire-and-Forget":   "FCE4D6",
        "Scheduler":         "EAD1DC",
    }

    # ── Shared border (thin, grey — matches reference BFBFBF) ─────────────────
    _THIN   = Side(style="thin", color="BFBFBF")
    _BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)

    # Minimum data row height — tall enough so wrapped text is readable
    _MIN_ROW_HEIGHT = 100

    # ──────────────────────────────────────────────────────────────────────────
    # Public entry point
    # ──────────────────────────────────────────────────────────────────────────
    def write(self, rows: list[dict], output_path: str) -> None:
        """
        Write *rows* (list of dicts from ServiceScanner) to *output_path* (.xlsx).
        Creates parent directories if needed.
        """
        os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)

        wb = Workbook()

        # ── Sheet 1: Integration Register ─────────────────────────────────────
        ws = wb.active
        ws.title = "Integration Register"
        self._write_main_sheet(ws, rows)

        # ── Sheet 2: Summary ──────────────────────────────────────────────────
        ws_summary = wb.create_sheet("Summary")
        self._write_summary_sheet(ws_summary, rows)

        wb.save(output_path)
        print(f"  Excel saved -> {output_path}  ({len(rows)} row(s))")

    # ──────────────────────────────────────────────────────────────────────────
    # Main sheet
    # ──────────────────────────────────────────────────────────────────────────
    def _write_main_sheet(self, ws, rows: list[dict]) -> None:
        num_cols = len(self.COLUMNS)
        last_col = get_column_letter(num_cols)

        # ── Row 1: Title banner ───────────────────────────────────────────────
        ws.merge_cells(f"A1:{last_col}1")
        title_cell = ws["A1"]
        title_cell.value     = "webMethods Integration Register"
        title_cell.font      = Font(name="Arial", size=16, bold=True, color="FFFFFF")
        title_cell.fill      = PatternFill("solid", fgColor=self._COLOR["title_bg"])
        title_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 35

        # ── Row 2: Subtitle ───────────────────────────────────────────────────
        ws.merge_cells(f"A2:{last_col}2")
        subtitle_cell = ws["A2"]
        subtitle_cell.value = (
            f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}  |  "
            f"Total integrations: {len(rows)}"
        )
        subtitle_cell.font      = Font(name="Arial", size=10, italic=True, color="444444")
        subtitle_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[2].height = 20

        # ── Row 3: Column headers ─────────────────────────────────────────────
        ws.row_dimensions[3].height = 36
        for col_idx, (col_name, _) in enumerate(self.COLUMNS, start=1):
            cell = ws.cell(row=3, column=col_idx, value=col_name)
            cell.fill      = PatternFill("solid", fgColor=self._COLOR["header_bg"])
            cell.font      = Font(name="Arial", size=10, bold=True,
                                  color=self._COLOR["header_fg"])
            cell.alignment = Alignment(horizontal="center", vertical="center",
                                       wrap_text=True)
            cell.border    = self._BORDER

        # ── Rows 4+: Data ──────────────────────────────────────────────────────
        for row_idx, row_data in enumerate(rows, start=4):
            pattern  = row_data.get("Integration Pattern", "")
            fill_hex = self._PATTERN_COLORS.get(
                pattern,
                self._COLOR["alt_odd"] if row_idx % 2 == 0 else self._COLOR["alt_even"]
            )
            row_fill = PatternFill("solid", fgColor=fill_hex)

            # Row height: content-driven but never smaller than the reference minimum
            desc_len   = len(row_data.get("End-to-End Flow Description", ""))
            chain_len  = len(row_data.get("Internal Call Chain", ""))
            proto_len  = len(row_data.get("Protocol(s)", ""))
            src_len    = len(row_data.get("Source System", ""))
            content_h  = max(desc_len // 8, chain_len // 6, proto_len // 3, src_len // 3) * 5
            row_height = max(self._MIN_ROW_HEIGHT, min(250, content_h))
            ws.row_dimensions[row_idx].height = row_height

            for col_idx, (col_name, _) in enumerate(self.COLUMNS, start=1):
                value = row_data.get(col_name, "")
                cell  = ws.cell(row=row_idx, column=col_idx, value=value)
                cell.fill      = row_fill
                cell.border    = self._BORDER
                # Bold Interface ID (col 1) to match reference style
                cell.font      = Font(name="Arial", size=9,
                                      bold=(col_idx == 1))
                # All cells: left-aligned, top-anchored, wrapped — matches reference
                cell.alignment = Alignment(
                    horizontal="left",
                    vertical="top",
                    wrap_text=True,
                )

        # ── Column widths ─────────────────────────────────────────────────────
        for col_idx, (_, width) in enumerate(self.COLUMNS, start=1):
            ws.column_dimensions[get_column_letter(col_idx)].width = width

        # ── Freeze at row 4 (below title + subtitle + header) ─────────────────
        ws.freeze_panes = "A4"
        ws.auto_filter.ref = f"A3:{last_col}3"

    # ──────────────────────────────────────────────────────────────────────────
    # Legend sheet
    # ──────────────────────────────────────────────────────────────────────────
    def _write_legend_sheet(self, ws) -> None:
        thin   = Side(style="thin", color="BFBFBF")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        # Title
        ws.merge_cells("A1:C1")
        ws["A1"].value     = "Integration Pattern Colour Legend"
        ws["A1"].font      = Font(name="Arial", size=13, bold=True, color="FFFFFF")
        ws["A1"].fill      = PatternFill("solid", fgColor=self._COLOR["title_bg"])
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 30

        headers = ["Pattern", "Colour", "Description"]
        for col_idx, h in enumerate(headers, start=1):
            cell = ws.cell(row=2, column=col_idx, value=h)
            cell.font      = Font(name="Arial", size=10, bold=True, color="FFFFFF")
            cell.fill      = PatternFill("solid", fgColor=self._COLOR["header_bg"])
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border    = border

        legend_data = [
            ("Publish-Subscribe", self._COLOR["pubsub"],
             "Service publishes a document; one or more subscribers receive and process it."),
            ("Request-Response",  self._COLOR["reqres"],
             "Synchronous call — caller sends a request and waits for a response."),
            ("Fire-and-Forget",   self._COLOR["fireforget"],
             "Sends data (FTP/file/storage) with no response expected."),
            ("Scheduler",         self._COLOR["scheduler"],
             "Polls or reads data on a schedule and processes it as a batch."),
        ]

        for row_idx, (pattern, color, desc) in enumerate(legend_data, start=3):
            fill = PatternFill("solid", fgColor=color)
            for col_idx, val in enumerate([pattern, color, desc], start=1):
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                cell.fill      = fill
                cell.border    = border
                cell.font      = Font(name="Arial", size=9)
                cell.alignment = Alignment(horizontal="left", vertical="center",
                                           wrap_text=True)
            ws.row_dimensions[row_idx].height = 30

        ws.column_dimensions["A"].width = 24
        ws.column_dimensions["B"].width = 14
        ws.column_dimensions["C"].width = 60

    # ──────────────────────────────────────────────────────────────────────────
    # Summary sheet
    # ──────────────────────────────────────────────────────────────────────────
    def _write_summary_sheet(self, ws, rows: list[dict]) -> None:
        thin   = Side(style="thin", color="BFBFBF")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        # Columns and widths match the reference summary sheet
        summary_cols = [
            ("Source Package",      34),
            ("Source Service",      36),
            ("Source System",       44),
            ("Integration Pattern", 24),
            ("Protocol(s)",         44),
            ("Target / End Service",52),
            ("Target System",       36),
            ("Target Endpoint",     56),
        ]

        # Title
        ws.merge_cells(f"A1:{get_column_letter(len(summary_cols))}1")
        ws["A1"].value     = "Integration Register — Summary"
        ws["A1"].font      = Font(name="Arial", size=13, bold=True, color="FFFFFF")
        ws["A1"].fill      = PatternFill("solid", fgColor=self._COLOR["title_bg"])
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28

        # Headers
        for col_idx, (col_name, _) in enumerate(summary_cols, start=1):
            cell = ws.cell(row=2, column=col_idx, value=col_name)
            cell.font      = Font(name="Arial", size=10, bold=True, color="FFFFFF")
            cell.fill      = PatternFill("solid", fgColor=self._COLOR["header_bg"])
            cell.alignment = Alignment(horizontal="center", vertical="center",
                                       wrap_text=True)
            cell.border    = border
        ws.row_dimensions[2].height = 30

        # Data
        for row_idx, row_data in enumerate(rows, start=3):
            pattern  = row_data.get("Integration Pattern", "")
            fill_hex = self._PATTERN_COLORS.get(
                pattern,
                self._COLOR["alt_odd"] if row_idx % 2 != 0 else self._COLOR["alt_even"]
            )
            row_fill = PatternFill("solid", fgColor=fill_hex)

            for col_idx, (col_name, _) in enumerate(summary_cols, start=1):
                cell = ws.cell(row=row_idx, column=col_idx,
                               value=row_data.get(col_name, ""))
                cell.fill      = row_fill
                cell.border    = border
                cell.font      = Font(name="Arial", size=9)
                cell.alignment = Alignment(horizontal="left", vertical="top",
                                           wrap_text=True)

            ws.row_dimensions[row_idx].height = 50

        # Column widths
        for col_idx, (_, width) in enumerate(summary_cols, start=1):
            ws.column_dimensions[get_column_letter(col_idx)].width = width

        ws.freeze_panes = "A3"
        ws.auto_filter.ref = f"A2:{get_column_letter(len(summary_cols))}2"
