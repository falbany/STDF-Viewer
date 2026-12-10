"""
#
# generator.py - exporter package - STDF Viewer
#
# Author: falbany (fork)
# Created Date: November 9th 2026
# -----
# Last Modified: Thu Nov 12 2026
# Modified By: falbany (fork)
# -----
# Copyright (c) 2026 falbany (fork)
# This program is free software: you can redistribute it and/or modify
# it under the terms of the GNU General Public License as published by
# the Free Software Foundation, either version 3 of the License, or
# (at your option) any later version.
#
# This program is distributed in the hope that it will be useful,
# but WITHOUT ANY WARRANTY; without even the implied warranty of
# MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
# GNU General Public License for more details.
#
# You should have received a copy of the GNU General Public License
# along with this program.  If not, see <https://www.gnu.org/licenses/>.
#
# Adapted from uic_stdExporter.py by noonchen (Copyright (c) 2020 noonchen)
#

Modern xlsxwriter report generator: plain, Test Summary and chart sheets.

``ModernReportGenerator`` subclasses the classic ``reportGenerator`` from
``deps.uic_stdExporter`` and keeps its threading contract verbatim — the
inherited ``generate_report`` slot, the ``waitFor*`` data handshake, the
``forceQuit`` early-exits and the ``loopCount`` / ``sendProgress`` cadence —
while writing the workbook with xlsxwriter through the exporter theme and
renderers.

Ninth wave (2026-11-10, A4 print design): the Bin Chart sheet gains a
merged A:F "Title" banner (``_bin_banner`` — "{Product ID} / {Sublot ID}"
extracted from the File Info table by ``bin_banner_from_file_info``, or
the sheet-name fallback), a "Headline 1" "Charts" band above the donuts
and a "Detailed Bin Contribution - HW Bin / SW Bin" band above the two
tables. ``report_core`` also pins the workbook default (Normal) font to
the theme's Times New Roman 8 via ``set_workbook_default_font``.

Tenth wave (2026-11-10, layout compaction): the banner wraps in a 50 pt
row 1, the per-block title row is gone (KPI cards one blank row under
the banner), the "Bin Charts" headline carries a blank row on both
sides, the contribution headline a blank row below, and the charts band
is one 250 pt row with 8.5 cm donuts cell-anchored A{row} / D{row}.

Instance state (``self._wb``, ``self._theme``, ``self._row``) replaces the
classic module-level ``sv`` statics, so several generators can coexist.
The Test Statistics matrix (2026-11-23 takeover name) is rendered through the Task 4/5 spec builder and
matrix renderer (die chunks beyond the Excel column cap get their own
"(n)" sheets); the chart sheets (bin, wafer, trend, histogram) embed the
GUI-provided PNGs and write their stat rows with the themed body style,
mirroring the classic cursor gaps and progress cadence.

Worksheets split (2026-11-12): the per-sheet writers moved verbatim to
``deps/exporter/worksheets/*.py`` as mixins (file_info, gdr_dtr,
test_statistics, dut_summary, bin_chart, wafer_map,
trend_chart, histogram); this module composes them into
``ModernReportGenerator`` and
keeps only the assembly — ``__init__`` state, the shared
``_autofit_columns`` / ``_write_body_row`` helpers, and ``report_core``.
"""

import contextlib
from datetime import datetime
from itertools import product

import xlsxwriter
from PyQt5 import QtCore

from deps.exporter.charts import complete_chart_flags
from deps.exporter.helpers import reorder_sheets_to_end
from deps.exporter.overview import build_overview_spec, render_overview
from deps.exporter.theme import ModernTheme
from deps.exporter.worksheets.bin_chart import BinChartMixin
from deps.exporter.worksheets.dut_summary import DUTSummaryMixin
from deps.exporter.worksheets.file_info import FileInfoMixin
from deps.exporter.worksheets.gdr_dtr import GdrDtrMixin
from deps.exporter.worksheets.histogram import HistogramMixin
from deps.exporter.worksheets.test_correlation import TestCorrelationMixin
from deps.exporter.worksheets.test_statistics import TestStatisticsMixin, order_dut_block
from deps.exporter.worksheets.trend_chart import TrendChartMixin
from deps.exporter.worksheets.wafer_heat_map import WaferHeatMapMixin
from deps.exporter.worksheets.wafer_map import WaferMapMixin
from deps.exporter.writer import (
    apply_autofit,
    reset_widths,
    write_body_cell,
)
from deps.SharedSrc import getSetting
from deps.uic_stdExporter import (
    ReportSelection,
    dataChannel,
    reportGenerator,
    signals,
)

# auto-fit column width = max content length * 1.1, capped (classic uses the
# same *1.1 factor via xlsxwriter set_column; the cap is the modern bound).
# Plain sheets only — the Test Statistics widths are pinned by the renderer.
AUTOFIT_FACTOR = 1.1
AUTOFIT_CAP = 60


class ModernReportGenerator(  # pylint: disable=too-many-ancestors,too-many-instance-attributes
    # fork(falbany): 14 ancestors after TestCorrelationMixin joined the
    # composition (2026-11-19) — one more mixin than max-parents=12 admits;
    # 17 instance attributes after the Report Overview stash joined
    # (2026-11-27) — three more than max-attributes=15 admits
    FileInfoMixin,
    GdrDtrMixin,
    TestStatisticsMixin,
    DUTSummaryMixin,
    BinChartMixin,
    WaferMapMixin,
    WaferHeatMapMixin,
    TestCorrelationMixin,
    TrendChartMixin,
    HistogramMixin,
    reportGenerator,
):
    """Modern xlsxwriter report generator: the worksheet mixins composed
    over the legacy ``reportGenerator`` threading base — instance state
    replaces the classic module statics (layout history in the module
    docstring)."""

    def __init__(
        self,
        sig: signals,
        mutex: QtCore.QMutex,
        conditionWait: QtCore.QWaitCondition,
        reportInfo: tuple,
        channel: dataChannel,
    ):
        super().__init__(sig, mutex, conditionWait, reportInfo, channel)
        # instance state replacing the classic module-level sv statics
        self._wb: xlsxwriter.Workbook | None = None
        self._theme = None  # ModernTheme binds to the workbook in report_core
        self._row: dict[ReportSelection, int] = {}  # per-sheet row cursors
        # per-run state — report_core re-binds every one of these before
        # any write* mixin runs (declared here so the attributes exist
        # from construction on)
        self._bin_banner = ""
        self._remeasure_drops: set | None = None
        # fork(falbany): issue #210 — result-filter + manual-exclusion drop
        # counts for the Report Overview (0 until _prepare_dut_context runs)
        self._dut210_drop_count: int = 0
        self._dut210_manual_count: int = 0
        self._fid_ranks_cache: dict | None = None
        self._wafer_fetched: list = []
        self._dut_sheet_block: list = []
        # Report Overview stash (fork, 2026-11-27): the close-time renderer
        # reads these; report_core re-binds every one per run
        self._overview_sheet = None
        self._file_info_table = None
        self._ov_facts: dict = {}

    # ----------------------------------------------------------------------
    # helpers
    # ----------------------------------------------------------------------

    def _autofit_columns(self, ws) -> None:
        """Apply the writer's width ledger as ``max content length * 1.1``
        capped at AUTOFIT_CAP (xlsxwriter cells cannot be re-read, so the
        renderer notes widths at write time)."""
        apply_autofit(ws, AUTOFIT_FACTOR, AUTOFIT_CAP)

    def _write_body_row(self, ws, row: int, values: list, fill=None) -> None:
        """One themed body row at 1-based ``row``: body font/alignment and
        thin border via writer.write_body_cell, optional band fill hex."""
        for column, value in enumerate(values, start=1):
            write_body_cell(ws, row, column, value, self._theme, fill=fill)

    # ----------------------------------------------------------------------
    # report assembly
    # ----------------------------------------------------------------------

    def report_core(self):  # pylint: disable=too-many-branches,too-many-statements
        # strings_to_urls MUST stay off: URL-looking strings (File Info
        # paths) would silently become hyperlinks (xlsxwriter's default)
        self._wb = xlsxwriter.Workbook(
            self.reportPath, {"strings_to_urls": False, "in_memory": False}
        )
        self._theme = ModernTheme(self._wb)
        reset_widths()
        self.sheetDict = {}
        self.loopCount = 0
        self._row = {}
        # Bin-sheet banner (ninth wave): the report_core default is the
        # sheet name; writeFileInfo overwrites it with
        # "{Product ID} / {Sublot ID}" when the File Info sheet is
        # selected and the English anchors resolve
        self._bin_banner = self.tr("Bin Chart")
        # re-measure filter hand-off (§7.2): None until
        # _prepare_dut_context stores its drop-set
        self._remeasure_drops: set | None = None
        # fork(falbany): issue #210 result-filter + manual-exclusion drops
        self._dut210_drop_count: int = 0
        self._dut210_manual_count: int = 0
        # supersede rank map (2026-11-13 wafer merge): None until the
        # first _fid_ranks() call — ONE waitForFileDates round-trip per
        # export, shared by the Test Summary dedup and the wafer merge
        self._fid_ranks_cache: dict | None = None
        # per-run stash (issue #13): (index, wafer, payload) triples
        # writeWaferMap fetched — the heat map's roster rides it; []
        # until pass 1 runs
        self._wafer_fetched: list = []
        # the DUT-derived sheet block (Test Summary base + chunk overflow +
        # temperature splits + the DUT Summary per-DUT sheets, base first)
        # for the close-time tab-order reorder (§7.4)
        self._dut_sheet_block: list = []
        # Report Overview per-run stash (fork, 2026-11-27): the sheet the
        # close-time renderer paints + the facts the writers stashed
        self._overview_sheet = None
        self._file_info_table = None
        self._ov_facts: dict = {}
        # the shared per-test table of the DUT-block context (finding 4):
        # empty until _prepare_dut_context rebuilds it — it runs whenever
        # either DUT-block sheet is selected, before the writers that
        # consume it (they gate on sheetDict first)
        self._dut_ctx_stats: dict = {}
        self._dut_ctx_pos: dict = {}
        # the rest of the DUT-block shared context (_dut_ctx_summary/
        # _dut_ids) binds in _prepare_dut_context, like the other per-run
        # state — _dut_ctx_temps/_dut_ctx_order bind None HERE so the
        # close-time overview render can gate on the binding itself
        # (2026-11-28 review fix: an early forceQuit used to leave them
        # unbound while the render's contextlib.suppress swallowed the
        # AttributeError, painting a completely blank first tab)
        self._dut_ctx_temps = None
        self._dut_ctx_order = None

        # the try/finally mirrors the classic `with Workbook(...)` block:
        # the (partial) workbook is saved on forceQuit early-returns and on
        # exceptions alike; only the success path emits closeSignal
        try:
            # fork(falbany): the Report Overview first sheet (2026-11-27) —
            # created BEFORE every content sheet so it owns tab position 1;
            # rendered at close time (the finally below) from the final
            # sheet list
            if ReportSelection.Overview in self.selectedContents:
                self._overview_sheet = self._wb.add_worksheet(
                    self.tr("Report Overview")
                )

            # 1. create sheets for each selected contents, in the fixed
            #    classic order; 2./3./4. below write them in classic order
            for cont in [
                ReportSelection.FileInfo,
                ReportSelection.Stat,
                ReportSelection.DUT,
                ReportSelection.GDR_DTR,
                ReportSelection.Trend,
                ReportSelection.Histo,
                ReportSelection.Bin,
                ReportSelection.Wafer,
                ReportSelection.PPQQ,
                ReportSelection.Correlation,
            ]:
                # sheet order in the xlsx is fixed
                if cont == ReportSelection.FileInfo:
                    sheetName = self.tr("File Info")
                elif cont == ReportSelection.Stat:
                    # 2026-11-23 takeover: Stat_cb drives the matrix in
                    # Modern mode (slot 2 kept — layout unchanged)
                    sheetName = self.tr("Test Statistics")
                elif cont == ReportSelection.DUT:
                    # Modern mode: the per-DUT sheet (DUTs on rows). Classic
                    # never sees this loop — its own writer keeps its
                    # upstream "DUT Summary" tab for the matrix.
                    sheetName = self.tr("DUT Summary")
                elif cont == ReportSelection.GDR_DTR:
                    sheetName = self.tr("GDR & DTR Summary")
                elif cont == ReportSelection.Trend:
                    sheetName = self.tr("Trend Chart")
                elif cont == ReportSelection.Histo:
                    sheetName = self.tr("Histogram")
                elif cont == ReportSelection.Bin:
                    sheetName = self.tr("Bin Chart")
                elif cont == ReportSelection.Wafer:
                    sheetName = self.tr("Wafer Map")
                elif cont == ReportSelection.PPQQ:
                    sheetName = self.tr("Normal Validation")
                else:
                    sheetName = self.tr("Correlation")
                if cont in self.selectedContents:
                    self.sheetDict[cont] = self._wb.add_worksheet(sheetName)
                    if cont == ReportSelection.Stat:
                        # block[0] = the Test Summary base sheet (§7.4
                        # reorder). The DUT Summary base joins the block at
                        # write time so the block stays in write order —
                        # the Test Summary family contiguous, then the
                        # per-DUT family (temperature splits must not be
                        # separated from their base sheet by the DUT base).
                        self._dut_sheet_block.append(self.sheetDict[cont])

            # ** write contents independent of test numbers
            # file info
            self.writeFileInfo()
            if self.forceQuit:
                return
            # GDR & DTR Summary
            self.writeGDR_DTR()
            if self.forceQuit:
                return
            # DUT block: one shared context (heavy fetch, FTR cache,
            # drop-set, prune, order/ids, temperatures) when either sheet
            # is selected — fetch-once; both-selected costs exactly one
            # round-trip per fetch. The writers run in tab order.
            if (
                ReportSelection.Stat in self.selectedContents
                or ReportSelection.DUT in self.selectedContents
                # fork(falbany): the Test Correlation Map rides the same
                # DUT-block context (flag mirrors + temperatures)
                or ReportSelection.TestCorrelation in self.selectedContents
            ):
                self._prepare_dut_context()
                if self.forceQuit:
                    return
            self.writeStatistic()
            if self.forceQuit:
                return
            # dut summary (per-DUT sheet)
            self.writeDUT_Summary()
            if self.forceQuit:
                return

            # test correlation maps (2026-11-19): self-gated mixin — one
            # matrix per temperature partition when split-temp mode
            # resolves >= 2 temperatures, one all-DUTs map otherwise
            self.writeTestCorrelationMap()
            if self.forceQuit:
                return

            # bin sheet
            self.writeBinChart()
            if self.forceQuit:
                return
            # wafer sheet
            self.writeWaferMap()
            if self.forceQuit:
                return

            # stacked all-wafers heat map (issue #13): self-gated mixin —
            # appends "Wafer Heat Map" last, after every wafer-dedicated sheet
            self.writeWaferHeatMap()
            if self.forceQuit:
                return

            # ** write contents related to test numbers
            for testTuple in self.testTuples:
                for head, site in product(self.selectedHeads, self.selectedSites):
                    if self.forceQuit:
                        return

                    self.writeTrendPlot(testTuple, head, site)
                    self.writeHistogram(testTuple, head, site)

                # add gap between different test items
                for key in (ReportSelection.Trend, ReportSelection.Histo):
                    self._row[key] = self._row.get(key, 0) + 2
        finally:
            # §7.4 placement ruling: sheets xlsxwriter appends mid-report
            # land at the workbook end — reposition the DUT-derived block
            # (base + chunk overflow + temperature splits) so it sits
            # adjacent to the base sheet. Tab order derives from the
            # worksheet list at close(), so the reposition is the whole
            # job. PRIVATE-LIST DEPENDENCY: Workbook.worksheets_objs is
            # pinned by TestDutBlockTabOrder (pure + integration) —
            # re-verify on xlsxwriter version bumps.
            if self._dut_sheet_block:
                self._wb.worksheets_objs = order_dut_block(
                    self._wb.worksheets_objs, self._dut_sheet_block
                )
            # fork(falbany): 2026-11-28 tab-order ruling — GDR & DTR Summary
            # then Bin Chart close the strip (identity-based; sheets that
            # were not selected are skipped)
            self._wb.worksheets_objs = reorder_sheets_to_end(
                self._wb.worksheets_objs,
                [
                    self.sheetDict.get(ReportSelection.GDR_DTR),
                    self.sheetDict.get(ReportSelection.Bin),
                ],
            )
            # Defined-name localSheetIds carry the sheet's CREATION index
            # (xlsxwriter workbook.py _prepare_defined_names reads
            # sheet.index) — the wafer base-sheet drop and the DUT-block
            # reorder above shift final positions, so an id can end up
            # out of range (Excel repairs the file: "Fonction supprimée:
            # Plage nommée") or point at the wrong sheet. Renumber to the
            # final tab order before close.
            for position, ws in enumerate(self._wb.worksheets_objs):
                ws.index = position
            # fork(falbany): Report Overview — rendered AT CLOSE from the
            # final sheet list (the TOC needs it), after the reorder and
            # the localSheetId renumber, BEFORE wb.close(). Guarded: a bug
            # in the convenience sheet must never block close or corrupt
            # the file (same spirit as complete_chart_flags' suppress).
            if self._overview_sheet is not None:
                with contextlib.suppress(Exception):
                    # the context BINDING is the truth, not the selection
                    # (2026-11-28 review fix): an early forceQuit can return
                    # report_core while the selection said the context
                    # should run — the reset block binds None, the writers
                    # are unreachable in that state
                    spec = build_overview_spec(
                        wss=self._wb.worksheets_objs,
                        overview_ws=self._overview_sheet,
                        sheet_dict=self.sheetDict,
                        file_info_rows=self._file_info_table,
                        facts=self._ov_facts,
                        drop_count=(
                            len(self._remeasure_drops)
                            if self._remeasure_drops is not None
                            else None
                        ),
                        hide_remeasured=getSetting().gen.hide_remeasured,
                        keep_all_runs=getSetting().gen.keep_all_runs,
                        match_wafer_xy=getSetting().gen.match_wafer_xy,
                        # fork(falbany): issue #210 filters for the Filters row
                        result_filter=getSetting().gen.result_filter,
                        exclude_aborted=getSetting().gen.exclude_aborted,
                        manual_exclusions=(
                            getSetting().gen.modern_export
                            and getSetting().gen.export_manual_exclusions
                            and self._dut210_manual_count > 0
                        ),
                        excluded_count=self._dut210_drop_count or None,
                        split_temperature=getSetting().gen.split_temperature,
                        wafer_heat_selected=(
                            ReportSelection.WaferHeatMap in self.selectedContents
                        ),
                        correlation_selected=(
                            ReportSelection.TestCorrelation in self.selectedContents
                        ),
                        ctx_temps=self._dut_ctx_temps,
                        selected_fids=self.selectedFiles,
                        test_count=len(self.testTuples),
                        dut_count=(
                            len(self._dut_ctx_order)
                            if self._dut_ctx_order is not None
                            else None
                        ),
                        heads=self.selectedHeads,
                        sites=self.selectedSites,
                        wafer_count=len(self._wafer_fetched) or None,
                        generated=datetime.now().strftime("%Y-%m-%d %H:%M"),
                        tr=self.tr,
                    )
                    render_overview(self._overview_sheet, spec, self._theme)
            self._wb.close()
            # xlsxwriter gap completion (charts.py): inject the data-label
            # show* zeros + <c:plotVisOnly val="0"/> it cannot emit — run on
            # every exit path so even a forceQuit partial file stays clean
            with contextlib.suppress(OSError):
                # a failed completion must not mask the report itself
                complete_chart_flags(self.reportPath)

        self.closeSignal.emit(True)
