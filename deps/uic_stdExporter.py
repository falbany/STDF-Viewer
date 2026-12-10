#
# uic_stdExporter.py - STDF Viewer
# 
# Author: noonchen - chennoon233@foxmail.com
# Created Date: December 11th 2020
# -----
# Last Modified: Sun Aug 30 2026
# Modified By: noonchen
# -----
# Copyright (c) 2020 noonchen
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



import re
import os, io, logging
import numpy as np
from enum import IntEnum
from itertools import product
from xlsxwriter import Workbook
from xlsxwriter.worksheet import Worksheet

from .ui.stdfViewer_exportUI import Ui_exportUI
from .ui.stdfViewer_loadingUI import Ui_loadingUI
from .SharedSrc import *
from .exporter.dedup import compute_fid_ranks

# pyqt5
from PyQt5 import QtCore, QtWidgets, QtGui
from PyQt5.QtWidgets import QAbstractItemView, QFileDialog, QMessageBox
from PyQt5.QtCore import pyqtSignal as Signal, pyqtSlot as Slot, QTranslator
from .temperature import format_temperature_group, temperature_sort_key  # fork(falbany) issue #30

# pyside2
# from PySide2 import QtCore, QtWidgets
# from PySide2.QtWidgets import QAbstractItemView, QFileDialog
# from PySide2.QtCore import Signal, Slot, QTranslator
# from .ui.stdfViewer_exportUI_side2 import Ui_exportUI
# from .ui.stdfViewer_loadingUI_side2 import Ui_loadingUI
# pyside6
# from PySide6 import QtCore, QtWidgets
# from PySide6.QtWidgets import QAbstractItemView, QFileDialog
# from PySide6.QtCore import Signal, Slot, QTranslator
# from .ui.stdfViewer_exportUI_side6 import Ui_exportUI
# from .ui.stdfViewer_loadingUI_side6 import Ui_loadingUI


logger = logging.getLogger(LOG_NAME)

    
class ReportSelection(IntEnum):
    FileInfo = 0
    DUT = 1
    Trend = 2
    Histo = 3
    Bin = 4
    Wafer = 5
    Stat = 6
    GDR_DTR = 7
    PPQQ = 8
    Correlation = 9
    WaferHeatMap = 11  # fork(falbany): the stacked all-wafers heat map (modern-only)
    TestCorrelation = 12  # fork(falbany): the Test Correlation Map (modern-only)
    Overview = 13  # fork(falbany): the Report Overview first sheet (modern-only)


class sv:
    '''static variables'''
    # file info
    finfoRow     = 0
    finfoCol     = 0
    # GDR/DTR
    drRow        = 0
    drCol        = 0
    
    trendRow     = 0
    histoRow     = 0
    binRow       = 0
    statRow      = 0
    # dut summary
    dutRow       = 0
    dutCol       = 0
    
    waferRow     = 0
    
    @staticmethod
    def init_variables():
        # file info
        sv.finfoRow  = 0
        sv.finfoCol  = 0
        # GDR/DTR
        sv.drRow     = 0
        sv.drCol     = 0
        
        sv.trendRow  = 0
        sv.histoRow  = 0
        sv.binRow    = 0
        sv.statRow   = 0
        # dut summary
        sv.dutRow    = 0
        sv.dutCol    = 0
        
        sv.waferRow  = 0


def list_operation(main, method, other):
    main = [] if main is None else main
    other = [] if other is None else other
    
    if method == "+":
        tmp = set(main) | set(other)
        return sorted(tmp, key=lambda item: int(item.split("\t")[0]))
    
    elif method == "-":
        tmp = set(main) - set(other)
        return sorted(tmp, key=lambda item: int(item.split("\t")[0]))


def ceil(n):
    return int(-1 * n // 1 * -1)


def write_row_col(sheet:Worksheet, row:int, col:int, dataL:list, cellFormat, writeRow:bool):
    # if cellFormat is a list, assign cellFormat to the corresponding data, 
    # else assign the same cellFormat to all data
    broadcast = (not isinstance(cellFormat, list))
    if not broadcast:
        if len(dataL) != len(cellFormat):
            raise ValueError("The length of data and formats should be the same")
            
    for i, data in enumerate(dataL):
        if writeRow:
            # row not changed, col increases with i
            tmpRow = row
            tmpCol = col+i
        else:
            # row increases with i, col not changed
            tmpRow = row+i
            tmpCol = col
            
        # write as number in default, otherwise as string
        try:
            sheet.write_number(tmpRow, tmpCol, float(data), cellFormat if broadcast else cellFormat[i])
        except (TypeError, ValueError):
            sheet.write_string(tmpRow, tmpCol, data, cellFormat if broadcast else cellFormat[i])


def getMaxLength(lenList: list[int], dataList: list[str]) -> list[int]:
    return [max(w, len(d)) for w, d in zip(lenList, dataList)]


class dataChannel:
    # for sharing data between threads
    imageChannel = None
    dataListChannel = None



class signals(QtCore.QObject):
    # get message
    msgSignal = Signal(str)
    # get progress
    progressBarSignal = Signal(int)
    # get close signal
    closeSignal = Signal(bool)
    # signals from report generation thread for requesting data
    
    # testTuple, head, sites, fids, chartType
    retrieveImageSignal = Signal(tuple, int, list, list, tab)
    
    # heads, sites, fids, chartType, {testTupleS} or {isHBIN}
    retrieveDataListSignal = Signal(list, list, list, tab, dict)
    
    # True, FileInfo table; False: DTR table; and the selected file ids
    retrieveTableDataSignal = Signal(bool, list)
    
    # selected heads, selected sites, selected files, testTuples
    retrieveDutSummarySignal = Signal(list, list, list, list)

    # fork(falbany): light dutInfo-only fetch (re-measure filter, stat-only)
    retrieveDutInfoSignal = Signal(list, list, list)

    # fork(falbany): supersede ordering — File_Info timestamps + SubFid counts
    retrieveFileDatesSignal = Signal(list)

    # fork(falbany): issue #210 — the live manually-excluded DUT set for
    # the export (fid list -> {fid: {dutIndex}})
    retrieveManualExclusionsSignal = Signal(list)

    # fork(falbany): issue #30 — the export dialog's checked temperature
    # groups (list of float | None; None marks the unresolved `T?` group)
    retrieveTemperatureSelectionSignal = Signal()


class reportGenerator(QtCore.QObject):
    def __init__(self, signals:signals, mutex:QtCore.QMutex, conditionWait:QtCore.QWaitCondition, reportInfo:tuple, channel:dataChannel):
        super().__init__()
        self.forceQuit = False
        self.mutex = mutex
        self.condWait = conditionWait
        self.loopCount = 0
        self.sheetDict = {}
        (self.selectedContents, 
         self.testTuples, 
         self.selectedFiles, 
         self.selectedHeads, 
         self.selectedSites, 
         self.reportPath, 
         self.waferTuples, 
         self.totalLoopCnt) = reportInfo
        # for sharing data from gui thread
        self.channel = channel
        # signals for updating progress bar dialog
        self.msgSignal = signals.msgSignal
        self.progressBarSignal = signals.progressBarSignal
        self.closeSignal = signals.closeSignal
        # signals for data communication
        self.retrieveImageSignal = signals.retrieveImageSignal
        self.retrieveDataListSignal = signals.retrieveDataListSignal
        self.retrieveTableDataSignal = signals.retrieveTableDataSignal
        self.retrieveDutSummarySignal = signals.retrieveDutSummarySignal
        # fork(falbany): retrieveDutInfoSignal was emitted by waitForDutInfo
        # but never bound here (latent production crash on the stat-only
        # fetch path) — bound alongside the supersede-ordering signal
        self.retrieveDutInfoSignal = signals.retrieveDutInfoSignal
        self.retrieveFileDatesSignal = signals.retrieveFileDatesSignal
        # fork(falbany): issue #210 manual-exclusion fetch
        self.retrieveManualExclusionsSignal = signals.retrieveManualExclusionsSignal
        # fork(falbany): issue #30 temperature-selection fetch
        self.retrieveTemperatureSelectionSignal = signals.retrieveTemperatureSelectionSignal
        
    
    def waitForImage(self, testTuple: tuple, head: int, sites: list[int], fids: list[int], chartType: tab) -> io.BytesIO:
        # pause thread until the data is received from gui thread
        self.mutex.lock()
        self.retrieveImageSignal.emit(testTuple, head, sites, fids, chartType)
        self.condWait.wait(self.mutex)      # self.mutex is unlocked here
        self.mutex.unlock()
        # by the time the thread is waked, the data is already published in imageChannel in mainthread
        return self.channel.imageChannel
            
            
    def waitForDataList(self, heads: list[int], sites: list[int], fids: list[int], chartType: tab, kargs: dict) -> list:
        # pause thread until the data is received from gui thread
        self.mutex.lock()
        self.retrieveDataListSignal.emit(heads, sites, fids, chartType, kargs)
        self.condWait.wait(self.mutex)
        self.mutex.unlock()
        # same as waitForImage
        return self.channel.dataListChannel
    
    
    def waitForTableData(self, isFileInfo: bool) -> list[str]:
        self.mutex.lock()
        self.retrieveTableDataSignal.emit(isFileInfo, self.selectedFiles)
        self.condWait.wait(self.mutex)
        self.mutex.unlock()
        return self.channel.dataListChannel
    
    
    def waitForDutSummary(self, selectedHeads: list[int], selectedSites: list[int], selectedFiles: list[int], testTuples: list):
        self.mutex.lock()
        self.retrieveDutSummarySignal.emit(selectedHeads, selectedSites, selectedFiles, testTuples)
        self.condWait.wait(self.mutex)
        self.mutex.unlock()
        return self.channel.dataListChannel


    def waitForDutInfo(self, selectedHeads: list[int], selectedSites: list[int], selectedFiles: list[int]) -> dict:
        # fork(falbany): re-measure filter — light dutInfo-only fetch
        # (stat-only exports; Part ID + DUT Flag suffice for the drop-set)
        self.mutex.lock()
        self.retrieveDutInfoSignal.emit(selectedHeads, selectedSites, selectedFiles)
        self.condWait.wait(self.mutex)
        self.mutex.unlock()
        return self.channel.dataListChannel


    def waitForFileDates(self, fids: list[int]) -> dict:
        # fork(falbany): supersede ordering — per-Fid SubFid counts + STDF
        # timestamps (merge mode ranks by fid, open mode by timestamps)
        self.mutex.lock()
        self.retrieveFileDatesSignal.emit(fids)
        self.condWait.wait(self.mutex)
        self.mutex.unlock()
        return self.channel.dataListChannel


    def waitForManualExclusions(self, fids: list[int]) -> dict:
        """fork(falbany): issue #210 — the live manually-excluded DUT set
        restricted to the export selection, fetched from the GUI thread."""
        self.mutex.lock()
        self.retrieveManualExclusionsSignal.emit(fids)
        self.condWait.wait(self.mutex)
        self.mutex.unlock()
        return self.channel.dataListChannel


    def waitForTemperatureSelection(self) -> list:
        """fork(falbany): issue #30 — the export dialog's checked
        temperature groups (list of float | None) or None when the
        selection is inactive, fetched from the GUI thread."""
        self.mutex.lock()
        self.retrieveTemperatureSelectionSignal.emit()
        self.condWait.wait(self.mutex)
        self.mutex.unlock()
        return self.channel.dataListChannel


    def _fid_ranks(self) -> dict:
        # fork(falbany): supersede ranks — merge mode orders by fid, open
        # mode by STDF timestamps; ONE fetch per export, shared by DUT
        # Summary and the wafer merge (cache reset in report_core)
        cached = getattr(self, "_fid_ranks_cache", None)
        if cached is None:
            cached = compute_fid_ranks(self.waitForFileDates(self.selectedFiles))
            self._fid_ranks_cache = cached
        return cached
            
        
    def sendProgress(self):
        self.progressBarSignal.emit(int(10000 * self.loopCount/self.totalLoopCnt))
    
    
    def writeFileInfo(self):
        InfoSheet = self.sheetDict.get(ReportSelection.FileInfo, None)
        if InfoSheet is None:
            return
        
        headerLabels = [self.tr("Property Name"), self.tr("Value")]
        maxColWidth = [len(s) for s in headerLabels]
        
        InfoSheet.write_row(sv.finfoRow, sv.finfoCol, headerLabels, self.centerStyle)
        sv.finfoRow += 1
        # get file info table
        dataTable = self.waitForTableData(isFileInfo=True)
                                
        for dataRow in dataTable:
            if self.forceQuit: return
            write_row_col(InfoSheet, 
                          sv.finfoRow, sv.finfoCol, 
                          dataRow, self.centerStyle, 
                          writeRow=True)
            maxColWidth = getMaxLength(maxColWidth, dataRow)
            sv.finfoRow += 1
            
        self.loopCount += 1
        self.sendProgress()
        _ = [InfoSheet.set_column(col, col, width*1.1) for col, width in enumerate(maxColWidth)]


    def writeGDR_DTR(self):
        GDR_DTR_Sheet = self.sheetDict.get(ReportSelection.GDR_DTR, None)
        if GDR_DTR_Sheet is None:
            return
        
        headerLabels = [self.tr("Record Type"), self.tr("Value"), self.tr("Approx. Location")]
        maxColWidth = [len(s) for s in headerLabels]
        
        GDR_DTR_Sheet.write_row(sv.drRow, sv.drCol, headerLabels, self.centerStyle)
        sv.drRow += 1
        dataTable = self.waitForTableData(isFileInfo=False)
                                
        for dataRow in dataTable:
            if self.forceQuit: return
            # remove \n that added besides values
            dataRow = [ele.strip("\n") for ele in dataRow]
            write_row_col(GDR_DTR_Sheet, 
                          sv.drRow, sv.drCol, 
                          dataRow, self.centerStyle, 
                          writeRow=True)
            maxColWidth = getMaxLength(maxColWidth, dataRow)
            sv.drRow += 1
            
        self.loopCount += 1
        self.sendProgress()
        _ = [GDR_DTR_Sheet.set_column(col, col, width*1.1) for col, width in enumerate(maxColWidth)]


    def writeDUT_Summary(self):
        DutSheet = self.sheetDict.get(ReportSelection.DUT, None)
        if DutSheet is None:
            return
        
        # keep in sync with `getFullDUTInfoFromDutArray` (plus the leading
        # "#DUT index" cell the rows are written with)
        headerLabelList = [["", self.tr("File ID"), self.tr("Part ID"), self.tr("Part Text"), 
                            self.tr("Test Head - Site"), self.tr("Tests Executed"), self.tr("Test Time"), 
                            self.tr("Hardware Bin"), self.tr("Software Bin"), 
                            self.tr("Wafer ID"), "(X, Y)", self.tr("DUT Flag")],
                            [self.tr("Test Number")],
                            [self.tr("Upper Limit")],
                            [self.tr("Lower Limit")],
                            [self.tr("Unit")]]
        maxColWidth = [len(s) for s in headerLabelList[0]]
        maxColWidth[0] = max([len(row[0]) for row in headerLabelList])
        
        # write headers
        for h in headerLabelList:
            DutSheet.write_row(sv.dutRow, sv.dutCol, h, self.centerStyle)
            sv.dutRow += 1
        # write DUT info
        # a complex dict structure
        # key: Data, value:     testTuple -> {fid, testDataDict}
        # key: TestInfo, value: testTuple -> testInfoDict
        # key: dut2ind, value:  fid -> {dutIndex -> dataIndex}
        # key: dutInfo, value:  fid -> {dutIndex -> dutSummary}
        summaryTable = self.waitForDutSummary(self.selectedHeads, 
                                              self.selectedSites, 
                                              self.selectedFiles,
                                              self.testTuples)
        # use a list to determine the dut order
        order = []
        for fid in sorted(summaryTable["dutInfo"].keys()):
            for dutIndex in sorted(summaryTable["dutInfo"][fid].keys()):
                order.append( (fid, dutIndex) )
        
        # write dut summary row by row
        for ind, (fid, dutIndex) in enumerate(order):
            if self.forceQuit: return
            
            dataRow = summaryTable["dutInfo"][fid][dutIndex]
            # convert all elements to str
            dataRow = ["#%d" % (ind+1)] + [d if isinstance(d, str) else str(d) for d in dataRow]
            # choose style by dut flag
            dutFlag: str = dataRow[-1]
            if dutFlag.startswith("P"):
                cellStyle = self.centerStyle
            elif dutFlag.startswith("F"):
                cellStyle = self.failedStyle
            elif dutFlag.startswith("Super"):
                cellStyle = self.overrideStyle
            else:
                cellStyle = self.unknownStyle
            write_row_col(DutSheet, sv.dutRow, sv.dutCol, dataRow, cellStyle, writeRow=True)
            maxColWidth = getMaxLength(maxColWidth, dataRow)
            sv.dutRow += 1
            
        self.loopCount += 1
        self.sendProgress()
        _ = [DutSheet.set_column(col, col, width*1.1) for col, width in enumerate(maxColWidth)]
        # set current col to the last empty column
        sv.dutCol = len(headerLabelList[0])
        
        # write test data col by col
        for testTuple in self.testTuples:
            testInfo = summaryTable["TestInfo"][testTuple]
            testData = summaryTable["Data"][testTuple]
            recHeader = REC.PTR
            dataList = []
            flagList = []
            for fid, dutIndex in order:
                try:
                    recHeader = testData[fid]["SUB_CODE"]
                    dataIndex = summaryTable["dut2ind"][fid][dutIndex]
                    dataList.append(testData[fid]["dataList"][dataIndex])
                    flagList.append(testData[fid]["flagList"][dataIndex])
                except (IndexError, KeyError):
                    dataList.append(np.nan)
                    flagList.append(-1)
            
            write_row_col(DutSheet, 
                          0, sv.dutCol, 
                          *self.stringifyDutSummaryTestData(testInfo, 
                                                            recHeader,
                                                            dataList, 
                                                            flagList), 
                          writeRow=False)
            sv.dutCol += 1
            self.loopCount += 1
            self.sendProgress()
                    
            
    def stringifyDutSummaryTestData(self, testInfo: list, recHeader: int, dataList: list, flagList: list):
        floatFormat = getSetting().getFloatFormat()
        dataRow = []
        cellFormats = []
        # only convert high low limits in `testInfo`
        testInfo[2:4] = ["N/A" if lim is None or np.isnan(lim) else floatFormat % lim for lim in testInfo[2:4]]
        dataRow.extend(testInfo)
        cellFormats.extend([self.centerStyle for _ in enumerate(testInfo)])
        # convert dataList
        for data, flag in zip(dataList, flagList):
            if recHeader == REC.FTR:
                dataRow.append("-" if np.isnan(data) or data < 0 else f"Test Flag: {data}")
            else:
                dataRow.append("-" if np.isnan(data) else floatFormat % data)
            cellFormats.append(self.centerStyle if isPass(flag) else self.failedStyle)
        
        return dataRow, cellFormats
    
    
    def writeBinChart(self):
        BinSheet = self.sheetDict.get(ReportSelection.Bin, None)
        if BinSheet is None:
            return
        
        maxColWidth = []
        getMaxSeg = lambda s: max([len(seg) for seg in s.split("\n")])
        for head, site in product(self.selectedHeads, self.selectedSites):
            if self.forceQuit: return
            # get bin image from GUI thread and insert to the sheet
            image_io = self.waitForImage(testTuple=(0, 0, ""), head=head, sites=[site], fids=self.selectedFiles, chartType=tab.Bin)
            image_width, image_height = get_png_size(image_io)
            
            # rescale the width of the image to 12 inches
            bin_scale = 12 / (image_width / 72)  # inches = pixel / dpi
            BinSheet.insert_image(sv.binRow, 0, "", {'x_scale': bin_scale, 'y_scale': bin_scale, 'image_data': image_io})
            sv.binRow += ceil((image_height / 72) * bin_scale / 0.21)
            
            # get hard bin list
            dataTable_HB = self.waitForDataList([head], [site], self.selectedFiles, tab.Bin, {"isHBIN": True})
            for dataList_HB in dataTable_HB:
                BinSheet.write_row(sv.binRow, 0, dataList_HB, self.txWrapStyle)
                sv.binRow += 1
            # get soft bin list
            dataTable_SB = self.waitForDataList([head], [site], self.selectedFiles, tab.Bin, {"isHBIN": False})
            for dataList_SB in dataTable_SB:
                BinSheet.write_row(sv.binRow, 0, dataList_SB, self.txWrapStyle)
                sv.binRow += 1
            sv.binRow += 3
            
            for dataL in (dataTable_HB + dataTable_SB):
                maxColWidth = [getMaxSeg(s) 
                               if maxColWidth[col:col+1] == [] 
                               or getMaxSeg(s) > maxColWidth[col] 
                               else maxColWidth[col] 
                               for col, s in enumerate(dataL)]
            
        self.loopCount += 1
        self.sendProgress()
        _ = [BinSheet.set_column(col, col, width*1.1) for col, width in enumerate(maxColWidth)]


    def writeWaferMap(self):
        WaferSheet = self.sheetDict.get(ReportSelection.Wafer, None)
        if WaferSheet is None:
            return
        
        for wafer in self.waferTuples:
            if self.forceQuit: return
            # wafer map is already associated with head
            image_io = self.waitForImage(wafer, 0, self.selectedSites, self.selectedFiles, tab.Wafer)
            image_width, image_height = get_png_size(image_io)
            # rescale the width of the image to 12 inches
            wafer_scale = 12 / (image_width / 72)  # inches = pixel / dpi
            WaferSheet.insert_image(sv.waferRow, 0, "", {'x_scale': wafer_scale, 'y_scale': wafer_scale, 'image_data': image_io})
            sv.waferRow += ceil((image_height / 72) * wafer_scale / 0.21) + 2
            # add wafer info
            dataTable = self.waitForDataList([], self.selectedSites, self.selectedFiles, tab.Wafer, {"testTuples": [wafer]})
            for dataList in dataTable:
                WaferSheet.write_row(sv.waferRow, 0, dataList, self.txWrapStyle)
                sv.waferRow += 1
            # gap between images
            sv.waferRow += 3
            self.loopCount += 1
            self.sendProgress()


    def writeTrendPlot(self, testTuple: tuple, head: int, site: int):
        TrendSheet:Worksheet = self.sheetDict.get(ReportSelection.Trend, None)
        if TrendSheet is None:
            return
        
        # get image and stat from main thread
        image_io = self.waitForImage(testTuple, head, [site], self.selectedFiles, tab.Trend)
        image_width, image_height = get_png_size(image_io)
        # rescale the width of the image to 12 inches
        trend_scale = 12 / (image_width / 72)  # inches = pixel / dpi
        dataTable = self.waitForDataList([head], [site], self.selectedFiles, tab.Trend, {"testTuples": [testTuple]})
        # insert into the work sheet
        TrendSheet.insert_image(sv.trendRow, 0, "", {'x_scale': trend_scale, 'y_scale': trend_scale, 'image_data': image_io})
        sv.trendRow += ceil((image_height / 72) * trend_scale / 0.21)
        
        for dataList in dataTable:
            write_row_col(TrendSheet, sv.trendRow, 0, dataList, self.centerStyle, writeRow=True)
            sv.trendRow += 1
        sv.trendRow += 2
        
        self.loopCount += 1
        self.sendProgress()


    def writeHistogram(self, testTuple: tuple, head: int, site: int):
        HistoSheet:Worksheet = self.sheetDict.get(ReportSelection.Histo, None)
        if HistoSheet is None:
            return
        
        image_io = self.waitForImage(testTuple, head, [site], self.selectedFiles, tab.Histo)
        dataTable = self.waitForDataList([head], [site], self.selectedFiles, tab.Histo, {"testTuples": [testTuple]})
        
        image_width, image_height = get_png_size(image_io)
        # rescale the width of the image to 12 inches
        histo_scale = 12 / (image_width / 72)  # inches = pixel / dpi
        HistoSheet.insert_image(sv.histoRow, 0, "", {'x_scale': histo_scale, 'y_scale': histo_scale, 'image_data': image_io})
        sv.histoRow += ceil((image_height / 72) * histo_scale / 0.21)
        
        for dataList in dataTable:
            write_row_col(HistoSheet, sv.histoRow, 0, dataList, self.centerStyle, writeRow=True)
            sv.histoRow += 1
        sv.histoRow += 2

        self.loopCount += 1
        self.sendProgress()
        
    
    def writeStatistic(self, testTuples: list, heads: list[int], sites: list[int]):
        # Sheet for statistics of test items, e.g. cpk, mean, etc.
        StatSheet:Worksheet = self.sheetDict.get(ReportSelection.Stat, None)
        if StatSheet is None:
            return
            
        dataTable = self.waitForDataList(heads, sites, self.selectedFiles, tab.Trend, {"testTuples": testTuples})
        for dataRow in dataTable:
            if self.forceQuit: return
            
            write_row_col(StatSheet, sv.statRow, 0, dataRow, self.centerStyle, writeRow=True)
            sv.statRow += 1
            self.loopCount += 1
            self.sendProgress()
        
        
    @Slot()
    def generate_report(self):
        try:
            test_f = open(self.reportPath, "ab+")
            test_f.close()
            
            self.report_core()
        except Exception as e:
            self.msgSignal.emit("Error@@@" + repr(e))
            self.closeSignal.emit(True)
            return
            
        
    def report_core(self):
        with Workbook(self.reportPath) as wb:
            self.centerStyle = wb.add_format({"align": "center", "valign": "vjustify"})
            self.failedStyle = wb.add_format({"align": "center", "valign": "vjustify", "bg_color": FAIL_DUT_COLOR, "bold": True})
            self.overrideStyle = wb.add_format({"align": "center", "valign": "vjustify", "bg_color": OVRD_DUT_COLOR, "bold": True})
            self.unknownStyle = wb.add_format({"align": "center", "valign": "vjustify", "bg_color": UNKN_DUT_COLOR, "bold": True})
            # style with newline
            self.txWrapStyle = wb.add_format({"align": "center", "valign": "vjustify"})
            self.txWrapStyle.set_text_wrap()
            
            # 1. create sheets for each selected contents, create a dict to store the sheet object.
            # 2. write the contents that don't relay on the test numbers: file header, bin, wafer, dut summary (dut info part)
            # 3. loop thru test numbers, write dut summary (test data part).
            # 4. loop thru site & head to get images
            self.sheetDict = {}
            self.loopCount = 0
            sv.init_variables()
                        
            for cont in [ReportSelection.FileInfo, ReportSelection.DUT, 
                         ReportSelection.GDR_DTR, ReportSelection.Stat, 
                         ReportSelection.Trend, ReportSelection.Histo, 
                         ReportSelection.Bin, ReportSelection.Wafer,
                         ReportSelection.PPQQ, ReportSelection.Correlation]:
                # sheet order in the xlsx is fixed
                if   cont == ReportSelection.FileInfo:  sheetName = self.tr("File Info")
                elif cont == ReportSelection.DUT:       sheetName = self.tr("DUT Summary")
                elif cont == ReportSelection.GDR_DTR:   sheetName = self.tr("GDR & DTR Summary")
                elif cont == ReportSelection.Stat:      sheetName = self.tr("Test Statistics")
                elif cont == ReportSelection.Trend:     sheetName = self.tr("Trend Chart")
                elif cont == ReportSelection.Histo:     sheetName = self.tr("Histogram")
                elif cont == ReportSelection.Bin:       sheetName = self.tr("Bin Chart")
                elif cont == ReportSelection.Wafer:     sheetName = self.tr("Wafer Map")
                elif cont == ReportSelection.PPQQ:      sheetName = self.tr("Normal Validation")
                else:                                   sheetName = self.tr("Correlation")
                if cont in self.selectedContents:       self.sheetDict[cont] = wb.add_worksheet(sheetName)
            
            # ** write contents independent of test numbers
            # file info
            self.writeFileInfo()
            if self.forceQuit: return
            # GDR & DTR Summary
            self.writeGDR_DTR()
            if self.forceQuit: return
            # dut summary
            self.writeDUT_Summary()
            if self.forceQuit: return
            
            # bin sheet
            self.writeBinChart()
            if self.forceQuit: return
            # wafer sheet
            self.writeWaferMap()
            if self.forceQuit: return
            
            # ** write contents related to test numbers
            self.writeStatistic(self.testTuples, self.selectedHeads, self.selectedSites)
            if self.forceQuit: return

            for testTuple in self.testTuples:
                for head, site in product(self.selectedHeads, self.selectedSites):
                    if self.forceQuit: return

                    self.writeTrendPlot(testTuple, head, site)
                    self.writeHistogram(testTuple, head, site)
                
                # we can safely modify these constants without if statement checking
                sv.trendRow += 2     # add gap between different test items
                sv.histoRow += 2     # add gap between different test items
            
        self.closeSignal.emit(True)
        
          

class progressDisplayer(QtWidgets.QDialog):
    '''a instance in GUI thread that passes data to generater thread'''
    def __init__(self, parent):
        super().__init__(parent)
        self.UI = Ui_loadingUI()
        self.UI.setupUi(self)
        # ref to top UI
        self.mainUI = parent.mainUI
        self.closeEventByThread = False
        self.errorOccured = False
        # thread sync
        self.mutex = QtCore.QMutex()
        self.condWait = QtCore.QWaitCondition()
        self.workThread = QtCore.QThread(parent=self)
        # for sharing data between threads
        self.channel = dataChannel()
        
        self.setWindowTitle(self.tr("Generating XLSX report..."))
        self.UI.progressBar.setMaximum(10000)
        self.signals = signals()
        self.signals.msgSignal.connect(self.showMsg)
        self.signals.progressBarSignal.connect(self.updateProgressBar)
        self.signals.closeSignal.connect(self.closeExporter)
        self.signals.retrieveImageSignal.connect(self.getImageFromParentMethod)
        self.signals.retrieveDataListSignal.connect(self.getDataListFromParentMethod)
        self.signals.retrieveTableDataSignal.connect(self.getTableDataFromParent)
        self.signals.retrieveDutSummarySignal.connect(self.getDutSummaryFromParent)
        self.signals.retrieveDutInfoSignal.connect(self.getDutInfoFromParent)  # fork(falbany): re-measure filter
        self.signals.retrieveFileDatesSignal.connect(self.getFileDatesFromParent)  # fork(falbany): supersede ordering
        self.signals.retrieveManualExclusionsSignal.connect(self.getManualExclusionsFromParent)  # fork(falbany): issue #210 manual exclusions
        self.signals.retrieveTemperatureSelectionSignal.connect(self.getTemperatureSelectionFromParent)  # fork(falbany): issue #30 filter-only parity
        
        
    # fork(falbany): pluggable report generator
    def setReportInfo(self, reportInfo: tuple, generator_class=reportGenerator):
        self.rg = generator_class(self.signals, 
                                  self.mutex, 
                                  self.condWait, 
                                  reportInfo,
                                  self.channel)
        self.rg.moveToThread(self.workThread)
        self.workThread.started.connect(self.rg.generate_report)


    def start(self):
        self.workThread.start()
        self.exec_()
    
    
    def clean(self):
        del self.rg
        self.channel.imageChannel = None
        self.channel.dataListChannel = None
    
    
    def closeEvent(self, event):
        if self.closeEventByThread:
            self.clean()
            event.accept()
        else:
            # close by clicking X
            close = QMessageBox.question(self, self.tr("QUIT"), 
                                         self.tr("Report is not finished,\nwanna terminate the process?"), 
                                         QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, 
                                         defaultButton=QMessageBox.StandardButton.No)
            if close == QMessageBox.StandardButton.Yes:
                # if user clicked yes, temrinate thread and close window
                self.rg.forceQuit = True
                self.workThread.quit()
                # self.thread.wait()
                self.clean()
                event.accept()
            else:
                event.ignore()


    @Slot(str)
    def showMsg(self, msg:str):
        msgType, msgContent = msg.split("@@@")
        if msgType == "Error":
            self.errorOccured = True
            QMessageBox.critical(self, msgType, msgContent)
            logger.critical(msgContent)
        elif msgType == "Warning":
            QMessageBox.warning(self, msgType, msgContent)
            logger.warning(msgContent)
        else:
            logger.info(msgContent)
    
    
    @Slot(int)
    def updateProgressBar(self, num):
        self.UI.progressBar.setValue(num)
        self.UI.progressBar.setFormat(self.tr("Writing: %.02f%%") %(num/100))
      
      
    @Slot(bool)
    def closeExporter(self, closeUI):
        self.closeEventByThread = closeUI
        if closeUI:
            # gracefully quit thread before close export ui
            self.workThread.quit()
            self.workThread.wait()
            self.close()


    @Slot(tuple, int, list, list, tab)
    def getImageFromParentMethod(self, testTuple: tuple, head: int, sites: list, fids: list, chartType: tab):
        '''
        Lessons:
        1. Never access GUI objects from another thread, it will raise a segfault which is nearly not debuggable.
        2. use signal to transfer the data back to the thread might not be a great practice when the thread needs
        the data immediately, because the executaion of slot is not determinable. Use a shared class instead.
        3. the mutex.lock() is used for preventing wakeAll() is called before wait().
        '''
        self.channel.imageChannel = self.mainUI.getImageBytesForReport(testTuple, head, sites, fids, chartType)
        self.mutex.lock()   # wait the mutex to unlock once the thread paused
        self.condWait.wakeAll()
        self.mutex.unlock()
    
    
    @Slot(list, list, list, tab, dict)
    def getDataListFromParentMethod(self, heads: list, sites: list, fids: list, chartType: tab, kargs: dict):
        self.channel.dataListChannel = self.mainUI.getTestStatisticForReport(heads, sites, fids, chartType, kargs)
        self.mutex.lock()   # wait the mutex to unlock once the thread paused
        self.condWait.wakeAll()
        self.mutex.unlock()
          
          
    @Slot(bool, list)
    def getTableDataFromParent(self, isFileInfo: bool, fids: list):
        if isFileInfo:                    
            self.channel.dataListChannel = self.mainUI.getFileInfoForReport(fids)
        else:
            self.channel.dataListChannel = self.mainUI.getDatalogForReport(fids)
        self.mutex.lock()
        self.condWait.wakeAll()
        self.mutex.unlock()
        
        
    @Slot(list, list, list, list)
    def getDutSummaryFromParent(self, selectedHeads: list, seletedSites: list, selectedFiles: list, testTuples: list):
        self.channel.dataListChannel = self.mainUI.getDUTSummaryForReport(selectedHeads, seletedSites, selectedFiles, testTuples)
        self.mutex.lock()   # wait the mutex to unlock once the thread paused
        self.condWait.wakeAll()
        self.mutex.unlock()


    @Slot(list, list, list)
    def getDutInfoFromParent(self, selectedHeads: list, selectedSites: list, selectedFiles: list):
        # fork(falbany): re-measure filter — light dutInfo-only fetch
        self.channel.dataListChannel = self.mainUI.getDutInfoForReport(selectedHeads, selectedSites, selectedFiles)
        self.mutex.lock()   # wait the mutex to unlock once the thread paused
        self.condWait.wakeAll()
        self.mutex.unlock()


    @Slot(list)
    def getFileDatesFromParent(self, fids: list):
        # fork(falbany): supersede ordering — File_Info timestamps + SubFid counts
        self.channel.dataListChannel = self.mainUI.getFileDatesForReport(fids)
        self.mutex.lock()   # wait the mutex to unlock once the thread paused
        self.condWait.wakeAll()
        self.mutex.unlock()


    def getManualExclusionsFromParent(self, fids: list):
        """fork(falbany): issue #210 — GUI-thread fetch of the manual set."""
        self.channel.dataListChannel = self.mainUI.getManualExclusionsForReport(fids)
        self.mutex.lock()   # wait the mutex to unlock once the thread paused
        self.condWait.wakeAll()
        self.mutex.unlock()


    def getTemperatureSelectionFromParent(self):
        """fork(falbany): issue #30 — GUI-thread fetch of the export
        dialog's checked temperature groups (filter-only parity).

        Regression fix: this handler lives on `progressDisplayer`, whose
        `mainUI` is the main window — `getSelectedTemperatures` belongs to
        the exporter dialog, so the fetch routes through the main window's
        `getTemperatureSelectionForReport()` like every sibling handler
        (an unguarded call crashed every Modern export with a DUT block:
        AttributeError: 'progressDisplayer' object has no attribute
        'getSelectedTemperatures')."""
        self.channel.dataListChannel = self.mainUI.getTemperatureSelectionForReport()
        self.mutex.lock()   # wait the mutex to unlock once the thread paused
        self.condWait.wakeAll()
        self.mutex.unlock()



def refreshLayoutHints(widget: QtWidgets.QWidget):
    '''
    Make every layout below widget recompute its size hints. A widget that is
    not on screen keeps stale layout caches at each nesting level (grid, group
    box, row) after its children change — checkboxes added, font changed.
    '''
    for child in widget.findChildren(QtWidgets.QWidget):
        child.updateGeometry()
    for layout in widget.findChildren(QtWidgets.QLayout):
        layout.invalidate()


class stdfExporter(QtWidgets.QDialog):
    # file checkboxes per row: same layout as the main window's File
    # Selection (MyWindow.CHECKBOX_PER_ROW)
    FILE_CB_PER_ROW = 4

    def __init__(self, parent = None):
        super().__init__(parent)
        self.exportUI = Ui_exportUI()
        self.exportUI.setupUi(self)
        # fork(falbany) issue #30: Temperature Selection group box on the
        # File/Head/Site page — one checkbox per resolved group, seeded
        # from the main window's selection at every open, Modern-only
        self.temp_cb_dict = {}
        self._buildTemperatureSelectionUI()
        # keep the whole dialog within the screen no matter how many files are
        # loaded, so the Previous/Next buttons always stay reachable (issue #202)
        self.applyScreenBounds()
        self.mainUI = parent
        self.translatorUI = QTranslator(self)
        self.translatorCode = QTranslator(self)
        # store file, head, site cb objects
        self.file_cb_dict = {}
        self.head_cb_dict = {}
        self.site_cb_dict = {}
        self.AllTestItems = tuple()
        self.AllWaferItems = tuple()
        self.remainTestItems = []
        self.exportTestItems = []
        self.initTestListBox()
        # init search-related UI
        self.exportUI.SearchBox.textChanged.connect(self.searchInBox)
        self.exportUI.Clear.clicked.connect(self.exportUI.SearchBox.clear)
        # bind func to buttons
        self.exportUI.Addbutton.clicked.connect(self.onAdd)
        self.exportUI.AddAllbutton.clicked.connect(self.onAddAll)
        self.exportUI.Removebutton.clicked.connect(self.onRM)
        self.exportUI.RemoveAllbutton.clicked.connect(self.onRMAll)
        
        self.exportUI.toolButton.clicked.connect(self.outFileDialog)
        self.exportUI.nextBtn.clicked.connect(self.gotoNextPage)
        self.exportUI.previousBtn.clicked.connect(self.gotoPreviousPage)
        
        self.exportUI.Trend_cb.clicked.connect(self.changeBtnStyle)
        self.exportUI.Histo_cb.clicked.connect(self.changeBtnStyle)
        self.exportUI.Bin_cb.clicked.connect(self.changeBtnStyle)
        self.exportUI.Stat_cb.clicked.connect(self.changeBtnStyle)
        self.exportUI.DUT_cb.clicked.connect(self.changeBtnStyle)
        self.exportUI.FileInfo_cb.clicked.connect(self.changeBtnStyle)
        self.exportUI.Wafer_cb.clicked.connect(self.changeBtnStyle)
        self.exportUI.WaferHeatMap_cb.clicked.connect(self.changeBtnStyle)  # fork(falbany)
        self.exportUI.TestCorrelation_cb.clicked.connect(self.changeBtnStyle)  # fork(falbany)
        self.exportUI.GDR_DTR_cb.clicked.connect(self.changeBtnStyle)
        self.exportUI.PPQQ_cb.clicked.connect(self.changeBtnStyle)
        self.exportUI.Correlation_cb.clicked.connect(self.changeBtnStyle)
        # fork(falbany): modern exporter toggle
        self.exportUI.ModernReport_cb.setChecked(getSetting().gen.modern_export)
        self.exportUI.ModernReport_cb.toggled.connect(self.onModernToggled)
        # fork(falbany): tri-state DUT Selection mode (Default / Latest Only / Keep All R&R) + wafer (X, Y) match
        gen_cfg = getSetting().gen
        if gen_cfg.hide_remeasured:
            self.exportUI.SupersedeLatest_rb.setChecked(True)
        elif gen_cfg.keep_all_runs:
            self.exportUI.SupersedeKeepAll_rb.setChecked(True)
        else:
            self.exportUI.SupersedeDefault_rb.setChecked(True)
        self.exportUI.SupersedeDefault_rb.toggled.connect(self.onSupersedeModeChanged)
        self.exportUI.SupersedeLatest_rb.toggled.connect(self.onSupersedeModeChanged)
        self.exportUI.SupersedeKeepAll_rb.toggled.connect(self.onSupersedeModeChanged)
        self.exportUI.MatchWaferXY_cb.setChecked(gen_cfg.match_wafer_xy)
        self.exportUI.MatchWaferXY_cb.toggled.connect(self.onMatchWaferXYToggled)
        self._init_result_filter_controls(gen_cfg)  # fork(falbany): issue #210
        self.exportUI.SplitTemperature_cb.setChecked(gen_cfg.split_temperature)
        self.exportUI.SplitTemperature_cb.toggled.connect(self.onSplitTemperatureToggled)
        # fork(falbany): Wafer Heat Map toggle (modern-only)
        self.exportUI.WaferHeatMap_cb.setChecked(getSetting().gen.wafer_heat_map)
        self.exportUI.WaferHeatMap_cb.toggled.connect(self.onWaferHeatMapToggled)
        # fork(falbany): Test Correlation Map toggle (modern-only)
        self.exportUI.TestCorrelation_cb.setChecked(getSetting().gen.test_correlation)
        self.exportUI.TestCorrelation_cb.toggled.connect(self.onTestCorrelationToggled)
        # fork(falbany): Report Overview toggle (modern-only)
        self.exportUI.Overview_cb.setChecked(getSetting().gen.report_overview)
        self.exportUI.Overview_cb.toggled.connect(self.onOverviewToggled)
        self._sync_option_checkboxes()
        # bind check/cancel button to function
        self.exportUI.checkAll.clicked.connect(lambda: self.toggleSite(True))
        self.exportUI.cancelAll.clicked.connect(lambda: self.toggleSite(False))
        # disable not implemented
        self.exportUI.PPQQ_cb.setHidden(True)
        self.exportUI.Correlation_cb.setHidden(True)
        
                
    def _init_result_filter_controls(self, gen_cfg):
        """fork(falbany): issue #210 — bind the DUT Result filter row (All /
        Pass Only / Fail Only + Exclude Aborted) and the live manual-exclusion
        toggle to their persisted settings."""
        if gen_cfg.result_filter == "pass_only":
            self.exportUI.ResultPass_rb.setChecked(True)
        elif gen_cfg.result_filter == "fail_only":
            self.exportUI.ResultFail_rb.setChecked(True)
        else:
            self.exportUI.ResultAll_rb.setChecked(True)
        self.exportUI.ResultAll_rb.toggled.connect(self.onResultModeChanged)
        self.exportUI.ResultPass_rb.toggled.connect(self.onResultModeChanged)
        self.exportUI.ResultFail_rb.toggled.connect(self.onResultModeChanged)
        self.exportUI.ExcludeAborted_cb.setChecked(gen_cfg.exclude_aborted)
        self.exportUI.ExcludeAborted_cb.toggled.connect(self.onExcludeAbortedToggled)
        self._manualExclusionCount = 0
        if self.mainUI.data_interface is not None:
            manual = self.mainUI.data_interface.getManualDutExclusions()
            self._manualExclusionCount = sum(len(duts) for duts in manual.values())
        self.exportUI.ManualExclusions_cb.setText(
            self.tr("Apply manual DUT exclusions (%d)") % self._manualExclusionCount
        )
        self.exportUI.ManualExclusions_cb.setChecked(gen_cfg.export_manual_exclusions)
        self.exportUI.ManualExclusions_cb.toggled.connect(self.onManualExclusionsToggled)

    def onModernToggled(self, checked: bool):
        # fork(falbany): persist modern exporter toggle
        getSetting().gen.modern_export = checked
        dumpConfigFile()
        self._sync_option_checkboxes()  # fork(falbany): options live only under Modern Report

    def onSupersedeModeChanged(self, checked: bool):
        if not checked:
            return
        # fork(falbany): persist tri-state DUT Selection mode
        gen_cfg = getSetting().gen
        gen_cfg.hide_remeasured = self.exportUI.SupersedeLatest_rb.isChecked()
        gen_cfg.keep_all_runs = self.exportUI.SupersedeKeepAll_rb.isChecked()
        dumpConfigFile()
        self._sync_option_checkboxes()

    def onMatchWaferXYToggled(self, checked: bool):
        # fork(falbany): persist wafer (X, Y) retest match toggle
        getSetting().gen.match_wafer_xy = checked
        dumpConfigFile()

    def onResultModeChanged(self, checked: bool):
        """Persist the issue #210 result filter radio selection."""
        if not checked:
            return
        if self.exportUI.ResultPass_rb.isChecked():
            getSetting().gen.result_filter = "pass_only"
        elif self.exportUI.ResultFail_rb.isChecked():
            getSetting().gen.result_filter = "fail_only"
        else:
            getSetting().gen.result_filter = "all"
        dumpConfigFile()

    def onExcludeAbortedToggled(self, checked: bool):
        """Persist the issue #210 Exclude Aborted toggle."""
        getSetting().gen.exclude_aborted = checked
        dumpConfigFile()

    def onManualExclusionsToggled(self, checked: bool):
        """Persist the issue #210 manual-exclusion toggle."""
        getSetting().gen.export_manual_exclusions = checked
        dumpConfigFile()

    def onSplitTemperatureToggled(self, checked: bool):
        # fork(falbany): persist split temperature toggle
        getSetting().gen.split_temperature = checked
        dumpConfigFile()

    def onWaferHeatMapToggled(self, checked: bool):
        # fork(falbany): persist Wafer Heat Map toggle
        getSetting().gen.wafer_heat_map = checked
        dumpConfigFile()

    def onTestCorrelationToggled(self, checked: bool):
        # fork(falbany): persist Test Correlation Map toggle
        getSetting().gen.test_correlation = checked
        dumpConfigFile()

    def onOverviewToggled(self, checked: bool):
        # fork(falbany): persist Report Overview toggle
        getSetting().gen.report_overview = checked
        dumpConfigFile()

    def _sync_option_checkboxes(self):
        # fork(falbany): these options are Modern-only — disabled with it
        enabled = self.exportUI.ModernReport_cb.isChecked()
        self.exportUI.dutModeLabel.setEnabled(enabled)
        self.exportUI.SupersedeDefault_rb.setEnabled(enabled)
        self.exportUI.SupersedeLatest_rb.setEnabled(enabled)
        self.exportUI.SupersedeKeepAll_rb.setEnabled(enabled)
        has_wafer = any(not item.startswith("-\t") for item in self.AllWaferItems)
        self.exportUI.MatchWaferXY_cb.setEnabled(
            enabled and self.exportUI.SupersedeLatest_rb.isChecked() and has_wafer
        )
        # fork(falbany): issue #210 controls — result filter is Modern-only;
        # the manual-exclusion checkbox additionally needs excluded DUTs
        self.exportUI.dutResultLabel.setEnabled(enabled)
        self.exportUI.ResultAll_rb.setEnabled(enabled)
        self.exportUI.ResultPass_rb.setEnabled(enabled)
        self.exportUI.ResultFail_rb.setEnabled(enabled)
        self.exportUI.ExcludeAborted_cb.setEnabled(enabled)
        self.exportUI.ManualExclusions_cb.setEnabled(
            enabled and getattr(self, "_manualExclusionCount", 0) > 0
        )
        self.exportUI.WaferHeatMap_cb.setEnabled(enabled)
        self.exportUI.TestCorrelation_cb.setEnabled(enabled)
        self.exportUI.Overview_cb.setEnabled(enabled)  # fork(falbany): Report Overview is Modern-only too
        # fork(falbany) issue #30: the Temperature Selection group (per-temp
        # checkboxes + the Split Temperature option) lives on the
        # File/Head/Site page and is Modern-only like the other DUT-level
        # filters — the whole group's visibility gates its content, so the
        # per-widget SplitTemperature_cb setEnabled is gone
        self.temperature_selection.setVisible(enabled)
        # the group's visibility changes the File/Head/Site row's natural
        # size — re-fit the scroll contents (issue #202 mechanics)
        self.fitSitePageContents()


    def applyScreenBounds(self):
        '''
        Cap the dialog to the available screen geometry, so it can never grow
        taller/wider than the screen no matter how many files are loaded —
        the File/Head/Site page scrolls inside itself instead (issue #202).
        '''
        screen = self.screen()
        if screen is None:
            screen = QtWidgets.QApplication.primaryScreen()
        if screen is not None:
            avail = screen.availableGeometry()
            self.setMaximumSize(max(avail.width() - 40, 400), max(avail.height() - 40, 300))


    def showEvent(self, event):
        # re-apply the screen bounds in case the dialog is shown on another
        # screen than the one it was created on
        self.applyScreenBounds()
        # fork(falbany) issue #30: mirror the viewer's current temperature
        # selection on every open (session state, like the file checkboxes)
        self.seedTemperatureSelection()
        super().showEvent(event)


    def fitSitePageContents(self):
        '''
        Size the File/Head/Site page's scroll contents to the natural size
        of its rows — the File/Head/Site group row plus the Temperature
        Selection group below it. The page scroll area (not
        widget-resizable) then scrolls whenever the page is smaller,
        instead of squeezing the checkbox labels (issue #202).
        '''
        ui = self.exportUI
        # the natural sizes just changed (checkboxes, font): see refreshLayoutHints
        refreshLayoutHints(ui.siteScrollContents)
        ui.siteScrollContents.resize(ui.verticalLayout_siteScroll.sizeHint())


    def fitToContent(self):
        '''
        Resize the dialog to its content — including the File/Head/Site page's
        natural grid size — within the screen cap set by applyScreenBounds(),
        so the grids show without scrollbars when they can, and scroll instead
        of clipping anything when they can't (issue #202).
        '''
        self.ensurePolished()
        # the room around the pages and the other pages are measured below:
        # their size hints must be up to date too (e.g. after a font change)
        refreshLayoutHints(self)
        self.fitSitePageContents()
        ui = self.exportUI
        # the room around the pages: dialog margins + the button row
        chrome = self.sizeHint() - ui.stackedWidget.sizeHint()
        # the dialog's natural size for its other pages. The site page's
        # scroll area reports a size hint of its own that depends on what it
        # last displayed, so it takes no part in it.
        others = (ui.contentPage, ui.testPage)
        base = QtCore.QSize(max(page.sizeHint().width() for page in others),
                            max(page.sizeHint().height() for page in others)) + chrome
        # size showing the whole File/Head/Site grids
        need = ui.siteScrollContents.size() + chrome
        size = base.expandedTo(need).boundedTo(self.maximumSize())
        # where the page must scroll, the scrollbar takes room from the other
        # axis: make room for it so no second, pointless scrollbar appears
        extent = self.style().pixelMetric(QtWidgets.QStyle.PM_ScrollBarExtent)
        if size.height() < need.height():
            size = size.expandedTo(QtCore.QSize(need.width() + extent, 0))
        if size.width() < need.width():
            size = size.expandedTo(QtCore.QSize(0, need.height() + extent))
        self.resize(size.boundedTo(self.maximumSize()))


    def showUI(self):
        # used to determine the source of close event
        self.closeEventByThread = False
        # init UI
        self.exportUI.stackedWidget.setCurrentIndex(0)
        self.exportUI.previousBtn.setDisabled(True)
        self.previousPageIndex = 0
        self.changeBtnStyle()
        # cap to the screen of the parent window, then fit inside that cap
        self.applyScreenBounds()
        self.fitToContent()
        self.exec_()
        
    
    def onAdd(self):
        selectedIndex = self.selModel_remain.selection().indexes()
        
        if selectedIndex:
            items = [i.data() for i in selectedIndex]
            self.remainTestItems = list_operation(self.remainTestItems, "-", items)
            self.exportTestItems = list_operation(self.exportTestItems, "+", items)
            self.updateTestLists(exportList=self.exportTestItems)
            
        # if user add items from the filtered list, filter should be applied to the updated remainTestItems
        self.searchInBox()
    
    
    def onAddAll(self):
        self.remainTestItems = []
        self.exportTestItems = list(self.AllTestItems)
        self.updateTestLists(self.remainTestItems, self.exportTestItems)
    
    
    def onRM(self):
        selectedIndex = self.selModel_export.selection().indexes()
        
        if selectedIndex:
            items = [i.data() for i in selectedIndex]
            self.remainTestItems = list_operation(self.remainTestItems, "+", items)
            self.exportTestItems = list_operation(self.exportTestItems, "-", items)
            self.updateTestLists(self.remainTestItems, self.exportTestItems)
                
    
    def onRMAll(self):
        self.remainTestItems = list(self.AllTestItems)
        self.exportTestItems = []
        self.updateTestLists(self.remainTestItems, self.exportTestItems)
                
        
    def outFileDialog(self):
        outPath = QFileDialog.getSaveFileName(None, caption=self.tr("Save Report As"), filter=self.tr("Excel file (*.xlsx)"))
        if outPath[0]:
            self.exportUI.plainTextEdit.setPlainText(outPath[0])
            
            
    def searchInBox(self):
        # get current string in search box as re pattern
        SString = self.exportUI.SearchBox.text()
        if SString:
            try:
                cpl_pattern = re.compile(SString, re.IGNORECASE)
                filterList = [item for item in self.remainTestItems if cpl_pattern.search(item)]
                self.updateTestLists(remainList=filterList)
            except re.error:
                self.updateTestLists(self.remainTestItems)
        else:
            # if the string is empty, skip filter process
            self.updateTestLists(self.remainTestItems)
        
        
    def updateTestLists(self, remainList=None, exportList=None):
        if remainList is not None: self.slm_remain.setStringList(remainList)
        if exportList is not None: self.slm_export.setStringList(exportList)


    def initTestListBox(self):
        self.slm_remain = QtCore.QStringListModel()
        self.exportUI.TestList.setModel(self.slm_remain)
        self.exportUI.TestList.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.exportUI.TestList.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.exportUI.TestList.doubleClicked.connect(self.onAdd)
        self.selModel_remain = self.exportUI.TestList.selectionModel()
        
        self.slm_export = QtCore.QStringListModel()
        self.exportUI.ExportTestList.setModel(self.slm_export)
        self.exportUI.ExportTestList.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.exportUI.ExportTestList.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.exportUI.ExportTestList.doubleClicked.connect(self.onRM)
        self.selModel_export = self.exportUI.ExportTestList.selectionModel()
    
    
    def removeSiteCBs(self):
        '''
        Called by main UI after loading database
        '''
        for layout in [self.exportUI.gridLayout_file, 
                       self.exportUI.gridLayout_head,
                       self.exportUI.gridLayout_site]:
            cBList = []
            for i in range(layout.count()):
                cB = layout.itemAt(i).widget()
                if cB.objectName() in ["All", "checkAll", "cancelAll"]:
                    # do not delete default buttons
                    continue
                cBList.append(cB)
            deleteWidget(cBList)
        self.file_cb_dict = {}
        self.head_cb_dict = {}
        self.site_cb_dict = {}
    
    
    def _buildTemperatureSelectionUI(self):
        """fork(falbany) issue #30: the Temperature Selection group box on
        the File/Head/Site page, after the Site Selection group — one
        checkbox per resolved temperature group plus the Split Temperature
        option (moved here from the first page's option list so every
        temperature control lives in one place)."""
        ui = self.exportUI
        self.temperature_selection = QtWidgets.QGroupBox(ui.siteScrollContents)
        self.temperature_selection.setObjectName("temperature_selection")
        self.temperature_selection.setTitle(self.tr("Temperature Selection"))
        font = QtGui.QFont()
        font.setPointSize(11)
        self.temperature_selection.setFont(font)
        verticalLayout_temp = QtWidgets.QVBoxLayout(self.temperature_selection)
        verticalLayout_temp.setContentsMargins(10, 5, 10, 5)
        verticalLayout_temp.setSpacing(4)
        verticalLayout_temp.setObjectName("verticalLayout_temp")
        self.gridLayout_temp = QtWidgets.QGridLayout()
        self.gridLayout_temp.setSizeConstraint(QtWidgets.QLayout.SetFixedSize)
        self.gridLayout_temp.setSpacing(20)
        self.gridLayout_temp.setObjectName("gridLayout_temp")
        verticalLayout_temp.addLayout(self.gridLayout_temp)
        # fork(falbany): the Split Temperature checkbox (Test Statistics
        # sheet splitting) — moved from the first page's option list into
        # this group; same object name and setting wiring as before
        self.exportUI.SplitTemperature_cb = QtWidgets.QCheckBox(self.temperature_selection)
        self.exportUI.SplitTemperature_cb.setObjectName("SplitTemperature_cb")
        self.exportUI.SplitTemperature_cb.setText(self.tr("Split Temperature"))
        self.exportUI.SplitTemperature_cb.setToolTip(
            self.tr("Split the Test Statistics into extra sheets, one per\n"
                    "resolved temperature (T25°C, T85°C, …). Applies when\n"
                    "several temperatures resolve; otherwise the report\n"
                    "keeps a single sheet.")
        )
        self.exportUI.SplitTemperature_cb.setAttribute(QtCore.Qt.WA_AlwaysShowToolTips, True)
        verticalLayout_temp.addWidget(self.exportUI.SplitTemperature_cb)
        ui.verticalLayout_siteScroll.addWidget(self.temperature_selection, 0, QtCore.Qt.AlignTop)
        self.temperature_selection.hide()

    def seedTemperatureSelection(self):
        """Re-seed the temperature checkboxes from the main window's
        current selection (issue #30, user ruling 8): all groups checked by
        default with the viewer's unchecked groups unchecked; no groups
        resolved leaves an empty grid above the Split Temperature option
        (the group box itself stays — it hosts that option now)."""
        for cb in self.temp_cb_dict.values():
            self.gridLayout_temp.removeWidget(cb)
            cb.deleteLater()
        self.temp_cb_dict = {}

        groups = []
        viewer_checked = None
        di = self.mainUI.data_interface if self.mainUI else None
        if di is not None and di.hasTemperatureSplit():
            groups = di.getTemperatureGroups()
            viewer_checked = self.mainUI.getCheckedTemperatures()
        checked_set = set(viewer_checked) if viewer_checked is not None else set(groups)
        for index, temp in enumerate(groups):
            cb = QtWidgets.QCheckBox(self.temperature_selection)
            cb.setText(format_temperature_group(temp))
            cb.setChecked(temp in checked_set)
            row = index // self.FILE_CB_PER_ROW
            col = index % self.FILE_CB_PER_ROW
            self.gridLayout_temp.addWidget(cb, row, col)
            self.temp_cb_dict[temp] = cb
        # the group's visibility is Modern-only (_sync_option_checkboxes);
        # here only the row of checkboxes comes and goes
        self.fitSitePageContents()

    def getSelectedTemperatures(self) -> list | None:
        """The dialog's checked temperature groups, or None when the
        selection is inactive (no checkboxes = no split / classic mode)."""
        if not self.temp_cb_dict:
            return None
        return sorted(
            (temp for temp, cb in self.temp_cb_dict.items() if cb.isChecked()),
            key=temperature_sort_key,
        )


    def refreshUI(self, completeTestList: list, completeWaferList: list, heads: list, sites: list, num_files: int):
        '''
        Called by main UI after loading database
        '''
        # get all test items from mainUI
        self.remainTestItems = completeTestList      # mutable
        self.exportTestItems = []
        # immutable, prevent parent list from modifying
        self.AllTestItems = tuple(self.remainTestItems)
        self.AllWaferItems = tuple(completeWaferList)
        self.updateTestLists(remainList=list(self.AllTestItems), exportList=self.exportTestItems)
        
        # add & enable checkboxes for files, heads and sites
        for fid in range(num_files):
            fileCB = QtWidgets.QCheckBox(self.exportUI.file_selection)
            fileCB.setText(f"File {fid}")
            # all file checkbox is checked by default
            fileCB.setChecked(True)
            # several checkboxes per row, like the main window's File
            # Selection, to slow down the vertical growth of the group (issue #202)
            row = fid//self.FILE_CB_PER_ROW
            col = fid%self.FILE_CB_PER_ROW
            self.exportUI.gridLayout_file.addWidget(fileCB, row, col)
            self.file_cb_dict[fid] = fileCB
        
        for i, headNum in enumerate(heads):
            headName = "Head %d" % headNum
            headCB = QtWidgets.QCheckBox(self.exportUI.site_selection)
            headCB.setObjectName(headName)
            headCB.setText(headName)
            self.exportUI.gridLayout_head.addWidget(headCB, i, 0)
            self.head_cb_dict[headNum] = headCB
                    
        for siteNum in sites:
            siteName = "Site %d" % siteNum
            siteCB = QtWidgets.QCheckBox(self.exportUI.site_selection)
            siteCB.setObjectName(siteName)
            siteCB.setText(siteName)
            row = 1 + siteNum//8
            col = siteNum % 8
            self.exportUI.gridLayout_site.addWidget(siteCB, row, col)
            self.site_cb_dict[siteNum] = siteCB
        self.fitSitePageContents()
        self._sync_option_checkboxes()
    
    
    def toggleSite(self, on=True):
        self.exportUI.All.setChecked(on)
        for cb in self.site_cb_dict.values():
            cb.setChecked(on)
       
       
    def getSelected_FileHeadSite(self) -> tuple:
        checkedFiles = []
        checkedHeads = []
        checkedSites = []
        
        if self.exportUI.All.isChecked():
            checkedSites.append(-1)
            
        for fid, cb_f in self.file_cb_dict.items():
            if cb_f.isChecked():
                checkedFiles.append(fid)
        for head_num, cb_h in self.head_cb_dict.items():
            if cb_h.isChecked():
                checkedHeads.append(head_num)        
        for site_num, cb_s in self.site_cb_dict.items():
            if cb_s.isChecked():
                checkedSites.append(site_num)
        
        checkedSites.sort()
        return checkedFiles, checkedHeads, checkedSites
    
    
    def getExportWaferTuples(self) -> list:
        '''
        Wafers to export: the stacked wafer map (fid == -1) plus the wafers of
        the checked files.
        '''
        checkedFiles, _, _ = self.getSelected_FileHeadSite()
        checkedFileSet = set(checkedFiles)
        waferTuples = [parseTestString(witem, True) for witem in self.AllWaferItems]
        waferTuples = [wt for wt in waferTuples if wt[1] == -1 or wt[1] in checkedFileSet]
        if len(waferTuples) == 1:
            # only default stacked wafer is in list, no actual wafer data exists
            waferTuples = []
        return waferTuples
    
    
    def getSelectedContents(self):
        selectedContents = []
        if self.exportUI.Trend_cb.isChecked(): selectedContents.append(ReportSelection.Trend)
        if self.exportUI.Histo_cb.isChecked(): selectedContents.append(ReportSelection.Histo)
        if self.exportUI.Bin_cb.isChecked(): selectedContents.append(ReportSelection.Bin)
        if self.exportUI.Stat_cb.isChecked(): selectedContents.append(ReportSelection.Stat)
        if self.exportUI.DUT_cb.isChecked(): selectedContents.append(ReportSelection.DUT)
        if self.exportUI.FileInfo_cb.isChecked(): selectedContents.append(ReportSelection.FileInfo)
        if self.exportUI.Wafer_cb.isChecked(): selectedContents.append(ReportSelection.Wafer)
        # fork(falbany): modern-only — the classic exporter never sees this member
        if self.exportUI.WaferHeatMap_cb.isChecked(): selectedContents.append(ReportSelection.WaferHeatMap)
        # fork(falbany): modern-only — the classic exporter never sees this member
        if self.exportUI.TestCorrelation_cb.isChecked(): selectedContents.append(ReportSelection.TestCorrelation)
        # fork(falbany): modern-only — the classic exporter never sees this member
        if self.exportUI.Overview_cb.isChecked(): selectedContents.append(ReportSelection.Overview)
        if self.exportUI.GDR_DTR_cb.isChecked(): selectedContents.append(ReportSelection.GDR_DTR)
        if self.exportUI.PPQQ_cb.isChecked(): selectedContents.append(ReportSelection.PPQQ)
        if self.exportUI.Correlation_cb.isChecked(): selectedContents.append(ReportSelection.Correlation)
        
        return selectedContents
    
    
    def getExportTestTuples(self):
        return [parseTestString(item) for item in self.exportTestItems]
    
    
    def getOutPath(self):
        path_out = self.exportUI.plainTextEdit.toPlainText()
        
        if path_out:
            if not os.access(os.path.dirname(path_out) , os.W_OK):
                return None
            return path_out
        else:
            return None
    
    
    def changeBtnStyle(self):
        currentPage = self.exportUI.stackedWidget.currentIndex()
        
        changeToConfirm = False
        if currentPage == 0:
            # change to "Confirm" only if file info & GDR/DTR are selected
            info_dr_set = {ReportSelection.FileInfo, ReportSelection.GDR_DTR}
            if set(self.getSelectedContents()) | info_dr_set == info_dr_set:
                changeToConfirm = True
        elif currentPage == 2:
            changeToConfirm = True
            
        if changeToConfirm:
            # in site page, change to Confirm
            # change the next button to Confirm
            self.exportUI.nextBtn.setStyleSheet("QPushButton {\n"
            "color: white;\n"
            "background-color: rgb(0, 120, 0); \n"
            "border: 1px solid rgb(0, 120, 0); \n"
            "border-radius: 5px;}\n"
            "\n"
            "QPushButton:pressed {\n"
            "background-color: rgb(0, 50, 0); \n"
            "border: 1px solid rgb(0, 50, 0);}")
            self.exportUI.nextBtn.setText(self.tr("Confirm"))
        
        else:
            # restore to Next>
            self.exportUI.nextBtn.setStyleSheet("QPushButton {\n"
            "color: white;\n"
            "background-color: rgb(120, 120, 120); \n"
            "border: 1px solid rgb(120, 120, 120); \n"
            "border-radius: 5px;}\n"
            "\n"
            "QPushButton:pressed {\n"
            "background-color: rgb(50, 50, 50); \n"
            "border: 1px solid rgb(50, 50, 50);}")
            self.exportUI.nextBtn.setText(self.tr("Next >"))
    
    
    def gotoPreviousPage(self):
        self.exportUI.stackedWidget.setCurrentIndex(self.previousPageIndex)
        if self.previousPageIndex == 0:
            self.exportUI.previousBtn.setDisabled(True)
        if self.previousPageIndex == 1:
            # make sure the user can return to the 1st page
            self.previousPageIndex = 0
        # ensure the next button shows "Next >"
        self.changeBtnStyle()
    
    
    def gotoNextPage(self):
        currentPage = self.exportUI.stackedWidget.currentIndex()
        if currentPage == 0:
            # content page
            if self.getOutPath() is None:
                QMessageBox.warning(self, self.tr("Warning"), self.tr("Output directory is invalid, not writable or not existed\n"))
                return
            
            selectedContents = self.getSelectedContents()
            if len(set(selectedContents) & {ReportSelection.Trend, 
                                            ReportSelection.Histo, 
                                            ReportSelection.DUT, 
                                            ReportSelection.Stat,
                                            ReportSelection.PPQQ,
                                            # fork(falbany): Test Correlation
                                            # selects its tests on the test page
                                            ReportSelection.TestCorrelation}) > 0:  # fork(falbany): hook #6
                # go to test page
                self.previousPageIndex = 0
                self.exportUI.previousBtn.setEnabled(True)
                self.exportUI.stackedWidget.setCurrentIndex(1)
                
            elif len(set(selectedContents) & {ReportSelection.Bin,
                                              ReportSelection.Wafer,
                                              ReportSelection.WaferHeatMap,
                                              ReportSelection.Correlation}) > 0:
                # go to site page
                self.previousPageIndex = 0
                self.exportUI.previousBtn.setEnabled(True)
                self.exportUI.stackedWidget.setCurrentIndex(2)
                self.changeBtnStyle()
                
            elif len(selectedContents) == 0:
                QMessageBox.warning(self, self.tr("Warning"), self.tr("Select at least one report content\n"))
                return
            
            else:
                # only file info & GDR/DTR are selected
                self.start()
        
        elif currentPage == 1:
            # test page
            testCount = len(self.getExportTestTuples())
            if (testCount > 0 or 
                len(set(self.getSelectedContents()) & {ReportSelection.Trend, 
                                                       ReportSelection.Histo,
                                                       ReportSelection.Stat,
                                                       ReportSelection.PPQQ,
                                                       # fork(falbany): the map
                                                       # is built from these tests
                                                       ReportSelection.TestCorrelation}) == 0):
                # go to site page
                self.previousPageIndex = 1
                self.exportUI.previousBtn.setEnabled(True)
                self.exportUI.stackedWidget.setCurrentIndex(2)
                self.changeBtnStyle()
            else:
                QMessageBox.warning(self, self.tr("Warning"), 
                                    self.tr("At least one test item should be selected when Trend/Histo/Statistic/NormalValidation/Test Correlation is checked\n"))
        
        else:
            # site page
            fileList, headList, siteList = self.getSelected_FileHeadSite()
            if 0 in [len(fileList), len(headList), len(siteList)]:
                QMessageBox.warning(self, self.tr("Warning"), 
                                    self.tr("File, Head and Site cannot be empty\n"))
            else:
                # start exporting
                self.start()
    
    
    def start(self):
        selectedContents = self.getSelectedContents()
        reportPath = self.getOutPath()
        selectedFiles, selectedHeads, selectedSites = self.getSelected_FileHeadSite()
        testTuples = self.getExportTestTuples()
        waferTuples = self.getExportWaferTuples()
       
        # determine the max value of progress bar
        totalLoopCnt = 0
        if ReportSelection.Trend in selectedContents:
            totalLoopCnt += len(testTuples) * len(selectedSites) * len(selectedHeads)
        if ReportSelection.Histo in selectedContents:
            totalLoopCnt += len(testTuples) * len(selectedSites) * len(selectedHeads)
        # fork(falbany): classic Stat ticks only — in Modern mode Stat_cb
        # drives the Test Statistics matrix, whose 1+N ticks hook #5 below
        # adds (unguarded, the term double-counted the Modern denominator)
        if ReportSelection.Stat in selectedContents and not getSetting().gen.modern_export:
            totalLoopCnt += len(testTuples) * len(selectedSites) * len(selectedHeads) * len(selectedFiles)
        if ReportSelection.Bin in selectedContents:
            totalLoopCnt += len(selectedSites) * len(selectedHeads)
        if ReportSelection.FileInfo in selectedContents:
            totalLoopCnt += 1
        if ReportSelection.DUT in selectedContents and not getSetting().gen.modern_export:
            totalLoopCnt += (1 + len(testTuples))   # dut info part + test part
        # fork(falbany): hook #5 — modern DUT-block denominator (1 context
        # fetch tick + one tick per test per selected sheet; Stat_cb drives
        # the Test Statistics matrix in Modern mode only, so the classic
        # Stat sheet never counts here). Also fixes the pre-existing
        # ride-along overshoot (the per-DUT sheet's ticks were never counted).
        if getSetting().gen.modern_export and (
            ReportSelection.DUT in selectedContents or ReportSelection.Stat in selectedContents
            # fork(falbany): the Test Correlation Map rides the same DUT
            # block (context tick counted, its sheets are tickless)
            or ReportSelection.TestCorrelation in selectedContents
        ):
            from .exporter.progress import dut_block_loop_count  # lazy, like wafer_merge below
            totalLoopCnt += dut_block_loop_count(
                test_count=len(testTuples),
                stat_selected=ReportSelection.Stat in selectedContents,
                dut_selected=ReportSelection.DUT in selectedContents,
                correlation_selected=ReportSelection.TestCorrelation in selectedContents,
            )
        if ReportSelection.Wafer in selectedContents:
            if getSetting().gen.modern_export:
                # fork(falbany): the stacked tuple's tick moved to the Wafer
                # Heat Map denominator below — the modern Wafer Map writes
                # real tuples + merged groups only (issue #13)
                totalLoopCnt += sum(1 for w in waferTuples if w[0] != -1)
            else:
                totalLoopCnt += len(waferTuples)
            if getSetting().gen.hide_remeasured:
                # 2026-11-13 wafer merge: one extra (Merged) sheet per
                # real wafer ID spanning 2+ tuples (one progress tick each)
                from .exporter.wafer_merge import merged_wafer_groups  # lazy, like the generator import below
                totalLoopCnt += len(merged_wafer_groups(waferTuples))
        # fork(falbany): Wafer Heat Map denominator (issue #13) — one sheet,
        # one tick, only when a stacked tuple exists; classic never counts it
        if (
            getSetting().gen.modern_export
            and ReportSelection.WaferHeatMap in selectedContents
            and any(w[0] == -1 for w in waferTuples)
        ):
            totalLoopCnt += 1
        if ReportSelection.GDR_DTR in selectedContents:
            totalLoopCnt += 1
                    
        # fork(falbany): select report generator
        if getSetting().gen.modern_export:
            from .exporter.generator import ModernReportGenerator  # lazy: avoids hard dep at import time
            gen_class = ModernReportGenerator
        else:
            gen_class = reportGenerator
        self.pd = progressDisplayer(parent=self)
        rinfo = (selectedContents, testTuples,
                 selectedFiles, selectedHeads, 
                 selectedSites, reportPath, 
                 waferTuples, totalLoopCnt)
        self.pd.setReportInfo(rinfo, generator_class=gen_class)
        # self.pd.getDutSummaryFromParent([1], [-1], [0, 1], {})
        # print(self.pd.channel.dataListChannel)
        self.pd.start()
        if self.pd.errorOccured:
            # error occured
            title = self.tr("Error occurred")
            msg = self.tr("Something's wrong when exporting, you can still check the report in:")
        elif self.pd.closeEventByThread:
            # end normally
            title = self.tr("Export completed!")
            msg = self.tr("Report path:")
        else:
            # aborted
            title = self.tr("Process Aborted!")
            msg = self.tr("Partial report is saved in:")
            
        showCompleteMessage(self.tr, 
                            reportPath, 
                            title, 
                            '%s\n\n%s\n'%(msg, reportPath), 
                            QMessageBox.Icon.Information)


