/**
 * SumCheck - 應用程式入口 (Flat Toolbar Version)
 * 整合所有模組並管理應用程式狀態
 */

const App = {
    isLoaded: false,
    currentMode: 'vertical_group',
    onlyErrors: false,

    /**
     * 初始化應用程式
     */
    init() {
        console.log('✓ SumCheck v2.2 (Flat Toolbar)');

        UIController.init();

        const container = document.getElementById('gridContainer');
        if (container) this._bindGridEvents(container);

        ['btnClearLogic', 'btnClearLogicToolbar'].forEach((id) => {
            document.getElementById(id)?.addEventListener('click', () => {
                UIController.clearSelection();
            });
        });

        this.setMode('vertical_group');
        console.log('✅ 應用程式初始化完成');
    },

    /**
     * 載入 Excel 檔案
     */
    async loadFile(file) {
        const result = await ExcelParser.parseFile(file);

        if (result.success) {
            this.isLoaded = true;
            this.onlyErrors = false;
            Validator.reset();
            UIController.reset();
            this._setActionState({ canValidate: true, canDownload: false, success: false });

            UIController.updateSheetSelector(result.sheetNames, result.currentSheet);

            const range = ExcelParser.detectDataRange();
            if (range) {
                document.getElementById('headerRow').value = range.headerRow;
                document.getElementById('endRow').value = range.endRow;
                document.getElementById('startCol').value = range.startCol;
                document.getElementById('endCol').value = range.endCol;
            }

            Store.setState({ sheetData: ExcelParser.getData() });
            this._runSmartDetection();
            this.renderGrid();
        }

        return result;
    },

    /**
     * 載入內建範例報表
     */
    loadSampleData() {
        const sample = GridShared.SAMPLE_DATA.map((row) => [...row]);
        ExcelParser.workbook = { SheetNames: ['範例預算表'], Sheets: {} };
        ExcelParser.currentSheet = '範例預算表';
        ExcelParser.sheetData = sample;

        this.isLoaded = true;
        this.onlyErrors = false;
        Validator.reset();
        UIController.reset();
        UIController.isFileLoaded = true;
        UIController._updateUIForMode(this.currentMode);
        this._setActionState({ canValidate: true, canDownload: false, success: false });

        UIController.updateSheetSelector(['範例預算表'], '範例預算表');
        const range = ExcelParser.detectDataRange();
        if (range) {
            document.getElementById('headerRow').value = range.headerRow;
            document.getElementById('endRow').value = range.endRow;
            document.getElementById('startCol').value = range.startCol;
            document.getElementById('endCol').value = range.endCol;
        }

        Store.setState({ sheetData: sample });
        this._runSmartDetection(true);
        this.renderGrid();

        UIController.elements.dropzone?.classList.add('hidden');
        UIController.elements.gridContainer?.classList.remove('hidden');
        UIController.showToast('success', '已載入範例預算表（含 3 處錯誤與 1 處文字型數字）');
    },

    /**
     * 切換工作表
     */
    switchSheet(sheetName) {
        ExcelParser.loadSheet(sheetName);
        const range = ExcelParser.detectDataRange();
        this.onlyErrors = false;
        Validator.reset();
        UIController.reset();
        this._setActionState({ canValidate: true, canDownload: false, success: false });

        if (range) {
            document.getElementById('headerRow').value = range.headerRow;
            document.getElementById('endRow').value = range.endRow;
            document.getElementById('startCol').value = range.startCol;
            document.getElementById('endCol').value = range.endCol;
        }

        Store.setState({ sheetData: ExcelParser.getData() });
        this._runSmartDetection(false);
        this.renderGrid();
    },

    /**
     * 執行智能偵測
     */
    _runSmartDetection(autoApply = true) {
        const data = ExcelParser.getData();
        const headerRow = parseInt(document.getElementById('headerRow')?.value, 10) || 1;
        const result = SmartDetect.analyze(data, headerRow - 1);
        UIController.showSmartDetection(result, autoApply);
    },

    /**
     * 設定驗算模式
     */
    setMode(mode) {
        this.currentMode = mode;
        UIController.selectedMode = mode;

        if (mode === 'vertical_group' || mode === 'vertical_indent') {
            if (UIController.selectedIndices.length > 1) {
                UIController.selectedIndices = [UIController.selectedIndices[0]];
            }
        }

        this.renderGrid();
    },

    /**
     * 切換「僅顯示錯誤列」
     */
    toggleErrorFilter() {
        this.onlyErrors = !this.onlyErrors;
        this.renderGrid();
        return this.onlyErrors;
    },

    /**
     * 渲染表格
     */
    renderGrid() {
        const container = document.getElementById('gridContainer');
        if (!container) return;

        const data = ExcelParser.getData();
        const settings = UIController.getSettings();
        const hRowIdx = settings.headerRow - 1;
        const headers = data?.[hRowIdx] || [];

        GridShared.renderDataGrid({
            container,
            data,
            settings,
            mode: this.currentMode,
            selectedIndices: UIController.selectedIndices,
            selectedSigns: UIController.selectedSigns,
            validator: Validator,
            onlyErrors: this.onlyErrors,
            emptyIcon: '📂',
            emptyText: '請先載入 Excel 檔案',
        });

        this._updateFormulaHint(headers);
    },

    /**
     * 僅更新欄/列選取狀態（不重繪整張表格）
     */
    updateSelectionVisuals() {
        const container = document.getElementById('gridContainer');
        const data = ExcelParser.getData();
        if (!container || !data || data.length === 0) return;

        const ok = GridShared.updateGridSelection({
            container,
            mode: this.currentMode,
            selectedIndices: UIController.selectedIndices,
            selectedSigns: UIController.selectedSigns,
        });
        if (!ok) {
            this.renderGrid();
            return;
        }
        const hRowIdx = (UIController.getSettings().headerRow || 1) - 1;
        this._updateFormulaHint(data[hRowIdx] || []);
    },

    /**
     * 即時算式預覽／操作提示
     */
    _updateFormulaHint(headers) {
        GridShared.updateFormulaHint({
            el: document.getElementById('logicHintText'),
            mode: this.currentMode,
            headers,
            selectedIndices: UIController.selectedIndices,
            selectedSigns: UIController.selectedSigns,
        });
    },

    /**
     * 綁定表格事件
     */
    _bindGridEvents(container) {
        container.addEventListener('click', (e) => {
            const el = e.target.closest('[data-action]');
            if (!el) return;

            const action = el.dataset.action;
            const col = parseInt(el.dataset.col, 10);
            const row = parseInt(el.dataset.row, 10);

            if (action === 'toggle') {
                const idx = !isNaN(col) ? col : row;

                if (this.currentMode === 'vertical_group' || this.currentMode === 'vertical_indent') {
                    UIController.selectedIndices = [idx];
                    this.updateSelectionVisuals();
                } else if (e.shiftKey && UIController.selectedIndices.length > 0) {
                    UIController.selectRange(UIController.selectedIndices[UIController.selectedIndices.length - 1], idx);
                } else {
                    UIController.toggleSelection(idx);
                }
            }
        });
    },

    /**
     * 執行驗算
     */
    runValidation() {
        const data = ExcelParser.getData();
        if (!data || data.length === 0) {
            UIController.showToast('error', '請先載入 Excel 檔案');
            return;
        }

        const settings = UIController.getSettings();

        if (['vertical_group', 'vertical_indent'].includes(this.currentMode)) {
            if (UIController.selectedIndices.length !== 1) {
                UIController.showToast('error', '請先點選名稱欄標題');
                return;
            }
        }

        if (['horizontal', 'vertical_row'].includes(this.currentMode)) {
            if (UIController.selectedIndices.length < 2) {
                UIController.showToast('error', '請至少選取 2 個欄位/列');
                return;
            }
        }

        UIController.showLoading(true);

        setTimeout(() => {
            try {
                const results = Validator.validate({
                    mode: this.currentMode,
                    sheetData: data,
                    headerRow: settings.headerRow,
                    endRow: settings.endRow,
                    startCol: settings.startCol,
                    endCol: settings.endCol,
                    selectedIndices: UIController.selectedIndices,
                    selectedSigns: UIController.selectedSigns,
                    keywords: settings.keywords,
                    sumDirection: settings.sumDirection,
                    tolerance: settings.tolerance,
                    checkGrandTotal: settings.checkGrandTotal,
                });

                this.onlyErrors = false;
                this.renderGrid();
                UIController.updateErrorPanel(results, data[settings.headerRow - 1] || []);
                this._setActionState({ canValidate: true, canDownload: results.hasErrors, success: !results.hasErrors });

                if (results.hasErrors) {
                    UIController.showToast('error', `發現 ${results.errorCount} 個錯誤`);
                } else {
                    UIController.showToast('success', '✅ 驗算成功！無錯誤');
                }
            } catch (err) {
                UIController.showToast('error', '驗算失敗：' + err.message);
            } finally {
                UIController.showLoading(false);
            }
        }, 50);
    },

    /**
     * 產生報告選項
     */
    _buildReportOptions() {
        const data = ExcelParser.getData();
        const settings = UIController.getSettings();
        const hRowIdx = settings.headerRow - 1;
        return {
            sheetData: data,
            headers: data[hRowIdx] || [],
            errors: Validator.errors,
            corrections: Validator.corrections,
            headerRowIndex: hRowIdx,
            startColIndex: settings.startCol - 1,
            endRowIndex: (settings.endRow || data.length) - 1,
            endColIndex: (settings.endCol || data[hRowIdx]?.length || 0) - 1,
        };
    },

    /**
     * 下載報告 (HTML)
     */
    downloadReport() {
        if (Validator.errors.size === 0) {
            UIController.showToast('error', '無錯誤可匯出');
            return;
        }
        ReportGenerator.download(this._buildReportOptions());
        UIController.showToast('success', 'HTML 報告已下載');
    },

    /**
     * 下載修正後的 Excel (.xlsx)
     */
    downloadExcel() {
        if (Validator.errors.size === 0) {
            UIController.showToast('error', '無錯誤可匯出');
            return;
        }
        ReportGenerator.downloadExcel(this._buildReportOptions());
        UIController.showToast('success', 'Excel 修正檔已下載');
    },

    /**
     * 重置應用程式狀態
     */
    reset() {
        this.onlyErrors = false;
        Validator.reset();
        UIController.reset();
        this._setActionState({ canValidate: this.isLoaded, canDownload: false, success: false });
        this.renderGrid();
        UIController.showToast('success', '已重置');
    },

    /**
     * 更新執行按鈕與成功橫幅狀態
     */
    _setActionState({ canValidate, canDownload, success }) {
        const btnValidate = document.getElementById('btnValidate');
        const btnDownload = document.getElementById('btnDownload');
        const btnDownloadXlsx = document.getElementById('btnDownloadXlsx');
        const banner = document.getElementById('successBanner');
        if (btnValidate) btnValidate.disabled = !canValidate;
        if (btnDownload) btnDownload.disabled = !canDownload;
        if (btnDownloadXlsx) btnDownloadXlsx.disabled = !canDownload;
        banner?.classList.toggle('hidden', !success);
    },
};

document.addEventListener('DOMContentLoaded', () => {
    App.init();
});

if (typeof module !== 'undefined' && module.exports) {
    module.exports = App;
}
