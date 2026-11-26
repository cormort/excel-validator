/**
 * SumCheck - 貼上頁應用程式 (Paste Tab)
 * 獨立運作的貼上內容驗算模組
 */

const PasteValidator = Object.create(Validator);
PasteValidator.errors = new Map();
PasteValidator.corrections = new Map();

const PasteApp = {
    isLoaded: false,
    currentMode: 'vertical_group',
    sheetData: [],
    onlyErrors: false,

    /**
     * 初始化
     */
    init() {
        PasteUIController.init();
        this.setMode('vertical_group');
        const gridContainer = document.getElementById('p-gridContainer');
        if (gridContainer) {
            this._bindGridEvents(gridContainer);
        }

        ['p-btnClearLogic', 'p-btnClearLogicToolbar'].forEach((id) => {
            document.getElementById(id)?.addEventListener('click', () => {
                PasteUIController.clearSelection();
            });
        });
        console.log('✓ PasteApp initialized');
    },

    /**
     * 解析貼上的文字為 2D 陣列
     * 保留中間空白列以維持列號對齊，並保留文字前導空白供縮排模式辨識
     */
    parseClipboardText(text) {
        if (!text || !text.trim()) return null;

        const lines = text.split(/\r\n|\n|\r/);
        while (lines.length > 0 && lines[lines.length - 1].trim() === '') {
            lines.pop();
        }
        while (lines.length > 0 && lines[0].trim() === '') {
            lines.shift();
        }
        if (lines.length === 0) return null;

        return lines.map((line) => {
            return line.split('\t').map((cell) => {
                const parsed = Validator._parseNumber(cell);
                if (!isNaN(parsed)) {
                    return parsed;
                }
                return cell.replace(/\s+$/, '');
            });
        });
    },

    /**
     * 載入貼上的資料
     */
    loadPastedData(text) {
        const data = this.parseClipboardText(text);
        if (!data || data.length === 0) {
            PasteUIController.showToast('error', '無法解析貼上的內容');
            return false;
        }

        this.sheetData = data;
        this.isLoaded = true;
        this.onlyErrors = false;
        PasteValidator.reset();
        PasteUIController.reset();
        this._setActionState({ canValidate: true, canDownload: false, success: false });
        document.getElementById('p-btnRepaste')?.classList.remove('hidden');

        const range = this._detectDataRange(data);
        if (range) {
            document.getElementById('p-headerRow').value = range.headerRow;
            document.getElementById('p-endRow').value = range.endRow;
            document.getElementById('p-startCol').value = range.startCol;
            document.getElementById('p-endCol').value = range.endCol;
        }

        this._runSmartDetection(true);
        this.renderGrid();

        PasteUIController.showToast('success', `成功載入 ${data.length} 列 × ${range?.endCol || 0} 欄`);
        return true;
    },

    /**
     * 自動偵測資料範圍
     */
    _detectDataRange(data) {
        if (!data || !data.length) return null;

        let headerRow = 1;
        const endRow = data.length;
        let endCol = 0;

        data.forEach((row) => {
            if (row?.length > endCol) endCol = row.length;
        });

        for (let r = 0; r < Math.min(10, data.length); r++) {
            const row = data[r];
            if (!row) continue;
            const nonEmpty = row.filter((c) => c !== null && c !== undefined && c !== '').length;
            if (nonEmpty >= 3) {
                headerRow = r + 1;
                break;
            }
        }

        return { headerRow, endRow, startCol: 1, endCol };
    },

    /**
     * 執行智能偵測
     */
    _runSmartDetection(autoApply = true) {
        const headerRow = parseInt(document.getElementById('p-headerRow')?.value, 10) || 1;
        if (typeof SmartDetect !== 'undefined') {
            const result = SmartDetect.analyze(this.sheetData, headerRow - 1);
            PasteUIController.showSmartDetection(result, autoApply);
        }
    },

    /**
     * 設定驗算模式
     */
    setMode(mode) {
        this.currentMode = mode;
        PasteUIController.selectedMode = mode;
        if (mode === 'vertical_group' || mode === 'vertical_indent') {
            if (PasteUIController.selectedIndices.length > 1) {
                PasteUIController.selectedIndices = [PasteUIController.selectedIndices[0]];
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
        const container = document.getElementById('p-gridContainer');
        if (!container) return;

        const data = this.sheetData;
        const settings = PasteUIController.getSettings();
        const hRowIdx = settings.headerRow - 1;
        const headers = data?.[hRowIdx] || [];

        GridShared.renderDataGrid({
            container,
            data,
            settings,
            mode: this.currentMode,
            selectedIndices: PasteUIController.selectedIndices,
            selectedSigns: PasteUIController.selectedSigns,
            validator: PasteValidator,
            onlyErrors: this.onlyErrors,
            emptyIcon: '📋',
            emptyText: '請先貼上 Excel 內容',
        });

        this._updateFormulaHint(headers);
    },

    /**
     * 僅更新欄/列選取狀態（不重繪整張表格）
     */
    updateSelectionVisuals() {
        const container = document.getElementById('p-gridContainer');
        if (!container || !this.sheetData || this.sheetData.length === 0) return;

        const ok = GridShared.updateGridSelection({
            container,
            mode: this.currentMode,
            selectedIndices: PasteUIController.selectedIndices,
            selectedSigns: PasteUIController.selectedSigns,
        });
        if (!ok) {
            this.renderGrid();
            return;
        }
        const hRowIdx = (PasteUIController.getSettings().headerRow || 1) - 1;
        this._updateFormulaHint(this.sheetData[hRowIdx] || []);
    },

    /**
     * 即時算式預覽／操作提示
     */
    _updateFormulaHint(headers) {
        GridShared.updateFormulaHint({
            el: document.getElementById('p-logicHintText'),
            mode: this.currentMode,
            headers,
            selectedIndices: PasteUIController.selectedIndices,
            selectedSigns: PasteUIController.selectedSigns,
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
                    PasteUIController.selectedIndices = [idx];
                    this.updateSelectionVisuals();
                } else if (e.shiftKey && PasteUIController.selectedIndices.length > 0) {
                    PasteUIController.selectRange(PasteUIController.selectedIndices[PasteUIController.selectedIndices.length - 1], idx);
                } else {
                    PasteUIController.toggleSelection(idx);
                }
            }
        });
    },

    /**
     * 執行驗算
     */
    runValidation() {
        if (!this.sheetData || this.sheetData.length === 0) {
            PasteUIController.showToast('error', '請先貼上資料');
            return;
        }

        const settings = PasteUIController.getSettings();

        if (['vertical_group', 'vertical_indent'].includes(this.currentMode)) {
            if (PasteUIController.selectedIndices.length !== 1) {
                PasteUIController.showToast('error', '請先點選名稱欄標題');
                return;
            }
        }

        if (['horizontal', 'vertical_row'].includes(this.currentMode)) {
            if (PasteUIController.selectedIndices.length < 2) {
                PasteUIController.showToast('error', '請至少選取 2 個欄位/列');
                return;
            }
        }

        PasteUIController.showLoading(true);

        setTimeout(() => {
            try {
                const results = PasteValidator.validate({
                    mode: this.currentMode,
                    sheetData: this.sheetData,
                    headerRow: settings.headerRow,
                    endRow: settings.endRow,
                    startCol: settings.startCol,
                    endCol: settings.endCol,
                    selectedIndices: PasteUIController.selectedIndices,
                    selectedSigns: PasteUIController.selectedSigns,
                    keywords: settings.keywords,
                    sumDirection: settings.sumDirection,
                    tolerance: settings.tolerance,
                    checkGrandTotal: settings.checkGrandTotal,
                });

                this.onlyErrors = false;
                this.renderGrid();
                PasteUIController.updateErrorPanel(results, this.sheetData[settings.headerRow - 1] || []);
                this._setActionState({ canValidate: true, canDownload: results.hasErrors, success: !results.hasErrors });

                if (results.hasErrors) {
                    PasteUIController.showToast('error', `發現 ${results.errorCount} 個錯誤`);
                } else {
                    PasteUIController.showToast('success', '✅ 驗算成功！無錯誤');
                }
            } catch (err) {
                PasteUIController.showToast('error', '驗算失敗：' + err.message);
            } finally {
                PasteUIController.showLoading(false);
            }
        }, 50);
    },

    _buildReportOptions() {
        const settings = PasteUIController.getSettings();
        const hRowIdx = settings.headerRow - 1;
        return {
            sheetData: this.sheetData,
            headers: this.sheetData[hRowIdx] || [],
            errors: PasteValidator.errors,
            corrections: PasteValidator.corrections,
            headerRowIndex: hRowIdx,
            startColIndex: settings.startCol - 1,
            endRowIndex: (settings.endRow || this.sheetData.length) - 1,
            endColIndex: (settings.endCol || this.sheetData[hRowIdx]?.length || 0) - 1,
        };
    },

    /**
     * 下載報告 (HTML)
     */
    downloadReport() {
        if (PasteValidator.errors.size === 0) {
            PasteUIController.showToast('error', '無錯誤可匯出');
            return;
        }
        ReportGenerator.download(this._buildReportOptions());
        PasteUIController.showToast('success', 'HTML 報告已下載');
    },

    /**
     * 下載修正後的 Excel (.xlsx)
     */
    downloadExcel() {
        if (PasteValidator.errors.size === 0) {
            PasteUIController.showToast('error', '無錯誤可匯出');
            return;
        }
        ReportGenerator.downloadExcel(this._buildReportOptions());
        PasteUIController.showToast('success', 'Excel 修正檔已下載');
    },

    /**
     * 重置
     */
    reset() {
        this.onlyErrors = false;
        PasteValidator.reset();
        PasteUIController.reset();
        this.sheetData = [];
        this.isLoaded = false;
        this._setActionState({ canValidate: false, canDownload: false, success: false });
        document.getElementById('p-btnRepaste')?.classList.add('hidden');
        this.renderGrid();
        PasteUIController.showToast('success', '已重置');
    },

    /**
     * 更新執行按鈕與成功橫幅狀態
     */
    _setActionState({ canValidate, canDownload, success }) {
        const btnValidate = document.getElementById('p-btnValidate');
        const btnDownload = document.getElementById('p-btnDownload');
        const btnDownloadXlsx = document.getElementById('p-btnDownloadXlsx');
        const banner = document.getElementById('p-successBanner');
        if (btnValidate) btnValidate.disabled = !canValidate;
        if (btnDownload) btnDownload.disabled = !canDownload;
        if (btnDownloadXlsx) btnDownloadXlsx.disabled = !canDownload;
        banner?.classList.toggle('hidden', !success);
    },
};
