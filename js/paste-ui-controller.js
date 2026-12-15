/**
 * SumCheck - 貼上頁 UI 控制器 (Paste Tab)
 * 獨立於 UIController，管理貼上頁的 UI 互動
 */

const PasteUIController = {
    selectedMode: 'vertical_group',
    selectedIndices: [],
    selectedSigns: new Map(),
    currentErrorIndex: 0,
    recommendedMode: null,

    elements: {},

    /**
     * 初始化
     */
    init() {
        this._cacheElements();
        this._restoreSavedConfig();
        this._bindEvents();
        this._updateUIForMode(this.selectedMode);
    },

    _restoreSavedConfig() {
        const saved = typeof GridShared !== 'undefined' ? GridShared.loadSavedConfig() : null;
        if (!saved) return;
        if (saved.keyword1 !== undefined && this.elements.keyword1) this.elements.keyword1.value = saved.keyword1;
        if (saved.keyword2 !== undefined && this.elements.keyword2) this.elements.keyword2.value = saved.keyword2;
        if (saved.sumDirection && this.elements.sumDirection) this.elements.sumDirection.value = saved.sumDirection;
        if (saved.tolerance !== undefined && this.elements.tolerance) this.elements.tolerance.value = saved.tolerance;
        if (saved.checkGrandTotal !== undefined && this.elements.checkGrandTotal) {
            this.elements.checkGrandTotal.checked = !!saved.checkGrandTotal;
        }
    },

    _persistConfig() {
        if (typeof GridShared === 'undefined') return;
        GridShared.saveConfig({
            keyword1: this.elements.keyword1?.value ?? '',
            keyword2: this.elements.keyword2?.value ?? '',
            sumDirection: this.elements.sumDirection?.value ?? 'top',
            tolerance: this.elements.tolerance?.value ?? '1',
            checkGrandTotal: !!this.elements.checkGrandTotal?.checked,
        });
    },

    /**
     * 快取 DOM
     */
    _cacheElements() {
        this.elements = {
            // 貼上區
            pasteArea: document.getElementById('p-pasteArea'),
            pasteInput: document.getElementById('p-pasteInput'),
            btnRepaste: document.getElementById('p-btnRepaste'),

            // 工具列
            calcMode: document.getElementById('p-calcMode'),
            btnRangeConfig: document.getElementById('p-btnRangeConfig'),
            btnLogicConfig: document.getElementById('p-btnLogicConfig'),
            btnValidate: document.getElementById('p-btnValidate'),
            btnDownload: document.getElementById('p-btnDownload'),
            btnDownloadXlsx: document.getElementById('p-btnDownloadXlsx'),
            btnReset: document.getElementById('p-btnReset'),
            btnModeHelp: document.getElementById('p-btnModeHelp'),

            // 配置面板
            rangeConfigPanel: document.getElementById('p-rangeConfigPanel'),
            logicConfigPanel: document.getElementById('p-logicConfigPanel'),

            // 模式說明
            modeHelpPanel: document.getElementById('p-modeHelpPanel'),
            btnCloseModeHelp: document.getElementById('p-btnCloseModeHelp'),
            modeCards: document.querySelectorAll('#paste-page .mode-card'),

            // 範圍設定
            headerRow: document.getElementById('p-headerRow'),
            endRow: document.getElementById('p-endRow'),
            startCol: document.getElementById('p-startCol'),
            endCol: document.getElementById('p-endCol'),

            // 關鍵字與進階邏輯設定
            logicPreset: document.getElementById('p-logicPreset'),
            keyword1: document.getElementById('p-keyword1'),
            keyword2: document.getElementById('p-keyword2'),
            sumDirection: document.getElementById('p-sumDirection'),
            sumDirectionGroup: document.getElementById('p-sumDirectionGroup'),
            tolerance: document.getElementById('p-tolerance'),
            checkGrandTotal: document.getElementById('p-checkGrandTotal'),
            checkGrandTotalGroup: document.getElementById('p-checkGrandTotalGroup'),

            // 智能偵測
            smartDetectPanel: document.getElementById('p-smartDetectPanel'),
            smartDetectResult: document.getElementById('p-smartDetectResult'),
            btnApplyRecommend: document.getElementById('p-btnApplyRecommend'),
            btnDismissSmartDetect: document.getElementById('p-btnDismissSmartDetect'),

            // 表格
            gridContainer: document.getElementById('p-gridContainer'),

            // 操作提示
            logicHint: document.getElementById('p-logicHint'),
            logicHintText: document.getElementById('p-logicHintText'),

            // 錯誤面板
            errorPanel: document.getElementById('p-errorPanel'),
            errorCount: document.getElementById('p-errorCount'),
            errorDiff: document.getElementById('p-errorDiff'),
            errorList: document.getElementById('p-errorList'),
            btnFilterErrors: document.getElementById('p-btnFilterErrors'),
            btnPrevError: document.getElementById('p-btnPrevError'),
            btnNextError: document.getElementById('p-btnNextError'),

            // 載入中
            loadingOverlay: document.getElementById('p-loadingOverlay'),

            // Toast (共用主頁的 toast container)
            toastContainer: document.getElementById('toastContainer'),
        };
    },

    /**
     * 綁定事件
     */
    _bindEvents() {
        // 貼上事件
        this.elements.pasteInput?.addEventListener('paste', (e) => {
            setTimeout(() => {
                const text = this.elements.pasteInput.value;
                if (text && text.trim()) {
                    const success = PasteApp.loadPastedData(text);
                    if (success) {
                        // 隱藏貼上區，顯示表格
                        this.elements.pasteArea?.classList.add('hidden');
                        this.elements.gridContainer?.classList.remove('hidden');
                    }
                }
            }, 50);
        });

        // 載入範例報表：轉成 TSV 走與貼上相同的路徑
        document.getElementById('p-btnLoadSample')?.addEventListener('click', () => {
            const tsv = GridShared.SAMPLE_DATA.map((row) => row.join('\t')).join('\n');
            if (PasteApp.loadPastedData(tsv)) {
                this.elements.pasteArea?.classList.add('hidden');
                this.elements.gridContainer?.classList.remove('hidden');
            }
        });

        // 重新貼上
        this.elements.btnRepaste?.addEventListener('click', () => {
            PasteApp.reset();
            this.elements.pasteArea?.classList.remove('hidden');
            this.elements.gridContainer?.classList.add('hidden');
            this.elements.pasteInput.value = '';
            this.elements.pasteInput.focus();
        });

        // 模式選擇
        this.elements.calcMode?.addEventListener('change', (e) => {
            this.selectMode(e.target.value);
        });

        // Toggle 配置面板
        this.elements.btnRangeConfig?.addEventListener('click', () => {
            this._togglePanel('p-rangeConfigPanel');
            this.elements.btnRangeConfig.classList.toggle('active');
        });

        this.elements.btnLogicConfig?.addEventListener('click', () => {
            this._togglePanel('p-logicConfigPanel');
            this.elements.btnLogicConfig.classList.toggle('active');
        });

        // 模式說明
        this.elements.btnModeHelp?.addEventListener('click', () => {
            this.elements.modeHelpPanel?.classList.toggle('hidden');
            this.elements.modeCards?.forEach(card => {
                card.classList.toggle('selected', card.dataset.mode === this.selectedMode);
            });
        });

        this.elements.btnCloseModeHelp?.addEventListener('click', () => {
            this.elements.modeHelpPanel?.classList.add('hidden');
        });

        // 模式卡片點擊
        this.elements.modeCards?.forEach(card => {
            card.addEventListener('click', () => {
                const mode = card.dataset.mode;
                if (mode) {
                    this.selectMode(mode);
                    this.elements.calcMode.value = mode;
                    this.elements.modeHelpPanel?.classList.add('hidden');
                    this.showToast('success', `已切換至：${card.querySelector('.mode-card-title').textContent}`);
                }
            });
        });

        // 驗算
        this.elements.btnValidate?.addEventListener('click', () => {
            PasteApp.runValidation();
        });

        // 下載報告 (HTML & Excel)
        this.elements.btnDownload?.addEventListener('click', () => {
            PasteApp.downloadReport();
        });
        this.elements.btnDownloadXlsx?.addEventListener('click', () => {
            PasteApp.downloadExcel();
        });

        // 重置
        this.elements.btnReset?.addEventListener('click', () => {
            PasteApp.reset();
            this.elements.pasteArea?.classList.remove('hidden');
            this.elements.gridContainer?.classList.add('hidden');
            this.elements.pasteInput.value = '';
        });

        // 錯誤導航與篩選
        this.elements.btnPrevError?.addEventListener('click', () => {
            this.navigateError('prev');
        });
        this.elements.btnNextError?.addEventListener('click', () => {
            this.navigateError('next');
        });
        this.elements.btnFilterErrors?.addEventListener('click', () => {
            const active = PasteApp.toggleErrorFilter();
            this.elements.btnFilterErrors?.classList.toggle('active', active);
        });

        // 範圍設定變更：清除舊錯誤並重繪，標題列變更時重跑智能偵測
        ['p-headerRow', 'p-endRow', 'p-startCol', 'p-endCol'].forEach(id => {
            document.getElementById(id)?.addEventListener('change', () => {
                PasteValidator.reset();
                this.currentErrorIndex = 0;
                this.elements.errorPanel?.classList.add('hidden');
                this.elements.btnFilterErrors?.classList.remove('active');
                PasteApp.onlyErrors = false;
                PasteApp._setActionState({ canValidate: PasteApp.isLoaded, canDownload: false, success: false });
                if (id === 'p-headerRow' && PasteApp.isLoaded) PasteApp._runSmartDetection(false);
                PasteApp.renderGrid();
            });
        });

        // 預設範本與設定儲存
        this.elements.logicPreset?.addEventListener('change', (e) => {
            const preset = GridShared?.PRESETS?.[e.target.value];
            if (!preset) return;
            if (this.elements.keyword1) this.elements.keyword1.value = preset.keyword1;
            if (this.elements.keyword2) this.elements.keyword2.value = preset.keyword2;
            if (this.elements.sumDirection) this.elements.sumDirection.value = preset.sumDirection;
            this._persistConfig();
        });

        ['p-keyword1', 'p-keyword2', 'p-sumDirection', 'p-tolerance', 'p-checkGrandTotal'].forEach(id => {
            document.getElementById(id)?.addEventListener('change', () => this._persistConfig());
        });

        // 套用與關閉智能推薦
        this.elements.btnApplyRecommend?.addEventListener('click', () => {
            if (this.recommendedMode) {
                this.selectMode(this.recommendedMode);
                this.elements.calcMode.value = this.recommendedMode;
                this._autoSelectNameCol();
            }
        });
        this.elements.btnDismissSmartDetect?.addEventListener('click', () => {
            this.elements.smartDetectPanel?.classList.add('hidden');
        });
    },

    /**
     * Toggle 面板
     */
    _togglePanel(panelId) {
        const panel = document.getElementById(panelId);
        if (panel) panel.classList.toggle('hidden');
    },

    /**
     * 選擇模式
     */
    selectMode(mode) {
        this.selectedMode = mode;
        this._updateUIForMode(mode);
        if (mode === 'vertical_group' || mode === 'vertical_indent') {
            this.selectedIndices = [];
        }
        PasteApp.setMode(mode);
    },

    /**
     * 根據模式更新 UI
     */
    _updateUIForMode(mode) {
        const isKeywordMode = ['vertical_group', 'horizontal_group'].includes(mode);
        const isManualMode = ['horizontal', 'vertical_row'].includes(mode);

        if (this.elements.btnLogicConfig) {
            this.elements.btnLogicConfig.style.display = '';
        }
        if (this.elements.sumDirectionGroup) {
            this.elements.sumDirectionGroup.style.display = mode === 'vertical_group' ? '' : 'none';
        }
        if (this.elements.checkGrandTotalGroup) {
            this.elements.checkGrandTotalGroup.style.display = mode === 'vertical_group' ? '' : 'none';
        }
        const needsNameCol = ['vertical_group', 'vertical_indent'].includes(mode);
        if (this.elements.logicHint) {
            if ((isManualMode || needsNameCol) && PasteApp.isLoaded) {
                this.elements.logicHint.classList.remove('hidden');
            } else {
                this.elements.logicHint.classList.add('hidden');
            }
        }
    },

    _autoSelectNameCol() {
        const col = this._recommendedTextCol;
        if (
            col !== undefined &&
            col !== null &&
            ['vertical_group', 'vertical_indent'].includes(this.selectedMode) &&
            this.selectedIndices.length === 0
        ) {
            this.selectedIndices = [col];
            PasteApp.updateSelectionVisuals();
        }
    },

    /**
     * 顯示智能偵測
     */
    showSmartDetection(result, autoApply = true) {
        const panel = this.elements.smartDetectPanel;
        if (!panel) return;

        if (!result || result.confidence < 30) {
            panel.classList.add('hidden');
            return;
        }

        this.recommendedMode = result.mode;
        this._recommendedTextCol = result.analysis?.textCols?.[0] ?? null;
        const modeInfo = SmartDetect.getModeInfo(result.mode);
        const reasonStr = result.reasons.join('、');

        panel.classList.remove('hidden', 'is-applied');
        if (this.elements.btnApplyRecommend) {
            this.elements.btnApplyRecommend.classList.remove('hidden');
        }

        if (this.elements.smartDetectResult) {
            this.elements.smartDetectResult.textContent = `${modeInfo.name} (${result.confidence}% 信心度) - ${reasonStr}`;
        }

        if (autoApply && result.confidence >= 70) {
            this.selectMode(result.mode);
            this.elements.calcMode.value = result.mode;
            this._autoSelectNameCol();
            panel.classList.add('is-applied');
            if (this.elements.btnApplyRecommend) {
                this.elements.btnApplyRecommend.classList.add('hidden');
            }
            if (this.elements.smartDetectResult) {
                this.elements.smartDetectResult.textContent = `已自動套用「${modeInfo.name}」（${reasonStr}）`;
            }
            this.showToast('success', `智能推薦已套用：${modeInfo.name}`);
        }
    },

    /**
     * 更新錯誤面板
     */
    updateErrorPanel(results, headers = []) {
        const panel = this.elements.errorPanel;
        if (!panel) return;

        if (!results.hasErrors) {
            panel.classList.add('hidden');
            if (this.elements.errorList) this.elements.errorList.innerHTML = '';
            return;
        }

        panel.classList.remove('hidden');
        this.elements.btnFilterErrors?.classList.remove('active');
        if (this.elements.errorCount) this.elements.errorCount.textContent = results.errorCount;
        if (this.elements.errorDiff) {
            const diff = results.totalDiff;
            this.elements.errorDiff.textContent = (diff >= 0 ? '+' : '') + diff.toLocaleString();
        }

        if (this.elements.errorList) {
            const list = this.elements.errorList;
            list.innerHTML = '';
            results.errorList.forEach((err, idx) => {
                const item = document.createElement('button');
                item.type = 'button';
                item.className = 'error-list-item';
                const colName = typeof ReportGenerator !== 'undefined'
                    ? ReportGenerator._getCellName(err.row, err.col)
                    : `R${err.row + 1}C${err.col + 1}`;
                const headerLabel = headers[err.col] ? ` (${headers[err.col]})` : '';

                const loc = document.createElement('span');
                loc.className = 'error-list-loc';
                loc.textContent = `${colName}${headerLabel}`;

                const msg = document.createElement('span');
                msg.className = 'error-list-msg';
                msg.textContent = err.message;

                item.appendChild(loc);
                item.appendChild(msg);
                item.addEventListener('click', () => {
                    this.currentErrorIndex = idx;
                    const cell = document.querySelector(`#paste-page [data-row="${err.row}"][data-col="${err.col}"]`);
                    if (cell) {
                        cell.scrollIntoView({ behavior: 'smooth', block: 'center', inline: 'center' });
                        cell.classList.add('highlight');
                        setTimeout(() => cell.classList.remove('highlight'), 2000);
                    }
                });
                list.appendChild(item);
            });
        }
    },

    /**
     * 導航錯誤
     */
    navigateError(direction) {
        const errors = Array.from(PasteValidator.errors.values());
        if (errors.length === 0) return;

        if (direction === 'next') {
            this.currentErrorIndex = (this.currentErrorIndex + 1) % errors.length;
        } else {
            this.currentErrorIndex = (this.currentErrorIndex - 1 + errors.length) % errors.length;
        }

        const error = errors[this.currentErrorIndex];
        const cell = document.querySelector(`#paste-page [data-row="${error.row}"][data-col="${error.col}"]`);
        if (cell) {
            cell.scrollIntoView({ behavior: 'smooth', block: 'center', inline: 'center' });
            cell.classList.add('highlight');
            setTimeout(() => cell.classList.remove('highlight'), 2000);
        }
    },

    /**
     * 切換選取
     */
    toggleSelection(index) {
        const pos = this.selectedIndices.indexOf(index);
        const isTarget =
            pos > -1 &&
            pos === this.selectedIndices.length - 1 &&
            this.selectedIndices.length > 1;

        if (pos === -1) {
            this.selectedIndices.push(index);
            this.selectedSigns.set(index, 1);
        } else if (isTarget || this.selectedSigns.get(index) === -1) {
            // 結果欄再點取消；減項再點取消（循環：+ → − → 取消）
            this.selectedIndices.splice(pos, 1);
            this.selectedSigns.delete(index);
        } else {
            this.selectedSigns.set(index, -1);
        }
        PasteApp.updateSelectionVisuals();
    },

    /**
     * 清除所有選取
     */
    clearSelection() {
        this.selectedIndices = [];
        this.selectedSigns.clear();
        PasteApp.updateSelectionVisuals();
    },

    /**
     * 範圍選取（Shift+點擊）：從錨點到目標間未選的全部補為加項，點擊的排最後
     */
    selectRange(anchor, to) {
        const [lo, hi] = anchor < to ? [anchor, to] : [to, anchor];
        for (let i = lo; i <= hi; i++) {
            if (i === to || this.selectedIndices.includes(i)) continue;
            this.selectedIndices.push(i);
            this.selectedSigns.set(i, 1);
        }
        if (!this.selectedIndices.includes(to)) {
            this.selectedIndices.push(to);
            this.selectedSigns.set(to, 1);
        }
        PasteApp.updateSelectionVisuals();
    },

    /**
     * Loading
     */
    showLoading(show) {
        this.elements.loadingOverlay?.classList.toggle('hidden', !show);
    },

    /**
     * Toast (共用主頁容器)
     */
    showToast(type, message, duration = 3000) {
        GridShared.showToast(this.elements.toastContainer, type, message, duration);
    },

    /**
     * 重置
     */
    reset() {
        this.selectedIndices = [];
        this.selectedSigns.clear();
        this.currentErrorIndex = 0;
        this.elements.errorPanel?.classList.add('hidden');
        this.elements.btnFilterErrors?.classList.remove('active');
        if (this.elements.errorList) this.elements.errorList.innerHTML = '';
    },

    /**
     * 取得設定值
     */
    getSettings() {
        const tolVal = parseFloat(this.elements.tolerance?.value);
        return {
            mode: this.selectedMode,
            headerRow: parseInt(this.elements.headerRow?.value, 10) || 1,
            endRow: parseInt(this.elements.endRow?.value, 10) || null,
            startCol: parseInt(this.elements.startCol?.value, 10) || 1,
            endCol: parseInt(this.elements.endCol?.value, 10) || null,
            keywords: {
                trigger: (this.elements.keyword1?.value || '').split(/[,，]/).map(k => k.trim()).filter(k => k),
                exclude: (this.elements.keyword2?.value || '').split(/[,，]/).map(k => k.trim()).filter(k => k),
            },
            sumDirection: this.elements.sumDirection?.value || 'top',
            tolerance: !isNaN(tolVal) && tolVal >= 0 ? tolVal : 1.0,
            checkGrandTotal: !!this.elements.checkGrandTotal?.checked,
            selectedIndices: this.selectedIndices,
            selectedSigns: this.selectedSigns,
        };
    },
};
