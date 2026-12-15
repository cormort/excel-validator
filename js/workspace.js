/**
 * SumCheck - 統一工作區模組
 * 檔案模式 (type='file') 與貼上模式 (type='paste') 共用同一套模板、狀態與驗算流程
 */

class Workspace {
  constructor({ root, type, toastContainer, onOpenModeHelp }) {
    this.root = root;
    this.type = type; // 'file' | 'paste'
    this.toastContainer = toastContainer;
    this.onOpenModeHelp = onOpenModeHelp;

    // 獨立的驗算器實例，避免兩分頁互相污染
    this.validator = Object.create(Validator);
    this.validator.errors = new Map();
    this.validator.corrections = new Map();

    // 狀態
    this.sheetData = [];
    this.isLoaded = false;
    this.currentMode = 'vertical_group';
    this.selectedIndices = [];
    this.selectedSigns = new Map();
    this.onlyErrors = false;
    this.currentErrorIndex = -1;
    this.errorPanelCollapsed = false;
    this.recommendedMode = null;
    this.recommendedTextCol = null;
    this.recommendedReasons = '';

    this._renderTemplate();
    this._cacheElements();
    this.syncConfigFromStorage();
    this._bindEvents();
    this._updateUIForMode(this.currentMode);
  }

  /**
   * 產生單一來源的工作區 DOM（消除兩分頁 HTML 重複與文案分歧）
   */
  _renderTemplate() {
    const isFile = this.type === 'file';
    const leftActionHtml = isFile
      ? `
        <button type="button" class="btn btn-primary" data-ref="btnLoadFile">
          <span>📁</span> 載入 Excel
        </button>
        <input type="file" data-ref="fileInput" accept=".xlsx,.xls,.ods,.csv" style="display: none" />
        <button type="button" class="btn btn-outline hidden" data-ref="btnHome" title="清除目前資料，回到載入畫面">
          <span>🏠</span> 回到初始畫面
        </button>
        <div class="input-group" data-ref="sheetGroup" style="display: none">
          <select class="select" data-ref="sheetSelector" aria-label="選擇工作表"></select>
        </div>
      `
      : `
        <button type="button" class="btn btn-primary hidden" data-ref="btnRepaste">
          <span>📋</span> 重新貼上
        </button>
      `;

    const emptyStateHtml = isFile
      ? `
        <div class="upload-dropzone" data-ref="dropzone">
          <div class="upload-icon">📂</div>
          <div class="upload-title">拖曳 Excel 檔案至此處</div>
          <div class="upload-hint">
            或點擊「載入 Excel」按鈕選取檔案（支援 .xlsx, .xls, .ods, .csv）
          </div>
          <div class="dropzone-actions">
            <button type="button" class="btn btn-outline btn-sm" data-ref="btnLoadSample">
              📊 載入範例報表試用
            </button>
          </div>
        </div>
      `
      : `
        <div class="paste-dropzone" data-ref="pasteArea">
          <textarea
            class="paste-textarea"
            data-ref="pasteInput"
            placeholder="在此貼上 Excel 複製的內容 (Ctrl+V / Cmd+V)&#10;提示：在 Excel 中選取範圍 → 複製 → 貼上即可自動解析，或編輯後點「解析並載入」"
            rows="14"
          ></textarea>
          <div class="dropzone-actions paste-actions">
            <button type="button" class="btn btn-primary btn-sm" data-ref="btnParsePaste">
              📥 解析並載入
            </button>
            <button type="button" class="btn btn-outline btn-sm" data-ref="btnLoadSample">
              📊 載入範例報表試用
            </button>
          </div>
        </div>
      `;

    const dropOverlayHtml = isFile
      ? `
        <div class="drop-overlay" data-ref="dropOverlay">
          <div class="drop-overlay-icon">📂</div>
          <div class="drop-overlay-text">放開滑鼠以載入檔案</div>
        </div>
      `
      : '';

    this.root.innerHTML = `
      <!-- Toolbar -->
      <div class="toolbar">
        <div class="toolbar-group">
          ${leftActionHtml}
        </div>

        <div class="toolbar-group">
          <label class="toolbar-label">驗算模式</label>
          <select class="select select-mode" data-ref="calcMode" aria-label="驗算模式">
            <option value="vertical_group">↕️ 縱向・關鍵字分組（預算表）</option>
            <option value="vertical_indent">↕️ 縱向・縮排分層（階層結構）</option>
            <option value="horizontal_group">↔️ 橫向・關鍵字分組（一般報表）</option>
            <option value="horizontal">↔️ 橫向・手動選欄（A±B=C）</option>
            <option value="vertical_row">↕️ 縱向・手動選列（A±B=C）</option>
          </select>
          <button type="button" class="btn btn-ghost btn-icon-sm" data-ref="btnModeHelp" title="查看模式說明" aria-label="查看模式說明">
            ❓
          </button>
        </div>

        <div class="toolbar-group">
          <button type="button" class="btn btn-outline btn-toggle" data-ref="btnRangeConfig" title="設定資料讀取的範圍" aria-expanded="false">
            <span>📐</span> 設定範圍
          </button>
          <button type="button" class="btn btn-outline btn-toggle" data-ref="btnLogicConfig" title="設定關鍵字與加總邏輯" aria-expanded="false">
            <span>🔑</span> 設定邏輯
          </button>
        </div>

        <div class="toolbar-group toolbar-actions">
          <button type="button" class="btn btn-success" data-ref="btnValidate" title="開始執行驗算 (Ctrl/Cmd + Enter)" disabled>
            <span>✓</span> 執行驗算
          </button>
          <button type="button" class="btn btn-danger" data-ref="btnDownload" title="下載 HTML 錯誤報告" disabled>
            <span>📑</span> 下載報告
          </button>
          <button type="button" class="btn btn-outline" data-ref="btnDownloadXlsx" title="下載修正後的 Excel (.xlsx)" disabled>
            <span>📥</span> 下載 Excel
          </button>
        </div>

        <div class="toolbar-group toolbar-reset">
          <button type="button" class="btn btn-outline" data-ref="btnReset" title="清除選取與驗算結果">
            <span>↺</span> 重置
          </button>
        </div>
      </div>

      <!-- 配置面板：範圍設定 -->
      <div class="config-panel hidden" data-ref="rangeConfigPanel">
        <div class="config-row">
          <div class="input-group">
            <label class="input-label">標題列號</label>
            <input type="number" class="input input-narrow" data-ref="headerRow" value="1" min="1" />
          </div>
          <div class="input-group">
            <label class="input-label">結束列號 (自動=空)</label>
            <input type="number" class="input input-narrow" data-ref="endRow" placeholder="自動" min="1" />
          </div>
          <div class="input-group">
            <label class="input-label">起始欄 (如 A)</label>
            <input type="text" class="input input-narrow" data-ref="startCol" value="A" autocapitalize="characters" spellcheck="false" />
          </div>
          <div class="input-group">
            <label class="input-label">結束欄 (自動=空)</label>
            <input type="text" class="input input-narrow" data-ref="endCol" placeholder="自動" autocapitalize="characters" spellcheck="false" />
          </div>
        </div>
        <div class="range-error hidden" data-ref="rangeError" role="alert"></div>
      </div>

      <!-- 配置面板：邏輯設定 -->
      <div class="config-panel hidden" data-ref="logicConfigPanel">
        <div class="config-row">
          <div class="input-group" data-ref="presetGroup">
            <label class="input-label">報表範本</label>
            <select class="select" data-ref="logicPreset">
              <option value="">自訂</option>
              <option value="budget">預算表（主管/小計・在上方）</option>
              <option value="accounting">會計報表（小計・在下方）</option>
              <option value="general">一般報表（Subtotal/Total）</option>
            </select>
          </div>
          <div class="input-group input-group-grow" data-ref="keyword1Group">
            <label class="input-label">關鍵字 1 (觸發結算)</label>
            <input type="text" class="input" data-ref="keyword1" value="主管, 小計, 核定" placeholder="以逗號分隔" />
          </div>
          <div class="input-group input-group-grow" data-ref="keyword2Group">
            <label class="input-label">關鍵字 2 (排除忽略)</label>
            <input type="text" class="input" data-ref="keyword2" value="合計, 總計" placeholder="以逗號分隔" />
          </div>
          <div class="input-group" data-ref="sumDirectionGroup">
            <label class="input-label">加總位置 (重要!)</label>
            <select class="select" data-ref="sumDirection">
              <option value="top">⬆️ 加總在上方 (歸戶式)</option>
              <option value="bottom">⬇️ 加總在下方 (會計式)</option>
            </select>
          </div>
          <div class="input-group">
            <label class="input-label">容差值</label>
            <input
              type="number"
              class="input input-narrow"
              data-ref="tolerance"
              value="1"
              min="0"
              step="any"
              title="允許的誤差範圍（0 = 嚴格比對，0.01 = 允許小數誤差）"
            />
          </div>
          <div class="input-group" data-ref="checkGrandTotalGroup">
            <label class="input-label">二階總計</label>
            <label class="logic-checkbox">
              <input type="checkbox" data-ref="checkGrandTotal" />
              <span>驗算合計／總計</span>
            </label>
          </div>
        </div>
      </div>

      <!-- 智能偵測提示 -->
      <div class="smart-detect-bar hidden" data-ref="smartDetectPanel">
        <span class="smart-detect-icon">🤖</span>
        <span class="smart-detect-text">智能推薦：</span>
        <span class="smart-detect-result" data-ref="smartDetectResult"></span>
        <button type="button" class="btn btn-sm btn-primary" data-ref="btnApplyRecommend">
          套用
        </button>
        <button type="button" class="btn btn-ghost btn-icon-sm" data-ref="btnDismissSmartDetect" title="關閉提示" aria-label="關閉提示">
          ✕
        </button>
      </div>

      <!-- Main Content -->
      <main class="main-content">
        ${emptyStateHtml}

        <!-- 驗算成功橫幅 -->
        <div class="success-banner hidden" data-ref="successBanner">
          <span>✅</span><span>驗算完成，未發現錯誤</span>
        </div>

        <!-- 引導與互動式算式條（固定在表格上方，捲動時常駐可見） -->
        <div class="logic-hint hidden" data-ref="logicHint">
          <span class="hint-icon">💡</span>
          <div class="formula-bar-content" data-ref="formulaContent"></div>
          <div class="formula-bar-actions">
            <button type="button" class="btn btn-outline btn-sm hidden" data-ref="btnClearLogic">
              ✕ 清除選取
            </button>
            <button type="button" class="btn btn-success btn-sm" data-ref="btnQuickValidate">
              ✓ 執行驗算
            </button>
          </div>
        </div>

        <!-- 資料表格 -->
        <div class="grid-container hidden" data-ref="gridContainer">
          <div class="grid-placeholder">
            <div class="grid-placeholder-icon">${isFile ? '📂' : '📋'}</div>
            <div>${isFile ? '請先載入 Excel 檔案' : '請先貼上 Excel 內容'}</div>
          </div>
        </div>
      </main>

      <!-- Error Panel (Floating & Collapsible) -->
      <div class="error-panel hidden" data-ref="errorPanel">
        <div class="error-panel-header">
          <span class="error-panel-icon">⚠️</span>
          <span class="error-panel-title">發現 <strong data-ref="errorCount">0</strong> 個錯誤<span data-ref="warningCountText"></span></span>
          <div class="error-panel-header-actions">
            <button type="button" class="btn btn-outline btn-sm btn-filter-errors" data-ref="btnFilterErrors" title="切換只顯示有錯誤的列">
              只看錯誤列
            </button>
            <button type="button" class="btn btn-ghost btn-icon-xs" data-ref="btnToggleErrorPanel" title="收合錯誤面板" aria-label="收合或展開錯誤面板" aria-expanded="true">
              ▾
            </button>
          </div>
        </div>
        <div class="error-panel-body" data-ref="errorPanelBody">
          <div class="error-stat">
            <span class="error-stat-label" data-ref="errorDiffLabel">差異總額</span>
            <span class="error-stat-value" data-ref="errorDiff">0</span>
          </div>
          <div class="error-stat error-stat-sub hidden" data-ref="errorNetDiffRow">
            <span class="error-stat-label">淨差額（正負抵銷）</span>
            <span class="error-stat-value" data-ref="errorNetDiff">0</span>
          </div>
          <div class="error-list-scroll" data-ref="errorList"></div>
          <div class="error-nav">
            <button type="button" class="btn btn-outline btn-sm" data-ref="btnPrevError">
              ← 上一個
            </button>
            <span class="error-nav-pos" data-ref="errorNavPos"></span>
            <button type="button" class="btn btn-outline btn-sm" data-ref="btnNextError">
              下一個 →
            </button>
          </div>
        </div>
      </div>

      ${dropOverlayHtml}

      <!-- Loading Overlay -->
      <div class="loading-overlay hidden" data-ref="loadingOverlay">
        <div class="loading-spinner"></div>
        <div class="loading-text">處理中...</div>
      </div>
    `;
  }

  _cacheElements() {
    this.el = {};
    this.root.querySelectorAll('[data-ref]').forEach((node) => {
      this.el[node.dataset.ref] = node;
    });
  }

  /**
   * 從 localStorage 同步邏輯與容差設定（切換分頁時也會呼叫）
   */
  syncConfigFromStorage() {
    const saved = GridShared.loadSavedConfig() || {};
    if (saved.keyword1 !== undefined && this.el.keyword1) this.el.keyword1.value = saved.keyword1;
    if (saved.keyword2 !== undefined && this.el.keyword2) this.el.keyword2.value = saved.keyword2;
    if (saved.sumDirection && this.el.sumDirection) this.el.sumDirection.value = saved.sumDirection;
    if (saved.tolerance !== undefined && this.el.tolerance) this.el.tolerance.value = saved.tolerance;
    if (saved.checkGrandTotal !== undefined && this.el.checkGrandTotal) {
      this.el.checkGrandTotal.checked = !!saved.checkGrandTotal;
    }
    this._syncPresetLabel();
  }

  /**
   * 邏輯設定改了：舊的驗算結果已不對應，清掉並重繪
   */
  _onLogicChanged() {
    if (!this.isLoaded) return;
    this._clearValidationState();
    this.renderGrid();
  }

  /**
   * 報表範本下拉跟著目前關鍵字走：符合某範本就顯示它，否則顯示「自訂」
   */
  _syncPresetLabel() {
    if (!this.el.logicPreset) return;
    const norm = (v) => (v || '').split(/[,，]/).map((k) => k.trim()).filter(Boolean).join(',');
    const match = Object.entries(GridShared.PRESETS).find(([, p]) =>
      norm(p.keyword1) === norm(this.el.keyword1?.value) &&
      norm(p.keyword2) === norm(this.el.keyword2?.value) &&
      p.sumDirection === this.el.sumDirection?.value);
    this.el.logicPreset.value = match ? match[0] : '';
  }

  _persistConfig() {
    GridShared.saveConfig({
      keyword1: this.el.keyword1?.value ?? '',
      keyword2: this.el.keyword2?.value ?? '',
      sumDirection: this.el.sumDirection?.value ?? 'top',
      tolerance: this.el.tolerance?.value ?? '1',
      checkGrandTotal: !!this.el.checkGrandTotal?.checked,
    });
  }

  _bindEvents() {
    // 檔案模式專屬事件
    if (this.type === 'file') {
      this.el.btnLoadFile?.addEventListener('click', () => this.el.fileInput?.click());
      this.el.btnHome?.addEventListener('click', () => this.returnToStart());
      this.el.fileInput?.addEventListener('change', (e) => {
        const file = e.target.files?.[0];
        if (file) {
          this._handleFileUpload(file);
        }
        // 允許修改原檔後重新上傳同一檔名
        e.target.value = '';
      });
      this.el.sheetSelector?.addEventListener('change', (e) => this.switchSheet(e.target.value));
      this._setupDropzone();
    } else {
      // 貼上模式專屬事件
      this.el.pasteInput?.addEventListener('paste', () => {
        setTimeout(() => {
          const text = this.el.pasteInput?.value || '';
          if (text.trim()) {
            this.loadPastedData(text);
          }
        }, 30);
      });
      this.el.btnParsePaste?.addEventListener('click', () => {
        const text = this.el.pasteInput?.value || '';
        if (!text.trim()) {
          this.showToast('error', '請先貼上或輸入表格內容');
          this.el.pasteInput?.focus();
          return;
        }
        this.loadPastedData(text);
      });
      this.el.btnRepaste?.addEventListener('click', () => this.returnToStart());
    }

    // 載入範例報表
    this.el.btnLoadSample?.addEventListener('click', (e) => {
      e.stopPropagation();
      this.loadSampleData();
    });

    // 驗算模式與說明
    this.el.calcMode?.addEventListener('change', (e) => {
      // 正在看範例時切換模式，直接換成該模式的範例
      if (this.isSample) this.loadSampleData(e.target.value);
      else this.setMode(e.target.value);
    });
    this.el.btnModeHelp?.addEventListener('click', () => this.onOpenModeHelp?.(this));

    // Toggle 配置面板
    this.el.btnRangeConfig?.addEventListener('click', () => {
      const hidden = this.el.rangeConfigPanel.classList.toggle('hidden');
      this.el.btnRangeConfig.classList.toggle('active', !hidden);
      this.el.btnRangeConfig.setAttribute('aria-expanded', String(!hidden));
    });
    this.el.btnLogicConfig?.addEventListener('click', () => {
      const hidden = this.el.logicConfigPanel.classList.toggle('hidden');
      this.el.btnLogicConfig.classList.toggle('active', !hidden);
      this.el.btnLogicConfig.setAttribute('aria-expanded', String(!hidden));
    });

    // 執行、匯出、清除、重置
    this.el.btnValidate?.addEventListener('click', () => this.runValidation());
    this.el.btnQuickValidate?.addEventListener('click', () => this.runValidation());
    this.el.btnClearLogic?.addEventListener('click', () => this.clearSelection());
    this.el.btnDownload?.addEventListener('click', () => this.downloadReport());
    this.el.btnDownloadXlsx?.addEventListener('click', () => this.downloadExcel());
    this.el.btnReset?.addEventListener('click', () => this.reset());

    // 錯誤面板互動
    this.el.btnPrevError?.addEventListener('click', () => this.navigateError('prev'));
    this.el.btnNextError?.addEventListener('click', () => this.navigateError('next'));
    this.el.btnFilterErrors?.addEventListener('click', () => {
      this.onlyErrors = !this.onlyErrors;
      this.el.btnFilterErrors.classList.toggle('active', this.onlyErrors);
      this.renderGrid();
    });
    this.el.btnToggleErrorPanel?.addEventListener('click', () => {
      this._setErrorPanelCollapsed(!this.errorPanelCollapsed);
    });

    // 範圍設定變更
    ['headerRow', 'endRow', 'startCol', 'endCol'].forEach((ref) => {
      this.el[ref]?.addEventListener('change', () => {
        if (ref === 'startCol' || ref === 'endCol') {
          const n = GridShared.parseCol(this.el[ref].value);
          if (n > 0) this.el[ref].value = GridShared.colLetter(n); // 「3」→「C」
        }
        this._clearValidationState();
        if (ref === 'headerRow' && this.isLoaded) {
          this._runSmartDetection(false);
        }
        this.renderGrid();
      });
    });

    // 報表範本與邏輯設定
    this.el.logicPreset?.addEventListener('change', (e) => {
      const preset = GridShared.PRESETS[e.target.value];
      if (!preset) return;
      if (this.el.keyword1) this.el.keyword1.value = preset.keyword1;
      if (this.el.keyword2) this.el.keyword2.value = preset.keyword2;
      if (this.el.sumDirection) this.el.sumDirection.value = preset.sumDirection;
      this._persistConfig();
      this._onLogicChanged();
    });

    ['keyword1', 'keyword2', 'sumDirection', 'tolerance', 'checkGrandTotal'].forEach((ref) => {
      this.el[ref]?.addEventListener('change', () => {
        this._persistConfig();
        this._syncPresetLabel();
        this._onLogicChanged();
      });
    });

    // 智能推薦：套用／關閉
    this.el.btnApplyRecommend?.addEventListener('click', () => this.applyRecommendation());
    this.el.btnDismissSmartDetect?.addEventListener('click', () => {
      this.el.smartDetectPanel?.classList.add('hidden');
    });

    // 表格點選（事件委派）
    this.el.gridContainer?.addEventListener('click', (e) => {
      const target = e.target.closest('[data-action="toggle"]');
      if (!target) return;

      const col = parseInt(target.dataset.col, 10);
      const row = parseInt(target.dataset.row, 10);
      const idx = !isNaN(col) ? col : row;
      if (isNaN(idx)) return;

      if (this.currentMode === 'vertical_group' || this.currentMode === 'vertical_indent') {
        this.selectedIndices = [idx];
        this.selectedSigns.clear();
        this.updateSelectionVisuals();
      } else if (e.shiftKey && this.selectedIndices.length > 0) {
        this._selectRange(this.selectedIndices[this.selectedIndices.length - 1], idx);
      } else {
        this._toggleSelection(idx);
      }
    });
  }

  _setupDropzone() {
    const dropzone = this.el.dropzone;
    const overlay = this.el.dropOverlay;
    if (!dropzone) return;

    dropzone.addEventListener('click', () => this.el.fileInput?.click());

    const isFileTabActive = () => !this.root.classList.contains('hidden');

    document.addEventListener('dragover', (e) => {
      if (!isFileTabActive()) return;
      e.preventDefault();
      overlay?.classList.add('active');
    });

    overlay?.addEventListener('dragleave', (e) => {
      if (e.target === overlay) {
        e.preventDefault();
        overlay.classList.remove('active');
      }
    });

    overlay?.addEventListener('drop', (e) => {
      e.preventDefault();
      overlay.classList.remove('active');
      if (!isFileTabActive()) return;
      const file = e.dataTransfer?.files?.[0];
      if (file) this._handleFileUpload(file);
    });

    dropzone.addEventListener('dragover', () => dropzone.classList.add('dragover'));
    dropzone.addEventListener('dragleave', () => dropzone.classList.remove('dragover'));
    dropzone.addEventListener('drop', () => dropzone.classList.remove('dragover'));
  }

  async _handleFileUpload(file) {
    this.showLoading(true);
    try {
      const result = await ExcelParser.parseFile(file);
      if (result.success) {
        this._updateSheetSelector(result.sheetNames, result.currentSheet);
        this._loadDataArray(ExcelParser.getData(), { autoApply: false });
        this.showToast('success', `成功載入：${file.name}`);
      }
    } catch (err) {
      this.showToast('error', '檔案載入失敗：' + err.message);
    } finally {
      this.showLoading(false);
    }
  }

  switchSheet(sheetName) {
    ExcelParser.loadSheet(sheetName);
    this._loadDataArray(ExcelParser.getData(), { autoApply: false });
  }

  loadPastedData(text) {
    const data = GridShared.parseClipboardText(text);
    if (!data || data.length === 0) {
      this.showToast('error', '無法解析貼上的內容');
      return false;
    }
    const range = this._loadDataArray(data, { autoApply: true });
    this.showToast('success', `成功載入 ${data.length} 列 × ${range?.endCol || 0} 欄`);
    return true;
  }

  /**
   * 載入目前驗算模式的內建範例，並預先設好關鍵字與選取，讓使用者一鍵就能執行驗算
   */
  loadSampleData(mode = this.currentMode) {
    if (!GridShared.SAMPLES[mode]) mode = 'vertical_group';
    const s = GridShared.SAMPLES[mode];
    const sample = s.data.map((row) => [...row]);
    if (this.type === 'file') {
      ExcelParser.workbook = { SheetNames: [s.name], Sheets: {} };
      ExcelParser.currentSheet = s.name;
      ExcelParser.sheetData = sample;
      this._updateSheetSelector([s.name], s.name);
    }
    if (s.keyword1 !== undefined) {
      if (this.el.keyword1) this.el.keyword1.value = s.keyword1;
      if (this.el.keyword2) this.el.keyword2.value = s.keyword2;
      if (s.sumDirection && this.el.sumDirection) this.el.sumDirection.value = s.sumDirection;
      this._syncPresetLabel();
    }

    this._loadDataArray(sample, { autoApply: false });
    this.el.smartDetectPanel?.classList.add('hidden');
    this.setMode(mode, { syncSelect: true });
    this.selectedIndices = [...(s.select || [])];
    this.selectedIndices.forEach((i) => this.selectedSigns.set(i, s.signs?.[i] ?? 1));
    this.updateSelectionVisuals();
    this.isSample = true;
    this.showToast('success', `已載入${s.name}，可直接點擊「執行驗算」體驗！切換驗算模式會換成對應範例`);
  }

  /**
   * 統一載入二維資料陣列的流程
   */
  _loadDataArray(data, { autoApply = true } = {}) {
    this.isSample = false;
    this.sheetData = data;
    this.isLoaded = true;
    this.selectedIndices = [];
    this.selectedSigns.clear();
    this._clearValidationState();

    const range = GridShared.detectDataRange(data);
    if (range) {
      if (this.el.headerRow) this.el.headerRow.value = range.headerRow;
      if (this.el.endRow) this.el.endRow.value = range.endRow;
      if (this.el.startCol) this.el.startCol.value = GridShared.colLetter(range.startCol);
      if (this.el.endCol) this.el.endCol.value = GridShared.colLetter(range.endCol);
    }
    this._checkRange();

    // 切換顯示表格
    if (this.type === 'file') {
      this.el.dropzone?.classList.add('hidden');
      this.el.btnHome?.classList.remove('hidden');
    } else {
      this.el.pasteArea?.classList.add('hidden');
      this.el.btnRepaste?.classList.remove('hidden');
    }
    this.el.gridContainer?.classList.remove('hidden');

    this._setActionState({ canValidate: true, canDownload: false, success: false });
    this._updateUIForMode(this.currentMode);
    this._runSmartDetection(autoApply);
    this.renderGrid();
    return range;
  }

  /**
   * 清除目前資料，回到初始畫面（檔案頁：上傳區；貼上頁：貼上框）
   */
  returnToStart() {
    this.sheetData = [];
    this.isLoaded = false;
    this.selectedIndices = [];
    this.selectedSigns.clear();
    this._clearValidationState();
    this._setActionState({ canValidate: false, canDownload: false, success: false });
    this.el.smartDetectPanel?.classList.add('hidden');
    this.el.logicHint?.classList.add('hidden');
    this.el.btnRepaste?.classList.add('hidden');
    this.el.btnHome?.classList.add('hidden');
    this.el.gridContainer?.classList.add('hidden');
    this.el.pasteArea?.classList.remove('hidden');
    this.el.dropzone?.classList.remove('hidden');
    if (this.el.fileInput) this.el.fileInput.value = '';
    if (this.el.sheetGroup) this.el.sheetGroup.style.display = 'none';
    if (this.el.pasteInput) {
      this.el.pasteInput.value = '';
      this.el.pasteInput.focus();
    }
  }

  _updateSheetSelector(sheetNames, currentSheet) {
    const selector = this.el.sheetSelector;
    if (!selector) return;
    selector.innerHTML = '';
    sheetNames.forEach((name) => {
      const option = document.createElement('option');
      option.value = name;
      option.textContent = name;
      option.selected = name === currentSheet;
      selector.appendChild(option);
    });
    if (this.el.sheetGroup) {
      this.el.sheetGroup.style.display = sheetNames.length > 1 ? '' : 'none';
    }
  }

  _runSmartDetection(autoApply = true) {
    const headerRow = parseInt(this.el.headerRow?.value, 10) || 1;
    const result = SmartDetect.analyze(this.sheetData, headerRow - 1);
    const panel = this.el.smartDetectPanel;
    if (!panel) return;

    if (!result || result.confidence < 30) {
      panel.classList.add('hidden');
      return;
    }

    this.recommendedMode = result.mode;
    this.recommendedTextCol = result.analysis?.textCols?.[0] ?? null;
    this.recommendedReasons = result.reasons.join('、');
    const modeInfo = SmartDetect.getModeInfo(result.mode);

    panel.classList.remove('hidden', 'is-applied');
    this.el.btnApplyRecommend?.classList.remove('hidden');
    if (this.el.smartDetectResult) {
      this.el.smartDetectResult.textContent = `${modeInfo.name}（${result.confidence}% 信心度）- ${this.recommendedReasons}`;
    }

    if (autoApply && result.confidence >= 70) {
      this.applyRecommendation();
    }
  }

  applyRecommendation({ silent = false } = {}) {
    if (!this.recommendedMode) return;
    const modeInfo = SmartDetect.getModeInfo(this.recommendedMode);

    this.setMode(this.recommendedMode, { syncSelect: true });

    if (
      this.recommendedTextCol !== null &&
      ['vertical_group', 'vertical_indent'].includes(this.currentMode)
    ) {
      this.selectedIndices = [this.recommendedTextCol];
      this.selectedSigns.clear();
      this.updateSelectionVisuals();
    }

    this.el.smartDetectPanel?.classList.add('is-applied');
    this.el.btnApplyRecommend?.classList.add('hidden');
    if (this.el.smartDetectResult) {
      this.el.smartDetectResult.textContent = `已套用「${modeInfo.name}」（${this.recommendedReasons}）`;
    }
    if (!silent) {
      this.showToast('success', `已套用推薦模式：${modeInfo.name}`);
    }
  }

  /**
   * 切換驗算模式（一律清除跨方向選取與舊驗算結果，避免殘留錯位）
   */
  setMode(mode, { syncSelect = false } = {}) {
    this.currentMode = mode;
    if (syncSelect && this.el.calcMode) {
      this.el.calcMode.value = mode;
    }

    this.selectedIndices = [];
    this.selectedSigns.clear();
    this._clearValidationState();
    this._updateUIForMode(mode);

    // 若使用者主動切離原本已套用的推薦模式，更新推薦列狀態避免誤導
    if (
      this.recommendedMode &&
      mode !== this.recommendedMode &&
      this.el.smartDetectPanel?.classList.contains('is-applied')
    ) {
      const modeInfo = SmartDetect.getModeInfo(this.recommendedMode);
      this.el.smartDetectPanel.classList.remove('is-applied');
      this.el.btnApplyRecommend?.classList.remove('hidden');
      if (this.el.smartDetectResult) {
        this.el.smartDetectResult.textContent = `${modeInfo.name}（${this.recommendedReasons}）`;
      }
    }

    if (this.isLoaded) {
      this.renderGrid();
    }
  }

  _updateUIForMode(mode) {
    // 關鍵字與範本只在兩種「關鍵字分組」模式有作用
    const usesKeywords = ['vertical_group', 'horizontal_group'].includes(mode);
    ['presetGroup', 'keyword1Group', 'keyword2Group'].forEach((ref) => {
      if (this.el[ref]) this.el[ref].style.display = usesKeywords ? '' : 'none';
    });
    if (this.el.sumDirectionGroup) {
      this.el.sumDirectionGroup.style.display = mode === 'vertical_group' ? '' : 'none';
    }
    if (this.el.checkGrandTotalGroup) {
      this.el.checkGrandTotalGroup.style.display = mode === 'vertical_group' ? '' : 'none';
    }
    if (this.el.logicHint) {
      this.el.logicHint.classList.toggle('hidden', !this.isLoaded);
    }
  }

  getSettings() {
    const tolVal = parseFloat(this.el.tolerance?.value);
    return {
      mode: this.currentMode,
      headerRow: parseInt(this.el.headerRow?.value, 10) || 1,
      endRow: parseInt(this.el.endRow?.value, 10) || null,
      startCol: GridShared.parseCol(this.el.startCol?.value) || 1,
      endCol: GridShared.parseCol(this.el.endCol?.value) || null,
      keywords: {
        trigger: (this.el.keyword1?.value || '')
          .split(/[,，]/)
          .map((k) => k.trim())
          .filter(Boolean),
        exclude: (this.el.keyword2?.value || '')
          .split(/[,，]/)
          .map((k) => k.trim())
          .filter(Boolean),
      },
      sumDirection: this.el.sumDirection?.value || 'top',
      tolerance: !isNaN(tolVal) && tolVal >= 0 ? tolVal : 1.0,
      checkGrandTotal: !!this.el.checkGrandTotal?.checked,
    };
  }

  renderGrid() {
    const settings = this.getSettings();
    const hRowIdx = settings.headerRow - 1;
    const headers = this.sheetData?.[hRowIdx] || [];

    GridShared.renderDataGrid({
      container: this.el.gridContainer,
      data: this.sheetData,
      settings,
      mode: this.currentMode,
      selectedIndices: this.selectedIndices,
      selectedSigns: this.selectedSigns,
      validator: this.validator,
      onlyErrors: this.onlyErrors,
      emptyIcon: this.type === 'file' ? '📂' : '📋',
      emptyText: this.type === 'file' ? '請先載入 Excel 檔案' : '請先貼上 Excel 內容',
    });

    this._renderFormulaBar(headers);
  }

  updateSelectionVisuals() {
    if (!this.sheetData || this.sheetData.length === 0) return;
    const ok = GridShared.updateGridSelection({
      container: this.el.gridContainer,
      mode: this.currentMode,
      selectedIndices: this.selectedIndices,
      selectedSigns: this.selectedSigns,
    });
    if (!ok) {
      this.renderGrid();
      return;
    }
    const hRowIdx = (this.getSettings().headerRow || 1) - 1;
    this._renderFormulaBar(this.sheetData[hRowIdx] || []);
  }

  _renderFormulaBar(headers) {
    if (!this.isLoaded) {
      this.el.logicHint?.classList.add('hidden');
      return;
    }
    this.el.logicHint?.classList.remove('hidden');

    GridShared.renderFormulaBar({
      contentEl: this.el.formulaContent,
      mode: this.currentMode,
      headers,
      selectedIndices: this.selectedIndices,
      selectedSigns: this.selectedSigns,
      onToggleSign: (idx) => {
        const current = this.selectedSigns.get(idx) || 1;
        this.selectedSigns.set(idx, current === 1 ? -1 : 1);
        this.updateSelectionVisuals();
      },
      onRemoveIndex: (idx) => {
        const pos = this.selectedIndices.indexOf(idx);
        if (pos > -1) {
          this.selectedIndices.splice(pos, 1);
          this.selectedSigns.delete(idx);
          this.updateSelectionVisuals();
        }
      },
    });

    this.el.btnClearLogic?.classList.toggle('hidden', this.selectedIndices.length === 0);
  }

  _toggleSelection(index) {
    const pos = this.selectedIndices.indexOf(index);
    const isTarget =
      pos > -1 &&
      pos === this.selectedIndices.length - 1 &&
      this.selectedIndices.length > 1;

    if (pos === -1) {
      this.selectedIndices.push(index);
      this.selectedSigns.set(index, 1);
    } else if (isTarget || this.selectedSigns.get(index) === -1) {
      this.selectedIndices.splice(pos, 1);
      this.selectedSigns.delete(index);
    } else {
      this.selectedSigns.set(index, -1);
    }
    this.updateSelectionVisuals();
  }

  _selectRange(anchor, to) {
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
    this.updateSelectionVisuals();
  }

  clearSelection() {
    this.selectedIndices = [];
    this.selectedSigns.clear();
    this.updateSelectionVisuals();
  }

  runValidation() {
    if (!this.isLoaded || !this.sheetData.length) {
      this.showToast('error', this.type === 'file' ? '請先載入 Excel 檔案' : '請先貼上資料');
      return;
    }

    const rangeMsg = this._checkRange();
    if (rangeMsg) {
      this.showToast('error', `範圍設定有誤：${rangeMsg}`);
      this.el.rangeConfigPanel?.classList.remove('hidden');
      return;
    }

    const settings = this.getSettings();

    if (['vertical_group', 'vertical_indent'].includes(this.currentMode)) {
      if (this.selectedIndices.length !== 1) {
        this.showToast('error', '請先點選名稱欄標題');
        return;
      }
    }

    if (['horizontal', 'vertical_row'].includes(this.currentMode)) {
      if (this.selectedIndices.length < 2) {
        this.showToast('error', '請至少選取 2 個欄位／列');
        return;
      }
    }

    this.showLoading(true);

    setTimeout(() => {
      try {
        const results = this.validator.validate({
          mode: this.currentMode,
          sheetData: this.sheetData,
          headerRow: settings.headerRow,
          endRow: settings.endRow,
          startCol: settings.startCol,
          endCol: settings.endCol,
          selectedIndices: this.selectedIndices,
          selectedSigns: this.selectedSigns,
          keywords: settings.keywords,
          sumDirection: settings.sumDirection,
          tolerance: settings.tolerance,
          checkGrandTotal: settings.checkGrandTotal,
        });

        this.onlyErrors = false;
        this.currentErrorIndex = results.hasErrors ? 0 : -1;
        this.el.btnFilterErrors?.classList.remove('active');
        this.renderGrid();
        this._updateErrorPanel(results, this.sheetData[settings.headerRow - 1] || []);
        this._setActionState({
          canValidate: true,
          canDownload: results.hasErrors || results.warnings.length > 0,
          success: !results.hasErrors,
        });

        if (results.hasErrors) {
          this.showToast('error', `發現 ${results.errorCount} 個錯誤`);
        } else if (results.warnings.length > 0) {
          this.showToast('success', `驗算完成，未發現錯誤（${results.warnings.length} 個警告）`);
        } else {
          this.showToast('success', '驗算完成，未發現錯誤！');
        }
      } catch (err) {
        this.showToast('error', '驗算失敗：' + err.message);
      } finally {
        this.showLoading(false);
      }
    }, 30);
  }

  _updateErrorPanel(results, headers = []) {
    const panel = this.el.errorPanel;
    if (!panel) return;

    const warnings = results.warnings || [];
    if (!results.hasErrors && warnings.length === 0) {
      panel.classList.add('hidden');
      if (this.el.errorList) this.el.errorList.innerHTML = '';
      return;
    }

    panel.classList.remove('hidden');
    // 手機面板會蓋住半個畫面，預設收合（與 CSS 窄螢幕斷點一致）
    this._setErrorPanelCollapsed(window.matchMedia('(max-width: 768px)').matches);

    if (this.el.errorCount) this.el.errorCount.textContent = results.errorCount;
    if (this.el.warningCountText) {
      this.el.warningCountText.textContent = warnings.length ? `、${warnings.length} 個警告` : '';
    }

    const totalDiff = results.totalDiff;
    const absDiff = results.absTotalDiff ?? Math.abs(totalDiff);
    const hasMixedSigns = Math.abs(totalDiff) !== absDiff;

    if (this.el.errorDiffLabel) {
      this.el.errorDiffLabel.textContent = hasMixedSigns ? '絕對差異總額' : '差異總額';
    }
    if (this.el.errorDiff) {
      this.el.errorDiff.textContent = hasMixedSigns
        ? absDiff.toLocaleString()
        : `${totalDiff >= 0 ? '+' : ''}${totalDiff.toLocaleString()}`;
    }
    if (this.el.errorNetDiffRow && this.el.errorNetDiff) {
      this.el.errorNetDiffRow.classList.toggle('hidden', !hasMixedSigns);
      this.el.errorNetDiff.textContent = `${totalDiff >= 0 ? '+' : ''}${totalDiff.toLocaleString()}`;
    }

    if (this.el.errorList) {
      const list = this.el.errorList;
      list.innerHTML = '';
      results.errorList.forEach((err, idx) => {
        const item = document.createElement('button');
        item.type = 'button';
        item.className = 'error-list-item';
        item.dataset.errIdx = String(idx);

        const cellName = ReportGenerator._getCellName(err.row, err.col);
        const headerLabel = headers[err.col] ? ` (${headers[err.col]})` : '';

        const loc = document.createElement('span');
        loc.className = 'error-list-loc';
        loc.textContent = `${cellName}${headerLabel}`;

        const msg = document.createElement('span');
        msg.className = 'error-list-msg';
        msg.textContent = err.message;

        item.appendChild(loc);
        item.appendChild(msg);
        item.addEventListener('click', () => {
          this.currentErrorIndex = idx;
          this._highlightActiveErrorItem();
          this._scrollToCell(err.row, err.col);
        });
        list.appendChild(item);
      });

      warnings.forEach((w) => {
        const item = document.createElement('button');
        item.type = 'button';
        item.className = 'error-list-item is-warning';
        const loc = document.createElement('span');
        loc.className = 'error-list-loc';
        loc.textContent = `⚠ 警告 ${ReportGenerator._getCellName(w.row, w.col)}`;
        const msg = document.createElement('span');
        msg.className = 'error-list-msg';
        msg.textContent = w.message;
        item.append(loc, msg);
        item.addEventListener('click', () => this._scrollToCell(w.row, w.col));
        list.appendChild(item);
      });
    }

    this._highlightActiveErrorItem();
  }

  _setErrorPanelCollapsed(collapsed) {
    this.errorPanelCollapsed = collapsed;
    this.el.errorPanel?.classList.toggle('is-collapsed', collapsed);
    if (this.el.btnToggleErrorPanel) {
      this.el.btnToggleErrorPanel.textContent = collapsed ? '▴' : '▾';
      this.el.btnToggleErrorPanel.title = collapsed ? '展開錯誤面板' : '收合錯誤面板';
      this.el.btnToggleErrorPanel.setAttribute('aria-expanded', String(!collapsed));
    }
  }

  _highlightActiveErrorItem() {
    const total = this.validator.errors.size;
    if (this.el.errorNavPos) {
      this.el.errorNavPos.textContent = total > 0 && this.currentErrorIndex >= 0
        ? `${this.currentErrorIndex + 1} / ${total}`
        : '';
    }
    this.el.errorList?.querySelectorAll('.error-list-item:not(.is-warning)').forEach((item, idx) => {
      const active = idx === this.currentErrorIndex;
      item.classList.toggle('is-active', active);
      if (active) {
        item.scrollIntoView({ block: 'nearest' });
      }
    });
  }

  navigateError(direction) {
    const errors = Array.from(this.validator.errors.values());
    if (errors.length === 0) return;

    if (this.currentErrorIndex < 0) {
      this.currentErrorIndex = 0;
    } else if (direction === 'next') {
      this.currentErrorIndex = (this.currentErrorIndex + 1) % errors.length;
    } else {
      this.currentErrorIndex = (this.currentErrorIndex - 1 + errors.length) % errors.length;
    }

    this._highlightActiveErrorItem();
    const err = errors[this.currentErrorIndex];
    this._scrollToCell(err.row, err.col);
  }

  _scrollToCell(row, col) {
    const cell = this.el.gridContainer?.querySelector(`[data-row="${row}"][data-col="${col}"]`);
    if (cell) {
      cell.scrollIntoView({ block: 'center', inline: 'center' });
      this._unblockFromErrorPanel(cell);
      cell.classList.add('highlight');
      setTimeout(() => cell.classList.remove('highlight'), 2000);
    }
  }

  /**
   * 浮動錯誤面板若蓋住儲存格，往上捲到面板上方（先捲表格容器，不夠再捲整頁）
   */
  _unblockFromErrorPanel(cell) {
    const panel = this.el.errorPanel;
    if (!panel || panel.classList.contains('hidden')) return;
    const p = panel.getBoundingClientRect();
    const c = cell.getBoundingClientRect();
    const overlaps = c.right > p.left && c.left < p.right && c.bottom > p.top && c.top < p.bottom;
    if (!overlaps) return;

    let delta = c.bottom - p.top + 16;
    const box = this.el.gridContainer;
    const before = box.scrollTop;
    box.scrollTop += delta;
    delta -= box.scrollTop - before;
    if (delta <= 0) return;

    // 頁面底部留出面板高度，讓最後幾列也能捲到面板上方
    const main = box.closest('.main-content');
    if (main) main.style.paddingBottom = `${p.height + 32}px`;
    window.scrollBy(0, delta);
  }

  _buildReportOptions() {
    const settings = this.getSettings();
    const hRowIdx = settings.headerRow - 1;
    return {
      sheetData: this.sheetData,
      headers: this.sheetData[hRowIdx] || [],
      errors: this.validator.errors,
      corrections: this.validator.corrections,
      warnings: this.validator.warnings,
      headerRowIndex: hRowIdx,
      startColIndex: settings.startCol - 1,
      endRowIndex: (settings.endRow || this.sheetData.length) - 1,
      endColIndex: (settings.endCol || this.sheetData[hRowIdx]?.length || 0) - 1,
    };
  }

  downloadReport() {
    if (this.validator.errors.size === 0 && this.validator.warnings.length === 0) {
      this.showToast('error', '無錯誤可匯出');
      return;
    }
    ReportGenerator.download(this._buildReportOptions());
    this.showToast('success', 'HTML 報告已下載');
  }

  downloadExcel() {
    if (this.validator.errors.size === 0) {
      this.showToast('error', '無錯誤可匯出');
      return;
    }
    ReportGenerator.downloadExcel(this._buildReportOptions());
    this.showToast('success', 'Excel 修正檔已下載');
  }

  /**
   * 重置選取與驗算結果（保留已載入資料，兩分頁行為一致）
   */
  reset() {
    this.selectedIndices = [];
    this.selectedSigns.clear();
    this._clearValidationState();
    this.renderGrid();
    this.showToast('success', '已重置選取與驗算結果');
  }

  _clearValidationState() {
    this.onlyErrors = false;
    this.currentErrorIndex = -1;
    this.validator.reset();
    this.el.errorPanel?.classList.add('hidden');
    const main = this.el.gridContainer?.closest('.main-content');
    if (main) main.style.paddingBottom = '';
    this.el.btnFilterErrors?.classList.remove('active');
    if (this.el.errorList) this.el.errorList.innerHTML = '';
    this._checkRange();
    this._setActionState({ canValidate: this.isLoaded, canDownload: false, success: false });
  }

  /**
   * 檢查範圍設定，有問題就顯示在範圍面板並回傳訊息（無問題回傳 null）
   */
  _checkRange() {
    const msg = this._rangeProblem();
    if (this.el.rangeError) {
      this.el.rangeError.textContent = msg ? `⚠ ${msg}` : '';
      this.el.rangeError.classList.toggle('hidden', !msg);
    }
    return msg;
  }

  _rangeProblem() {
    if (!this.isLoaded || !this.sheetData.length) return null;
    const rows = this.sheetData.length;
    const cols = this.sheetData.reduce((m, r) => Math.max(m, r?.length || 0), 0);
    const header = parseInt(this.el.headerRow?.value, 10);
    const endRow = parseInt(this.el.endRow?.value, 10);
    const startCol = GridShared.parseCol(this.el.startCol?.value);
    const endCol = GridShared.parseCol(this.el.endCol?.value);
    const L = (n) => GridShared.colLetter(n);

    if (!(header >= 1)) return '標題列號請填 1 以上的數字';
    if (header >= rows) return `標題列號 ${header} 之後沒有資料（共 ${rows} 列）`;
    if (endRow && endRow <= header) return `結束列號 ${endRow} 必須大於標題列號 ${header}`;
    if (Number.isNaN(startCol)) return '起始欄請填欄名（如 A）或欄號（如 1）';
    if (Number.isNaN(endCol)) return '結束欄請填欄名（如 E）或欄號，留空為自動';
    if ((startCol || 1) > cols) return `起始欄 ${L(startCol)} 超出資料範圍（最後一欄是 ${L(cols)}）`;
    if (endCol && endCol < (startCol || 1)) return `結束欄 ${L(endCol)} 在起始欄 ${L(startCol || 1)} 之前`;
    return null;
  }

  _setActionState({ canValidate, canDownload, success }) {
    if (this.el.btnValidate) this.el.btnValidate.disabled = !canValidate;
    if (this.el.btnQuickValidate) this.el.btnQuickValidate.disabled = !canValidate;
    if (this.el.btnDownload) this.el.btnDownload.disabled = !canDownload;
    if (this.el.btnDownloadXlsx) this.el.btnDownloadXlsx.disabled = !canDownload;
    this.el.successBanner?.classList.toggle('hidden', !success);
  }

  showLoading(show) {
    this.el.loadingOverlay?.classList.toggle('hidden', !show);
  }

  showToast(type, message, duration = 3200) {
    GridShared.showToast(this.toastContainer, type, message, duration);
  }
}

if (typeof module !== 'undefined' && module.exports) {
  module.exports = Workspace;
}
