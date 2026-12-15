/**
 * SumCheck - 共用表格渲染、算式列與資料解析工具
 */

function escHtml(s) {
  return String(s ?? '').replace(/[&<>"']/g, (c) => ({
    '&': '&amp;',
    '<': '&lt;',
    '>': '&gt;',
    '"': '&quot;',
    "'": '&#39;',
  }[c]));
}

const GridShared = {
  STORAGE_KEY: 'sumcheck_config_v1',

  PRESETS: {
    budget: {
      label: '預算表（主管／小計／核定・加總在上方）',
      keyword1: '主管, 小計, 核定',
      keyword2: '合計, 總計',
      sumDirection: 'top',
    },
    accounting: {
      label: '會計報表（小計・加總在下方）',
      keyword1: '小計',
      keyword2: '合計, 總計',
      sumDirection: 'bottom',
    },
    general: {
      label: '一般報表（Subtotal / Total）',
      keyword1: '小計, Subtotal',
      keyword2: '合計, 總計, Total, Grand Total',
      sumDirection: 'bottom',
    },
  },

  /**
   * 各驗算模式的內建範例，每份刻意放 3 處互不連動的錯誤。
   * select：預選的名稱欄或 A±B=C 欄／列（最後一個是 C）；signs：減項為 -1。
   */
  SAMPLES: {
    vertical_group: {
      name: '範例預算表',
      keyword1: '主管, 小計, 核定',
      keyword2: '合計, 總計',
      sumDirection: 'top',
      select: [0],
      data: [
        ['項目', 'Q1', 'Q2', 'Q3', '年度預算'],
        ['主管一', 300, 450, 300, 1050],
        ['　項目 A（人事）', 100, 150, 100, 350],
        ['　項目 B（業務）', 200, 250, 200, 650],
        ['主管二', 250, 300, 250, 820],
        ['　項目 C（設備）', '150', 200, 150, 500],
        ['　項目 D（維運）', 100, 100, 100, 300],
        ['主管三', 100, 100, 100, 300],
        ['　項目 E（雜支）', 100, 100, 100, 300],
        ['總計', 650, 850, 650, 2170],
      ],
    },
    vertical_indent: {
      name: '範例費用階層表',
      select: [0],
      data: [
        ['項目', '上半年', '下半年', '全年'],
        ['營業費用', 1000, 1000, 2050],
        ['　推銷費用', 500, 500, 1000],
        ['　　廣告費', 300, 320, 620],
        ['　　運費', 200, 180, 380],
        ['　管理費用', 500, 500, 1000],
        ['　　薪資', 400, 400, 800],
        ['　　租金', 100, 100, 200],
        ['研發費用', 200, 200, 410],
        ['　人事', 150, 150, 300],
        ['　材料', 50, 60, 110],
        ['營業外支出', 90, 70, 150],
        ['　利息', 50, 50, 100],
        ['　手續費', 30, 20, 50],
      ],
    },
    horizontal_group: {
      name: '範例月報表',
      keyword1: '小計',
      keyword2: '合計, 總計',
      data: [
        ['項目', '1月', '2月', '3月', 'Q1小計', '4月', '5月', '6月', 'Q2小計', '上半年合計'],
        ['營收', 100, 120, 130, 360, 140, 150, 160, 450, 800],
        ['成本', 60, 70, 80, 210, 80, 90, 90, 250, 470],
        ['費用', 20, 20, 25, 65, 25, 25, 30, 85, 145],
      ],
    },
    horizontal: {
      name: '範例收支表（收入 − 支出 = 淨額）',
      select: [1, 2, 3],
      signs: { 2: -1 },
      data: [
        ['月份', '收入', '支出', '淨額'],
        ['1月', 500, 300, 200],
        ['2月', 620, 410, 210],
        ['3月', 580, 350, 250],
        ['4月', 700, 450, 250],
        ['5月', 650, 480, 180],
        ['6月', 720, 500, 230],
      ],
    },
    vertical_row: {
      name: '範例存貨表（期初 + 進貨 − 銷貨 = 期末）',
      select: [1, 2, 3, 4],
      signs: { 3: -1 },
      data: [
        ['項目', 'A 商品', 'B 商品', 'C 商品', 'D 商品'],
        ['期初存貨', 100, 80, 50, 30],
        ['本期進貨', 200, 150, 120, 60],
        ['本期銷貨', 180, 160, 100, 40],
        ['期末存貨', 120, 75, 80, 45],
      ],
    },
  },

  escHtml,

  /** 欄號（1 起算）→ 欄名：1→A、27→AA */
  colLetter(n) {
    let s = '';
    for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
    return s;
  },

  /** 欄名或欄號 → 欄號（1 起算）；空白回 null，看不懂回 NaN */
  parseCol(v) {
    const t = String(v ?? '').trim().toUpperCase();
    if (!t) return null;
    if (/^\d+$/.test(t)) return parseInt(t, 10) || NaN;
    if (/^[A-Z]{1,3}$/.test(t)) return [...t].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
    return NaN;
  },

  loadSavedConfig() {
    try {
      const raw = localStorage.getItem(this.STORAGE_KEY);
      return raw ? JSON.parse(raw) : null;
    } catch {
      return null;
    }
  },

  saveConfig(cfg) {
    try {
      localStorage.setItem(this.STORAGE_KEY, JSON.stringify(cfg));
    } catch {
      // ignore storage quota errors
    }
  },

  /**
   * 解析剪貼簿 TSV 文字為 2D 陣列
   * 保留中間空白列以維持列號對齊，並保留前導空白供縮排模式辨識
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

    return lines.map((line) =>
      line.split('\t').map((cell) => {
        const parsed = Validator._parseNumber(cell);
        if (!isNaN(parsed)) return parsed;
        return cell.replace(/\s+$/, '');
      })
    );
  },

  /**
   * 自動偵測二維陣列的資料範圍
   */
  detectDataRange(data) {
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
   * 安全顯示 Toast 通知（支援多則堆疊與點擊關閉）
   */
  showToast(container, type, message, duration = 3200) {
    if (!container) return;

    const toast = document.createElement('div');
    toast.className = `toast toast-${type}`;
    toast.setAttribute('role', 'status');

    const icon = document.createElement('span');
    icon.className = 'toast-icon';
    icon.textContent = type === 'success' ? '✅' : type === 'info' ? 'ℹ️' : '❌';

    const msg = document.createElement('span');
    msg.className = 'toast-message';
    msg.textContent = String(message ?? '');

    toast.appendChild(icon);
    toast.appendChild(msg);
    container.appendChild(toast);

    let removed = false;
    const dismiss = () => {
      if (removed) return;
      removed = true;
      toast.classList.add('toast-leaving');
      setTimeout(() => toast.remove(), 260);
    };

    toast.addEventListener('click', dismiss);
    setTimeout(dismiss, duration);
  },

  /**
   * 取得選取角色的 CSS class（避免 inline style 與 !important 衝突）
   */
  _roleClass(idx, mode, selectedIndices, selectedSigns) {
    const pos = selectedIndices.indexOf(idx);
    if (pos === -1) return '';
    if (mode === 'vertical_group' || mode === 'vertical_indent') {
      return 'sel-key';
    }
    const isTarget = pos === selectedIndices.length - 1 && selectedIndices.length > 1;
    if (isTarget) return 'sel-target';
    const isPlus = (selectedSigns.get(idx) || 1) === 1;
    return isPlus ? 'sel-input' : 'sel-minus';
  },

  _badgeHtml(idx, mode, selectedIndices, selectedSigns) {
    if (mode === 'horizontal' || mode === 'vertical_row') {
      const pos = selectedIndices.indexOf(idx);
      const isTarget = pos === selectedIndices.length - 1 && selectedIndices.length > 1;
      if (isTarget) {
        return '<span class="logic-tag tag-target">=</span>';
      }
      const isPlus = (selectedSigns.get(idx) || 1) === 1;
      return `<span class="logic-tag ${isPlus ? 'tag-input' : 'tag-minus'}">${isPlus ? '+' : '−'}</span>`;
    }
    return '<span class="logic-tag tag-key">鍵</span>';
  },

  _makeBadgeEl(idx, mode, selectedIndices, selectedSigns) {
    const span = document.createElement('span');
    span.className = 'logic-tag';
    if (mode === 'horizontal' || mode === 'vertical_row') {
      const pos = selectedIndices.indexOf(idx);
      const isTarget = pos === selectedIndices.length - 1 && selectedIndices.length > 1;
      if (isTarget) {
        span.classList.add('tag-target');
        span.textContent = '=';
      } else {
        const isPlus = (selectedSigns.get(idx) || 1) === 1;
        span.classList.add(isPlus ? 'tag-input' : 'tag-minus');
        span.textContent = isPlus ? '+' : '−';
      }
    } else {
      span.classList.add('tag-key');
      span.textContent = '鍵';
    }
    return span;
  },

  /**
   * 完整渲染資料表格
   */
  renderDataGrid({
    container,
    data,
    settings,
    mode,
    selectedIndices,
    selectedSigns,
    validator,
    onlyErrors = false,
    emptyIcon = '📂',
    emptyText = '請先載入 Excel 檔案',
  }) {
    if (!container) return;

    if (!data || data.length === 0) {
      container.innerHTML = `
        <div class="grid-placeholder">
          <div class="grid-placeholder-icon">${emptyIcon}</div>
          <div>${escHtml(emptyText)}</div>
        </div>
      `;
      return;
    }

    const { headerRow, endRow, startCol, endCol } = settings;
    const hRowIdx = headerRow - 1;
    const sColIdx = startCol - 1;
    const maxRow = endRow || data.length;
    const maxCol = endCol || (data[hRowIdx]?.length || 0);
    const headers = data[hRowIdx] || [];

    const errorRowSet = new Set();
    if (onlyErrors && validator && validator.errors.size > 0) {
      validator.errors.forEach((err) => errorRowSet.add(err.row));
    }
    const filterActive = onlyErrors && errorRowSet.size > 0;

    // 範圍外的列／欄也畫出來但淡化，讓使用者看得到哪些沒被驗算
    const totalCols = data.reduce((m, r) => Math.max(m, r?.length || 0), maxCol);
    const inCols = (c) => c >= sColIdx && c < maxCol;
    const outCell = (content) => `<td class="out-of-range" title="範圍外（不驗算）">${content}</td>`;

    let html = '<table class="data-grid"><thead><tr class="sticky-header">';
    html += '<th class="row-header">列</th>';

    const isColClickable = ['horizontal', 'vertical_group', 'vertical_indent'].includes(mode);

    for (let c = 0; c < totalCols; c++) {
      const h = headers[c];
      if (!inCols(c)) {
        html += `<th class="out-of-range" title="範圍外（不驗算）"><span class="th-label">${escHtml(h || 'Col ' + (c + 1))}</span></th>`;
        continue;
      }
      const isSelected = mode !== 'vertical_row' && selectedIndices.includes(c);
      const classes = [];
      if (isColClickable) classes.push('clickable');
      if (isSelected) {
        classes.push('selected', this._roleClass(c, mode, selectedIndices, selectedSigns));
      }
      const badge = isSelected ? this._badgeHtml(c, mode, selectedIndices, selectedSigns) : '';
      const clickAttr = isColClickable ? `data-col="${c}" data-action="toggle"` : '';
      html += `<th class="${classes.join(' ')}" ${clickAttr}>${badge}<span class="th-label">${escHtml(h || 'Col ' + (c + 1))}</span></th>`;
    }
    html += '</tr></thead><tbody>';

    const isRowClickable = mode === 'vertical_row';

    for (let r = 0; r < data.length; r++) {
      if (r === hRowIdx) continue;
      if (r < hRowIdx || r >= maxRow) {
        if (filterActive) continue;
        const outRow = data[r] || [];
        html += `<tr class="out-of-range-row"><td class="row-header out-of-range">${r + 1}</td>`;
        for (let c = 0; c < totalCols; c++) html += outCell(escHtml(ExcelParser.formatNumber(outRow[c])));
        html += '</tr>';
        continue;
      }
      const isRowSelected = mode === 'vertical_row' && selectedIndices.includes(r);
      if (filterActive && !errorRowSet.has(r) && !isRowSelected) {
        continue;
      }

      const row = data[r] || [];
      const rowClasses = ['row-header'];
      if (isRowClickable) rowClasses.push('clickable');
      let rowBadge = '';
      if (isRowSelected) {
        rowClasses.push('selected', this._roleClass(r, mode, selectedIndices, selectedSigns));
        rowBadge = this._badgeHtml(r, mode, selectedIndices, selectedSigns);
      }

      const rowClickAttr = isRowClickable ? `data-row="${r}" data-action="toggle"` : '';
      html += `<tr><td class="${rowClasses.join(' ')}" ${rowClickAttr}>${r + 1}${rowBadge ? ' ' + rowBadge : ''}</td>`;

      for (let c = 0; c < totalCols; c++) {
        if (!inCols(c)) {
          html += outCell(escHtml(ExcelParser.formatNumber(row[c])));
          continue;
        }
        const val = row[c];
        const display = ExcelParser.formatNumber(val);
        const hasError = validator ? validator.hasError(r, c) : false;
        const errorMsg = validator ? validator.getErrorMessage(r, c) : null;
        const isTextNumber = typeof val === 'string' && !isNaN(Validator._parseNumber(val));

        const cellClasses = [];
        if (hasError) {
          cellClasses.push('err-cell');
        } else if (mode === 'horizontal' && selectedIndices.includes(c)) {
          cellClasses.push(this._roleClass(c, mode, selectedIndices, selectedSigns));
        } else if (mode === 'vertical_row' && isRowSelected) {
          cellClasses.push(this._roleClass(r, mode, selectedIndices, selectedSigns));
        } else if (mode !== 'vertical_row' && selectedIndices.includes(c)) {
          cellClasses.push('sel-key');
        }

        if (isTextNumber) cellClasses.push('text-num-cell');
        const title = isTextNumber ? ' title="文字型數字：Excel 的 SUM 不會加總這格"' : '';
        html += `<td class="${cellClasses.join(' ')}" data-row="${r}" data-col="${c}"${title}>`;
        html += escHtml(display);
        if (isTextNumber) html += '<span class="text-num-tag">文字型數字</span>';
        if (errorMsg) html += `<span class="err-msg">${escHtml(errorMsg)}</span>`;
        html += '</td>';
      }
      html += '</tr>';
    }

    html += '</tbody></table>';
    container.innerHTML = html;
  },

  /**
   * 增量更新欄／列選取樣式，避免大型表格點擊時全量重繪
   */
  updateGridSelection({ container, mode, selectedIndices, selectedSigns }) {
    const table = container?.querySelector('table.data-grid');
    if (!table) return false;

    const ROLE_CLASSES = ['sel-input', 'sel-minus', 'sel-target', 'sel-key'];

    // 更新標題欄
    table.querySelectorAll('thead th[data-col]').forEach((th) => {
      const c = parseInt(th.dataset.col, 10);
      th.querySelector('.logic-tag')?.remove();
      th.classList.remove('selected', ...ROLE_CLASSES);

      const isSelected = mode !== 'vertical_row' && selectedIndices.includes(c);
      if (isSelected) {
        th.classList.add('selected', this._roleClass(c, mode, selectedIndices, selectedSigns));
        th.prepend(this._makeBadgeEl(c, mode, selectedIndices, selectedSigns));
      }
    });

    // 更新列頭
    table.querySelectorAll('tbody td.row-header').forEach((td) => {
      const r = parseInt(td.dataset.row, 10);
      td.querySelector('.logic-tag')?.remove();
      td.classList.remove('selected', ...ROLE_CLASSES);

      const isSelected = mode === 'vertical_row' && selectedIndices.includes(r);
      if (isSelected && !isNaN(r)) {
        td.classList.add('selected', this._roleClass(r, mode, selectedIndices, selectedSigns));
        td.appendChild(document.createTextNode(' '));
        td.appendChild(this._makeBadgeEl(r, mode, selectedIndices, selectedSigns));
      }
    });

    // 更新資料儲存格底色（不覆蓋 err-cell）
    table.querySelectorAll('tbody td[data-row][data-col]').forEach((td) => {
      td.classList.remove(...ROLE_CLASSES);
      if (td.classList.contains('err-cell')) return;

      const r = parseInt(td.dataset.row, 10);
      const c = parseInt(td.dataset.col, 10);
      if (mode === 'horizontal' && selectedIndices.includes(c)) {
        td.classList.add(this._roleClass(c, mode, selectedIndices, selectedSigns));
      } else if (mode === 'vertical_row' && selectedIndices.includes(r)) {
        td.classList.add(this._roleClass(r, mode, selectedIndices, selectedSigns));
      } else if (mode !== 'vertical_row' && selectedIndices.includes(c)) {
        td.classList.add('sel-key');
      }
    });

    return true;
  },

  /**
   * 渲染位於表格上方的引導／互動式算式條
   */
  renderFormulaBar({
    contentEl,
    mode,
    headers,
    selectedIndices,
    selectedSigns,
    onToggleSign,
    onRemoveIndex,
  }) {
    if (!contentEl) return;
    contentEl.innerHTML = '';

    const appendText = (text, cls = 'formula-text') => {
      const span = document.createElement('span');
      span.className = cls;
      span.textContent = text;
      contentEl.appendChild(span);
    };

    if (mode === 'horizontal_group') {
      appendText('系統將依標題列關鍵字自動橫向分組加總，可直接點「執行驗算」');
      return;
    }

    if (mode === 'vertical_group' || mode === 'vertical_indent') {
      if (selectedIndices.length === 0) {
        appendText('請點選代表項目名稱的欄位標題（例如：項目、科目）');
      } else {
        const idx = selectedIndices[0];
        const colName = headers[idx] || `第 ${idx + 1} 欄`;
        appendText('名稱欄：');
        const chip = document.createElement('span');
        chip.className = 'formula-chip chip-key';
        chip.textContent = `鍵 ${colName}`;
        contentEl.appendChild(chip);
        appendText('（點其他欄標題可切換，或直接執行驗算）', 'formula-subhint');
      }
      return;
    }

    // 手動模式（horizontal / vertical_row）：互動式算式 Chips
    const unitName = mode === 'horizontal' ? '欄' : '列';
    const labelOf = (idx) =>
      mode === 'horizontal' ? (headers[idx] || `第 ${idx + 1} 欄`) : `第 ${idx + 1} 列`;

    if (selectedIndices.length === 0) {
      appendText(`請點選${unitName === '欄' ? '欄位標題' : '列號'}建立算式（支援 Shift+點擊連選，最後一個為結果${unitName}）`);
      return;
    }

    appendText('算式：', 'formula-label');

    selectedIndices.forEach((idx, pos) => {
      const isTarget = pos === selectedIndices.length - 1 && selectedIndices.length > 1;
      const sign = (selectedSigns.get(idx) || 1) === 1 ? '+' : '−';

      if (isTarget) {
        appendText('=', 'formula-op');
      } else if (pos > 0) {
        // 運算符號由 chip 本身呈現，避免重複
      }

      const chip = document.createElement('span');
      chip.className = `formula-chip ${isTarget ? 'chip-target' : sign === '+' ? 'chip-input' : 'chip-minus'}`;

      if (!isTarget) {
        const signBtn = document.createElement('button');
        signBtn.type = 'button';
        signBtn.className = 'chip-sign-btn';
        signBtn.textContent = sign;
        signBtn.title = '點擊切換 ＋／−';
        signBtn.addEventListener('click', () => onToggleSign?.(idx));
        chip.appendChild(signBtn);
      } else {
        const eqSpan = document.createElement('span');
        eqSpan.className = 'chip-eq-badge';
        eqSpan.textContent = '結果';
        chip.appendChild(eqSpan);
      }

      const labelSpan = document.createElement('span');
      labelSpan.textContent = labelOf(idx);
      chip.appendChild(labelSpan);

      const removeBtn = document.createElement('button');
      removeBtn.type = 'button';
      removeBtn.className = 'chip-remove-btn';
      removeBtn.textContent = '×';
      removeBtn.title = '移除此項';
      removeBtn.addEventListener('click', () => onRemoveIndex?.(idx));
      chip.appendChild(removeBtn);

      contentEl.appendChild(chip);
    });

    if (selectedIndices.length === 1) {
      appendText(`請再點選至少 1 個${unitName}作為結果`, 'formula-subhint');
    } else {
      appendText('（點 ＋／− 可直接切換加減）', 'formula-subhint');
    }
  },
};

if (typeof module !== 'undefined' && module.exports) {
  module.exports = GridShared;
}
