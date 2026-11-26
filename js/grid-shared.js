/**
 * SumCheck - 共用表格渲染與工具模組
 * 供檔案模式 (App) 與貼上模式 (PasteApp) 共用，避免雙份邏輯分歧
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

  SAMPLE_DATA: [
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

  escHtml,

  /**
   * 讀取已儲存的邏輯與容差設定
   */
  loadSavedConfig() {
    try {
      const raw = localStorage.getItem(this.STORAGE_KEY);
      return raw ? JSON.parse(raw) : null;
    } catch {
      return null;
    }
  },

  /**
   * 儲存邏輯與容差設定至 localStorage
   */
  saveConfig(cfg) {
    try {
      localStorage.setItem(this.STORAGE_KEY, JSON.stringify(cfg));
    } catch {
      // ignore storage quota errors
    }
  },

  /**
   * 安全顯示 Toast 通知（不使用 innerHTML 拼接外部訊息）
   */
  showToast(container, type, message, duration = 3000) {
    if (!container) return;

    const toast = document.createElement('div');
    toast.className = `toast toast-${type}`;

    const icon = document.createElement('span');
    icon.className = 'toast-icon';
    icon.textContent = type === 'success' ? '✅' : '❌';

    const msg = document.createElement('span');
    msg.className = 'toast-message';
    msg.textContent = String(message ?? '');

    toast.appendChild(icon);
    toast.appendChild(msg);
    container.appendChild(toast);

    setTimeout(() => {
      toast.style.animation = 'slideOut 0.3s ease forwards';
      setTimeout(() => toast.remove(), 300);
    }, duration);
  },

  /**
   * 計算選取角色的底色樣式
   */
  _roleBg(idx, selectedIndices, selectedSigns) {
    const pos = selectedIndices.indexOf(idx);
    if (pos === -1) return '';
    const isTarget = pos === selectedIndices.length - 1 && selectedIndices.length > 1;
    if (isTarget) return 'background: var(--success-light);';
    const isPlus = (selectedSigns.get(idx) || 1) === 1;
    return `background: var(${isPlus ? '--info-light' : '--error-light'});`;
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

    let html = '<table class="data-grid"><thead><tr class="sticky-header">';
    html += '<th class="row-header">列</th>';

    for (let c = sColIdx; c < maxCol; c++) {
      const h = headers[c];
      const isSelected = mode !== 'vertical_row' && selectedIndices.includes(c);
      const isClickable = ['horizontal', 'vertical_group', 'vertical_indent'].includes(mode);

      let badge = '';
      let thStyle = '';
      let className = isClickable ? 'clickable' : '';
      if (isSelected) {
        className += ' selected';
        if (mode === 'horizontal') {
          const pos = selectedIndices.indexOf(c);
          const isTarget = pos === selectedIndices.length - 1 && selectedIndices.length > 1;
          thStyle = this._roleBg(c, selectedIndices, selectedSigns) + ' font-weight: 700;';
          if (isTarget) {
            badge = '<span class="logic-tag" style="background:var(--badge-target)">=</span>';
          } else {
            const isPlus = (selectedSigns.get(c) || 1) === 1;
            badge = `<span class="logic-tag" style="background:${isPlus ? 'var(--badge-input)' : 'var(--badge-minus)'}">${isPlus ? '+' : '-'}</span>`;
          }
        } else {
          badge = '<span class="logic-tag" style="background:#f59e0b">鍵</span>';
        }
      }

      const clickHandler = isClickable ? `data-col="${c}" data-action="toggle"` : '';
      html += `<th class="${className}" style="${thStyle}" ${clickHandler}>${badge}${escHtml(h || 'Col ' + (c + 1))}</th>`;
    }
    html += '</tr></thead><tbody>';

    for (let r = hRowIdx + 1; r < maxRow; r++) {
      const isRowSelected = mode === 'vertical_row' && selectedIndices.includes(r);
      if (filterActive && !errorRowSet.has(r) && !isRowSelected) {
        continue;
      }

      const row = data[r] || [];
      const isRowClickable = mode === 'vertical_row';

      let rowBadge = '';
      let rowClass = 'row-header' + (isRowClickable ? ' clickable' : '');

      if (isRowSelected) {
        rowClass += ' selected';
        const pos = selectedIndices.indexOf(r);
        const isTarget = pos === selectedIndices.length - 1 && selectedIndices.length > 1;
        if (isTarget) {
          rowBadge = '<span class="logic-tag" style="background:var(--badge-target)">=</span>';
        } else {
          const isPlus = (selectedSigns.get(r) || 1) === 1;
          rowBadge = `<span class="logic-tag" style="background:${isPlus ? 'var(--badge-input)' : 'var(--badge-minus)'}">${isPlus ? '+' : '-'}</span>`;
        }
      }

      const rowClickHandler = isRowClickable ? `data-row="${r}" data-action="toggle"` : '';
      const rowStyle = isRowSelected ? this._roleBg(r, selectedIndices, selectedSigns) + ' font-weight: 700;' : '';
      html += `<tr><td class="${rowClass}" style="${rowStyle}" ${rowClickHandler}>${r + 1} ${rowBadge}</td>`;

      for (let c = sColIdx; c < maxCol; c++) {
        const val = row[c];
        const display = ExcelParser.formatNumber(val);
        const hasError = validator ? validator.hasError(r, c) : false;
        const errorMsg = validator ? validator.getErrorMessage(r, c) : null;
        const isTextNumber = typeof val === 'string' && !isNaN(Validator._parseNumber(val));

        let cellClass = '';
        let style = '';

        if (hasError) {
          cellClass = 'err-cell';
        } else if (mode === 'horizontal' && selectedIndices.includes(c)) {
          style = this._roleBg(c, selectedIndices, selectedSigns);
        } else if (mode === 'vertical_row' && isRowSelected) {
          style = this._roleBg(r, selectedIndices, selectedSigns);
        } else if (isRowSelected || (mode !== 'vertical_row' && selectedIndices.includes(c))) {
          style = 'background: var(--primary-light);';
        }

        if (isTextNumber) cellClass += ' text-num-cell';
        const title = isTextNumber ? ' title="文字型數字：Excel 的 SUM 不會加總這格"' : '';
        html += `<td class="${cellClass.trim()}" style="${style}" data-row="${r}" data-col="${c}"${title}>`;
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

    const makeBadge = (idx) => {
      const span = document.createElement('span');
      span.className = 'logic-tag';
      if (mode === 'horizontal' || mode === 'vertical_row') {
        const pos = selectedIndices.indexOf(idx);
        const isTarget = pos === selectedIndices.length - 1 && selectedIndices.length > 1;
        if (isTarget) {
          span.style.background = 'var(--badge-target)';
          span.textContent = '=';
        } else {
          const isPlus = (selectedSigns.get(idx) || 1) === 1;
          span.style.background = isPlus ? 'var(--badge-input)' : 'var(--badge-minus)';
          span.textContent = isPlus ? '+' : '-';
        }
      } else {
        span.style.background = '#f59e0b';
        span.textContent = '鍵';
      }
      return span;
    };

    const getRoleBgColor = (idx) => {
      const pos = selectedIndices.indexOf(idx);
      if (pos === -1) return '';
      const isTarget = pos === selectedIndices.length - 1 && selectedIndices.length > 1;
      if (isTarget) return 'var(--success-light)';
      const isPlus = (selectedSigns.get(idx) || 1) === 1;
      return `var(${isPlus ? '--info-light' : '--error-light'})`;
    };

    // 更新標題欄
    table.querySelectorAll('thead th[data-col]').forEach((th) => {
      const c = parseInt(th.dataset.col, 10);
      th.querySelector('.logic-tag')?.remove();
      const isSelected = mode !== 'vertical_row' && selectedIndices.includes(c);
      th.classList.toggle('selected', isSelected);
      if (isSelected) {
        th.prepend(makeBadge(c));
        if (mode === 'horizontal') {
          th.style.background = getRoleBgColor(c);
          th.style.fontWeight = '700';
        } else {
          th.style.background = '';
          th.style.fontWeight = '';
        }
      } else {
        th.style.background = '';
        th.style.fontWeight = '';
      }
    });

    // 更新列頭
    table.querySelectorAll('tbody td.row-header').forEach((td) => {
      const r = parseInt(td.dataset.row, 10);
      td.querySelector('.logic-tag')?.remove();
      const isSelected = mode === 'vertical_row' && selectedIndices.includes(r);
      td.classList.toggle('selected', isSelected);
      if (isSelected && !isNaN(r)) {
        td.appendChild(document.createTextNode(' '));
        td.appendChild(makeBadge(r));
        td.style.background = getRoleBgColor(r);
        td.style.fontWeight = '700';
      } else {
        td.style.background = '';
        td.style.fontWeight = '';
      }
    });

    // 更新資料儲存格底色（不覆蓋 err-cell）
    table.querySelectorAll('tbody td[data-row][data-col]').forEach((td) => {
      if (td.classList.contains('err-cell')) {
        td.style.background = '';
        return;
      }
      const r = parseInt(td.dataset.row, 10);
      const c = parseInt(td.dataset.col, 10);
      if (mode === 'horizontal' && selectedIndices.includes(c)) {
        td.style.background = getRoleBgColor(c);
      } else if (mode === 'vertical_row' && selectedIndices.includes(r)) {
        td.style.background = getRoleBgColor(r);
      } else if (mode !== 'vertical_row' && selectedIndices.includes(c)) {
        td.style.background = 'var(--primary-light)';
      } else {
        td.style.background = '';
      }
    });

    return true;
  },

  /**
   * 更新操作提示／即時算式預覽
   */
  updateFormulaHint({ el, mode, headers, selectedIndices, selectedSigns }) {
    if (!el) return;

    if (mode === 'vertical_group' || mode === 'vertical_indent') {
      if (selectedIndices.length === 0) {
        el.textContent = '請點選代表項目名稱的欄位標題（例如：項目、科目）';
      } else {
        const idx = selectedIndices[0];
        const colName = headers[idx] || `第 ${idx + 1} 欄`;
        el.textContent = `已選名稱欄：「${colName}」，可直接點擊「執行驗算」（或點其他欄切換）`;
      }
      return;
    }

    if (!['horizontal', 'vertical_row'].includes(mode)) return;

    const unitName = mode === 'horizontal' ? '欄' : '列';
    const labelOf = (idx) =>
      mode === 'horizontal'
        ? (headers[idx] || `第 ${idx + 1} 欄`)
        : `第 ${idx + 1} 列`;

    if (selectedIndices.length === 0) {
      el.textContent = `請點選${unitName === '欄' ? '欄位標題' : '列號'}組合算式（最後點選的為結果${unitName}）`;
    } else if (selectedIndices.length === 1) {
      el.textContent = `已選「${labelOf(selectedIndices[0])}」，請繼續點選其他${unitName}（最後點選的為結果${unitName}；再次點擊可切換 +/− 或取消）`;
    } else {
      const target = selectedIndices[selectedIndices.length - 1];
      const formula = selectedIndices.slice(0, -1)
        .map((idx, i) => {
          const sign = (selectedSigns.get(idx) || 1) === 1 ? '+' : '−';
          return i === 0 && sign === '+' ? labelOf(idx) : `${sign} ${labelOf(idx)}`;
        })
        .join(' ');
      el.textContent = `算式：${formula} = ${labelOf(target)}（再次點擊可切換 +/− 或取消）`;
    }
  },
};

if (typeof module !== 'undefined' && module.exports) {
  module.exports = GridShared;
}
