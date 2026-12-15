/**
 * Excel 驗算大師 - 驗算邏輯模組
 * 核心驗算引擎
 */

const Validator = {
    errors: new Map(),
    corrections: new Map(),
    warnings: [],
    _tolerance: 1.0,

    /**
     * 執行驗算
     * @param {Object} options - 驗算選項
     * @returns {Object} 驗算結果
     */
    validate(options) {
        this.errors.clear();
        this.corrections.clear();

        const {
            mode,
            sheetData,
            headerRow,
            endRow,
            startCol,
            endCol,
            selectedIndices,
            selectedSigns,
            keywords,
            sumDirection,
            tolerance,
            checkGrandTotal = false,
        } = options;

        this._tolerance = (typeof tolerance === 'number' && !isNaN(tolerance) && tolerance >= 0) ? tolerance : 1.0;

        const hRowIdx = headerRow - 1;
        const sColIdx = startCol - 1;
        const maxRow = endRow || sheetData.length;
        const maxCol = endCol || (sheetData[hRowIdx]?.length || 0);
        const headers = sheetData[hRowIdx] || [];

        switch (mode) {
            case 'vertical_group':
                this._validateVerticalGroup({
                    sheetData, hRowIdx, maxRow, sColIdx, maxCol,
                    nameColIndex: selectedIndices[0],
                    triggerKeywords: keywords.trigger,
                    excludeKeywords: keywords.exclude,
                    sumDirection,
                    checkGrandTotal,
                });
                break;

            case 'horizontal_group':
                this._validateHorizontalGroup({
                    sheetData, headers, hRowIdx, maxRow, sColIdx, maxCol,
                    triggerKeywords: keywords.trigger,
                    excludeKeywords: keywords.exclude,
                });
                break;

            case 'vertical_indent':
                this._validateVerticalIndent({
                    sheetData, hRowIdx, maxRow, sColIdx, maxCol,
                    nameColIndex: selectedIndices[0],
                });
                break;

            case 'horizontal':
                this._validateHorizontalManual({
                    sheetData, hRowIdx, maxRow,
                    selectedIndices, selectedSigns,
                });
                break;

            case 'vertical_row':
                this._validateVerticalManual({
                    sheetData, sColIdx, maxCol,
                    selectedIndices, selectedSigns,
                });
                break;
        }

        // 警告：驗算範圍內存成文字的數字（本工具會加總，但 Excel 的 SUM 會略過）
        this.warnings = [];
        for (let r = hRowIdx + 1; r < maxRow; r++) {
            const row = sheetData[r] || [];
            for (let c = sColIdx; c < maxCol; c++) {
                const val = row[c];
                if (typeof val === 'string' && !isNaN(this._parseNumber(val))) {
                    this.warnings.push({ row: r, col: c, message: `文字型數字「${val}」：Excel 的 SUM 不會加總這格` });
                }
            }
        }

        return this.getResults();
    },

    /**
     * 縱向關鍵字分組驗算
     */
    _validateVerticalGroup(opts) {
        const { sheetData, hRowIdx, maxRow, sColIdx, maxCol, nameColIndex,
            triggerKeywords, excludeKeywords, sumDirection, checkGrandTotal = false } = opts;

        for (let c = sColIdx; c < maxCol; c++) {
            if (c === nameColIndex) continue;

            let tempSum = 0;
            let pendingCheck = null;
            let pendingGrandTotal = null;
            let groupSumTotal = 0;
            let groupCount = 0;

            for (let r = hRowIdx + 1; r < maxRow; r++) {
                const row = sheetData[r];
                if (!row) continue;

                const name = String(row[nameColIndex] || '');
                const val = this._parseNumber(row[c]);
                const isNum = !isNaN(val);

                const isTrigger = triggerKeywords.some(k => name.includes(k));
                const isExclude = excludeKeywords.some(k => name.includes(k));

                if (isExclude) {
                    if (sumDirection === 'top' && pendingCheck !== null) {
                        this._checkValue(pendingCheck.row, c, tempSum, pendingCheck.target);
                        groupSumTotal += pendingCheck.target;
                        groupCount++;
                        pendingCheck = null;
                        tempSum = 0;
                    }
                    if (checkGrandTotal && isNum) {
                        if (groupCount > 0) {
                            this._checkValue(r, c, groupSumTotal, val);
                            groupSumTotal = 0;
                            groupCount = 0;
                            tempSum = 0;
                            pendingGrandTotal = null;
                        } else if (sumDirection === 'bottom' && tempSum !== 0) {
                            this._checkValue(r, c, tempSum, val);
                            tempSum = 0;
                        } else if (sumDirection === 'top' && pendingGrandTotal === null) {
                            // 歸戶式報表的總計列常放在最上方（各分組之前）
                            pendingGrandTotal = { row: r, target: val };
                        }
                    }
                    continue;
                }

                if (isTrigger) {
                    if (sumDirection === 'bottom') {
                        // 加總在下方：先累計，遇到關鍵字時驗算
                        if (isNum) {
                            this._checkValue(r, c, tempSum, val);
                            groupSumTotal += val;
                            groupCount++;
                        }
                        tempSum = 0;
                    } else {
                        // 加總在上方：遇到關鍵字時記錄待驗算
                        if (pendingCheck !== null) {
                            this._checkValue(pendingCheck.row, c, tempSum, pendingCheck.target);
                            groupSumTotal += pendingCheck.target;
                            groupCount++;
                        }
                        tempSum = 0;
                        pendingCheck = isNum ? { row: r, target: val } : null;
                    }
                } else {
                    if (isNum) tempSum += val;
                }
            }

            // 處理最後一組（加總在上方）
            if (sumDirection === 'top' && pendingCheck !== null) {
                this._checkValue(pendingCheck.row, c, tempSum, pendingCheck.target);
                groupSumTotal += pendingCheck.target;
                groupCount++;
            }

            // 處理位於最上方的二階總計列
            if (checkGrandTotal && sumDirection === 'top' && pendingGrandTotal !== null && groupCount > 0) {
                this._checkValue(pendingGrandTotal.row, c, groupSumTotal, pendingGrandTotal.target);
            }
        }
    },

    /**
     * 橫向關鍵字分組驗算
     */
    _validateHorizontalGroup(opts) {
        const { sheetData, headers, hRowIdx, maxRow, sColIdx, maxCol,
            triggerKeywords, excludeKeywords } = opts;

        for (let r = hRowIdx + 1; r < maxRow; r++) {
            const row = sheetData[r];
            if (!row) continue;

            let tempSum = 0;

            for (let c = sColIdx; c < maxCol; c++) {
                const headerName = String(headers[c] || '');
                const val = this._parseNumber(row[c]);
                const isNum = !isNaN(val);

                if (triggerKeywords.some(k => headerName.includes(k))) {
                    if (isNum) this._checkValue(r, c, tempSum, val);
                    tempSum = 0;
                } else if (!excludeKeywords.some(k => headerName.includes(k))) {
                    if (isNum) tempSum += val;
                }
            }
        }
    },

    /**
     * 縱向縮排驗算
     */
    _validateVerticalIndent(opts) {
        const { sheetData, hRowIdx, maxRow, sColIdx, maxCol, nameColIndex } = opts;

        // 計算每列的縮排層級與是否為空白分隔列
        const rowLevels = [];
        const isRowEmpty = [];
        for (let r = hRowIdx + 1; r < maxRow; r++) {
            const row = sheetData[r];
            const name = row ? String(row[nameColIndex] ?? '') : '';
            rowLevels[r] = this._countLeadingSpaces(name);

            let empty = name.trim() === '';
            if (empty && row) {
                for (let c = sColIdx; c < maxCol; c++) {
                    if (c === nameColIndex) continue;
                    if (!isNaN(this._parseNumber(row[c]))) {
                        empty = false;
                        break;
                    }
                }
            }
            isRowEmpty[r] = empty;
        }

        // 對每個數值欄位進行驗算
        for (let c = sColIdx; c < maxCol; c++) {
            if (c === nameColIndex) continue;

            for (let r = hRowIdx + 1; r < maxRow - 1; r++) {
                if (isRowEmpty[r]) continue;

                // 找下一筆非空白列，判斷是否縮排更深（表示這是一個父節點）
                let nextIdx = r + 1;
                while (nextIdx < maxRow && isRowEmpty[nextIdx]) nextIdx++;
                if (nextIdx >= maxRow) continue;

                if (rowLevels[nextIdx] > rowLevels[r]) {
                    const targetLevel = rowLevels[nextIdx];
                    let childrenSum = 0;
                    let hasChild = false;

                    // 加總同層級的子項目（忽略中間的空白分隔列）
                    for (let k = nextIdx; k < maxRow; k++) {
                        if (isRowEmpty[k]) continue;
                        if (rowLevels[k] <= rowLevels[r]) break;
                        if (rowLevels[k] === targetLevel) {
                            const val = this._parseNumber(sheetData[k]?.[c]);
                            if (!isNaN(val)) {
                                childrenSum += val;
                                hasChild = true;
                            }
                        }
                    }

                    if (hasChild) {
                        const targetVal = this._parseNumber(sheetData[r]?.[c]);
                        if (!isNaN(targetVal)) {
                            this._checkValue(r, c, childrenSum, targetVal);
                        }
                    }
                }
            }
        }
    },

    /**
     * 橫向手動驗算 (A±B=C)
     */
    _validateHorizontalManual(opts) {
        const { sheetData, hRowIdx, maxRow, selectedIndices, selectedSigns } = opts;

        if (selectedIndices.length < 2) return;

        const targetIdx = selectedIndices[selectedIndices.length - 1];
        const inputs = selectedIndices.slice(0, -1);

        for (let r = hRowIdx + 1; r < maxRow; r++) {
            const row = sheetData[r];
            if (!row) continue;

            const targetVal = this._parseNumber(row[targetIdx]);
            if (isNaN(targetVal)) continue;

            let sum = 0;
            inputs.forEach(i => {
                const v = this._parseNumber(row[i]);
                sum += (isNaN(v) ? 0 : v) * (selectedSigns.get(i) || 1);
            });

            this._checkValue(r, targetIdx, sum, targetVal);
        }
    },

    /**
     * 縱向手動驗算 (A±B=C)
     */
    _validateVerticalManual(opts) {
        const { sheetData, sColIdx, maxCol, selectedIndices, selectedSigns } = opts;

        if (selectedIndices.length < 2) return;

        const targetIdx = selectedIndices[selectedIndices.length - 1];
        const inputs = selectedIndices.slice(0, -1);

        for (let c = sColIdx; c < maxCol; c++) {
            const targetVal = this._parseNumber(sheetData[targetIdx]?.[c]);
            if (isNaN(targetVal)) continue;

            let sum = 0;
            inputs.forEach(r => {
                const v = this._parseNumber(sheetData[r]?.[c]);
                sum += (isNaN(v) ? 0 : v) * (selectedSigns.get(r) || 1);
            });

            this._checkValue(targetIdx, c, sum, targetVal);
        }
    },

    /**
     * 檢查數值並記錄錯誤
     */
    _checkValue(row, col, calculated, actual) {
        const tolerance = (typeof this._tolerance === 'number' && !isNaN(this._tolerance)) ? this._tolerance : 1.0;
        if (Math.abs(calculated - actual) > tolerance + 1e-9) {
            const key = this.getErrorKey(row, col);
            const expected = Number(calculated.toFixed(10));
            const diff = Number((actual - expected).toFixed(10));
            this.errors.set(key, {
                row,
                col,
                expected,
                actual,
                diff,
                message: `應為 ${expected.toLocaleString()} (差 ${diff >= 0 ? '+' : ''}${diff.toLocaleString()})`,
            });
            this.corrections.set(key, expected);
        }
    },

    /**
     * 取得驗算結果
     */
    getResults() {
        const errorList = Array.from(this.errors.values());
        const totalDiff = Number(errorList.reduce((sum, e) => sum + e.diff, 0).toFixed(10));
        const absTotalDiff = Number(errorList.reduce((sum, e) => sum + Math.abs(e.diff), 0).toFixed(10));

        return {
            errorCount: this.errors.size,
            errors: this.errors,
            corrections: this.corrections,
            errorList,
            totalDiff,
            absTotalDiff,
            hasErrors: this.errors.size > 0,
            warnings: this.warnings,
        };
    },

    /**
     * 取得錯誤鍵值
     */
    getErrorKey(row, col) {
        return `${row}:${col}`;
    },

    /**
     * 檢查儲存格是否有錯誤
     */
    hasError(row, col) {
        return this.errors.has(this.getErrorKey(row, col));
    },

    /**
     * 取得儲存格錯誤訊息
     */
    getErrorMessage(row, col) {
        const error = this.errors.get(this.getErrorKey(row, col));
        return error?.message || null;
    },

    /**
     * 數值解析
     */
    _parseNumber(val) {
        if (val === null || val === undefined || val === '') return NaN;
        if (typeof val === 'number') return Number.isFinite(val) ? val : NaN;

        let cleanStr = String(val)
            .trim()
            .replace(/[\uFF0D\u2212]/g, '-')
            .replace(/\uFF0B/g, '+')
            .replace(/[,，\s]/g, '');
        if (cleanStr === '') return NaN;

        let isNeg = false;
        if (cleanStr.startsWith('(') && cleanStr.endsWith(')')) {
            isNeg = true;
            cleanStr = cleanStr.slice(1, -1);
        }

        if (cleanStr.startsWith('-')) {
            isNeg = !isNeg;
            cleanStr = cleanStr.slice(1);
        } else if (cleanStr.startsWith('+')) {
            cleanStr = cleanStr.slice(1);
        }

        const isPercent = /[%％]+$/.test(cleanStr);
        cleanStr = cleanStr.replace(/[%％]+$/g, '');

        // 安全移除常見貨幣前綴／後綴（例如 NT$、USD、€、£、元）
        cleanStr = cleanStr
            .replace(/^(?:NT\$|US\$|HK\$|TW\$|TWD|USD|JPY|RMB|CNY|EUR|GBP|[\$￥¥€£])/i, '')
            .replace(/(?:TWD|USD|JPY|RMB|CNY|EUR|GBP|元)$/i, '');

        if (cleanStr.startsWith('-')) {
            isNeg = !isNeg;
            cleanStr = cleanStr.slice(1);
        } else if (cleanStr.startsWith('+')) {
            cleanStr = cleanStr.slice(1);
        }

        if (!/^(?:\d+\.?\d*|\.\d+)$/.test(cleanStr)) return NaN;

        let num = Number(cleanStr);
        if (!Number.isFinite(num)) return NaN;
        if (isNeg && num !== 0) num = -num;
        return isPercent ? num / 100 : num;
    },

    /**
     * 計算前導空白數
     */
    _countLeadingSpaces(str) {
        if (!str || typeof str !== 'string') return 0;
        const match = str.match(/^[\s\u00a0\u3000]*/);
        return match ? match[0].length : 0;
    },

    /**
     * 清除狀態
     */
    reset() {
        this.errors.clear();
        this.corrections.clear();
        this.warnings = [];
    },
};

// 匯出模組
if (typeof module !== 'undefined' && module.exports) {
    module.exports = Validator;
}
