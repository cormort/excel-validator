# SumCheck ✓

> 智能 Excel 數值驗算工具，自動檢查合計與小計錯誤

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](https://opensource.org/licenses/MIT)

🎬 操作示範影片：[demo.mp4](demo.mp4)（約 2 分 40 秒）

## ✨ 功能特色

- 📁 **兩種匯入方式** - 載入 Excel 檔（.xlsx / .xls / .ods / .csv），或從 Excel 複製後直接貼上
- 📊 **五種驗算模式** - 縱向／橫向、關鍵字分組、縮排分層、手動指定 A±B=C
- 🧪 **內建範例** - 每種模式各一份範例（各含 3 處錯誤），點「載入範例報表試用」即可體驗；看範例時切換模式會換成對應範例
- 🤖 **智能模式推薦** - 自動分析表格結構，推薦最適合的驗算模式
- 🎯 **錯誤面板** - 列出每個錯誤的「應為多少、差多少」，可逐一跳到儲存格、只看錯誤列；手機上預設收合
- ⚠️ **文字型數字警告** - 標出存成文字的數字（Excel 的 SUM 不會加總），列在錯誤面板與報告的警告區
- 📐 **設定範圍** - 指定標題列與起訖列／欄（欄位可填 A、AA 或欄號）；範圍外的列欄淡化顯示，設定有誤即時提示
- 🔑 **設定邏輯** - 報表範本、關鍵字、加總位置、容差、二階總計驗算；修改後自動清除舊結果，範本隨關鍵字顯示「自訂」
- 📑 **稽核報告** - 一鍵產生 HTML 報告（錯誤、警告、建議修正值），也可下載修正後的 Excel
- 🏠 **回到初始畫面** - 清除目前資料，重新載入其他檔案
- ⌨️ **快捷鍵** - `Ctrl/⌘ + Enter` 執行驗算
- 🌙 **明暗主題** - 支援 Light/Dark 模式切換
- 🚀 **零後端依賴** - 純前端運作，資料不會上傳

## 🎯 使用方式

### 線上使用
直接開啟 [GitHub Pages](https://cormort.github.io/excel-validator/)

### 本地使用
1. Clone 此專案
2. 用瀏覽器開啟 `index.html`

## 📖 驗算模式說明

| 模式 | 適用場景 | 操作方式 | 內建範例 |
|------|---------|---------|---------|
| **縱向 (關鍵字分組)** | 預算表、財務報表 | 選擇名稱欄，系統依關鍵字自動分組 | 預算表（主管／項目） |
| **縱向 (縮排分層)** | 階層結構表格 | 選擇名稱欄，系統依縮排自動辨識 | 費用階層表 |
| **橫向 (關鍵字分組)** | 一般報表 | 系統依標題關鍵字（如「小計」）自動結算 | 月報表（Q1／Q2 小計） |
| **橫向 (手動指定)** | 自訂公式 | 點選欄位設定 A±B=C | 收支表（收入 − 支出 = 淨額） |
| **縱向 (手動指定)** | 自訂公式 | 點選列設定 A±B=C | 存貨表（期初 + 進貨 − 銷貨 = 期末） |

## 🏗️ 專案結構

```
excel-validator-main/
├── index.html              # 主頁面
├── css/
│   ├── variables.css       # CSS 變數與主題
│   ├── components.css      # UI 元件樣式
│   └── main.css           # 主樣式整合
├── js/
│   ├── app.js             # 應用程式入口
│   ├── excel-parser.js    # Excel 解析模組
│   ├── validator.js       # 驗算邏輯模組
│   ├── smart-detect.js    # 智能偵測模組
│   ├── grid-shared.js     # 表格共用工具與範例資料
│   ├── workspace.js       # 檔案／貼上工作區 UI
│   └── report.js          # 報告產生模組
├── mcp/                   # MCP server：讓 AI agent 呼叫驗算引擎（見 mcp/README.md）
├── demo.mp4               # 操作示範影片
├── README.md
└── LICENSE
```

## 🛠️ 技術棧

- **Excel 解析**: [SheetJS](https://sheetjs.com/) (xlsx)
- **UI**: 原生 HTML/CSS/JavaScript
- **設計系統**: CSS Variables + 響應式設計
- **主題**: Light/Dark 模式

## 📝 授權條款

MIT License - 詳見 [LICENSE](LICENSE)

## 🤝 貢獻

歡迎提交 Issue 和 Pull Request！
