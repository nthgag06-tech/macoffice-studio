# MacOffice Studio — macOS 全能辦公套裝（Word / Excel / PowerPoint）

專為 **macOS** 打造的免費開源辦公軟體，提供貼近 **Microsoft Office for Mac** 的 Fluent Ribbon 繁體中文操作介面，並內建高保真 OOXML（`.docx`、`.xlsx`、`.pptx`）雙向讀寫與版面驗證引擎。

## 核心特色

- **仿 Microsoft Office for Mac 體驗**：原生 macOS 視窗標題列（`hiddenInset` 紅黃綠控制按鈕）、快速存取列、多檔案分頁、藍/綠/橘應用主題色、macOS 深色模式與快捷鍵（`⌘S`、`⇧⌘S`、`⌘O`、`⌘P`）。
- **Word 文字處理（`.docx`）**：
  - 精準實體紙張排版（A4 / Letter / B5、直向 / 橫向、標準 / 窄 / 中等 / 寬邊界）、公分尺規、導覽大綱窗格、頁首頁尾與頁碼。
  - 自訂 OOXML 解析器與 `docx` 匯出引擎，保留字型（含中文字型）、字級、色彩、螢光筆、段落對齊與行距、項目與編號清單、表格與跨欄底色、內嵌圖片。
  - 內建 **「OOXML 精準比對預覽」**（`docx-preview`），編輯後可一鍵編譯成真實 `.docx` 確認最終分頁零跑版。
- **Excel 試算表（`.xlsx`）**：
  - 內建 **HyperFormula 公式引擎**，支援 380+ Excel 函數（`SUM`、`AVERAGE`、`IF`、`VLOOKUP`、`COUNTIF`、跨工作表參照等）。
  - 完整支援跨欄置中（合併儲存格）、拖曳調整欄寬/列高、框線、千分位/貨幣/百分比數值格式、凍結頂端列、排序、條件化正負值標色、即時連動圖表（直條/折線/圓餅圖）與狀態列即時平均值/計數/加總。
  - 透過 **ExcelJS** 雙向讀寫 `.xlsx`，同時保留公式與預計算快取結果，在微軟 Excel 或 macOS 預覽中都能無縫開啟。
- **PowerPoint 簡報（`.pptx`）**：
  - 16:9（`13.333" × 7.5"`）與 4:3（`10" × 7.5"`）座標 1:1 映射引擎，避免匯出 `.pptx` 後物件位移。
  - 支援文字方塊、幾何圖案、圖片、可編輯表格、原生圖表、智慧置中對齊輔助線、佈景主題切換、演講者備忘稿，以及全螢幕放映（含轉場動畫與紅色虛擬雷射筆）。

## 本機開發與打包至 macOS `.dmg`

### 1. 本機啟動（macOS / Windows 皆可）

```bash
npm install
# 瀏覽器即時預覽模式
npm run dev
# 或啟動 Electron 桌面應用程式
npm run dev:electron
```

### 2. 在 Mac 上打包為原生 `.dmg` 安裝檔（支援 Apple Silicon M1–M4 與 Intel）

```bash
npm install
npm run dist:mac
```

完成後，安裝檔將輸出至 `release/` 目錄（含 `arm64` 與 `x64` 的 `.dmg` 與 `.zip`），並已內建 `.docx`、`.xlsx`、`.pptx` 的 macOS Finder 雙擊檔案關聯設定。

> **若您目前手邊只有 Windows 電腦**：專案已附帶 [`.github/workflows/build-mac.yml`](.github/workflows/build-mac.yml)，推送至 GitHub 後即可在 Actions 頁面一鍵觸發雲端 macOS 編譯並下載 `.dmg` 安裝檔。
