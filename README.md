# FAQ 轉換工具 (FAQ Converter)

這是一個專為處理 FAQ 資料設計的轉換工具，能夠在 JSON 和 Excel 格式之間進行雙向轉換，方便非技術人員編輯維護，也方便工程人員直接匯入系統使用。

## 🌟 主要功能

- **JSON 轉 Excel**
  - 支援一次上傳多份 JSON 檔案
  - 支援拖曳調整工作表（Sheet）的順序
  - 自動生成「填寫說明」頁面並置於首頁
  - 預設匯出檔名包含當日系統日期（例如：`faq_240624`）

- **Excel 轉 JSON**
  - 支援上傳一份維護好的 Excel 檔案
  - 自動將每個工作表（Sheet）獨立轉換為對應的 JSON 檔案
  - 提供設定匯出檔名，並會將所有轉換後的 JSON 檔案打包成一個 ZIP 壓縮檔


## 🛠️ 開發技術棧
- **前端核心**: React 19 + Vite
- **UI 樣式**: Tailwind CSS
- **圖示庫**: Lucide React
- **Excel 處理**: ExcelJS
- **檔案打包與下載**: JSZip & FileSaver.js