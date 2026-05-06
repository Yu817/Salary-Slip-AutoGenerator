# Automatic Salary Slip Generator (薪資明細自動產生器)

![Python](https://img.shields.io/badge/Python-3.10+-blue)
![Framework](https://img.shields.io/badge/UI-CustomTkinter-orange)
![License](https://img.shields.io/badge/license-MIT-green)

這是一款為企業行政設計的薪資明細自動化處理工具。透過視覺化介面輸入員工薪資數據，一鍵生成符合勞基法規範的薪資明細表（Word 與 PDF 格式）。

## ✨ 功能特色

- **📊 結構化薪資管理**：將薪資區分為「約定薪資結構 (A)」、「非固定支付項目 (B)」與「應代扣項目 (C)」，自動計算實領金額。
- **👥 員工主檔維護**：內建本地資料庫，可儲存員工姓名、入帳帳號與各項薪資參數，支援快速載入與切換。
- **📅 歷史快照系統**：自動保存每個月分的薪資發放紀錄，方便隨時追蹤、修改或重新產生單據。
- **📑 雙格式輸出**：
  - **Word (.docx)**：基於範本精確帶入數據，保留高度可編輯性。
  - **PDF**：透過 Word 引擎自動轉換，確保排版不跑位，適合直接發送給員工。
- **🎨 現代化介面**：採用 `CustomTkinter` 打造深色/淺色模式切換的專業介面。

## 🛠️ 技術細節

- **UI Framework**: `CustomTkinter` (基於 tkinter 的現代化封裝)
- **Document Engine**: `python-docx`
- **PDF Conversion**: `pywin32` (需安裝 Microsoft Word 環境)
- **Data Persistence**: `SQLite3` 與 `JSON` 雙重持久化機制。

## 📦 安裝與執行

1. 安裝必要套件：
   ```bash
   pip install customtkinter python-docx pywin32
   ```
2. 執行主程式：
   ```bash
   python salary_slip_app.py
   ```

## ⚠️ 注意事項 (隱私與安全)

- **數據排除**：為了保護隱私，推送到 GitHub 的版本已透過 `.gitignore` 排除所有的 `salary_data.json`、`salary_history.db` 以及生成的薪資明細檔案。
- **範本檔案**：本程式啟動時需要 `薪資明細表_範本.docx`。請確保根目錄存在正確的範本格式。

## 📄 授權協議

本專案採用 [MIT License](LICENSE) 授權。
