# APS 郵件工具

APS 郵件工具是一個功能完整的郵件處理與自動化工具，支援郵件收發、Google Sheets 整合、Excel 處理等功能。

## 功能特色

- 📧 郵件收發功能（IMAP/SMTP）
- 📊 Google Sheets 整合
- 📈 Excel 檔案處理
- 🌐 網頁自動化（Selenium）
- 🖼️ 圖像處理（PIL）
- 📅 日期選擇器（tkcalendar）
- 🎨 現代化 GUI 介面（Tkinter）

## 系統需求

- Python 3.7+
- Windows 10/11

## 安裝步驟

### 1. 安裝 Python 依賴

```bash
pip install -r requirements.txt
```

### 2. 設置 Resource 資料夾

在專案根目錄下創建 `Resource` 資料夾，並放置以下檔案：

- `credentials.json` - Google API 認證檔案
- `service_account.json` - Google Service Account 認證檔案
- `token.json` - Google OAuth Token（執行後自動生成）

**⚠️ 注意：這些認證檔案包含敏感資訊，請勿上傳到版本控制系統！**

### 3. 執行程式

```bash
python APS郵件工具v05.py
```

## 專案結構

```
APS郵件工具資料夾/
├── APS郵件工具v05.py          # 主程式
├── greendb_ehs_checker_gui.py # GreenDB EHS 檢查工具 GUI
├── requirements.txt            # Python 依賴清單
├── Resource/                   # 資源檔案（認證資訊等）
│   ├── credentials.json
│   ├── service_account.json
│   └── token.json
└── README.md                   # 本檔案
```

## 主要功能模組

### 郵件處理
- IMAP 郵件接收
- SMTP 郵件發送
- 郵件附件處理
- 郵件編碼解碼

### Google Sheets 整合
- 讀取/寫入 Google Sheets
- Service Account 認證
- OAuth 2.0 認證

### Excel 處理
- 讀取/寫入 Excel 檔案
- 格式設定（顏色、字體、邊框等）
- 多種 Excel 格式支援（.xlsx, .xls）

### 網頁自動化

- Selenium WebDriver 整合
- Chrome/Edge 瀏覽器支援
- 自動化 Driver 更新

## 開發說明

### 打包成執行檔

專案包含多個打包腳本，可將 Python 程式打包成 Windows 執行檔：

- `build_exe.bat` - 標準打包
- `快速打包.bat` - 快速打包腳本
- `CMD打包.bat` - CMD 打包腳本

### 依賴套件

主要依賴套件請參考 `requirements.txt`：

- pandas - 資料處理
- openpyxl - Excel 處理
- gspread - Google Sheets API
- selenium - 網頁自動化
- tkcalendar - 日期選擇器
- Pillow - 圖像處理
- pyinstaller - 打包工具

## 注意事項

1. **認證檔案安全**：`Resource` 資料夾中的認證檔案不應上傳到公開版本控制系統
2. **環境變數**：某些功能可能需要設置環境變數或 API 金鑰
3. **瀏覽器驅動**：Selenium 功能會自動下載匹配的瀏覽器驅動程式

## 授權

本專案為內部工具，請勿外傳。

## 版本歷史

- v0.5 - 當前版本

## 聯絡資訊

如有問題或建議，請聯絡專案維護者。
