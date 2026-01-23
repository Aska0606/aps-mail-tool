# APS郵件工具 - 打包說明

## 📦 打包方式

### 方式一：使用 .spec 檔案（推薦）

1. 確保已安裝所有依賴：
```bash
pip install -r requirements.txt
```

2. 執行打包腳本：
```bash
build_exe.bat
```

3. 打包完成後，執行檔位於 `dist\APS郵件工具.exe`

### 方式二：資料夾模式（啟動更快）

執行：
```bash
build_exe_onedir.bat
```

打包完成後，整個程式位於 `dist\APS郵件工具\` 資料夾中。

## ⚡ 啟動速度優化

已實施的優化：

1. **背景載入 Google Sheet**：Google Sheet 設定載入改為背景執行緒，不阻塞 UI
2. **優化啟動畫面**：顯示實際載入進度
3. **打包優化**：排除不必要的模組，減少檔案大小

## 📋 打包前檢查清單

- [ ] `Resource\service_account.json` 存在
- [ ] `Resource\token.json` 存在（如需要）
- [ ] 所有依賴已安裝（`pip install -r requirements.txt`）
- [ ] 測試程式可正常執行

## 🚀 分發注意事項

### 單檔案模式（--onefile）
- 優點：單一 exe 檔案，方便分發
- 缺點：首次啟動較慢（需要解壓縮）
- 建議：適合個人使用或內部工具

### 資料夾模式（--onedir）
- 優點：啟動較快，檔案較小
- 缺點：需要整個資料夾一起分發
- 建議：適合正式分發

## 🔧 疑難排解

### 問題：打包失敗
- 檢查是否已安裝所有依賴
- 確認 Python 版本（建議 3.8+）
- 檢查是否有語法錯誤

### 問題：執行檔啟動很慢
- 首次啟動會較慢（解壓縮臨時檔案）
- 後續啟動會較快
- 可考慮使用 `--onedir` 模式

### 問題：找不到 Resource 資料夾
- 確認 `Resource` 資料夾與 exe 在同一目錄
- 檢查 `.spec` 檔案中的 `datas` 設定

### 問題：缺少模組錯誤
- 檢查 `hiddenimports` 是否包含所有必要模組
- 執行 `pyinstaller --collect-all 模組名稱` 收集所有子模組

## 📝 版本資訊

- 打包工具：PyInstaller
- Python 版本：建議 3.8+
- 打包模式：單檔案（--onefile）或資料夾（--onedir）

