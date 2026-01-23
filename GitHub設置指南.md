# GitHub 版本控制設置指南

## 步驟 1：初始化 Git 倉庫

### 方法 A：使用批次檔（推薦）
1. 雙擊執行 `setup_git.bat`
2. 腳本會自動：
   - 初始化 Git 倉庫
   - 添加主要檔案
   - 創建初始提交

### 方法 B：手動執行命令
在專案資料夾中開啟命令提示字元或 PowerShell，執行：

```bash
# 初始化 Git 倉庫
git init

# 添加檔案
git add .gitignore
git add README.md
git add requirements.txt
git add "APS郵件工具v05.py"
git add "greendb_ehs_checker_gui.py"
git add "Resource\ChatGPT Image 2025年7月21日 上午09_42_25.png"

# 創建初始提交
git commit -m "Initial commit: APS郵件工具專案"
```

## 步驟 2：在 GitHub 上創建新倉庫

1. 登入 GitHub（https://github.com）
2. 點擊右上角的 `+` 按鈕，選擇 `New repository`
3. 輸入倉庫名稱（例如：`aps-mail-tool`）
4. 選擇 `Private` 或 `Public`（建議選擇 Private，因為包含敏感資訊）
5. **不要**勾選 "Initialize this repository with a README"（因為我們已經有 README）
6. 點擊 `Create repository`

## 步驟 3：連接並推送到 GitHub

### 方法 A：使用批次檔（推薦）
1. 雙擊執行 `push_to_github.bat`
2. 輸入你的 GitHub 倉庫 URL（例如：`https://github.com/你的用戶名/倉庫名稱.git`）
3. 腳本會自動推送程式碼

### 方法 B：手動執行命令

```bash
# 設置遠端倉庫（替換成你的倉庫 URL）
git remote add origin https://github.com/你的用戶名/倉庫名稱.git

# 設置主分支名稱
git branch -M main

# 推送到 GitHub
git push -u origin main
```

## 重要注意事項

### ⚠️ 敏感檔案已排除

以下敏感檔案已透過 `.gitignore` 排除，**不會**上傳到 GitHub：

- `Resource/credentials.json`
- `Resource/service_account.json`
- `Resource/token.json`
- `Resource/*.json`
- `ehs-d-*.json`
- 所有日誌檔案
- 編譯產物（build/, dist/）

### 📝 後續更新程式碼

當你修改程式碼後，使用以下命令更新 GitHub：

```bash
# 查看變更
git status

# 添加變更的檔案
git add .

# 提交變更
git commit -m "描述你的變更"

# 推送到 GitHub
git push
```

## 常見問題

### Q: 推送時要求輸入帳號密碼？
A: GitHub 已不再支援密碼認證。請使用以下方式之一：
- **Personal Access Token (PAT)**：在 GitHub Settings > Developer settings > Personal access tokens 創建
- **SSH 金鑰**：設置 SSH 金鑰後使用 SSH URL（`git@github.com:用戶名/倉庫.git`）

### Q: 如何更新 .gitignore？
A: 直接編輯 `.gitignore` 檔案，然後執行：
```bash
git add .gitignore
git commit -m "更新 .gitignore"
git push
```

### Q: 如何查看提交歷史？
A: 執行 `git log` 查看所有提交記錄

### Q: 如何撤銷最後一次提交？
A: 執行 `git reset --soft HEAD~1`（保留變更）或 `git reset --hard HEAD~1`（刪除變更）

## 檔案說明

- `.gitignore` - Git 忽略檔案清單，定義哪些檔案不應上傳
- `README.md` - 專案說明文件
- `setup_git.bat` - 自動初始化 Git 倉庫的批次檔
- `push_to_github.bat` - 自動推送到 GitHub 的批次檔

## 完成！

設置完成後，你的程式碼已經在 GitHub 上進行版本控制了。可以開始使用 Git 來追蹤變更、協作開發和管理版本。
