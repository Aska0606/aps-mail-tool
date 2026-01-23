# GitHub 中文化插件安裝指南

## 快速安裝（推薦）

### 方法一：GreasyFork 安裝（穩定版）

1. **安裝 Tampermonkey**
   - Chrome/Edge: [Tampermonkey 擴充功能](https://chrome.google.com/webstore/detail/tampermonkey/dhdgffkkebhmkfjojejmpbldmpobfkfo)
   - Firefox: [Tampermonkey 擴充功能](https://addons.mozilla.org/firefox/addon/tampermonkey/)

2. **開啟開發者模式**（Chrome/Edge 需要）
   - 進入「擴充功能」管理頁面
   - 開啟「開發者模式」
   - 確保 Tampermonkey 的「允許執行使用者腳本」已啟用

3. **安裝腳本**
   - 訪問 [GreasyFork 安裝頁面](https://greasyfork.org/zh-TW/scripts/435208)
   - 點擊「安裝此腳本」
   - 確認安裝

4. **完成**
   - 重新整理 GitHub 頁面即可看到中文化效果

### 方法二：GitHub 源安裝（開發版）

1. 安裝 Tampermonkey（同上）

2. 訪問以下任一連結安裝：
   - [繁體中文版](https://raw.githubusercontent.com/maboloshi/github-chinese/gh-pages/main_zh-TW.user.js)
   - [簡體中文版](https://raw.githubusercontent.com/maboloshi/github-chinese/gh-pages/main.user.js)

3. Tampermonkey 會自動偵測並提示安裝

## 本地安裝（進階）

如果已克隆倉庫到本地：

1. **下載檔案**
   - `main_zh-TW.user.js` - 主腳本（繁體中文）
   - `locals_zh-TW.js` - 詞庫檔案

2. **修改腳本引用路徑**
   - 打開 `main_zh-TW.user.js`
   - 找到 `@require` 行
   - 將線上 URL 改為本地路徑：
     ```javascript
     // @require file:///D:/github-chinese/locals_zh-TW.js
     ```

3. **Tampermonkey 設定**
   - 進入 Tampermonkey 設定
   - 將「配置模式」設為「進階」
   - 在「安全」中啟用「允許腳本存取本機檔案」

4. **安裝腳本**
   - 在 Tampermonkey 中點擊「新增腳本」
   - 貼上修改後的 `main_zh-TW.user.js` 內容
   - 儲存

## 功能說明

- ✅ 全面中文化 GitHub 介面（選單、按鈕、標題等）
- ✅ 智能正則匹配翻譯
- ✅ 支援專案描述翻譯
- ✅ 自動本地化時間元素
- ✅ 持續更新詞庫

## 版本說明

- **開發版**（GitHub 源）：每週五自動更新詞庫
- **穩定版**（GreasyFork）：每週一同步開發版，更穩定

## 問題排除

1. **無效果**
   - 確認 Tampermonkey 已啟用
   - 重新整理頁面
   - 檢查腳本是否在執行中（Tampermonkey 圖示）

2. **部分未翻譯**
   - 等待腳本載入完成
   - 檢查是否有錯誤訊息
   - 嘗試重新安裝腳本

3. **與其他擴充功能衝突**
   - 暫時停用其他 GitHub 相關擴充功能測試
   - 回報問題到 [GitHub Issues](https://github.com/maboloshi/github-chinese/issues)

## 相關連結

- [專案首頁](https://github.com/maboloshi/github-chinese)
- [GreasyFork 頁面](https://greasyfork.org/zh-TW/scripts/435208)
- [問題回報](https://github.com/maboloshi/github-chinese/issues)
