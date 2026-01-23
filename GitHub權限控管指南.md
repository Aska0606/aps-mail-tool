# GitHub 權限控管指南

## 一、倉庫級別權限

### 1. 倉庫可見性（Visibility）

#### Private（私有倉庫）- **強烈推薦**
- ✅ 只有你授權的人才能看到和訪問
- ✅ 適合包含敏感資訊的專案
- ✅ 可以設置協作者權限
- ⚠️ 免費帳號限制：最多 3 個協作者

#### Public（公開倉庫）
- ⚠️ 任何人都可以看到程式碼
- ⚠️ 不適合包含敏感資訊的專案
- ✅ 完全免費，無協作者限制

**設置方式：**
1. 進入 GitHub 倉庫
2. 點擊 `Settings` > `General`
3. 在 `Danger Zone` 區域可以更改可見性

### 2. 協作者權限（Collaborator Access）

GitHub 提供三種協作者權限等級：

#### Read（唯讀）
- ✅ 可以查看和克隆倉庫
- ❌ 無法推送變更
- ❌ 無法修改設定

#### Write（寫入）
- ✅ 可以查看、克隆、推送變更
- ✅ 可以創建和刪除分支
- ❌ 無法修改倉庫設定
- ❌ 無法刪除倉庫

#### Admin（管理員）
- ✅ 擁有所有權限
- ✅ 可以修改倉庫設定
- ✅ 可以添加/移除協作者
- ✅ 可以刪除倉庫

**添加協作者：**
1. 進入倉庫 `Settings` > `Collaborators`
2. 點擊 `Add people`
3. 輸入 GitHub 用戶名或 Email
4. 選擇權限等級（Read/Write/Admin）
5. 協作者會收到邀請通知

## 二、分支保護規則（Branch Protection）

### 保護主分支（main/master）

**設置方式：**
1. 進入 `Settings` > `Branches`
2. 點擊 `Add rule` 或編輯現有規則
3. 輸入分支名稱（例如：`main`）

**可設置的保護選項：**

#### ✅ Require pull request reviews before merging
- 必須經過 Code Review 才能合併
- 可以要求至少 N 個審查者批准
- 可以要求特定人員審查

#### ✅ Require status checks to pass before merging
- 必須通過 CI/CD 檢查才能合併
- 適合有自動化測試的專案

#### ✅ Require conversation resolution before merging
- 必須解決所有討論才能合併

#### ✅ Require signed commits
- 要求提交必須經過 GPG 簽名

#### ✅ Require linear history
- 禁止合併提交，只允許 Rebase

#### ✅ Do not allow bypassing the above settings
- 即使是管理員也必須遵守規則

#### ✅ Restrict who can push to matching branches
- 限制只有特定人員可以推送
- 其他人必須通過 Pull Request

## 三、組織（Organization）權限管理

如果使用 GitHub Organization，可以設置更細緻的權限：

### 團隊（Teams）權限
- 可以創建團隊並分配權限
- 可以設置團隊對不同倉庫的權限
- 支援繼承和覆蓋權限

### 角色（Roles）
- **Owner**：組織擁有者，完全控制
- **Member**：一般成員
- **Outside collaborator**：外部協作者

## 四、敏感檔案保護

### 使用 .gitignore（已設置）
✅ 已排除以下敏感檔案：
- `Resource/credentials.json`
- `Resource/service_account.json`
- `Resource/token.json`
- `Resource/*.json`
- `ehs-d-*.json`

### GitHub Secrets（用於 CI/CD）
如果使用 GitHub Actions，可以將敏感資訊存儲在 Secrets：
1. 進入 `Settings` > `Secrets and variables` > `Actions`
2. 點擊 `New repository secret`
3. 輸入名稱和值
4. 在 Actions 工作流程中使用 `${{ secrets.SECRET_NAME }}`

### GitHub Security Advisories
- 可以私下報告安全漏洞
- 在修復後再公開

## 五、實際設置建議

### 對於 APS 郵件工具專案

#### 1. 設置為 Private 倉庫
```bash
# 在 GitHub 網頁上設置
Settings > General > Danger Zone > Change visibility > Make private
```

#### 2. 添加協作者（如果需要）
- 開發人員：**Write** 權限
- 審查人員：**Read** 權限（可升級為 Write）
- 專案管理員：**Admin** 權限

#### 3. 保護 main 分支
建議啟用：
- ✅ Require pull request reviews before merging
- ✅ Require at least 1 approval
- ✅ Do not allow bypassing

#### 4. 創建開發分支策略
```
main (受保護)
  ├── develop (開發分支)
  ├── feature/新功能名稱
  └── hotfix/緊急修復
```

## 六、權限檢查清單

### 初始設置
- [ ] 倉庫設為 Private
- [ ] 添加必要的協作者
- [ ] 設置適當的協作者權限
- [ ] 保護 main 分支
- [ ] 確認 .gitignore 正確排除敏感檔案

### 定期檢查
- [ ] 檢查協作者列表，移除不再需要的人員
- [ ] 審查分支保護規則
- [ ] 檢查是否有未授權的訪問
- [ ] 審查提交歷史，確認無敏感資訊洩露

## 七、常見權限問題

### Q: 如何撤銷某人的訪問權限？
A: `Settings` > `Collaborators` > 找到該用戶 > 點擊 `Remove`

### Q: 如何查看誰有權限訪問倉庫？
A: `Settings` > `Collaborators` 查看所有協作者列表

### Q: 如何限制只有特定人員可以合併 PR？
A: 在分支保護規則中設置 `Restrict who can push to matching branches`

### Q: 如何防止意外刪除倉庫？
A: 在分支保護規則中啟用 `Do not allow bypassing`，並限制 Admin 權限

### Q: 如何查看倉庫的訪問日誌？
A: `Settings` > `Audit log` 可以查看所有操作記錄

## 八、安全最佳實踐

1. **最小權限原則**：只給予必要的權限
2. **定期審查**：定期檢查協作者列表和權限設置
3. **使用 2FA**：啟用雙因素認證
4. **保護主分支**：設置分支保護規則
5. **敏感資訊管理**：使用 Secrets 和 .gitignore
6. **審查變更**：要求 Pull Request Review
7. **監控活動**：定期查看 Audit Log

## 九、權限設置腳本

如果需要批量管理權限，可以使用 GitHub CLI 或 API：

```bash
# 使用 GitHub CLI 添加協作者
gh api repos/:owner/:repo/collaborators/:username \
  -X PUT \
  -f permission=write

# 查看協作者列表
gh api repos/:owner/:repo/collaborators
```

## 總結

GitHub 提供了完整的權限控管機制，從倉庫可見性到細緻的分支保護規則。對於包含敏感資訊的專案（如 APS 郵件工具），建議：

1. ✅ 設為 **Private** 倉庫
2. ✅ 設置 **分支保護規則**
3. ✅ 使用 **.gitignore** 排除敏感檔案
4. ✅ 定期 **審查權限設置**
5. ✅ 要求 **Pull Request Review**

這樣可以確保程式碼安全，同時保持團隊協作的靈活性。
