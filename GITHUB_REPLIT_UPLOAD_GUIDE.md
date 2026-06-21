# GitHub / Replit 上傳說明

目前此電腦環境找不到 `git` 或 `gh` 指令，因此我已先把專案整理成可上傳狀態。

## 方法 A：安裝 Git 後上傳

安裝 Git for Windows 後，在此資料夾執行：

```powershell
git init
git add .
git commit -m "Initial production alert dashboard"
git branch -M main
git remote add origin https://github.com/YOUR_ACCOUNT/YOUR_REPO.git
git push -u origin main
```

請把 `YOUR_ACCOUNT/YOUR_REPO` 換成你的 GitHub repository。

## 方法 B：不安裝 Git，使用上傳腳本

此專案已提供 `Upload-ToGitHub.ps1`，會使用 GitHub API 上傳整理好的網站檔案。

執行：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File ".\Upload-ToGitHub.ps1"
```

腳本會要求貼上 GitHub Personal Access Token。Token 需要能寫入 `george0315tw-coder/employeespeed` 這個 repository。

預設上傳來源：

```text
outputs\github-upload\production-alert-dashboard
```

預設目標：

```text
https://github.com/george0315tw-coder/employeespeed
```

## 方法 C：用 GitHub 網頁上傳

1. 到 GitHub 建立新的 repository。
2. 選擇 `uploading an existing file`。
3. 上傳此專案資料夾內的檔案。
4. 不要上傳 `work/`，裡面可能有原始現場資料。

## Replit 匯入

1. 到 Replit 建立新 Repl。
2. 選擇 `Import from GitHub`。
3. 貼上 GitHub repository URL。
4. Replit 會讀取 `.replit` 並執行 `npm start`。

網站會以 Node.js 靜態伺服器提供 `public/` 內的頁面。
