# Production Alert Dashboard

紡織成衣現場產能警示工具原型。

## Replit 執行方式

1. 將此專案上傳到 GitHub。
2. 在 Replit 選擇 `Create Repl` -> `Import from GitHub`。
3. 匯入此 repository。
4. Replit 會執行：

```bash
npm start
```

網站入口：

```text
/index.html
```

## 目前網站內容

- `public/index.html`：入口頁
- `public/reports/產能警示報告.html`：主管巡查主報告
- `public/reports/生產人員產能報告.html`：員工產能報告
- `public/reports/每日產能趨勢模擬報告.html`：7 日趨勢模擬報告

## 分析工具

原始分析程式保留在：

```text
outputs/ProductionAlertTool.ps1
```

在 Windows PowerShell 執行範例：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File ".\outputs\ProductionAlertTool.ps1" -InputPath ".\work" -OutputDir ".\outputs\sample-run"
```

注意：`work/` 內通常包含現場原始 Excel 檔與員工資料，預設不納入 Git。
