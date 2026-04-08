# Cloudflare 部署說明

本專案可透過 Cloudflare Workers Static Assets 部署為 Office Add-in 的正式前端站點。

## 1. 設定正式網址

在 PowerShell 中先設定正式 HTTPS 網址。網址必須是最終對外可訪問的 Cloudflare 網址。

```powershell
$env:ADDIN_BASE_URL="https://your-addin.your-subdomain.workers.dev"
```

如果你已綁定自訂網域，也可以直接填入自訂網域，例如：

```powershell
$env:ADDIN_BASE_URL="https://addin.example.com"
```

## 2. 建置正式版本

```powershell
npm run build:cloudflare
npm run validate:dist
```

產物會輸出到 `dist/`，其中 `dist/manifest.xml` 已經會改寫成正式網址。

## 3. 部署到 Cloudflare

```powershell
npm run deploy:cloudflare
```

此命令會：

1. 重新建置正式版
2. 驗證 `dist/manifest.xml`
3. 透過 `wrangler.jsonc` 將 `dist/` 部署到 Cloudflare

## 4. 分發給使用者

部署完成後，請使用 `dist/manifest.xml` 進行 Office 外掛分發，而不是原始的 `manifest.xml`。

可用方式：

1. Microsoft 365 Admin Center 集中部署
2. Shared Folder Catalog 測試安裝
3. AppSource 上架

## 5. 重要提醒

1. Office Add-in 的安裝依賴 `manifest.xml`，不是 `.exe` 安裝包。
2. 正式網址必須使用 HTTPS。
3. 若未設定 `ADDIN_BASE_URL`，正式建置會使用預設示例網址，分發前務必改成自己的 Cloudflare 網址。