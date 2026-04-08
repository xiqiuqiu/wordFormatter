# WordFormatter

WordFormatter 是一個 Microsoft Word Web Add-in，用來將公文內容快速整理為符合 GB/T 9704-2012 的常用版式。專案目前已完成本地開發、Cloudflare 正式部署，以及 Windows 一鍵安裝分發包。

線上部署地址：

- https://wordformatter-addin.xiqiuqiu.workers.dev

## 目前能力

- 一鍵套用頁邊距：上 3.7cm、下 3.5cm、左 2.8cm、右 2.6cm
- 設定版心為 22 行 x 28 字
- 套用標題、正文、一級至四級標題常用字型與字級規則
- 中文字型使用方正小標宋、仿宋、黑體、楷體等候選字型
- 西文與數字統一使用 Times New Roman
- 在工作窗格中顯示執行狀態與最近日誌，便於排查 Word API 例外

## 已知限制

- 頁碼「-1-」與奇偶頁左右位置規則目前未自動化，仍需在 Word 中手動複核
- 部分機器若缺少對應中文字型，會回退到候選字型，版面可能略有差異
- 這是 Office Web Add-in，不是原生桌面 EXE；正式使用仍依賴 manifest 與線上前端資源

## 專案結構

- [Word](Word)：Word 外掛主工程
- [Word/src/taskpane/components/App.tsx](Word/src/taskpane/components/App.tsx)：主要格式化邏輯與工作窗格 UI
- [Word/manifest.xml](Word/manifest.xml)：開發用 manifest
- [Word/dist/manifest.xml](Word/dist/manifest.xml)：正式部署後使用的 manifest
- [Word/CLOUDFLARE_DEPLOY.md](Word/CLOUDFLARE_DEPLOY.md)：Cloudflare 部署說明
- [Word/distribution](Word/distribution)：Windows 分發安裝腳本與啟動文件
- [index.jsx](index.jsx)：最初的格式化原型參考實作

## 本地開發

環境需求：

- Node.js 16-20
- npm 7-10
- Windows 版 Microsoft Word

啟動方式：

```powershell
cd Word
npm install
npm start
```

啟動後會以開發模式註冊 manifest，並嘗試啟動 Word 載入外掛。

常用命令：

```powershell
cd Word
npm run build:dev
npm run validate
npm run stop
```

## 正式部署

Cloudflare 部署流程已內建在專案中：

```powershell
cd Word
$env:ADDIN_BASE_URL="https://your-addin.your-subdomain.workers.dev"
npm run build:cloudflare
npm run validate:dist
npm run deploy:cloudflare
```

更完整的說明見 [Word/CLOUDFLARE_DEPLOY.md](Word/CLOUDFLARE_DEPLOY.md)。

## 分發方式

目前倉庫內已提供 Windows 分發包：

- [Word/WordFormatter-package.zip](Word/WordFormatter-package.zip)

壓縮包解壓後，執行 `INSTALL_AND_LAUNCH.cmd` 即可：

1. 將正式 manifest 註冊到目前 Windows 使用者的 Office 開發者目錄
2. 複製必要檔案到本機資料夾
3. 開啟預先生成的 Word sideload 文件以載入外掛

分發包詳細說明可參考 [Word/distribution/README.txt](Word/distribution/README.txt)。

## 技術說明

- 前端：React 18 + Fluent UI 9
- 宿主：Office.js Word API
- 打包：Webpack
- 正式託管：Cloudflare Workers Static Assets

## 版本發佈

此倉庫使用 GitHub Release 釋出版本。建議將正式分發包 `Word/WordFormatter-package.zip` 作為 release asset 一併上傳，方便直接下載安裝。