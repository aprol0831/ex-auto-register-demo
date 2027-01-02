# EX 表單

公司的快遞叫件登記表。同事用瀏覽器打開網址、輸入一組共用密碼，就能在同一份表格新增、掃描、匯入、編輯，再複製或下載成 Excel。欄位順序和公司的 EX 表單 A 到 O 欄相同。

這份文件寫給接手開發和維護的人。

## 目前進度

| 項目 | 狀態 |
|---|---|
| 網頁：新增、編輯、搜尋、待補篩選、下拉選單、掃描單號、複製、匯入與下載 Excel | 完成 |
| 匯入全球快遞官網下載的託運單 PDF | 完成。要人工下載，屬於過渡做法 |
| 共用資料庫與即時更新（Firestore） | 完成 |
| 共用密碼登入 | 程式和規則完成，在模擬器測過。正式專案要照「第一次上線」設定 |
| Dropbox Excel 雙向同步 | 程式完成，只用虛構檔案、模擬器和假的 Dropbox 測過。還沒連過真的 Dropbox 或 Apps Script |
| 全球快遞自動帶入 | 未做。官網要人工登入，要先請業務窗口提供通知信或定期報表 |
| 順豐自動帶入 | 未做。QR Code 裡只有單號，其他欄位手動輸入；可以問順豐能否提供月結寄件明細 |
| Lalamove 自動帶入 | 先不做，公司很少使用 |
| 真實手機的相機掃描 | 還沒實測 |

## 檔案

```
public/            網站本體，不需要編譯，改了就能部署
  index.html       畫面和主要邏輯
  cloud.js         登入、即時同步、寫入
  config.js        Firebase 專案識別資料（公開的，不是密碼）
  ex-core.js       解析 EX 格式的 Excel，網頁和同步程式共用
  ex-xlsx.js       在瀏覽器讀寫 .xlsx
  gb-pdf.js        讀取全球快遞託運單 PDF
  firebase.js      由 npm run build 產生，不要直接修改
  其他 *.min.js    ZXing（掃描）和 PDF.js，授權條款放在旁邊
firestore.rules    資料庫權限，所有讀寫都在這裡把關
firebase.json      網站、規則、安全標頭和模擬器設定
sync/              Dropbox 同步，執行在 Google Apps Script
  engine.js        同步流程
  ex-sync.js       三方合併、直接修改原本的 Excel
  gas.js           Dropbox 和 Firestore 的連線
  dist/Code.gs     由 npm run build 產生，貼進 Apps Script 用
tests/             自動測試，只用虛構資料
```

## 在自己的電腦執行

需要 Node.js 20 以上。完整測試另外需要 Java 21 以上、Python 3 和 `openpyxl`，並在 macOS 或 Linux 執行（Windows 請用 WSL）。

```
npm install
npx playwright install chromium
npm start          # http://127.0.0.1:5000/?demo
npm test
```

網址加 `?demo` 會進入示範版：不用登入，資料是虛構的，只存在那台裝置。

## 第一次上線

需要 Firebase 專案 `ex-courier` 的權限。由專案擁有者在 Firebase 主控台的「使用者和權限」加入你的 Google 帳號。

1. **Authentication → 設定 → 使用者動作**：關閉「允許建立帳戶（註冊）」和「允許刪除帳戶」。
2. **Authentication → 登入方式**：開啟「電子郵件/密碼」，關閉 Google。
3. **Authentication → 使用者 → 新增使用者**：Email 填 `ex@ex-courier.firebaseapp.com`，密碼由公司管理的人自己輸入，至少 12 個字。這個 Email 只是帳號名稱，沒有信箱。
4. 執行 `npx firebase login`，再執行 `npm run deploy`。網站和資料庫規則會一起更新。也可以在主控台打開 Cloud Shell，用 `firebase deploy --only hosting,firestore:rules`，不用在自己的電腦登入。
5. 打開 https://ex-courier.web.app/ ，確認密碼錯誤時進不去、正確時看得到表格。

之後改程式只要重做第 4 步。

### 換密碼

這個帳號收不到重設密碼信。請在「使用者」刪除它，再用同一個 Email 和新密碼新增一次。表格資料不受影響，所有裝置要重新輸入密碼，已登入的裝置最慢約一小時後失效。

## 設定 Dropbox 同步

先用 EX 的**複本**測試，確認沒問題並得到公司同意後再改用正本。

1. 用公司的 Dropbox 帳號在 [Dropbox 開發者後台](https://www.dropbox.com/developers/apps) 建立 Scoped access 程式，權限勾 `files.metadata.read`、`files.content.read`、`files.content.write`，完成一次離線授權，取得 refresh token。
2. 用 Firebase 專案擁有者的 Google 帳號建立 Apps Script 專案，貼上 `sync/dist/Code.gs` 和 `sync/appsscript.json`。
3. 在「專案設定 → 指令碼屬性」填 `PROJECT_ID`、`DROPBOX_APP_KEY`、`DROPBOX_APP_SECRET`、`DROPBOX_REFRESH_TOKEN`、`DROPBOX_PATH`。有好幾張工作表時再填 `SHEET`。金鑰只放在這裡。
4. 手動執行一次 `syncNow` 並看記錄，正確後執行 `install`，之後每 5 分鐘同步一次。

同步規則：

- 用託運單號對應同一列。兩邊改不同欄位會合併；同一格兩邊都改過，網頁會列出來讓人選。
- 在 Excel 刪除的列會先問，不直接刪。一次少超過 5 列且超過 20% 時，整個同步會暫停。
- 只改有變動的儲存格，保留公式、格式、註解和其他工作表。
- 檔案版本不符時不寫入，下次再試。每天第一次寫入前，會在 `EX 備份` 資料夾留一份備份。

## 已知限制

- 共用密碼看不出是誰改的資料。有人離職時要換密碼。
- 畫面最多載入最近 500 列，數字在 `public/cloud.js` 的 `MAX_ROWS`。
- 專案用免費的 Spark 方案，每天有讀寫次數上限，也沒有資料庫自動備份。請定期用「下載 Excel」留存。
- 掃描只會讀出單號。

## 注意

- 表格裡有姓名、電話和地址。真實資料、截圖、PDF、密碼和 Dropbox 金鑰都不要放進 Git。測試只用虛構資料。
- 改了 `firestore.rules` 要部署才會生效，部署前請先跑 `npm test`。
- 不要在網頁裡放快遞官網的帳號密碼，也不要繞過對方的登入或驗證碼。
