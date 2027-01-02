# EX 表單

公司的快遞叫件登記表。同事用瀏覽器打開網址、用自己的 Google 帳號登入，就能在同一份表格新增、掃描、匯入、編輯，再複製或下載成 Excel。欄位順序和公司的 EX 表單 A 到 O 欄相同。

這份文件寫給接手開發和維護的人。

## 目前進度

| 項目 | 狀態 |
|---|---|
| 網頁：新增、編輯、搜尋、待補篩選、下拉選單、掃描單號、複製、匯入與下載 Excel | 完成 |
| 匯入全球快遞官網下載的託運單 PDF | 完成。要人工下載，屬於過渡做法 |
| 共用資料庫與即時更新（Firestore） | 完成 |
| Google 登入與成員名單 | 完成。規則在模擬器測過，正式網址部署後還要實際登入一次 |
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

## 第一次上線（Mac）

Firebase 專案 `ex-courier` 已經建好，Google 登入、資料庫、授權網域和第一位管理員也都設定過，只差部署。請用**建立這個專案的公司 Google 帳號**操作。

打開「終端機」，依序貼上：

**1. 確認有 Node.js 20 以上**

```
node -v
```

出現 `command not found` 或版本低於 20，請到 https://nodejs.org 下載 LTS 版安裝，再重開終端機。

**2. 下載專案**

```
mkdir -p ~/ex-form && curl -L https://github.com/aprol0831/ex-auto-register-demo/archive/refs/heads/firebase-hosting.tar.gz | tar -xz --strip-components=1 -C ~/ex-form && cd ~/ex-form
```

**3. 登入 Firebase**（會打開瀏覽器，請選公司帳號；終端機問要不要收集使用資料或啟用 Gemini 時，輸入 `n`）

```
npx -y firebase-tools@14.27.0 login --reauth
```

**4. 部署網站和資料庫規則**

```
npx -y firebase-tools@14.27.0 deploy --only hosting,firestore:rules
```

如果問 site name，請輸入 `ex-courier`。看到 `Deploy complete!` 就完成了。

**5. 確認**：打開 https://ex-courier.web.app ，用公司帳號登入，應該會看到表格和「成員」按鈕。再開一個無痕視窗，應該只看到登入畫面。

之後改程式，只要在 `~/ex-form` 重做第 4 步。

### 加入同事

管理員登入後按「成員」，輸入同事的 Google Email。公司帳號或個人 Gmail 都可以。沒加入的人登入後看不到任何資料；移除後立刻失去權限。

### 登入不了時

先在 [Firebase 主控台](https://console.firebase.google.com/project/ex-courier/authentication/providers) 檢查這幾項。如果曾照舊版說明改成共用密碼，也是照這裡恢復：

| 看到的狀況 | 檢查的地方 |
|---|---|
| 「Google 登入還沒有開啟」 | Authentication → 登入方式：Google 要開啟，「電子郵件/密碼」要關閉。Authentication → 設定 → 使用者動作：「允許建立帳戶（註冊）」要開啟，否則新同事第一次登入會失敗 |
| 「這個網址還沒加入授權網域」 | Authentication → 設定 → 授權網域：要有 `ex-courier.web.app`、`ex-courier.firebaseapp.com` |
| 「還沒有開通」 | 這個 Email 不在成員名單。管理員在網頁的「成員」加入 |
| 管理員自己也「還沒有開通」 | Firestore → 資料 → `members`：要有一份文件，文件 ID 是管理員的完整 Email（小寫），欄位 `role`（string）是 `admin` |
| Google 顯示「僅限機構內部使用」 | Google Cloud 的「Google 驗證平台 → 目標對象」改成「外部」，個人 Gmail 才能登入 |
| 在 LINE 裡打不開登入 | Google 不允許。請用 Safari 或 Chrome 開啟網址 |

舊版說明建立的使用者 `ex@ex-courier.firebaseapp.com` 已經用不到，可以刪除。留著也讀不到資料。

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

- 每一列只記錄最後修改的人，沒有完整的修改歷程。有人離職時，請在「成員」移除。
- 畫面最多載入最近 500 列，數字在 `public/cloud.js` 的 `MAX_ROWS`。
- 專案用免費的 Spark 方案，每天有讀寫次數上限，也沒有資料庫自動備份。請定期用「下載 Excel」留存。
- 掃描只會讀出單號。

## 注意

- 表格裡有姓名、電話和地址。真實資料、截圖、PDF 和 Dropbox 金鑰都不要放進 Git。測試只用虛構資料。
- 改了 `firestore.rules` 要部署才會生效，部署前請先跑 `npm test`。
- 不要在網頁裡放快遞官網的帳號密碼，也不要繞過對方的登入或驗證碼。
