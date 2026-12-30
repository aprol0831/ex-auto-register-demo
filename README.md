# EX 自動登記測試版

快遞叫件登記表的測試網頁：掃描單號自動新增一列，點列編輯，再複製貼回 Excel。

- 線上版：https://aprol0831.github.io/ex-auto-register-demo/
- 沒有連接快遞商、信箱或 Dropbox。這個儲存庫不放任何真實資料；掃描影像不會上傳。
- 目前是共用模式：名單上的人用 Google 帳號登入，看到同一份資料。`config.js` 是公開的 Firebase 專案識別資料，不是密碼；讀寫權限由 `firestore.rules` 在伺服器端檢查，改了規則要到 Firebase 重新發布。
- 把 `config.js` 的設定改成 `null` 會回到示範模式：資料只留在使用者的裝置，範例皆為虛構。
- 掃描辨識使用 ZXing（Apache 2.0，見 zxing-LICENSE.txt）。
- 登入與同步使用 Firebase JS SDK（Apache 2.0，見 firebase-LICENSE.txt）。
- 匯入全球快遞託運單 PDF 是過渡做法，檔案只在瀏覽器裡讀取。使用 PDF.js（Apache 2.0，見 pdfjs-LICENSE.txt）。
- 可匯入與下載 EX 格式的 Excel（`ex-xlsx.js`），檔案只在瀏覽器裡處理。
