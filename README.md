# EX 自動登記測試版

快遞叫件登記表的測試網頁：掃描單號自動新增一列，點列編輯，再複製貼回 Excel。

- 線上版：https://aprol0831.github.io/ex-auto-register-demo/
- 範例皆為虛構，不使用 API Key，也沒有連接快遞商、信箱或 Dropbox。
- 目前是示範模式：資料只留在使用者的裝置。掃描影像在任何模式都不會上傳。
- 共用模式：把 Firebase 專案的公開設定填入 `config.js` 後，名單上的人用 Google 帳號登入，看到同一份資料。讀寫權限由 `firestore.rules` 在伺服器端檢查，必須先發布到 Firebase。
- 掃描辨識使用 ZXing（Apache 2.0，見 zxing-LICENSE.txt）。
- 登入與同步使用 Firebase JS SDK（Apache 2.0，見 firebase-LICENSE.txt）。
- 匯入全球快遞託運單 PDF 是過渡做法，檔案只在瀏覽器裡讀取。使用 PDF.js（Apache 2.0，見 pdfjs-LICENSE.txt）。
- 可匯入與下載 EX 格式的 Excel（`ex-xlsx.js`），檔案只在瀏覽器裡處理。
