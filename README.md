# 五味鼎 Daily Check — iPhone 全螢幕外殼（PWA shell）

這個資料夾是本機製作的靜態外殼：把 Daily Check（Apps Script 網頁 App）放進滿版 iframe，加上 PWA manifest 與圖示。

> 狀態：**只在本機**。尚未推 GitHub、尚未設定 DNS、尚未部署、尚未改 Apps Script。預定網域（暫定）是 `https://dailycheck.wuweidinchinesecuisine.com`。

做法比照 WWD Order 外殼（V75），但 Daily Check 是單頁應用，**沒有** postMessage 換頁橋接，也**沒有** service worker（Order 外殼同樣沒有）。

`index.html` 的 `EXEC_URL` 已填正式版 exec 網址。iframe `allow` 比照既有 Firebase 外框，並依 Login.html 實際需求加上 GPS 與拍照（`geolocation *`、`camera *`）；沒有使用麥克風，故未加 `microphone`。
