# ACT-009 公益服裝義賣

3501 × 3502 十週年紀念公益服裝：整套 5 件 NT$3,000，單件隨機 NT$600。扣除製作成本後餘款全數捐贈桃園市推廣動物保護協會。

目前 `index.html` 尚未設定 Google Apps Script 網址，可直接開啟；在填入網址前，送出表單不會寫入資料。正式上線前請先完成串接，並經創辦人核准。

## 三步驟部署

1. **建立 Google Sheets 與 Apps Script**
   - 使用公司帳號的試算表 [ACT-009_3501x3502_十週年公益服裝認購統計表](https://docs.google.com/spreadsheets/d/1ygaHj7AEzHMg0Hcz6HAdhSQjuwcH97dpai3V8_P_LBs/edit)，開啟「擴充功能 → Apps Script」（或建立新的獨立式 Apps Script 專案），將 `Code.gs` 全部貼上並儲存。請勿覆蓋原 ACT-009 報名專案。
   - 在編輯器選擇 `setupSheet` 並執行，依畫面完成授權。這會初始化「公益服裝認購紀錄」、「即時統計總覽」與「尺寸明細統計」三張工作表，並依主紀錄重建尺寸明細。
   - 點選「部署 → 新增部署作業 → 網頁應用程式」，執行身分選「我」，誰可以存取選「所有人」，完成部署後複製以 `/exec` 結尾的網址。開啟該網址應看到 `{"ok":true,...}`。

2. **串接網頁**
   - 將上述網址貼入 `index.html` 內的 `const GAS_ENDPOINT = "";` 引號內。
   - 匯款資訊已依 [ACT-009 活動報名頁面](https://act009.xplorekaleidoscope.com/#register) 填入：玉山銀行（808）、帳號 1171979086007、戶名 陳祿元。如需變更，請同步修改頁面中的匯款資訊、常見問題及 `BANK_TRANSFER_INFO`。
   - 用測試資料送出一筆，確認試算表有新增紀錄，再刪除該筆測試資料。
   - 試算表維持 18 欄。「取貨方式」（第 14 欄）儲存 pickupMethod，內容為「ACT-009 新春聯誼晚宴現場領取」或「郵寄配送」；「收件地址」（第 15 欄）儲存 shippingAddress，選擇郵寄配送時必填，現場領取時留空。

3. **發布至 Cloudflare Pages**
   - 程式碼存放於 [xk2022/ACT-009-charity-apparel](https://github.com/xk2022/ACT-009-charity-apparel)。
   - Cloudflare Pages 專案為 act009-charity-apparel，正式分支為 main。
   - 經創辦人核准後，建立獨立發布目錄，只放入 index.html 與 assets/，再以 Wrangler 部署。請勿公開 Code.gs、README.md、.git 或預覽截圖。

## 上線前確認

- 本頁僅登記訂單，採直接匯款至 ACT-009 相同帳戶或現場確認，不經二清金流。
- 尺寸表已更新為 UA2350 系列 S 至 4XL；郵寄運費及單件隨機款式範圍，請由主辦單位確認。頁面使用創辦人提供的六張正式服飾設計圖，存放於 assets/。離線開啟或打包時，請將 index.html 與 assets/ 放在一起。
- 隱藏款卡片目前提供測試用的圖稿預覽按鈕；正式公開前若要保留驚喜，請移除該按鈕及 `mysteryActual` 範本。
- 頁面目前保留 `noindex, nofollow`。正式開放且希望搜尋引擎收錄時，可移除此 meta 標籤。
- 試算表含個人資料，請勿公開分享。主辦單位核款後，手動將「對帳狀態」改為「已對帳」（統計亦相容舊稱「已核款」）。手動刪除訂單時，請同步刪除「尺寸明細統計」中相同訂單編號的資料，或在 Apps Script 執行 `rebuildSizeDetails`。
- 修改 `Code.gs` 後，須在「部署 → 管理部署作業」更新為新版本，網址才會使用最新程式。

## UA2350 尺寸更新

1. 發布新版網頁前，先用公司帳號開啟認購試算表的 Apps Script，儲存更新後的 `Code.gs`，執行 `migrateSizeSummary()`。此函式只更新「即時統計總覽」的尺寸統計，不會重建或更改訂單。
2. 確認「即時統計總覽」B24 至 H24 為 S、M、L、XL、2XL、3XL、4XL。舊訂單的 XS 會計入 J 欄，且包含在 I 欄合計中。
3. 在「部署 → 管理部署作業」將原網頁應用程式更新為新版本，保留原網址。開啟原網址，確認回傳的 `sizes` 包含 4XL。
4. 再發布 Cloudflare Pages。切勿以另建部署作業的方式更換網址。
