# 給 Claude 的維護說明

這是 SAF 組的網站 https://gcms-fid-classifier.onrender.com ，推送到 `main` 後 Render 會自動上線（約 2～3 分鐘）。
一律用繁體中文回覆。程式庫和網站都是**公開的**。

## 更新「儀器指南」分頁

1. **只改 `guide/guide.md`**，不要手改 `static/suite/guide.html`（它是產生出來的）。
2. 照 `guide/guide.md` 第 7 節逐項到官網核對。查不到就說查不到，不要猜。
3. 先把「舊的 → 新的 → 來源網址」列給使用者看，**確認後才改**。
4. 改完同步更新：第一段的「最後更新」日期、第 7.1 節的「目前版本」、「資料來源」的查閱日期。
5. 執行 `python tools/build_guide.py`（只需要 Python 內建功能）。出現 `STOP` 或 `AUDIT FAILED` 就先修好。
6. 連到新的網域時，要把網域加進 `tools/audit_suite.py` 的 `LINK_HOSTS`。
7. commit、push，等線上版更新後，打開 https://gcms-fid-classifier.onrender.com/#guide 確認，才能說已上線。

價格欄位要看對身分：化工系看「本校」（不是「本系」）、共儀看「校內學術」、貴儀組看「國科會計畫」。
不可寫入：帳號、密碼、身分證字號、私人手機、e-mail。不要替使用者送出預約、登記單或付款。

## 其他部分

- FID 分類規則在 `app.py`，改動前先讀 `README_回來看這裡.md`，並先問 Jack。
- `static/suite/` 的其他工具由 `tools/build_suite.py` 產生，不要手改。
