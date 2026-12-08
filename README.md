# Ntpc-BCG
新北市卡介苗工作人員業務管理系統

## 自動部署

GitHub `main` 分支有新提交時，Apps Script 會在約 10 分鐘內自動更新程式碼與網頁部署（`deploy.js`），不需要手動複製貼上或使用 clasp。

首次安裝（只需做一次）：

1. 到 https://script.google.com/home/usersettings 開啟「Google Apps Script API」。
2. Apps Script 編輯器 →「專案設定」→ 勾選「在編輯器中顯示 appsscript.json 資訊清單檔案」。
3. 在編輯器新增指令碼檔案 `deploy`，貼上 `deploy.js` 內容；再把 `appsscript.json` 換成本 repo 的版本，儲存。
4. 上方函式選單選 `setupAutoDeploy`，按「執行」，完成授權。

注意事項：

- 只有合併進 `main` 的修改才會上線；在 Apps Script 網頁編輯器直接修改的內容會被下一次自動部署覆蓋，請一律改 GitHub。
- 新增程式檔（.js / .html）時，要加到 `deploy.js` 的 `AUTO_DEPLOY_CONFIG.files`。
- 執行紀錄可在 Apps Script 左側「執行作業」查看；要停用請執行 `disableAutoDeploy`。

## 歷年指導紀錄欄位格式

「新北市在職清冊」工作表中的「歷年指導紀錄」欄位使用 JSON 儲存兩種紀錄。沒有資料時，兩個陣列都使用空陣列：

```json
{
  "assistantRecords": [
    { "year": 113 }
  ],
  "traineeRecords": [
    {
      "year": 113,
      "studentName": "學員姓名",
      "city": "所在縣市",
      "district": "行政區域",
      "unit": "服務單位名稱",
      "shots": 10
    }
  ]
}
```

管理者可在工作人員資料明細中的「歷年指導紀錄」按「直接修改」，透過表單新增、刪除或拖曳排序初訓年度及學員指導紀錄，填妥各欄位後儲存。排序僅限各自區塊內調整，系統會將表單資料轉為 JSON 儲存至清冊欄位。