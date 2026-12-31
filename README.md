# 身評闖關病房

身體評估 AI 自學遊戲平台：腹部疼痛、腦中風與 NIHSS、下肢缺血與 PAOD、顏面神經麻痺、急性呼吸困難。

| 檔案 | 用途 |
|---|---|
| `index.html` | 學生前台 |
| `teacher.html` | 教師後台：學習情況、逐項評分、評語、成績匯出 |
| `assets/config.js` | 填入資料庫網址，唯一需要修改的檔案 |
| `assets/cases.js` | 五個單元的案例與題目 |
| `backend/Code.gs` | 貼到 Google Apps Script 的後端，資料存在您的 Google 試算表 |

GitHub 只放網頁。學生成績、老師評分和密碼都存在 Google 那一端。

## 上線

1. **後端**：新增 Google 試算表，開啟「擴充功能」→「Apps Script」，把 `backend/Code.gs` 全部貼上並儲存。
2. 「部署」→「新增部署作業」→「網頁應用程式」。執行身分選「我」，存取權選「所有人」，複製 `/exec` 結尾的網址。
3. **連線**：把網址貼進 `assets/config.js` 的 `API_URL`。
4. **前後台**：把這個資料夾的內容上傳到 GitHub 儲存庫，到 Settings → Pages，選 `main` 分支和 `/ (root)`。
5. 先開 `teacher.html` 設定後台密碼（至少 8 個字），再把 `index.html` 的網址給學生。

## 注意

- 免費帳號的 GitHub Pages 需要公開儲存庫，題目和答案因此看得到。不要上傳學生名單、密碼或金鑰。
- 題目若有修改，`assets/cases.js` 和 `backend/Code.gs` 內的題庫要一起更新。
- AI 病人要在教師後台貼上 Gemini API 金鑰。沒有金鑰時，病人依案例內容回答。
- 學生以學號和姓名登入，沒有密碼。計入成績前請確認身分。
- 所有案例皆為虛構，只供教學，不能取代臨床判斷與正式量表。
