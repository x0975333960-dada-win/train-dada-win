# 大大升學新人培訓工作台：架構與維護說明（train.dada-win.com 版）

## 網址與位置

| 項目 | 位置 |
|---|---|
| 工作台網址 | https://train.dada-win.com |
| 畫面程式 | GitHub `x0975333960-dada-win/train-dada-win`（GitHub Pages） |
| 後端程式 | 試算表「大大升學新人培訓工作台」→ 擴充功能 → Apps Script |
| 資料 | 同一份試算表的「人員」「任務」「連結」工作表（公司帳號 x0975333960@dada-win.com） |
| Google 登入 | Google Cloud 專案 `dada-train-workbench` → Google Auth Platform，用戶端「train.dada-win.com」 |
| DNS | Squarespace → dada-win.com → CNAME `train` → x0975333960-dada-win.github.io |

## 運作方式

1. 同仁打開 train.dada-win.com，按「用 Google 登入」（公司信箱或個人 Gmail 都可以）。**一律用 Google 帳號，沒有工號或 PIN。** 沒有 Google 帳號的同仁，請先免費申請一個 Gmail。
2. 新同仁登入後按「申請加入」，只要填姓名。負責人核准時安排分校、身份、培訓角色（職務）與帶教導師，到職日期自動記為核准當天。系統自動產生內部編號（U001、U002…），同仁不需要知道。
3. 網頁把 Google 發的登入憑證送到 Apps Script 後端。後端向 Google 驗證是真的、而且是發給這個網站的，再換成工作台自己的登入憑證（6 小時有效）。
4. 後端依人員表判斷身份（負責人／導師／新人／待審核）。每一個操作都在後端檢查權限。
5. **培訓內容庫與連結只會送給已核准的人。** GitHub 上的網頁程式不含任何培訓內容或人員資料。

## 兩個 Apps Script 部署

| 部署 | 存取權 | 用途 |
|---|---|---|
| API for train.dada-win.com | 所有人 | train.dada-win.com 呼叫的 API（網址寫在 index.html 的 API_URL） |
| v1/v2 申請審核版 | 擁有 Google 帳戶的使用者 | 舊網址，現在會自動轉到 train.dada-win.com |

## 修改程式時

- **改後端（Code.gs）**：在 Apps Script 改完存檔 → 部署 → 管理部署作業 → 「API for train.dada-win.com」→ 編輯 → 版本選「建立新版本」→ 部署。API 網址不變。也請把 Code.gs 同步到 GitHub 的 `backend/` 當備份。
- **改畫面（index.html）**：改 GitHub repo 的 index.html，推上去 1–2 分鐘後自動更新。
- **內容庫（Lib.gs）**：只存在 Apps Script，不要放到 GitHub（GitHub repo 是公開的）。

## 試算表選單「培訓工作台」

| 選單 | 用途 |
|---|---|
| ① 初始化 | 只在第一次建立時用 |
| ② 設定 Claude API 金鑰 | AI 檢查用（sk-ant- 開頭） |
| ③ 設定 Google 登入用戶端 ID | 已設定，除非換用戶端，否則不用動 |
| 立即執行 AI 檢查／寄出提醒信 | 手動觸發每晚 00:30、每早 08:00 的排程 |

## 注意

- 負責人直接「新增人員」時，填對方登入用的 Google 帳號（Email）即可。
- 試算表不要分享給一般同仁（裡面有全部人的成果與分數）。
- Google 登入「用戶人數上限」：只要求 Email 與姓名的基本權限，不受 100 人上限影響；若之後加入其他 Google 權限，需要重新評估。
- 隱私權說明頁：https://train.dada-win.com/privacy.html


## 教材庫（2026-12 新增）
- 原始培訓資料 15 份（報到導引、行政內容細則、善化 WORKDO、兩校班務 SOP、冬令營兩份工具包、品牌規範、系統資料庫、增補手冊、資源總覽、師資盤點、打包索引等）已轉成網頁格式，存在試算表「教材庫」分頁。
- 欄位：文件代號｜標題｜來源檔案｜排序｜段落｜內容（HTML；單格上限約 5 萬字，超過就分成多列、段落 1、2…）。
- 內容只存在試算表，不放進公開的 GitHub repo；只有已核准的人登入後才讀得到（API：boot 回傳清單、getDoc 回傳單份內容）。
- 成長旅程的「參考素材」若對得到教材，會變成可點的連結並跳到相關段落。對照表在 index.html 的 DOCMAP。
- WORKDO 個案裡的學生、家長姓名已遮成「李○妤」這種格式。
