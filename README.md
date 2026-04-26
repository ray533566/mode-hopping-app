# Mode Hopping Analysis — Streamlit Web App

一鍵分析 WRP / PC Raw 光學收發器測試資料，輸出 Excel 報告。

## 部署到 Streamlit Cloud（免費）

### 步驟 1 — 上傳到 GitHub

1. 到 [github.com](https://github.com) 建立一個新的 **public** repository（例如 `mode-hopping-app`）
2. 把這個資料夾裡的所有檔案上傳：
   ```
   app.py
   requirements.txt
   README.md
   ```

### 步驟 2 — 部署到 Streamlit Cloud

1. 前往 [share.streamlit.io](https://share.streamlit.io)
2. 用 GitHub 帳號登入
3. 點 **"New app"**
4. 選你的 repo → branch: `main` → Main file: `app.py`
5. 點 **"Deploy"** — 約 1~2 分鐘後網址就可以用了

### 步驟 3 — 分享給同事

部署完成後你會得到一個網址，例如：
```
https://your-name-mode-hopping-app.streamlit.app
```
把這個網址傳給同事，他們直接開瀏覽器就能使用，不需要安裝任何東西。

---

## 支援的資料格式

### PC Raw Data
- 每個 SN 兩個 CSV 檔：
  - `{SN}_Operational Current_{date}.csv`
  - `{SN}_Maximum Current_{date}.csv`
- 欄位名稱有 `[brackets]`

### WRP Raw Data
- 每個 SN 一個 CSV 檔（`P172254XXXXXX.csv`）
- 包含 `TESTNUMBER` / `TESTSN` / `EQUPMENT` 欄位

---

## 使用方式

1. 把所有 CSV 壓成一個 **ZIP 檔**
2. 上傳 ZIP
3. 選擇格式（或 Auto-detect）
4. 點 **Analyze**
5. 下載結果 Excel

---

## Issue 分類顏色對照

| Issue | 顏色 |
|---|---|
| Mode Hopping | 黃色 |
| SMSR | 橘色 |
| Multimode | 紅色 |
| TxP Less | 水藍色 |
| PASS | 綠色 |
