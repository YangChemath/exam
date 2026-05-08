# 楊澈數學｜知識點出卷系統 v0.1

這是一個第一版 Streamlit 原型，用來測試：

- 上傳 Word 題庫
- 依照知識點 / 小單元 / 題型篩選
- 勾選題目加入組卷籃
- 設定考卷名稱、時間、配分
- 匯出學生版 Word
- 匯出教師詳解版 Word

## 本機執行

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Streamlit Cloud 部署

1. 建立 GitHub repo
2. 上傳以下三個檔案：
   - `app.py`
   - `requirements.txt`
   - `README.md`
3. 到 Streamlit Cloud 新增 App
4. 選擇 repo 與 `app.py`
5. Deploy

## Word 格式建議

建議題庫 Word 維持以下格式：

```text
知識點A：多項式的定義
A-1：認識多項式
題型一：多項式判定

1. 題目內容
【答案】答案內容
【詳解】
詳解內容
```

## 注意

目前是原型版，對 Word 方程式物件的支援有限。
正式版建議把題目本體保留成原始 Word 區塊或圖片，分類欄位則進資料庫。
