# RAG Frontend

本專案為 **Retrieval-Augmented Generation (RAG)** 系統的前端介面，提供與後端 LLM 系統互動的視覺化操作。

## 📂 專案結構

```
rag_frontend/
├── backend/      # 後端 API 串接
├── frontend/     # 前端頁面與元件
├── bin/          # 工具與執行腳本
└── etc/          # 設定檔與環境變數
```

## 🚀 安裝與啟動

### 1️⃣ 安裝相依套件

```bash
npm install
```

### 2️⃣ 啟動開發模式

```bash
npm run dev
```

### 3️⃣ 打包正式版本

```bash
npm run build
```

## ⚙️ 設定

* 請確認 `.env` 或設定檔內，API URL 指向正確的 RAG 後端服務。
* 預設後端 API 埠號為 `5000`，可於設定檔中修改。

## 📜 授權

本專案遵循 MIT License。
