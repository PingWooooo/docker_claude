---
name: notebook-slide
description: 將文件轉換成 NotebookLM 風格的可編輯 pptx 投影片。當用戶想把文件做成簡報時使用。
---

# Notebook Slide

將 $ARGUMENTS 的文件一鍵轉換成專業投影片。

## 使用方式
```
/notebook-slide 檔案名稱 "簡報需求描述"
```

---

## 第一階段：讀取與評估文件

1. 解析 $ARGUMENTS，第一個空格前為檔案名稱，引號內為需求描述
2. 用 Read 工具讀取 `/workspace/[檔案名稱]`
3. 評估內容，若符合以下任一條件則需要 WebFetch 補充：
   - 字數少於 500 字
   - 缺乏具體數據
   - 背景說明薄弱
   - 需求描述含「深入」「完整」「詳細」「專家」

### 資料不足時：主動 WebFetch 補充

a. 從文件推斷 2~4 個核心關鍵詞
b. 依序嘗試抓取：
   - 繁中 Wikipedia：`https://zh.wikipedia.org/wiki/[關鍵詞]`
   - 英文 Wikipedia：`https://en.wikipedia.org/wiki/[keyword]`
   - 若涉及法規或標準，嘗試官方來源
c. 從抓取內容提取：重要數據、背景脈絡、專業定義、實際案例
d. 記錄所有成功抓取的 URL

---

## 第二階段：產生結構化摘要

整合原始文件與補充資料，用 Write 工具存到 `/workspace/summary.md`：
```
# 文件摘要：[檔名]

## 基本資訊
- 檔案：[檔名]
- 補充來源：[URL 列表或「無」]

## 核心主題
[一句話說明]

## 重點整理
1. [重點一]
2. [重點二]
3. [重點三]
（最多 7 點）

## 數據與金句
- [重要數字或引言]

## 投影片建議
- 建議頁數：[數字] 頁
- 建議架構：封面、[章節]...、結論
- 目標受眾：[根據需求判斷]
```

---

## 第三階段：規劃投影片結構

根據 summary.md 和需求描述規劃每一頁，
用 Write 工具存到 `/workspace/slides-plan.json`。

### Layout 選擇原則
- 有 2~4 個統計數字 → `stats`
- 有可比較的數值序列 → `bar_chart`
- 有時間順序或發展歷程 → `timeline`
- 有兩個概念並排對比 → `two_column`
- 有值得強調的金句 → `quote`
- 章節開始需要分隔 → `section`
- 一般重點條列 → `bullets`
- **圖表類 layout 至少佔總頁數的 40%**
- 第一頁固定 `cover`，最後一頁固定 `closing`

### JSON 格式
```json
{
  "source": "檔名.md",
  "total_pages": 頁數,
  "slides": [

    {
      "page": 1,
      "layout": "cover",
      "title": "標題（20字內）",
      "subtitle": "副標題",
      "source": "原始檔名"
    },

    {
      "page": 2,
      "layout": "stats",
      "title": "頁面標題",
      "stats_data": [
        {"number": "70%", "unit": "以上", "label": "範疇三佔總排放比例"}
      ]
    },

    {
      "page": 3,
      "layout": "bar_chart",
      "title": "頁面標題",
      "chart_data": [
        {"label": "範疇一", "value": 15, "unit": "%"},
        {"label": "範疇二", "value": 10, "unit": "%"},
        {"label": "範疇三", "value": 75, "unit": "%"}
      ]
    },

    {
      "page": 4,
      "layout": "timeline",
      "title": "頁面標題",
      "timeline_data": [
        {"year": "1998", "event": "GHG Protocol 創立"},
        {"year": "2001", "event": "企業標準首次發布"}
      ]
    },

    {
      "page": 5,
      "layout": "two_column",
      "title": "頁面標題",
      "left_column": {
        "title": "左欄標題",
        "points": ["要點1", "要點2"]
      },
      "right_column": {
        "title": "右欄標題",
        "points": ["要點1", "要點2"]
      }
    },

    {
      "page": 6,
      "layout": "bullets",
      "title": "頁面標題",
      "bullets": ["要點一", "要點二", "要點三"]
    },

    {
      "page": 7,
      "layout": "quote",
      "title": "引言出處",
      "quote": "引言內容（50字內）"
    },

    {
      "page": 8,
      "layout": "section",
      "title": "章節標題",
      "subtitle": "章節說明"
    },

    {
      "page": 9,
      "layout": "closing",
      "title": "結論",
      "bullets": ["結論要點1", "結論要點2"]
    }

  ]
}
```

注意：
- `total_pages` 與 `slides` 陣列長度一致
- `page` 從 1 開始連續編號
- 所有文字用繁體中文
- JSON 格式合法，不能有多餘逗號

---

## 第四階段：產生 pptx 檔案

依序執行以下 Bash 指令：

**步驟 1：安裝套件**
```bash
pip install python-pptx --break-system-packages -q
```

**步驟 2：找到 build_pptx.py**
```bash
find / -name "build_pptx.py" 2>/dev/null | head -1
```

**步驟 3：複製到 workspace**
```bash
cp [步驟2找到的路徑] /workspace/build_pptx.py
```

**步驟 4：執行產生**
```bash
python3 /workspace/build_pptx.py \
  /workspace/slides-plan.json \
  /workspace/slides.pptx
```

**步驟 5：確認檔案**
```bash
ls -lh /workspace/slides.pptx
```

若步驟 4 執行失敗，用 Read 工具讀取錯誤訊息，
檢查 slides-plan.json 的 JSON 格式是否合法後重試。

---

## 完成回報
```
✅ notebook-slide 完成！

📄 原始文件：[檔名]
🌐 補充來源：[URL 列表或「無」]
📊 投影片：共 [N] 頁（圖表頁 [M] 頁）
💾 輸出檔案：/workspace/slides.pptx

頁面結構：
  第1頁  cover      [標題]
  第2頁  [layout]   [標題]
  ...
  第N頁  closing    結論

👉 請到 workspace-pro 資料夾取得 slides.pptx
```