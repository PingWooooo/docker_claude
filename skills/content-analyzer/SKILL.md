---
name: content-analyzer
description: 分析 /workspace/summary.md，產生投影片用的 JSON 結構。在 file-reader 之後使用，為產生 pptx 做準備。支援文字、圖表、時間軸、統計數字、左右對比等多種版面。
---

# Content Analyzer

讀取 /workspace/summary.md，轉換成投影片的 JSON 資料結構，存到 /workspace/slides-plan.json。

## 步驟

1. 用 Read 工具讀取 /workspace/summary.md
2. 分析內容，依照以下原則規劃每一頁投影片：
   - 有數字、統計、市場規模 → 優先用 stats 或 bar_chart
   - 有時間順序、發展歷程 → 用 timeline
   - 有兩個概念對比 → 用 two_column
   - 有值得強調的金句 → 用 quote
   - 一般重點條列 → 用 bullets
   - 盡量讓圖表類 layout 佔總頁數的 40% 以上
3. 用 Write 工具將結果存到 /workspace/slides-plan.json

## Layout 類型與欄位規則

### cover（封面）
必要：title、subtitle
選用：source（資料來源檔名）
```json
{
  "page": 1,
  "layout": "cover",
  "title": "標題（不超過20字）",
  "subtitle": "副標題",
  "source": "原始檔名.md"
}
```

### stats（統計數字卡片）
有 2~4 個大數字時使用，視覺衝擊力最強
必要：title、stats_data
```json
{
  "page": 2,
  "layout": "stats",
  "title": "頁面標題",
  "stats_data": [
    {"number": "1.8兆", "unit": "美元", "label": "2030年市場規模"},
    {"number": "85%",   "unit": "企業", "label": "計畫導入AI"}
  ]
}
```

### bar_chart（長條圖）
有可比較的數值序列時使用（例如逐年成長、各項目比較）
必要：title、chart_data
```json
{
  "page": 3,
  "layout": "bar_chart",
  "title": "頁面標題",
  "chart_data": [
    {"label": "2022", "value": 420, "unit": "十億美元"},
    {"label": "2024", "value": 750, "unit": "十億美元"}
  ]
}
```

### timeline（時間軸）
有時間順序或發展階段時使用，最多6個節點
必要：title、timeline_data
```json
{
  "page": 4,
  "layout": "timeline",
  "title": "頁面標題",
  "timeline_data": [
    {"year": "2022", "event": "事件說明（15字內）"},
    {"year": "2024", "event": "事件說明（15字內）"}
  ]
}
```

### two_column（左右對比）
有兩個概念需要並排比較時使用
必要：title、left_column、right_column
```json
{
  "page": 5,
  "layout": "two_column",
  "title": "頁面標題",
  "left_column": {
    "title": "左欄標題",
    "points": ["要點1", "要點2", "要點3"]
  },
  "right_column": {
    "title": "右欄標題",
    "points": ["要點1", "要點2", "要點3"]
  }
}
```

### bullets（條列）
一般重點整理，每頁 2~5 點
必要：title、bullets
```json
{
  "page": 6,
  "layout": "bullets",
  "title": "頁面標題",
  "bullets": [
    "要點一（30字內）",
    "要點二（30字內）"
  ]
}
```

### quote（金句）
有值得強調的引言或核心主張時使用，整份簡報放 1~2 頁
必要：title、quote
```json
{
  "page": 7,
  "layout": "quote",
  "title": "引言出處或主題",
  "quote": "引言內容（50字內）"
}
```

### section（章節分隔）
內容較多需要分段時使用
必要：title
選用：subtitle
```json
{
  "page": 8,
  "layout": "section",
  "title": "章節標題",
  "subtitle": "章節說明"
}
```

### closing（結尾）
最後一頁，深色底
必要：title、bullets
```json
{
  "page": 9,
  "layout": "closing",
  "title": "結論",
  "bullets": ["結論要點1", "結論要點2"]
}
```

## 輸出格式

完整的 slides-plan.json 結構：
```json
{
  "source": "原始檔名.md",
  "total_pages": 頁數,
  "slides": [
    ... 依序放入每一頁的物件 ...
  ]
}
```

## 注意事項

- 第一頁固定是 cover，最後一頁固定是 closing
- total_pages 要和 slides 陣列的長度一致
- 每個 page 欄位要從 1 開始連續編號
- 所有文字內容用繁體中文
- JSON 格式要合法，不能有多餘的逗號

## 完成後

回報：「✅ 投影片規劃已儲存至 /workspace/slides-plan.json，共 [N] 頁，其中圖表類頁面 [M] 頁」