---
name: pptx-builder
description: 讀取 /workspace/slides-plan.json，用 Python 產生可編輯的 pptx 投影片。在 content-analyzer 之後使用。
---

# PPTX Builder

將 slides-plan.json 轉換成真正可編輯的 .pptx 檔案。

## 步驟

1. 確認 /workspace/slides-plan.json 存在，若無則報錯停止

2. 用 Bash 確認並安裝 python-pptx：
   pip install python-pptx --break-system-packages -q

3. 把 skill 資料夾裡的 build_pptx.py 複製到 /workspace/：
   先用 Bash 執行：find / -name "build_pptx.py" 2>/dev/null | head -1
   找到路徑後，cp [找到的路徑] /workspace/build_pptx.py

4. 用 Bash 執行：
   python3 /workspace/build_pptx.py /workspace/slides-plan.json /workspace/slides.pptx

5. 確認 /workspace/slides.pptx 存在後回報：
   「✅ 投影片已產生：/workspace/slides.pptx，請到 workspace-pro 資料夾取得檔案」