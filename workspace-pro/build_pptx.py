import json
import sys
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.chart.data import ChartData
from pptx.enum.chart import XL_CHART_TYPE
import math

# ── NotebookLM 風格色彩系統 ────────────────────────────
# 主色調：乾淨白底 + 深藍強調（Presenter Slides 風格）
BG_WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
BG_DARK      = RGBColor(0x0D, 0x1B, 0x2A)   # 深海藍（封面用）
ACCENT_BLUE  = RGBColor(0x1A, 0x73, 0xE8)   # Google 藍
ACCENT_TEAL  = RGBColor(0x00, 0xBF, 0xD8)   # 亮青（圖表用）
ACCENT_GREEN = RGBColor(0x0F, 0x96, 0x69)   # 深綠（數據用）
ACCENT_AMBER = RGBColor(0xF9, 0xAB, 0x00)   # 琥珀（強調數字）
TEXT_DARK    = RGBColor(0x20, 0x21, 0x24)   # 近黑
TEXT_MID     = RGBColor(0x5F, 0x63, 0x68)   # 中灰
TEXT_LIGHT   = RGBColor(0xFF, 0xFF, 0xFF)   # 白
LINE_COLOR   = RGBColor(0xE8, 0xEA, 0xED)   # 淡灰線

SLIDE_W = Inches(13.33)
SLIDE_H = Inches(7.5)

# ── 基礎工具函數 ───────────────────────────────────────

def set_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_textbox(slide, text, left, top, width, height,
                font_size=20, bold=False, color=TEXT_DARK,
                align=PP_ALIGN.LEFT, italic=False, wrap=True):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return txBox

def add_rect(slide, left, top, width, height, fill_color, line_color=None):
    shape = slide.shapes.add_shape(1, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if line_color:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(0.5)
    else:
        shape.line.fill.background()
    return shape

def add_rounded_rect(slide, left, top, width, height, fill_color):
    """用圓角矩形（MSO_SHAPE 5 = ROUNDED_RECTANGLE）"""
    from pptx.util import Emu
    shape = slide.shapes.add_shape(5, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    # 調整圓角程度
    shape.adjustments[0] = 0.05
    return shape

def add_top_stripe(slide, color=ACCENT_BLUE, height=Inches(0.08)):
    """NotebookLM 風格的頂部色條"""
    add_rect(slide, 0, 0, SLIDE_W, height, color)

def add_slide_number(slide, page_num, total, color=TEXT_MID):
    add_textbox(slide, f"{page_num} / {total}",
                Inches(12.3), Inches(7.1), Inches(1), Inches(0.35),
                font_size=11, color=color, align=PP_ALIGN.RIGHT)

# ── Layout 函數 ────────────────────────────────────────

def make_cover(slide, data, page_num, total):
    """封面：深藍底，大白字，副標題"""
    set_bg(slide, BG_DARK)

    # 頂部亮色細條
    add_rect(slide, 0, 0, SLIDE_W, Inches(0.06), ACCENT_BLUE)

    # 左側裝飾塊
    add_rect(slide, Inches(0.5), Inches(1.8),
             Inches(0.12), Inches(2.2), ACCENT_TEAL)

    # 主標題
    add_textbox(slide, data["title"],
                Inches(0.9), Inches(1.8), Inches(11.2), Inches(2.0),
                font_size=52, bold=True, color=TEXT_LIGHT)

    # 分隔線
    add_rect(slide, Inches(0.9), Inches(4.0),
             Inches(4.0), Inches(0.03), ACCENT_TEAL)

    # 副標題
    subtitle = data.get("subtitle", "")
    if subtitle:
        add_textbox(slide, subtitle,
                    Inches(0.9), Inches(4.2), Inches(11.2), Inches(0.9),
                    font_size=22, color=RGBColor(0xBD, 0xC1, 0xC6))

    # 底部來源標注
    source = data.get("source", "")
    if source:
        add_textbox(slide, f"資料來源：{source}",
                    Inches(0.9), Inches(6.8), Inches(11), Inches(0.4),
                    font_size=11, color=RGBColor(0x80, 0x86, 0x8D),
                    italic=True)


def make_bullets(slide, data, page_num, total):
    """條列頁：白底，左側色條，圖示圓點"""
    set_bg(slide, BG_WHITE)
    add_top_stripe(slide)

    # 標題區背景
    add_rect(slide, 0, Inches(0.08), SLIDE_W,
             Inches(1.35), RGBColor(0xF8, 0xF9, 0xFA))

    # 標題
    add_textbox(slide, data["title"],
                Inches(0.7), Inches(0.25), Inches(11.5), Inches(0.9),
                font_size=30, bold=True, color=TEXT_DARK)

    # 條列項目
    bullets = data.get("bullets", [])
    colors = [ACCENT_BLUE, ACCENT_TEAL, ACCENT_GREEN,
              ACCENT_AMBER, ACCENT_BLUE]

    for i, bullet in enumerate(bullets[:5]):
        top = Inches(1.7) + i * Inches(0.98)
        dot_color = colors[i % len(colors)]

        # 圓形色點
        dot = slide.shapes.add_shape(
            9,  # OVAL
            Inches(0.55), top + Inches(0.22),
            Inches(0.28), Inches(0.28)
        )
        dot.fill.solid()
        dot.fill.fore_color.rgb = dot_color
        dot.line.fill.background()

        # 條列文字
        add_textbox(slide, bullet,
                    Inches(1.05), top, Inches(11.5), Inches(0.88),
                    font_size=21, color=TEXT_DARK)

        # 淡色底線
        if i < len(bullets) - 1:
            add_rect(slide, Inches(0.55), top + Inches(0.9),
                     Inches(12.2), Inches(0.01), LINE_COLOR)

    add_slide_number(slide, page_num, total)


def make_stats(slide, data, page_num, total):
    """統計數字頁：大數字視覺化，NotebookLM infographic 風格"""
    set_bg(slide, BG_WHITE)
    add_top_stripe(slide)

    add_textbox(slide, data["title"],
                Inches(0.7), Inches(0.25), Inches(11.5), Inches(0.9),
                font_size=30, bold=True, color=TEXT_DARK)

    stats = data.get("stats_data", [])
    colors = [ACCENT_BLUE, ACCENT_TEAL, ACCENT_GREEN, ACCENT_AMBER]

    # 根據數量決定排版
    n = len(stats)
    card_w = Inches(11.5 / n) - Inches(0.3)
    start_x = Inches(0.7)

    for i, stat in enumerate(stats[:4]):
        left = start_x + i * (card_w + Inches(0.3))
        top = Inches(1.8)
        clr = colors[i % len(colors)]

        # 卡片背景
        card = slide.shapes.add_shape(
            5, left, top, card_w, Inches(4.2))
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor(0xF8, 0xF9, 0xFA)
        card.line.color.rgb = LINE_COLOR
        card.line.width = Pt(0.75)
        card.adjustments[0] = 0.04

        # 頂部色條
        add_rect(slide, left, top, card_w, Inches(0.08), clr)

        # 大數字
        add_textbox(slide, stat.get("number", ""),
                    left, top + Inches(0.5), card_w, Inches(1.8),
                    font_size=54, bold=True, color=clr,
                    align=PP_ALIGN.CENTER)

        # 單位
        unit = stat.get("unit", "")
        if unit:
            add_textbox(slide, unit,
                        left, top + Inches(2.1), card_w, Inches(0.6),
                        font_size=16, color=TEXT_MID,
                        align=PP_ALIGN.CENTER)

        # 說明標籤
        add_textbox(slide, stat.get("label", ""),
                    left + Inches(0.15), top + Inches(2.8),
                    card_w - Inches(0.3), Inches(1.2),
                    font_size=16, color=TEXT_DARK,
                    align=PP_ALIGN.CENTER, wrap=True)

    add_slide_number(slide, page_num, total)


def make_bar_chart(slide, data, page_num, total):
    """長條圖頁：用 python-pptx 原生圖表"""
    set_bg(slide, BG_WHITE)
    add_top_stripe(slide)

    add_textbox(slide, data["title"],
                Inches(0.7), Inches(0.25), Inches(11.5), Inches(0.9),
                font_size=30, bold=True, color=TEXT_DARK)

    chart_data_raw = data.get("chart_data", [])
    if not chart_data_raw:
        make_bullets(slide, data, page_num, total)
        return

    # 建立圖表資料
    cd = ChartData()
    cd.categories = [item["label"] for item in chart_data_raw]
    cd.add_series("數值", [item["value"] for item in chart_data_raw])

    # 加入圖表
    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.BAR_CLUSTERED,
        Inches(0.7), Inches(1.4),
        Inches(11.8), Inches(5.6),
        cd
    ).chart

    # 美化圖表
    chart.has_legend = False
    plot = chart.plots[0]
    plot.gap_width = 60

    # 設定數列顏色
    series = plot.series[0]
    fill = series.format.fill
    fill.solid()
    fill.fore_color.rgb = ACCENT_BLUE

    # 數值標籤
    series.has_data_labels = True
    dls = series.data_labels
    dls.font.size = Pt(13)
    dls.font.bold = True
    dls.font.color.rgb = TEXT_DARK

    # 字型
    unit = chart_data_raw[0].get("unit", "") if chart_data_raw else ""
    if unit:
        add_textbox(slide, f"單位：{unit}",
                    Inches(0.7), Inches(7.1), Inches(4), Inches(0.35),
                    font_size=11, color=TEXT_MID, italic=True)

    add_slide_number(slide, page_num, total)


def make_timeline(slide, data, page_num, total):
    """時間軸頁：水平時間線"""
    set_bg(slide, BG_WHITE)
    add_top_stripe(slide)

    add_textbox(slide, data["title"],
                Inches(0.7), Inches(0.25), Inches(11.5), Inches(0.9),
                font_size=30, bold=True, color=TEXT_DARK)

    events = data.get("timeline_data", [])
    if not events:
        make_bullets(slide, data, page_num, total)
        return

    n = len(events)
    colors = [ACCENT_BLUE, ACCENT_TEAL, ACCENT_GREEN,
              ACCENT_AMBER, ACCENT_BLUE]

    # 水平主線
    line_y = Inches(3.8)
    line_x_start = Inches(0.8)
    line_x_end = Inches(12.5)
    add_rect(slide, line_x_start, line_y,
             line_x_end - line_x_start, Inches(0.04),
             RGBColor(0xDA, 0xDC, 0xE0))

    step = (line_x_end - line_x_start) / (n - 1) if n > 1 else 0

    for i, event in enumerate(events[:6]):
        x = line_x_start + i * step
        clr = colors[i % len(colors)]

        # 圓形節點
        dot = slide.shapes.add_shape(
            9, x - Inches(0.18), line_y - Inches(0.18),
            Inches(0.36), Inches(0.36))
        dot.fill.solid()
        dot.fill.fore_color.rgb = clr
        dot.line.color.rgb = BG_WHITE
        dot.line.width = Pt(2)

        # 年份（節點上方）
        add_textbox(slide, event.get("year", ""),
                    x - Inches(0.8), line_y - Inches(1.1),
                    Inches(1.6), Inches(0.6),
                    font_size=16, bold=True, color=clr,
                    align=PP_ALIGN.CENTER)

        # 垂直連接線（交替上下）
        if i % 2 == 0:
            add_rect(slide, x - Inches(0.02),
                     line_y - Inches(0.65),
                     Inches(0.04), Inches(0.47), clr)
            # 事件說明（上方）
            add_textbox(slide, event.get("event", ""),
                        x - Inches(1.0), line_y - Inches(2.5),
                        Inches(2.0), Inches(1.3),
                        font_size=14, color=TEXT_DARK,
                        align=PP_ALIGN.CENTER, wrap=True)
        else:
            add_rect(slide, x - Inches(0.02),
                     line_y + Inches(0.18),
                     Inches(0.04), Inches(0.47), clr)
            # 事件說明（下方）
            add_textbox(slide, event.get("event", ""),
                        x - Inches(1.0), line_y + Inches(0.8),
                        Inches(2.0), Inches(1.3),
                        font_size=14, color=TEXT_DARK,
                        align=PP_ALIGN.CENTER, wrap=True)

    add_slide_number(slide, page_num, total)


def make_two_column(slide, data, page_num, total):
    """左右對比頁"""
    set_bg(slide, BG_WHITE)
    add_top_stripe(slide)

    add_textbox(slide, data["title"],
                Inches(0.7), Inches(0.25), Inches(11.5), Inches(0.9),
                font_size=30, bold=True, color=TEXT_DARK)

    left = data.get("left_column", {})
    right = data.get("right_column", {})

    for col_data, x_start, clr in [
        (left,  Inches(0.5),  ACCENT_BLUE),
        (right, Inches(6.9),  ACCENT_TEAL)
    ]:
        # 欄位頂部色塊
        add_rect(slide, x_start, Inches(1.35),
                 Inches(5.9), Inches(0.55), clr)

        # 欄位標題
        add_textbox(slide, col_data.get("title", ""),
                    x_start + Inches(0.15), Inches(1.38),
                    Inches(5.6), Inches(0.5),
                    font_size=18, bold=True, color=TEXT_LIGHT)

        # 欄位內容
        for j, point in enumerate(col_data.get("points", [])[:5]):
            py = Inches(2.1) + j * Inches(0.9)
            add_rect(slide, x_start + Inches(0.2), py + Inches(0.25),
                     Inches(0.12), Inches(0.12), clr)
            add_textbox(slide, point,
                        x_start + Inches(0.5), py,
                        Inches(5.2), Inches(0.82),
                        font_size=18, color=TEXT_DARK)

    # 中間分隔線
    add_rect(slide, Inches(6.6), Inches(1.35),
             Inches(0.02), Inches(5.8), LINE_COLOR)

    add_slide_number(slide, page_num, total)


def make_quote(slide, data, page_num, total):
    """金句頁：深底，大字"""
    set_bg(slide, BG_DARK)
    add_top_stripe(slide, ACCENT_TEAL)

    # 裝飾引號
    add_textbox(slide, "\u201c",
                Inches(0.5), Inches(0.6), Inches(2.5), Inches(2.5),
                font_size=160, color=ACCENT_TEAL, bold=True)

    add_textbox(slide, data.get("quote", ""),
                Inches(1.3), Inches(2.0), Inches(10.5), Inches(3.0),
                font_size=28, bold=True, color=TEXT_LIGHT,
                align=PP_ALIGN.LEFT, italic=True)

    add_textbox(slide, "— " + data.get("title", ""),
                Inches(1.3), Inches(5.2), Inches(10.5), Inches(0.7),
                font_size=17, color=ACCENT_TEAL)

    add_slide_number(slide, page_num, total,
                     color=RGBColor(0x80, 0x86, 0x8D))


def make_section(slide, data, page_num, total):
    """章節分隔頁"""
    set_bg(slide, BG_WHITE)
    add_top_stripe(slide)

    # 左側大色塊
    add_rect(slide, 0, 0, Inches(0.35), SLIDE_H, ACCENT_BLUE)

    add_textbox(slide, data["title"],
                Inches(0.7), Inches(2.6), Inches(11.5), Inches(1.6),
                font_size=44, bold=True, color=TEXT_DARK)

    subtitle = data.get("subtitle", "")
    if subtitle:
        add_textbox(slide, subtitle,
                    Inches(0.7), Inches(4.4), Inches(11.5), Inches(0.8),
                    font_size=22, color=TEXT_MID)

    add_slide_number(slide, page_num, total)


def make_closing(slide, data, page_num, total):
    """結尾頁"""
    set_bg(slide, BG_DARK)
    add_top_stripe(slide, ACCENT_GREEN)

    add_textbox(slide, data["title"],
                Inches(0.8), Inches(0.8), Inches(11.5), Inches(1.0),
                font_size=34, bold=True, color=TEXT_LIGHT)

    add_rect(slide, Inches(0.8), Inches(1.9),
             Inches(3.5), Inches(0.04), ACCENT_GREEN)

    bullets = data.get("bullets", [])
    for i, b in enumerate(bullets[:4]):
        top = Inches(2.2) + i * Inches(1.0)
        add_rect(slide, Inches(0.8), top + Inches(0.3),
                 Inches(0.25), Inches(0.25), ACCENT_GREEN)
        add_textbox(slide, b,
                    Inches(1.3), top, Inches(11.0), Inches(0.88),
                    font_size=22, color=TEXT_LIGHT)

    add_slide_number(slide, page_num, total,
                     color=RGBColor(0x80, 0x86, 0x8D))


# ── 主程式 ─────────────────────────────────────────────

def build(json_path, output_path):
    with open(json_path, encoding="utf-8") as f:
        plan = json.load(f)

    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    blank = prs.slide_layouts[6]

    builders = {
        "cover":      make_cover,
        "bullets":    make_bullets,
        "stats":      make_stats,
        "bar_chart":  make_bar_chart,
        "timeline":   make_timeline,
        "two_column": make_two_column,
        "quote":      make_quote,
        "section":    make_section,
        "closing":    make_closing,
    }

    total = len(plan["slides"])
    for slide_data in plan["slides"]:
        slide = prs.slides.add_slide(blank)
        layout = slide_data.get("layout", "bullets")
        fn = builders.get(layout, make_bullets)
        fn(slide, slide_data, slide_data["page"], total)

    prs.save(output_path)
    print(f"✅ 已產生 {output_path}，共 {total} 頁")

if __name__ == "__main__":
    json_path   = sys.argv[1] if len(sys.argv) > 1 else "/workspace/slides-plan.json"
    output_path = sys.argv[2] if len(sys.argv) > 2 else "/workspace/slides.pptx"
    build(json_path, output_path)