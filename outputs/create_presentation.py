from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import copy

# === Color Palette ===
COLOR_DARK_BG    = RGBColor(0x1A, 0x1A, 0x2E)   # 深藍黑 - 背景
COLOR_ACCENT     = RGBColor(0x16, 0x21, 0x3E)   # 中藍 - 次要背景
COLOR_HIGHLIGHT  = RGBColor(0x0F, 0x3A, 0x6B)   # 亮藍 - 強調
COLOR_GREEN      = RGBColor(0x2E, 0xCC, 0x71)   # 綠色 - 機會/優勢
COLOR_RED        = RGBColor(0xE7, 0x4C, 0x3C)   # 紅色 - 風險/弱點
COLOR_ORANGE     = RGBColor(0xF3, 0x96, 0x00)   # 橘色 - 警告
COLOR_WHITE      = RGBColor(0xFF, 0xFF, 0xFF)   # 白
COLOR_LIGHT_GRAY = RGBColor(0xCC, 0xD6, 0xE8)   # 淺灰藍

prs = Presentation()
prs.slide_width  = Inches(13.33)
prs.slide_height = Inches(7.5)

blank_layout = prs.slide_layouts[6]  # completely blank

# ─────────────────────────────────────────
# Helper functions
# ─────────────────────────────────────────

def add_rect(slide, left, top, width, height, fill_color, transparency=0):
    shape = slide.shapes.add_shape(1, Inches(left), Inches(top), Inches(width), Inches(height))
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    return shape

def add_text_box(slide, text, left, top, width, height,
                 font_size=18, bold=False, color=COLOR_WHITE,
                 align=PP_ALIGN.LEFT, wrap=True):
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    txBox.word_wrap = wrap
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = "Calibri"
    return txBox

def add_bullet_slide(slide, items, left, top, width, height,
                     font_size=16, color=COLOR_WHITE, bullet_color=COLOR_GREEN):
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    txBox.word_wrap = True
    tf = txBox.text_frame
    tf.word_wrap = True
    first = True
    for item in items:
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()
        p.space_before = Pt(4)
        run = p.add_run()
        run.text = "▸  " + item
        run.font.size = Pt(font_size)
        run.font.color.rgb = color
        run.font.name = "Calibri"
    return txBox

def set_slide_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_divider(slide, top, color=COLOR_HIGHLIGHT):
    add_rect(slide, 0.5, top, 12.33, 0.04, color)

# ─────────────────────────────────────────
# SLIDE 1 — Title
# ─────────────────────────────────────────
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, COLOR_DARK_BG)

add_rect(slide, 0, 0, 13.33, 7.5, COLOR_DARK_BG)
add_rect(slide, 0, 4.8, 13.33, 2.7, COLOR_HIGHLIGHT)

add_text_box(slide, "TaskFlow", 0.8, 0.5, 11, 0.8,
             font_size=18, bold=False, color=COLOR_LIGHT_GRAY)
add_text_box(slide, "AI 聊天功能競爭分析\n與回應策略", 0.8, 1.2, 11, 2.5,
             font_size=44, bold=True, color=COLOR_WHITE)
add_text_box(slide, "競爭情報報告  ·  2026-03-01  ·  機密", 0.8, 5.1, 11, 0.6,
             font_size=16, color=COLOR_LIGHT_GRAY)
add_text_box(slide, "研究方法：5 個平行 AI Agent 同步分析 Asana、ClickUp、Notion、Linear、Monday.com",
             0.8, 5.8, 11, 0.8, font_size=14, color=COLOR_LIGHT_GRAY)

# ─────────────────────────────────────────
# SLIDE 2 — Executive Summary
# ─────────────────────────────────────────
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, COLOR_DARK_BG)
add_rect(slide, 0, 0, 13.33, 1.1, COLOR_HIGHLIGHT)
add_text_box(slide, "執行摘要", 0.5, 0.2, 12, 0.7, font_size=28, bold=True, color=COLOR_WHITE)

add_text_box(slide, "核心發現：所有競爭對手都存在相同的 AI 功能缺口",
             0.5, 1.3, 12, 0.5, font_size=20, bold=True, color=COLOR_GREEN)

# 3 key boxes
def kpi_box(slide, left, label, value, sub, bg):
    add_rect(slide, left, 2.0, 3.8, 2.2, bg)
    add_text_box(slide, label, left+0.15, 2.1, 3.5, 0.4, font_size=13, color=COLOR_LIGHT_GRAY)
    add_text_box(slide, value, left+0.15, 2.45, 3.5, 0.8, font_size=30, bold=True, color=COLOR_WHITE)
    add_text_box(slide, sub, left+0.15, 3.25, 3.5, 0.7, font_size=13, color=COLOR_LIGHT_GRAY)

kpi_box(slide, 0.5,  "競爭對手數量", "5 家", "全部存在相同弱點", COLOR_HIGHLIGHT)
kpi_box(slide, 4.55, "共同市場空白", "6 項", "沒有任何對手解決", RGBColor(0x1A, 0x3A, 0x5C))
kpi_box(slide, 8.6,  "本週行動項目", "5 項", "立即可執行", RGBColor(0x0A, 0x3D, 0x2B))

add_text_box(slide, "策略建議：TaskFlow 不應「跟上」競爭，而是藉由解決所有競爭對手忽視的根本問題，建立差異化領導地位。",
             0.5, 4.4, 12.3, 0.8, font_size=17, color=COLOR_WHITE)

findings = [
    "無持久 AI 記憶 — 所有工具每次對話都要重新解釋背景",
    "額外收費 — ClickUp +$7、Notion +$8-10、Monday +$10",
    "幻覺問題普遍 — 每家平台都有 AI 捏造內容的用戶投訴",
    "黑盒決策 — 沒有工具解釋 AI 為何這樣建議",
]
add_bullet_slide(slide, findings, 0.5, 5.2, 12.3, 2.0, font_size=15)

# ─────────────────────────────────────────
# SLIDE 3 — Feature Comparison Matrix
# ─────────────────────────────────────────
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, COLOR_DARK_BG)
add_rect(slide, 0, 0, 13.33, 1.1, COLOR_HIGHLIGHT)
add_text_box(slide, "功能比較矩陣", 0.5, 0.2, 12, 0.7, font_size=28, bold=True, color=COLOR_WHITE)

headers = ["功能", "Asana", "ClickUp", "Notion", "Linear", "Monday"]
col_w   = [3.2, 1.6, 1.7, 1.7, 1.6, 1.8]
col_x   = [0.35]
for w in col_w[:-1]:
    col_x.append(col_x[-1] + w)

rows = [
    ("AI Chat / 對話查詢",  "有限",   "深度整合", "工作區問答", "Ask Linear", "AI Assistant"),
    ("持久對話記憶",         "✗",      "✗",        "✗",          "✗",         "✗"),
    ("跨平台搜尋",           "✗",      "✓ 1000+",  "部分",       "✗",         "✗"),
    ("AI 工作流程自動化",    "AI Studio","AI Auto",  "✗",          "✗",         "AI Blocks"),
    ("AI 代理 (Agents)",    "✓",      "路線圖",   "路線圖",     "路線圖",    "✓"),
    ("自訂 LLM 模型",        "✗",      "✗(路線圖)", "✗",         "✗",         "✗"),
    ("風險預測",             "✓",      "基礎",     "✗",          "✗",         "✗"),
    ("AI 包含在方案內",      "✓",      "需附加 $7", "需附加$8-10","✓ $8起",   "需附加 $10"),
]

header_y = 1.2
row_h = 0.56

# header row
add_rect(slide, 0.35, header_y, 12.63, row_h, RGBColor(0x0F, 0x3A, 0x6B))
for i, h in enumerate(headers):
    add_text_box(slide, h, col_x[i]+0.05, header_y+0.08, col_w[i]-0.1, 0.4,
                 font_size=13, bold=True, color=COLOR_WHITE, align=PP_ALIGN.CENTER)

for ri, row in enumerate(rows):
    y = header_y + row_h * (ri+1)
    bg = RGBColor(0x16, 0x21, 0x3E) if ri % 2 == 0 else COLOR_DARK_BG
    add_rect(slide, 0.35, y, 12.63, row_h, bg)
    for ci, cell in enumerate(row):
        color = COLOR_WHITE
        if cell in ("✗",):     color = COLOR_RED
        if cell in ("✓",):     color = COLOR_GREEN
        if "路線圖" in cell:   color = COLOR_ORANGE
        add_text_box(slide, cell, col_x[ci]+0.05, y+0.1, col_w[ci]-0.1, 0.38,
                     font_size=12, color=color,
                     align=PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER)

# ─────────────────────────────────────────
# SLIDE 4 — Competitor Deep Dive: Asana & ClickUp
# ─────────────────────────────────────────
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, COLOR_DARK_BG)
add_rect(slide, 0, 0, 13.33, 1.1, COLOR_HIGHLIGHT)
add_text_box(slide, "競爭對手分析（1/3）：Asana & ClickUp", 0.5, 0.2, 12, 0.7,
             font_size=26, bold=True, color=COLOR_WHITE)

# Asana column
add_rect(slide, 0.3, 1.2, 5.9, 5.9, RGBColor(0x16, 0x21, 0x3E))
add_text_box(slide, "Asana Intelligence", 0.5, 1.3, 5.5, 0.5,
             font_size=18, bold=True, color=COLOR_WHITE)
add_text_box(slide, "G2: 4.4/5  |  最低 AI 方案: $24.99/人/月", 0.5, 1.75, 5.5, 0.35,
             font_size=13, color=COLOR_ORANGE)
add_text_box(slide, "強項", 0.5, 2.15, 5.5, 0.35, font_size=14, bold=True, color=COLOR_GREEN)
add_bullet_slide(slide, ["無程式碼 AI Studio","AI Teammates 代理","截止日期風險預測"], 0.5, 2.5, 5.5, 1.1, font_size=13, bullet_color=COLOR_GREEN)
add_text_box(slide, "弱點", 0.5, 3.65, 5.5, 0.35, font_size=14, bold=True, color=COLOR_RED)
add_bullet_slide(slide, ["後天加上去的感覺，非原生設計","AI Studio 鎖在 $24.99 高階方案","幻覺問題、工作流程更新後易損壞","封閉生態，不支援外部 LLM"], 0.5, 4.0, 5.5, 1.7, font_size=13, color=COLOR_LIGHT_GRAY, bullet_color=COLOR_RED)

# ClickUp column
add_rect(slide, 6.8, 1.2, 5.9, 5.9, RGBColor(0x16, 0x21, 0x3E))
add_text_box(slide, "ClickUp Brain", 7.0, 1.3, 5.5, 0.5,
             font_size=18, bold=True, color=COLOR_WHITE)
add_text_box(slide, "G2: 4.7/5  |  最低 AI 方案: $14/人/月（需附加 $7）", 7.0, 1.75, 5.5, 0.35,
             font_size=13, color=COLOR_ORANGE)
add_text_box(slide, "強項", 7.0, 2.15, 5.5, 0.35, font_size=14, bold=True, color=COLOR_GREEN)
add_bullet_slide(slide, ["Connected Search 跨 1000+ 工具","AI Writer 深度整合任務文件","AI 整合最自然，非外掛感"], 7.0, 2.5, 5.5, 1.1, font_size=13, bullet_color=COLOR_GREEN)
add_text_box(slide, "弱點", 7.0, 3.65, 5.5, 0.35, font_size=14, bold=True, color=COLOR_RED)
add_bullet_slide(slide, ["AI 需額外付費 $7/人/月，用戶不滿","平台本身學習曲線陡峭","AI 準確性問題，幻覺影響信任","免費用戶完全無法體驗 Brain"], 7.0, 4.0, 5.5, 1.7, font_size=13, color=COLOR_LIGHT_GRAY, bullet_color=COLOR_RED)

# ─────────────────────────────────────────
# SLIDE 5 — Competitor Deep Dive: Notion & Linear
# ─────────────────────────────────────────
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, COLOR_DARK_BG)
add_rect(slide, 0, 0, 13.33, 1.1, COLOR_HIGHLIGHT)
add_text_box(slide, "競爭對手分析（2/3）：Notion & Linear", 0.5, 0.2, 12, 0.7,
             font_size=26, bold=True, color=COLOR_WHITE)

# Notion
add_rect(slide, 0.3, 1.2, 5.9, 5.9, RGBColor(0x16, 0x21, 0x3E))
add_text_box(slide, "Notion AI", 0.5, 1.3, 5.5, 0.5, font_size=18, bold=True, color=COLOR_WHITE)
add_text_box(slide, "G2: 4.7/5  |  最低 AI 方案: $16-20/人/月（需附加 $8-10）", 0.5, 1.75, 5.5, 0.35, font_size=12, color=COLOR_ORANGE)
add_text_box(slide, "強項", 0.5, 2.15, 5.5, 0.35, font_size=14, bold=True, color=COLOR_GREEN)
add_bullet_slide(slide, ["跨工作區問答（Q&A over Workspace）","AI 感覺最原生，頁面理解深","Apple Intelligence 整合（2025）"], 0.5, 2.5, 5.5, 1.1, font_size=13, bullet_color=COLOR_GREEN)
add_text_box(slide, "弱點", 0.5, 3.65, 5.5, 0.35, font_size=14, bold=True, color=COLOR_RED)
add_bullet_slide(slide, ["雙重費用：基礎方案 + AI 附加費","AI 寫作品質不如 ChatGPT/Claude","大型 Workspace 準確度急劇下降","資料隱私疑慮（用戶反映）"], 0.5, 4.0, 5.5, 1.7, font_size=13, color=COLOR_LIGHT_GRAY, bullet_color=COLOR_RED)

# Linear
add_rect(slide, 6.8, 1.2, 5.9, 5.9, RGBColor(0x16, 0x21, 0x3E))
add_text_box(slide, "Linear AI", 7.0, 1.3, 5.5, 0.5, font_size=18, bold=True, color=COLOR_WHITE)
add_text_box(slide, "G2: 4.7/5  |  最低 AI 方案: $8/人/月（AI 包含在方案內 ✓）", 7.0, 1.75, 5.5, 0.35, font_size=12, color=COLOR_GREEN)
add_text_box(slide, "強項", 7.0, 2.15, 5.5, 0.35, font_size=14, bold=True, color=COLOR_GREEN)
add_bullet_slide(slide, ["AI 包含在付費方案，無附加費","Ask Linear 對話查詢，速度極快","AI Triage 節省 Sprint 規劃時間"], 7.0, 2.5, 5.5, 1.1, font_size=13, bullet_color=COLOR_GREEN)
add_text_box(slide, "弱點", 7.0, 3.65, 5.5, 0.35, font_size=14, bold=True, color=COLOR_RED)
add_bullet_slide(slide, ["受眾過窄：只服務工程師團隊","AI 功能成熟度最低（競爭對手中）","200+ 人後規模化困難","非技術團隊（行銷/HR）難以上手"], 7.0, 4.0, 5.5, 1.7, font_size=13, color=COLOR_LIGHT_GRAY, bullet_color=COLOR_RED)

# ─────────────────────────────────────────
# SLIDE 6 — Competitor Deep Dive: Monday.com
# ─────────────────────────────────────────
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, COLOR_DARK_BG)
add_rect(slide, 0, 0, 13.33, 1.1, COLOR_HIGHLIGHT)
add_text_box(slide, "競爭對手分析（3/3）：Monday.com", 0.5, 0.2, 12, 0.7,
             font_size=26, bold=True, color=COLOR_WHITE)

add_rect(slide, 0.3, 1.2, 8.5, 5.9, RGBColor(0x16, 0x21, 0x3E))
add_text_box(slide, "Monday AI  —  宣稱「AI-first Company」", 0.5, 1.3, 8.0, 0.5,
             font_size=18, bold=True, color=COLOR_WHITE)
add_text_box(slide, "G2: 4.7/5  |  最低完整 AI 方案: $19-22/人/月（需附加 $10）", 0.5, 1.78, 8.0, 0.4, font_size=13, color=COLOR_ORANGE)

add_text_box(slide, "2025 新推出功能", 0.5, 2.3, 8.0, 0.35, font_size=14, bold=True, color=COLOR_GREEN)
add_bullet_slide(slide, [
    "AI Blocks — 視覺化多步驟 AI 工作流程（2025年2月）",
    "AI Agents — 自主代理 SDR/HR/IT（2025年2月）",
    "Monday AI Assistant — 廣泛開放對話式助理",
], 0.5, 2.65, 8.0, 1.1, font_size=13, bullet_color=COLOR_GREEN)

add_text_box(slide, "核心弱點", 0.5, 3.85, 8.0, 0.35, font_size=14, bold=True, color=COLOR_RED)
add_bullet_slide(slide, [
    "AI 積分制度不透明，大型團隊快速耗盡",
    "完整功能鎖在 Pro（$19+），中小企業難以負擔",
    "AI 無法跨多個 Board 理解脈絡",
    "缺乏真正對話式 AI，更像指令執行工具",
], 0.5, 4.2, 8.0, 1.7, font_size=13, color=COLOR_LIGHT_GRAY, bullet_color=COLOR_RED)

# right info panel
add_rect(slide, 9.1, 1.2, 3.9, 5.9, RGBColor(0x0A, 0x25, 0x4A))
add_text_box(slide, "AI 功能評分", 9.3, 1.3, 3.5, 0.4, font_size=14, bold=True, color=COLOR_LIGHT_GRAY)
ratings = [
    ("AI 任務摘要",     "★★★★★"),
    ("自然語言自動化",  "★★★★"),
    ("AI 公式建構器",   "★★★★"),
    ("AI 郵件撰寫",     "★★★½"),
    ("跨 Board 理解",   "★★"),
]
for i, (label, stars) in enumerate(ratings):
    y = 1.8 + i * 0.75
    add_text_box(slide, label, 9.3, y, 2.2, 0.35, font_size=13, color=COLOR_LIGHT_GRAY)
    add_text_box(slide, stars, 11.2, y, 1.5, 0.35, font_size=13, color=COLOR_ORANGE, align=PP_ALIGN.RIGHT)

# ─────────────────────────────────────────
# SLIDE 7 — Pricing Comparison
# ─────────────────────────────────────────
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, COLOR_DARK_BG)
add_rect(slide, 0, 0, 13.33, 1.1, COLOR_HIGHLIGHT)
add_text_box(slide, "定價比較總覽", 0.5, 0.2, 12, 0.7, font_size=28, bold=True, color=COLOR_WHITE)

price_headers = ["競爭對手", "入門 AI 方案", "AI 是否額外收費", "最低 AI 成本/人/月"]
price_col_w   = [2.2, 3.8, 3.2, 3.3]
price_col_x   = [0.4]
for w in price_col_w[:-1]:
    price_col_x.append(price_col_x[-1] + w)

price_rows = [
    ("Asana",       "Advanced",              "包含在方案",     "$24.99"),
    ("ClickUp",     "Unlimited + Brain",     "需附加 $7",      "$14.00"),
    ("Notion",      "Plus + AI",             "需附加 $8-10",   "$16-20"),
    ("Linear",      "Basic",                 "包含在方案 ✓",   "$8.00"),
    ("Monday.com",  "Pro 或 Standard+附加",  "需附加 $10",     "$19-22"),
]

hy = 1.3
rh = 0.88
add_rect(slide, 0.4, hy, 12.53, rh, RGBColor(0x0F, 0x3A, 0x6B))
for i, h in enumerate(price_headers):
    add_text_box(slide, h, price_col_x[i]+0.1, hy+0.2, price_col_w[i]-0.2, 0.5,
                 font_size=14, bold=True, color=COLOR_WHITE, align=PP_ALIGN.CENTER)

for ri, row in enumerate(price_rows):
    y = hy + rh * (ri + 1)
    bg = RGBColor(0x16, 0x21, 0x3E) if ri % 2 == 0 else COLOR_DARK_BG
    add_rect(slide, 0.4, y, 12.53, rh, bg)
    for ci, cell in enumerate(row):
        color = COLOR_WHITE
        if "✓" in cell:    color = COLOR_GREEN
        if cell == "$8.00": color = COLOR_GREEN
        add_text_box(slide, cell, price_col_x[ci]+0.1, y+0.2, price_col_w[ci]-0.2, 0.5,
                     font_size=15 if ci == 3 else 14,
                     bold=(ci == 3),
                     color=color,
                     align=PP_ALIGN.CENTER)

add_text_box(slide, "💡  Linear 是唯一 AI 包含在方案且最便宜的工具，但功能最弱、受眾最窄（僅工程師）",
             0.4, 6.5, 12.5, 0.6, font_size=15, color=COLOR_ORANGE)

# ─────────────────────────────────────────
# SLIDE 8 — Market Opportunities (Common Gaps)
# ─────────────────────────────────────────
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, COLOR_DARK_BG)
add_rect(slide, 0, 0, 13.33, 1.1, RGBColor(0x0A, 0x3D, 0x2B))
add_text_box(slide, "所有競爭對手共同忽視的市場空白  →  TaskFlow 的機會", 0.5, 0.2, 12, 0.7,
             font_size=24, bold=True, color=COLOR_WHITE)

gaps = [
    ("無持久 AI 記憶",    "每次對話都是全新起點，用戶必須重新解釋背景",    "記憶功能讓 AI 真正成為隊友而非工具"),
    ("幻覺問題普遍",      "所有平台 AI 都會捏造資料，G2/Reddit 大量投訴",  "RAG 架構確保 AI 只從真實資料回答"),
    ("黑盒決策",          "AI 建議無理由，用戶不信任也不知道如何改善",      "每個建議附理由，建立用戶信任"),
    ("額外收費",          "ClickUp/Notion/Monday 的 AI 都需付附加費",       "AI 包含在方案內，無附加費"),
    ("無法選 LLM",        "所有工具鎖定自家 AI，企業無彈性",               "開放架構，企業可選 GPT/Claude/自有模型"),
    ("跨工具整合弱",      "平台內 AI 很強，跨工具理解幾乎沒有",            "成為工作流程 AI 神經中樞"),
]

for i, (title, problem, opportunity) in enumerate(gaps):
    col = i % 3
    row = i // 3
    x = 0.35 + col * 4.33
    y = 1.3 + row * 2.8
    add_rect(slide, x, y, 4.1, 2.6, RGBColor(0x16, 0x21, 0x3E))
    add_rect(slide, x, y, 4.1, 0.42, COLOR_HIGHLIGHT)
    add_text_box(slide, title, x+0.12, y+0.06, 3.9, 0.32, font_size=14, bold=True, color=COLOR_WHITE)
    add_text_box(slide, "現況：" + problem, x+0.12, y+0.52, 3.85, 0.9, font_size=11, color=COLOR_LIGHT_GRAY)
    add_text_box(slide, "機會：" + opportunity, x+0.12, y+1.55, 3.85, 0.9, font_size=12, bold=True, color=COLOR_GREEN)

# ─────────────────────────────────────────
# SLIDE 9 — Section divider: Strategy
# ─────────────────────────────────────────
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, COLOR_DARK_BG)
add_rect(slide, 0, 2.5, 13.33, 2.5, RGBColor(0x0A, 0x3D, 0x2B))
add_text_box(slide, "PART 2", 0.8, 2.6, 11, 0.5, font_size=18, color=COLOR_LIGHT_GRAY)
add_text_box(slide, "TaskFlow 回應策略", 0.8, 3.0, 11, 1.2, font_size=40, bold=True, color=COLOR_WHITE)
add_text_box(slide, "即時 → Q1 → Q2+ 三段式行動計劃", 0.8, 4.15, 11, 0.5, font_size=18, color=COLOR_LIGHT_GRAY)

# ─────────────────────────────────────────
# SLIDE 10 — Immediate Response (this week)
# ─────────────────────────────────────────
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, COLOR_DARK_BG)
add_rect(slide, 0, 0, 13.33, 1.1, COLOR_HIGHLIGHT)
add_text_box(slide, "即時回應（本週）", 0.5, 0.2, 12, 0.7, font_size=28, bold=True, color=COLOR_WHITE)

# Sales message
add_rect(slide, 0.3, 1.2, 7.5, 2.8, RGBColor(0x16, 0x21, 0x3E))
add_rect(slide, 0.3, 1.2, 7.5, 0.45, COLOR_HIGHLIGHT)
add_text_box(slide, "銷售團隊話術", 0.5, 1.26, 7.0, 0.35, font_size=14, bold=True, color=COLOR_WHITE)
add_text_box(slide,
    "「我們非常了解市場上的這些功能。坦白說，現在所有工具的 AI chat 都存在同樣的根本問題——"
    "對話沒有記憶、AI 常捏造內容、而且需要額外付費。我們正在建構的方式不一樣。」",
    0.45, 1.75, 7.1, 1.1, font_size=13, color=COLOR_WHITE)
add_text_box(slide, "關鍵數據支援：", 0.45, 2.95, 7.0, 0.35, font_size=13, bold=True, color=COLOR_ORANGE)
add_bullet_slide(slide, ["ClickUp Brain 需額外付 $7/人/月","Notion AI 需額外付 $8-10/人/月","Monday.com AI 需額外付 $10/人/月"], 0.45, 3.3, 7.1, 0.9, font_size=12, bullet_color=COLOR_ORANGE)

# FAQ
add_rect(slide, 8.1, 1.2, 4.9, 5.9, RGBColor(0x16, 0x21, 0x3E))
add_rect(slide, 8.1, 1.2, 4.9, 0.45, RGBColor(0x0A, 0x3D, 0x2B))
add_text_box(slide, "客戶 FAQ 話術", 8.3, 1.26, 4.5, 0.35, font_size=14, bold=True, color=COLOR_WHITE)

faqs = [
    ("Q：何時推出 AI？", "我們正在設計解決真正問題的 AI，並開放 Early Access 報名"),
    ("Q：競爭對手 AI 很厲害？", "現有 AI chat 都有：無記憶、幻覺問題、額外收費三大缺陷"),
    ("Q：我該換工具嗎？", "切換前先算 TCO — Asana Advanced 要 $24.99/人/月"),
]
for i, (q, a) in enumerate(faqs):
    y = 1.8 + i * 1.65
    add_text_box(slide, q, 8.3, y, 4.5, 0.35, font_size=13, bold=True, color=COLOR_ORANGE)
    add_text_box(slide, a, 8.3, y+0.35, 4.5, 1.1, font_size=12, color=COLOR_LIGHT_GRAY)

# ─────────────────────────────────────────
# SLIDE 11 — Q1 Priorities
# ─────────────────────────────────────────
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, COLOR_DARK_BG)
add_rect(slide, 0, 0, 13.33, 1.1, COLOR_HIGHLIGHT)
add_text_box(slide, "Q1 2026 優先功能（直接佔領競爭對手空白）", 0.5, 0.2, 12, 0.7,
             font_size=24, bold=True, color=COLOR_WHITE)

priorities = [
    ("P1", "AI Chat with Memory", "含記憶的 AI 對話",
     "所有競爭對手都是無狀態 AI，每次對話重新解釋背景是用戶最大痛點",
     "AI 對話滿意度 > 4.0/5\n重複使用率 > 60%"),
    ("P2", "Explainable AI", "透明 AI 決策",
     "競爭對手普遍被抱怨「黑盒決策」— Asana 和 ClickUp 都有明確負評",
     "AI 建議採納率 > 50%\n相關支援票減少 70%"),
    ("P3", "AI Included in Plan", "AI 無附加費",
     "ClickUp/Notion/Monday 的 AI 都需額外付費，是最廣泛的用戶抱怨點",
     "成為行銷主要差異點\n推動從競爭對手跳槽"),
    ("P4", "Anti-Hallucination", "準確性優先",
     "幻覺問題是所有平台共同弱點，G2/Reddit 有大量負評",
     "所有 AI 回答附可驗證來源\n明確表示不確定而非捏造"),
]

for i, (p, title_en, title_zh, reason, metric) in enumerate(priorities):
    y = 1.3 + i * 1.45
    add_rect(slide, 0.3, y, 12.73, 1.35, RGBColor(0x16, 0x21, 0x3E))
    add_rect(slide, 0.3, y, 1.0, 1.35, COLOR_HIGHLIGHT)
    add_text_box(slide, p, 0.32, y+0.42, 0.95, 0.5, font_size=18, bold=True, color=COLOR_WHITE, align=PP_ALIGN.CENTER)
    add_text_box(slide, f"{title_en}  /  {title_zh}", 1.45, y+0.08, 5.0, 0.45,
                 font_size=16, bold=True, color=COLOR_WHITE)
    add_text_box(slide, reason, 1.45, y+0.55, 7.2, 0.65, font_size=12, color=COLOR_LIGHT_GRAY)
    add_rect(slide, 9.0, y+0.1, 3.9, 1.15, RGBColor(0x0A, 0x3D, 0x2B))
    add_text_box(slide, "成功指標", 9.1, y+0.12, 3.7, 0.3, font_size=11, color=COLOR_GREEN, bold=True)
    add_text_box(slide, metric, 9.1, y+0.42, 3.7, 0.75, font_size=12, color=COLOR_WHITE)

# ─────────────────────────────────────────
# SLIDE 12 — Long-term Differentiation
# ─────────────────────────────────────────
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, COLOR_DARK_BG)
add_rect(slide, 0, 0, 13.33, 1.1, COLOR_HIGHLIGHT)
add_text_box(slide, "長期差異化策略（Q2+ 2026）", 0.5, 0.2, 12, 0.7, font_size=28, bold=True, color=COLOR_WHITE)

strategies = [
    ("「AI 隊友」而非「AI 工具」",
     "競爭對手定位：工具（Asana AI Studio、ClickUp Brain）\nTaskFlow 定位：真正理解你工作的隊友",
     ["持久記憶 → 真的了解你的工作模式","主動提醒 → 不等你問就說「有任務快超時」","可解釋性 → 解釋它為什麼這樣想"]),
    ("開放 AI 架構（Open AI Architecture）",
     "所有競爭對手鎖定自家或單一 AI 提供商，讓有合規要求的企業（金融、醫療）無法使用",
     ["讓企業選擇 GPT-4o / Claude / Gemini / 自有模型","成為受管制產業的首選工作管理工具","吸引高 LTV 的企業客戶"]),
    ("真正的跨工具 AI 整合",
     "沒有工具真正解決「AI 需同時理解 Slack、GitHub PR 和任務清單」的問題",
     ["成為工作流程的 AI 神經中樞","無論資料在哪個工具都能整合理解","解決所有競爭對手的「資料孤島」問題"]),
]

for i, (title, context, bullets) in enumerate(strategies):
    y = 1.3 + i * 1.95
    add_rect(slide, 0.3, y, 12.73, 1.85, RGBColor(0x16, 0x21, 0x3E))
    add_rect(slide, 0.3, y, 0.45, 1.85, COLOR_GREEN)
    add_text_box(slide, title, 0.9, y+0.1, 11.5, 0.45, font_size=17, bold=True, color=COLOR_WHITE)
    add_text_box(slide, context, 0.9, y+0.5, 5.5, 1.2, font_size=12, color=COLOR_LIGHT_GRAY)
    add_bullet_slide(slide, bullets, 6.6, y+0.4, 6.2, 1.3, font_size=12, bullet_color=COLOR_GREEN)

# ─────────────────────────────────────────
# SLIDE 13 — Competitive Positioning Matrix
# ─────────────────────────────────────────
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, COLOR_DARK_BG)
add_rect(slide, 0, 0, 13.33, 1.1, COLOR_HIGHLIGHT)
add_text_box(slide, "競爭定位矩陣：對手現狀 vs. TaskFlow 目標", 0.5, 0.2, 12, 0.7,
             font_size=26, bold=True, color=COLOR_WHITE)

dim_headers = ["維度", "競爭對手現狀", "TaskFlow 目標"]
dim_col_w = [2.8, 5.5, 4.7]
dim_col_x = [0.4]
for w in dim_col_w[:-1]:
    dim_col_x.append(dim_col_x[-1] + w)

dim_rows = [
    ("AI 記憶",     "所有對手：無狀態，每次重新開始",       "持久跨會話記憶"),
    ("定價透明",    "ClickUp/Notion/Monday：AI 需額外付費", "AI 包含在方案內，無附加費"),
    ("AI 準確性",   "普遍幻覺問題，大量用戶負評",           "可驗證來源，準確性優先"),
    ("決策透明度",  "黑盒決策，用戶不知道 AI 為何這樣建議", "每個建議都附理由說明"),
    ("跨工具整合",  "有限（ClickUp Connected Search 最佳）","真正的跨工具 AI 神經中樞"),
    ("模型選擇",    "無（全部鎖定自家或 OpenAI）",          "企業可選擇 LLM 提供商"),
]

hy = 1.3
rh = 0.82
add_rect(slide, 0.4, hy, 12.53, rh, RGBColor(0x0F, 0x3A, 0x6B))
for i, h in enumerate(dim_headers):
    add_text_box(slide, h, dim_col_x[i]+0.1, hy+0.2, dim_col_w[i]-0.2, 0.45,
                 font_size=14, bold=True, color=COLOR_WHITE, align=PP_ALIGN.CENTER)

for ri, row in enumerate(dim_rows):
    y = hy + rh * (ri + 1)
    bg = RGBColor(0x16, 0x21, 0x3E) if ri % 2 == 0 else COLOR_DARK_BG
    add_rect(slide, 0.4, y, 12.53, rh, bg)
    add_text_box(slide, row[0], dim_col_x[0]+0.1, y+0.2, dim_col_w[0]-0.2, 0.45,
                 font_size=14, bold=True, color=COLOR_WHITE, align=PP_ALIGN.CENTER)
    add_text_box(slide, row[1], dim_col_x[1]+0.1, y+0.17, dim_col_w[1]-0.2, 0.5,
                 font_size=12, color=COLOR_RED, align=PP_ALIGN.LEFT)
    add_text_box(slide, row[2], dim_col_x[2]+0.1, y+0.17, dim_col_w[2]-0.2, 0.5,
                 font_size=13, bold=True, color=COLOR_GREEN, align=PP_ALIGN.LEFT)

# ─────────────────────────────────────────
# SLIDE 14 — Action Items (this week)
# ─────────────────────────────────────────
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, COLOR_DARK_BG)
add_rect(slide, 0, 0, 13.33, 1.1, RGBColor(0x6B, 0x23, 0x00))
add_text_box(slide, "本週行動清單", 0.5, 0.2, 12, 0.7, font_size=28, bold=True, color=COLOR_WHITE)

actions = [
    ("🔴 緊急", "今天",   "發送銷售訊息備忘給所有業務代表",                "銷售主管", COLOR_RED),
    ("🔴 緊急", "明天",   "更新客戶 FAQ 到客服知識庫",                      "客服主管", COLOR_RED),
    ("🟠 本週", "週五",   "AI 功能 Early Access 報名頁面上線",              "行銷",     COLOR_ORANGE),
    ("🟠 本週", "週五",   "高層確認 Q1 AI 功能優先級排序",                  "產品主管", COLOR_ORANGE),
    ("🟡 下週", "週三",   "競爭對手 AI 深度測試（工程師手動試用）",         "工程",     RGBColor(0xF1, 0xC4, 0x0F)),
]

for i, (priority, deadline, action, owner, color) in enumerate(actions):
    y = 1.3 + i * 1.1
    add_rect(slide, 0.3, y, 12.73, 1.0, RGBColor(0x16, 0x21, 0x3E))
    add_rect(slide, 0.3, y, 1.5, 1.0, RGBColor(0x20, 0x20, 0x30))
    add_text_box(slide, priority, 0.35, y+0.08, 1.4, 0.4, font_size=13, color=color, align=PP_ALIGN.CENTER)
    add_text_box(slide, deadline, 0.35, y+0.52, 1.4, 0.38, font_size=13, bold=True, color=COLOR_WHITE, align=PP_ALIGN.CENTER)
    add_text_box(slide, action, 2.0, y+0.25, 8.5, 0.5, font_size=15, color=COLOR_WHITE)
    add_rect(slide, 10.8, y+0.15, 2.1, 0.7, RGBColor(0x0A, 0x25, 0x4A))
    add_text_box(slide, owner, 10.85, y+0.25, 2.0, 0.45, font_size=14, bold=True, color=COLOR_LIGHT_GRAY, align=PP_ALIGN.CENTER)

# ─────────────────────────────────────────
# SLIDE 15 — Closing / Thank You
# ─────────────────────────────────────────
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, COLOR_DARK_BG)
add_rect(slide, 0, 0, 13.33, 7.5, COLOR_DARK_BG)
add_rect(slide, 0, 3.5, 13.33, 4.0, RGBColor(0x0A, 0x3D, 0x2B))

add_text_box(slide, "核心策略結論", 0.8, 0.5, 11, 0.6, font_size=20, color=COLOR_LIGHT_GRAY)
add_text_box(slide, "不追趕，而是跳越", 0.8, 1.1, 11, 1.3, font_size=48, bold=True, color=COLOR_WHITE)
add_text_box(slide,
    "所有競爭對手都在互相複製同樣有缺陷的 AI 功能。\n"
    "TaskFlow 的機會是解決他們都忽視的根本問題：記憶、透明、準確、無額外費用。",
    0.8, 2.4, 11, 1.0, font_size=17, color=COLOR_LIGHT_GRAY)

add_text_box(slide, "有記憶  ·  有解釋  ·  無附加費  ·  不幻覺", 0.8, 3.8, 11, 0.7,
             font_size=22, bold=True, color=COLOR_WHITE)
add_text_box(slide, "這個組合，目前沒有任何競爭對手做到。", 0.8, 4.55, 11, 0.6,
             font_size=18, color=COLOR_LIGHT_GRAY)
add_text_box(slide, "TaskFlow  ·  競爭情報報告  ·  2026-03-01", 0.8, 6.5, 11, 0.5,
             font_size=14, color=RGBColor(0x88, 0xAA, 0x88))

# ─────────────────────────────────────────
# Save
# ─────────────────────────────────────────
out_path = "/Users/yanfulin/VSprojects/claude-code-course/outputs/TaskFlow_AI_競爭策略報告.pptx"
prs.save(out_path)
print(f"Done! Saved to: {out_path}")
print(f"Total slides: {len(prs.slides)}")
