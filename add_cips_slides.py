from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.chart.data import ChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.oxml.ns import qn
from lxml import etree
import copy

# Color palette
DARK_BLUE  = RGBColor(0x00, 0x3A, 0x6E)
MID_BLUE   = RGBColor(0x00, 0x6E, 0xAF)
LIGHT_BLUE = RGBColor(0xB0, 0xD0, 0xE8)
ACCENT     = RGBColor(0xF0, 0x8C, 0x00)
RED        = RGBColor(0xC0, 0x20, 0x20)
GREEN      = RGBColor(0x20, 0x8A, 0x40)
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
GRAY       = RGBColor(0x60, 0x60, 0x60)
LIGHT_GRAY = RGBColor(0xF2, 0xF2, 0xF2)
ORANGE_LIGHT = RGBColor(0xFF, 0xF5, 0xE6)
BLUE_LIGHT   = RGBColor(0xE8, 0xF4, 0xFF)
RED_LIGHT    = RGBColor(0xFF, 0xE8, 0xE8)
GREEN_LIGHT  = RGBColor(0xE8, 0xF8, 0xEC)

pptx_path = r"D:\Projects_2\claude_code\インドネシア農業食料システム変革_世界銀行報告書.pptx"
prs = Presentation(pptx_path)

BLANK = prs.slide_layouts[6]


# ─────────────── helpers ───────────────
def add_rect(slide, l, t, w, h, fill_rgb=None):
    shape = slide.shapes.add_shape(1, Inches(l), Inches(t), Inches(w), Inches(h))
    if fill_rgb:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_rgb
    else:
        shape.fill.background()
    shape.line.fill.background()
    return shape

def add_text(slide, text, l, t, w, h,
             font_size=14, bold=False, color=None,
             align=PP_ALIGN.LEFT, italic=False):
    tb = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tb.text_frame.word_wrap = True
    p = tb.text_frame.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = "Meiryo"
    if color:
        run.font.color.rgb = color
    return tb

def add_bullets(slide, items, l, t, w, h, font_size=12, color=None, bullet="●"):
    tb = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tb.text_frame.word_wrap = True
    first = True
    for item in items:
        p = tb.text_frame.paragraphs[0] if first else tb.text_frame.add_paragraph()
        first = False
        p.space_before = Pt(3)
        run = p.add_run()
        run.text = f"{bullet}  {item}"
        run.font.size = Pt(font_size)
        run.font.name = "Meiryo"
        if color:
            run.font.color.rgb = color
    return tb

def slide_header(slide, title, subtitle=None):
    add_rect(slide, 0, 0, 13.33, 1.2, fill_rgb=DARK_BLUE)
    add_text(slide, title, 0.4, 0.15, 12.5, 0.7,
             font_size=26, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    if subtitle:
        add_text(slide, subtitle, 0.4, 0.82, 12.5, 0.35,
                 font_size=13, color=LIGHT_BLUE, align=PP_ALIGN.LEFT)
    add_rect(slide, 0, 7.3, 13.33, 0.2, fill_rgb=MID_BLUE)
    add_text(slide, "世界銀行・CIPS | インドネシア農業食料システム変革",
             0.3, 7.28, 10, 0.22, font_size=9, color=WHITE)


# ───────────────────────────────────────────────────────────────────
# NEW SLIDE A: 肥料補助金の構造的問題（CIPS分析）
# ───────────────────────────────────────────────────────────────────
slide_a = prs.slides.add_slide(BLANK)
slide_header(slide_a, "補助金の構造的課題（CIPS政策論文より）",
             "Targeting Efficiency: Reviewing Indonesia's Fertilizer Subsidy Reform — Center for Indonesian Policy Studies")

# Source badge
add_rect(slide_a, 9.8, 1.35, 3.2, 0.45, fill_rgb=RGBColor(0x20, 0x60, 0xA0))
add_text(slide_a, "出典：CIPS Policy Paper No.63（2025年）",
         9.85, 1.38, 3.1, 0.38, font_size=9.5, color=WHITE)

# ── Left: Current System Problems ──
add_rect(slide_a, 0.3, 1.35, 6.2, 5.7, fill_rgb=RED_LIGHT)
add_rect(slide_a, 0.3, 1.35, 6.2, 0.48, fill_rgb=RED)
add_text(slide_a, "現行制度の構造的問題", 0.5, 1.38, 5.9, 0.42,
         font_size=14, bold=True, color=WHITE)

problems = [
    "農業生産性向上・農家福祉改善に繋がっていない\n（多数の制度改正にもかかわらず）",
    "多層的な流通チェーンが汚職・不正管理のリスクを高める",
    "各段階でのリーケージ（補助金肥料の\n横流し・ブラックマーケット流出）が常態化",
    "農民カード（Kartu Tani）は2015年に\n中部ジャワで導入も普及率低迷\n→ 遠隔地でのIT格差・アクセス問題",
    "デジタル化しても流通の根本構造\n（国有企業PIHCに依存した閉鎖型）は変わらず",
    "補助金受益者の特定精度が低く、\n本来の受益対象外への漏れが発生",
]
add_bullets(slide_a, problems, 0.5, 1.9, 5.8, 4.9,
            font_size=12, color=RGBColor(0x60, 0x10, 0x10), bullet="⚠")

# ── Right: New Reform Plan (BLP) ──
add_rect(slide_a, 6.85, 1.35, 6.15, 5.7, fill_rgb=GREEN_LIGHT)
add_rect(slide_a, 6.85, 1.35, 6.15, 0.48, fill_rgb=GREEN)
add_text(slide_a, "新制度（BLP）への転換：2025年〜", 7.0, 1.38, 5.9, 0.42,
         font_size=14, bold=True, color=WHITE)

add_text(slide_a, "BLP（直接肥料支援：Bantuan Langsung Pupuk）",
         7.0, 1.93, 5.9, 0.4, font_size=12, bold=True, color=DARK_BLUE)
add_text(slide_a, "2025年1月、大統領令第6号により第三者販売業者への流通開放",
         7.0, 2.35, 5.9, 0.4, font_size=11, color=GRAY, italic=True)

blp_features = [
    "現物給付 → 農家口座残高への\n現金給付（キャッシュトランスファー）へ移行",
    "農家が自由に肥料ブランド・\n生産者を選択できる柔軟性を確保",
    "現金給付方式により肥料市場の\n自由化を促進（任意ブランドに使用可）",
    "社会扶助・貧困データベースと\n統合した精緻な受益者ターゲティング",
    "農家向け金融リテラシー教育の\n実施が前提条件",
    "主要コメ産地3地域でのパイロット\n実施後に全国展開を計画",
]
add_bullets(slide_a, blp_features, 7.0, 2.8, 5.9, 4.0,
            font_size=12, color=RGBColor(0x10, 0x50, 0x20), bullet="✓")


# ───────────────────────────────────────────────────────────────────
# NEW SLIDE B: 両報告書の比較・統合分析（補助金改革）
# ───────────────────────────────────────────────────────────────────
slide_b = prs.slides.add_slide(BLANK)
slide_header(slide_b, "肥料補助金改革：両報告書の統合分析",
             "世界銀行 ASA完了報告書 × CIPS政策論文の知見を統合")

# ── Timeline chart replacement: Reform trajectory ──
add_rect(slide_b, 0.3, 1.35, 12.5, 0.55, fill_rgb=DARK_BLUE)
add_text(slide_b, "改革の軌跡（時系列）",
         0.5, 1.38, 12.1, 0.48, font_size=13, bold=True, color=WHITE)

timeline = [
    ("2015年", MID_BLUE,   "農民カード（Kartu Tani）を中部ジャワで試験導入"),
    ("2020年", ACCENT,     "世界銀行、MoFへ肥料補助金改革TA開始・Kartu Taniベースの移行プログラム検討"),
    ("2021年", MID_BLUE,   "財務大臣が肥料補助金改革を公開提言（世界銀行分析を引用）"),
    ("2022年", ACCENT,     "世界銀行、インド・EU・ケニアの直接給付（DBT）国際事例を調査・共有"),
    ("2023年", MID_BLUE,   "CMEA主導の肥料改革タスクフォースと世界銀行が直接連携開始"),
    ("2025年1月", GREEN,   "大統領令第6号：第三者流通業者への開放、BLP（直接支援）制度創設へ"),
]

for i, (year, color, event) in enumerate(timeline):
    y = 2.05 + i * 0.84
    add_rect(slide_b, 0.3, y, 1.4, 0.72, fill_rgb=color)
    add_text(slide_b, year, 0.32, y + 0.18, 1.36, 0.38,
             font_size=12, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_rect(slide_b, 1.75, y, 11.05, 0.72, fill_rgb=LIGHT_GRAY)
    add_text(slide_b, event, 1.9, y + 0.1, 10.8, 0.55,
             font_size=12, color=GRAY)

# ── Bottom comparison table ──
add_rect(slide_b, 0.3, 7.12, 12.5, 0.0)  # spacer

# ───────────────────────────────────────────────────────────────────
# NEW SLIDE C: 2報告書の提言比較（チャート付き）
# ───────────────────────────────────────────────────────────────────
slide_c = prs.slides.add_slide(BLANK)
slide_header(slide_c, "補助金改革：提言の比較と共通点",
             "世界銀行（2023）とCIPS（2025）の主要提言を比較")

# Comparison table header
headers = ["論点", "世界銀行 ASA（2023年）", "CIPS 政策論文（2025年）", "評価"]
col_widths = [2.4, 4.0, 4.0, 1.7]
col_starts = [0.3, 2.75, 6.8, 10.85]

for j, (hdr, cw, cx) in enumerate(zip(headers, col_widths, col_starts)):
    add_rect(slide_c, cx, 1.35, cw, 0.5, fill_rgb=DARK_BLUE)
    add_text(slide_c, hdr, cx + 0.1, 1.38, cw - 0.15, 0.44,
             font_size=12, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

rows = [
    ("給付方式",
     "デジタル農民カードを通じた直接給付（DBT）への移行",
     "現物→現金給付（農家口座残高）に転換すべき",
     "合致", GREEN),
    ("流通構造",
     "国有メーカー経由の間接補助から脱却を推奨",
     "第三者流通業者への開放で競争促進",
     "合致", GREEN),
    ("受益者特定",
     "デジタル農家台帳（farmer registry）の整備が重要",
     "社会扶助・貧困DBと統合した精緻なターゲティング",
     "補完的", MID_BLUE),
    ("市場自由化",
     "輸入関税・数量制限の撤廃を提言",
     "現金給付方式が肥料市場自由化を促進",
     "合致", GREEN),
    ("デジタル化",
     "インド・ケニア・EUの事例をインドネシアに適用",
     "デジタル化のみでは不十分。制度設計の抜本改革が必要",
     "深化", ACCENT),
    ("課題認識",
     "肥料補助金が生産性投資をクラウドアウト",
     "農家福祉・生産性改善に繋がっていないと明確化",
     "合致", GREEN),
]

for i, (topic, wb, cips, judge, jcolor) in enumerate(rows):
    y = 1.9 + i * 0.88
    bg = LIGHT_GRAY if i % 2 == 0 else WHITE
    for j, (val, cw, cx) in enumerate(zip([topic, wb, cips, judge],
                                           col_widths, col_starts)):
        cell_bg = jcolor if j == 3 else bg
        add_rect(slide_c, cx, y, cw, 0.82, fill_rgb=cell_bg)
        cell_color = WHITE if j == 3 else (DARK_BLUE if j == 0 else GRAY)
        add_text(slide_c, val, cx + 0.08, y + 0.08, cw - 0.12, 0.68,
                 font_size=10.5 if j != 0 else 11,
                 bold=(j == 0 or j == 3),
                 color=cell_color,
                 align=PP_ALIGN.CENTER if j in (0, 3) else PP_ALIGN.LEFT)

# Legend
add_text(slide_c, "■ 合致：両報告書が同方向の提言　■ 補完的：お互いを補強　■ 深化：CIPSがさらに踏み込んだ分析",
         0.3, 7.15, 12.5, 0.25, font_size=9, color=GRAY)


# ───────────────────────────────────────────────────────────────────
# NEW SLIDE D: 課題別グラフ（補助金の問題を可視化）
# ───────────────────────────────────────────────────────────────────
slide_d = prs.slides.add_slide(BLANK)
slide_header(slide_d, "肥料補助金：効果と問題の定量的整理",
             "補助金増加にもかかわらず生産性は停滞")

# Chart 1: Rice yield growth (already in deck but repeated here for context)
chart_data1 = ChartData()
chart_data1.categories = ["1961-1990年\n（平均年間成長率）", "1991-2020年\n（平均年間成長率）"]
chart_data1.add_series("コメ収量年間増加率（%）", (3.2, 0.6))

chart1 = slide_d.shapes.add_chart(
    XL_CHART_TYPE.COLUMN_CLUSTERED,
    Inches(0.3), Inches(1.35), Inches(4.1), Inches(3.5),
    chart_data1
).chart
chart1.has_title = True
chart1.chart_title.text_frame.text = "コメ収量年間成長率（%）"
chart1.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(11)
chart1.chart_title.text_frame.paragraphs[0].runs[0].font.bold = True
chart1.chart_title.text_frame.paragraphs[0].runs[0].font.color.rgb = DARK_BLUE
chart1.series[0].format.fill.solid()
chart1.series[0].format.fill.fore_color.rgb = MID_BLUE
chart1.has_legend = False

# Chart 2: Distribution chain stages (conceptual - showing number of layers)
chart_data2 = ChartData()
chart_data2.categories = ["生産者\n(Pupuk Indonesia)", "一次\n流通業者", "二次\n流通業者", "小売\n(Kios)", "農家"]
chart_data2.add_series("流通段階数（現行）", (1, 1, 1, 1, 1))

chart2 = slide_d.shapes.add_chart(
    XL_CHART_TYPE.BAR_CLUSTERED,
    Inches(4.6), Inches(1.35), Inches(4.3), Inches(3.5),
    chart_data2
).chart
chart2.has_title = True
chart2.chart_title.text_frame.text = "現行：5段階の流通チェーン（汚職リスク大）"
chart2.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(11)
chart2.chart_title.text_frame.paragraphs[0].runs[0].font.bold = True
chart2.chart_title.text_frame.paragraphs[0].runs[0].font.color.rgb = RED
chart2.series[0].format.fill.solid()
chart2.series[0].format.fill.fore_color.rgb = RED
chart2.has_legend = False

# Chart 3: Before/After reform comparison (conceptual)
chart_data3 = ChartData()
chart_data3.categories = ["流通段階数", "農家の選択肢\n(ブランド数)", "ターゲティング\n精度(相対値)"]
chart_data3.add_series("現行制度", (5, 1, 3))
chart_data3.add_series("BLP改革後（目標）", (2, 5, 8))

chart3 = slide_d.shapes.add_chart(
    XL_CHART_TYPE.COLUMN_CLUSTERED,
    Inches(9.2), Inches(1.35), Inches(3.8), Inches(3.5),
    chart_data3
).chart
chart3.has_title = True
chart3.chart_title.text_frame.text = "改革前後の比較（概念図）"
chart3.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(11)
chart3.chart_title.text_frame.paragraphs[0].runs[0].font.bold = True
chart3.chart_title.text_frame.paragraphs[0].runs[0].font.color.rgb = DARK_BLUE
chart3.series[0].format.fill.solid()
chart3.series[0].format.fill.fore_color.rgb = RED
chart3.series[1].format.fill.solid()
chart3.series[1].format.fill.fore_color.rgb = GREEN
chart3.has_legend = True

# Bottom key message
add_rect(slide_d, 0.3, 5.05, 12.5, 2.05, fill_rgb=ORANGE_LIGHT)
add_text(slide_d, "両報告書の核心メッセージ",
         0.5, 5.12, 12.1, 0.38, font_size=13, bold=True, color=ACCENT)

key_msgs = [
    "【世界銀行】：肥料補助金は農業GDPと収量の伸び停滞にもかかわらず拡大。R&D・普及・農村インフラへの生産性投資をクラウドアウトしている。",
    "【CIPS】：多層的流通チェーンがリーケージと汚職を生む。デジタル化だけでは不十分。現金給付（BLP）+市場自由化+精緻なターゲティングの三位一体改革が必要。",
    "【共通提言】：国有企業依存の閉鎖型間接補助金 → デジタル農民台帳に基づく農家直接現金給付（DBT/BLP）へ抜本転換。",
]
for i, msg in enumerate(key_msgs):
    y = 5.55 + i * 0.5
    add_text(slide_d, msg, 0.5, y, 12.1, 0.45,
             font_size=11.5, color=GRAY)


# ─────────────────────────────────────────────
# Move new slides: insert after slide index 5 (0-based: the existing TA2 slide is ~slide 5)
# The existing slides are:
#  0: Title, 1: TOC, 2: Background, 3: Stats, 4: TA1, 5: TA2, 6: TA3/4, 7: Hackathon, 8: Vision2045, 9: Policy, 10: Assessment, 11: Future, 12: Closing
# We want to insert A, B, C, D after slide index 5 (TA2 slide)
# python-pptx doesn't have insert_slide; we need to manipulate the XML directly.

def move_slide(presentation, old_index, new_index):
    xml_slides = presentation.slides._sldIdLst
    slides = list(xml_slides)
    slide_el = slides[old_index]
    xml_slides.remove(slide_el)
    xml_slides.insert(new_index, slide_el)

# Current order after adding:
# 0-12: original slides
# 13: slide_a  (CIPS problems/BLP)
# 14: slide_b  (Timeline)
# 15: slide_c  (Comparison table)
# 16: slide_d  (Charts)
# We want them at positions 6,7,8,9 (after TA2 at index 5)

# Insert a,b,c,d in order after index 5 (TA2 slide)
# New slides are at 13(a), 14(b), 15(c), 16(d)
move_slide(prs, 13, 6)   # a -> 6; b,c,d shift to 14,15,16
move_slide(prs, 14, 7)   # b -> 7; c,d shift to 15,16
move_slide(prs, 15, 8)   # c -> 8; d shifts to 16
move_slide(prs, 16, 9)   # d -> 9

# Save
output = r"D:\Projects_2\claude_code\インドネシア農業食料システム変革_世界銀行報告書.pptx"
prs.save(output)
print(f"Saved: {output}")
print(f"Total slides: {len(prs.slides)}")
