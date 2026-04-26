from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.chart.data import ChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt
import copy

# Color palette
DARK_BLUE = RGBColor(0x00, 0x3A, 0x6E)   # World Bank dark blue
MID_BLUE  = RGBColor(0x00, 0x6E, 0xAF)   # World Bank mid blue
LIGHT_BLUE= RGBColor(0xB0, 0xD0, 0xE8)
ACCENT    = RGBColor(0xF0, 0x8C, 0x00)   # Orange accent
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
GRAY      = RGBColor(0x60, 0x60, 0x60)
LIGHT_GRAY= RGBColor(0xF2, 0xF2, 0xF2)

prs = Presentation()
prs.slide_width  = Inches(13.33)
prs.slide_height = Inches(7.5)

BLANK = prs.slide_layouts[6]  # completely blank


# ─────────────────────────────────────────────
# Helper functions
# ─────────────────────────────────────────────
def add_rect(slide, l, t, w, h, fill_rgb=None, line_rgb=None, line_width=None):
    from pptx.util import Pt as PtU
    shape = slide.shapes.add_shape(1, Inches(l), Inches(t), Inches(w), Inches(h))
    if fill_rgb:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_rgb
    else:
        shape.fill.background()
    if line_rgb:
        shape.line.color.rgb = line_rgb
        if line_width:
            shape.line.width = PtU(line_width)
    else:
        shape.line.fill.background()
    return shape


def add_text(slide, text, l, t, w, h,
             font_size=18, bold=False, color=None, align=PP_ALIGN.LEFT,
             wrap=True, italic=False):
    txBox = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    txBox.text_frame.word_wrap = wrap
    tf = txBox.text_frame
    tf.auto_size = None
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    if color:
        run.font.color.rgb = color
    run.font.name = "Meiryo"
    return txBox


def add_bullet_box(slide, items, l, t, w, h,
                   font_size=14, color=None, bullet="●", line_spacing=1.2):
    txBox = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    txBox.text_frame.word_wrap = True
    tf = txBox.text_frame
    tf.auto_size = None
    first = True
    for item in items:
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()
        p.space_before = Pt(4)
        run = p.add_run()
        run.text = f"{bullet}  {item}"
        run.font.size = Pt(font_size)
        run.font.name = "Meiryo"
        if color:
            run.font.color.rgb = color
    return txBox


def slide_header(slide, title, subtitle=None):
    # Top blue bar
    add_rect(slide, 0, 0, 13.33, 1.2, fill_rgb=DARK_BLUE)
    add_text(slide, title, 0.4, 0.15, 12.5, 0.7,
             font_size=28, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    if subtitle:
        add_text(slide, subtitle, 0.4, 0.8, 12.5, 0.38,
                 font_size=14, color=LIGHT_BLUE, align=PP_ALIGN.LEFT)
    # Bottom accent line
    add_rect(slide, 0, 7.3, 13.33, 0.2, fill_rgb=MID_BLUE)
    # Page number area (placeholder)
    add_text(slide, "世界銀行 | インドネシア農業食料システム変革 完了報告書",
             0.3, 7.28, 10, 0.22, font_size=9, color=WHITE)


# ─────────────────────────────────────────────
# SLIDE 1: Title
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(BLANK)

add_rect(slide, 0, 0, 13.33, 7.5, fill_rgb=DARK_BLUE)
add_rect(slide, 0, 4.8, 13.33, 2.7, fill_rgb=MID_BLUE)
add_rect(slide, 0, 4.75, 13.33, 0.12, fill_rgb=ACCENT)

add_text(slide, "インドネシア農業食料システムの変革", 0.6, 1.0, 12.1, 1.0,
         font_size=36, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_text(slide, "TRANSFORMING INDONESIA'S AGRI-FOOD SYSTEM  (P175446)", 0.6, 2.1, 12.1, 0.5,
         font_size=16, color=LIGHT_BLUE, align=PP_ALIGN.CENTER)
add_text(slide, "完了報告書　Completion Report", 0.6, 2.7, 12.1, 0.6,
         font_size=20, bold=True, color=ACCENT, align=PP_ALIGN.CENTER)

add_text(slide, "世界銀行  |  Indonesia Advisory Services and Analytics (ASA)", 0.6, 4.95, 12.1, 0.5,
         font_size=14, color=WHITE, align=PP_ALIGN.CENTER)
add_text(slide, "報告期間：2020年12月 ～ 2023年5月", 0.6, 5.5, 12.1, 0.4,
         font_size=13, color=LIGHT_BLUE, align=PP_ALIGN.CENTER)
add_text(slide, "プレゼンテーション作成日：2026年4月", 0.6, 5.95, 12.1, 0.4,
         font_size=13, color=LIGHT_BLUE, align=PP_ALIGN.CENTER)


# ─────────────────────────────────────────────
# SLIDE 2: Table of Contents
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(BLANK)
slide_header(slide, "目次", "本報告書の構成")

sections = [
    ("01", "背景と課題", "インドネシア農業の現状と主要課題"),
    ("02", "主要経済指標", "数値で見るインドネシア農業"),
    ("03", "成果物①：食料安全保障の枠組み", "政策対話とTA実施内容"),
    ("04", "成果物②：農業公共支出の再設計", "予算分析・施策提言"),
    ("05", "成果物③④：農業デジタル化計画", "ハッカソン・知識交流"),
    ("06", "成果物⑤：農業ビジョン2045", "長期戦略フレームワーク"),
    ("07", "政策提言と必要な改革", "5つの政策転換"),
    ("08", "評価と教訓", "成果・今後の展望"),
]

for i, (num, title, desc) in enumerate(sections):
    col = i % 2
    row = i // 2
    x = 0.4 + col * 6.5
    y = 1.4 + row * 1.4
    add_rect(slide, x, y, 6.1, 1.2, fill_rgb=LIGHT_GRAY)
    add_rect(slide, x, y, 0.55, 1.2, fill_rgb=MID_BLUE)
    add_text(slide, num, x + 0.05, y + 0.3, 0.5, 0.6,
             font_size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(slide, title, x + 0.65, y + 0.05, 5.3, 0.5,
             font_size=14, bold=True, color=DARK_BLUE)
    add_text(slide, desc, x + 0.65, y + 0.6, 5.3, 0.5,
             font_size=11, color=GRAY)


# ─────────────────────────────────────────────
# SLIDE 3: Background & Context
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(BLANK)
slide_header(slide, "01  背景と課題", "インドネシア農業食料システムの現状")

# Left column
add_rect(slide, 0.3, 1.35, 6.1, 5.7, fill_rgb=LIGHT_GRAY)
add_text(slide, "インドネシアの農業の現状", 0.5, 1.45, 5.7, 0.45,
         font_size=15, bold=True, color=DARK_BLUE)

facts = [
    "農村部人口：総人口の約43%",
    "農業従事者：労働力人口の約29%",
    "農業GDP比率：12.44%（2022年）",
    "コメの自給自足を達成し、価格安定に成功",
    "過去数十年で栄養不足を大幅に削減",
    "中間層の急速な拡大と輸出市場の成長",
    "デジタル農業技術・次世代起業家の台頭",
]
add_bullet_box(slide, facts, 0.5, 1.95, 5.7, 3.0, font_size=12.5, color=GRAY)

add_text(slide, "政策の問題点", 0.5, 4.95, 5.7, 0.4,
         font_size=13, bold=True, color=DARK_BLUE)
policy_issues = [
    "公的農業支援は新興国・OECD諸国で最高水準",
    "支援の大半が肥料補助金と灌漑（主にコメ）に集中",
    "生産性向上への投資（R&D・普及・農村インフラ）が不足",
]
add_bullet_box(slide, policy_issues, 0.5, 5.35, 5.7, 1.5, font_size=11.5, color=GRAY)

# Right column: 5 challenges
add_rect(slide, 6.8, 1.35, 6.2, 5.7, fill_rgb=RGBColor(0xE8, 0xF4, 0xFF))
add_text(slide, "5つの主要課題", 7.0, 1.45, 5.8, 0.45,
         font_size=15, bold=True, color=DARK_BLUE)

challenges = [
    ("①", "農家所得が低すぎる"),
    ("②", "農業生産性の伸びが鈍化"),
    ("③", "健康的な食事が十分に手頃でない"),
    ("④", "農業食料システムが持続不可能"),
    ("⑤", "リスク・ショックへの脆弱性が増大"),
]
for j, (num, txt) in enumerate(challenges):
    y_pos = 2.0 + j * 0.95
    add_rect(slide, 7.0, y_pos, 0.5, 0.7, fill_rgb=ACCENT)
    add_text(slide, num, 7.0, y_pos + 0.1, 0.5, 0.5,
             font_size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_rect(slide, 7.55, y_pos, 5.2, 0.7, fill_rgb=WHITE)
    add_text(slide, txt, 7.65, y_pos + 0.1, 5.0, 0.5,
             font_size=13, bold=True, color=DARK_BLUE)


# ─────────────────────────────────────────────
# SLIDE 4: Key Statistics - Charts
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(BLANK)
slide_header(slide, "02  主要経済指標", "数値で見るインドネシア農業")

# Chart 1: GDP/Population/Employment
chart_data1 = ChartData()
chart_data1.categories = ["農村部人口\n(総人口比)", "農業就業者\n(労働人口比)", "農業GDP比率\n(2022年)"]
chart_data1.add_series("割合 (%)", (43, 29, 12.44))

chart1 = slide.shapes.add_chart(
    XL_CHART_TYPE.COLUMN_CLUSTERED,
    Inches(0.4), Inches(1.35), Inches(5.8), Inches(3.5),
    chart_data1
).chart
chart1.has_title = True
chart1.chart_title.text_frame.text = "農業部門の基本指標（%）"
chart1.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(12)
chart1.chart_title.text_frame.paragraphs[0].runs[0].font.bold = True
chart1.chart_title.text_frame.paragraphs[0].runs[0].font.color.rgb = DARK_BLUE
chart1.series[0].format.fill.solid()
chart1.series[0].format.fill.fore_color.rgb = MID_BLUE
chart1.value_axis.has_title = True
chart1.value_axis.axis_title.text_frame.text = "%"
chart1.has_legend = False

# Chart 2: Rice yield growth
chart_data2 = ChartData()
chart_data2.categories = ["1961-1990年（平均）", "1991-2020年（平均）"]
chart_data2.add_series("年間収量増加率 (%)", (3.2, 0.6))

chart2 = slide.shapes.add_chart(
    XL_CHART_TYPE.COLUMN_CLUSTERED,
    Inches(6.8), Inches(1.35), Inches(5.8), Inches(3.5),
    chart_data2
).chart
chart2.has_title = True
chart2.chart_title.text_frame.text = "コメ収量の年間成長率（%）"
chart2.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(12)
chart2.chart_title.text_frame.paragraphs[0].runs[0].font.bold = True
chart2.chart_title.text_frame.paragraphs[0].runs[0].font.color.rgb = DARK_BLUE
chart2.series[0].format.fill.solid()
chart2.series[0].format.fill.fore_color.rgb = ACCENT
chart2.value_axis.has_title = True
chart2.value_axis.axis_title.text_frame.text = "%"
chart2.has_legend = False

# Chart 3: Food inflation
chart_data3 = ChartData()
chart_data3.categories = ["農業生産コスト増加\n（2022年10月・前年比）", "食料インフレ・ピーク\n（2022年7月）"]
chart_data3.add_series("上昇率 (%)", (5.7, 10.3))

chart3 = slide.shapes.add_chart(
    XL_CHART_TYPE.COLUMN_CLUSTERED,
    Inches(0.4), Inches(5.0), Inches(5.8), Inches(2.1),
    chart_data3
).chart
chart3.has_title = True
chart3.chart_title.text_frame.text = "2022年の物価上昇率（%）"
chart3.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(11)
chart3.chart_title.text_frame.paragraphs[0].runs[0].font.bold = True
chart3.chart_title.text_frame.paragraphs[0].runs[0].font.color.rgb = DARK_BLUE
chart3.series[0].format.fill.solid()
chart3.series[0].format.fill.fore_color.rgb = RGBColor(0xC0, 0x30, 0x20)
chart3.has_legend = False

# Annotation box
add_rect(slide, 6.8, 5.0, 5.8, 2.1, fill_rgb=RGBColor(0xFF, 0xF5, 0xE6))
add_text(slide, "背景：ウクライナ侵攻の影響", 7.0, 5.1, 5.4, 0.35,
         font_size=12, bold=True, color=ACCENT)
notes = [
    "ロシアのウクライナ侵攻により食料・燃料・肥料価格が世界的に急騰",
    "インドネシア国内でも農業生産コストが前年比5.7%上昇（2022年10月）",
    "食料インフレは2022年7月に10.3%でピーク",
    "ジョコ・ウィドド大統領への食料安全保障ブリーフィングノートを作成・提出",
]
add_bullet_box(slide, notes, 7.0, 5.5, 5.5, 1.5, font_size=10.5, color=GRAY)


# ─────────────────────────────────────────────
# SLIDE 5: Deliverable 1 - Food Security Framework
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(BLANK)
slide_header(slide, "03  成果物①：食料安全保障の枠組み",
             "Technical Assistance on the Food Security Framework")

activities = [
    ("2020年12月", "インドネシア経済見通し（IEP）への食料安全保障枠組みレビュー掲載\n公開バーチャルローンチイベント（12月17日）"),
    ("2021年6月", "食料安全保障枠組みに関する政策対話・ワークショップ\n省庁間FGDに278名参加（MoF・CMEA・Bappenas・MoA・MoT等）"),
    ("2021年5-6月", "副財務大臣へ最終報告\n・肥料補助金改革 → 財務大臣が公開講演で提言を発表\n・食料エステート勧告 → 2022年財政注記に反映"),
]

for i, (date, desc) in enumerate(activities):
    y = 1.4 + i * 1.65
    add_rect(slide, 0.3, y, 1.5, 1.45, fill_rgb=MID_BLUE)
    add_text(slide, date, 0.35, y + 0.45, 1.4, 0.55,
             font_size=12, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_rect(slide, 1.85, y, 10.8, 1.45, fill_rgb=LIGHT_GRAY)
    add_text(slide, desc, 2.0, y + 0.15, 10.5, 1.2,
             font_size=12.5, color=GRAY)

# Key recommendations box
add_rect(slide, 0.3, 6.25, 12.5, 0.85, fill_rgb=RGBColor(0xE8, 0xF4, 0xFF))
add_text(slide, "★ 短期的提言（大統領宛ブリーフィングより）：",
         0.5, 6.3, 12.1, 0.35, font_size=11, bold=True, color=DARK_BLUE)
add_text(slide, "①G20議長国として自由貿易促進を呼びかけ　②輸入関税・数量制限の撤廃　③脆弱層への直接現金給付　④輸入先の多様化　⑤価格統制・直接市場介入の回避",
         0.5, 6.65, 12.1, 0.35, font_size=11, color=GRAY)


# ─────────────────────────────────────────────
# SLIDE 6: Deliverable 2 - Repurposing Public Expenditure
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(BLANK)
slide_header(slide, "04  成果物②：農業公共支出の再設計",
             "Re-purposing Public Expenditure in Agriculture")

items = [
    ("2.1", "2020年12月", "2021年農業予算に向けたジャストインタイムTA\n肥料補助金・種子補助金・灌漑・R&D・農業普及への予算配分改善勧告"),
    ("2.2", "2022年6月", "2022-2024年計画・予算に向けたジャストインタイムTA\nBULOG（国家物流庁）の役割と肥料補助金の机上レビュー"),
    ("2.3", "2022年12月", "公共支出の再設計：戦略とオプション\n2017-2021年データを用いた食料安全保障支出のタグ付け・追跡・分析\nFAO-MAFAP手法を財務省が内部採用を検討"),
    ("2.7", "2022年11月", "農業人民事業融資（KUR）に関する政策助言\n農業KURの業績・課題・機会の評価、農家の正規金融アクセス改善"),
    ("2.8", "2022-23年", "コメ価格技術ノートとIEP食料安全保障ボックス\nインドネシアのコメ価格が域内比較国を一貫して上回っていることを分析"),
]

for i, (num, date, desc) in enumerate(items):
    y = 1.35 + i * 1.12
    col_bg = LIGHT_GRAY if i % 2 == 0 else WHITE
    add_rect(slide, 0.3, y, 12.5, 1.05, fill_rgb=col_bg)
    add_rect(slide, 0.3, y, 0.55, 1.05, fill_rgb=MID_BLUE)
    add_text(slide, num, 0.3, y + 0.25, 0.55, 0.55,
             font_size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(slide, date, 0.95, y + 0.05, 1.4, 0.35,
             font_size=10, bold=True, color=ACCENT)
    add_text(slide, desc, 0.95, y + 0.38, 11.7, 0.6,
             font_size=11, color=GRAY)


# ─────────────────────────────────────────────
# SLIDE 7: Deliverable 3&4 - Digitalization
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(BLANK)
slide_header(slide, "05  成果物③④：農業デジタル化計画",
             "Strategic Planning for Digitalization of Agriculture Phase I & II")

# Left: Phase I
add_rect(slide, 0.3, 1.35, 6.1, 5.7, fill_rgb=LIGHT_GRAY)
add_rect(slide, 0.3, 1.35, 6.1, 0.45, fill_rgb=MID_BLUE)
add_text(slide, "フェーズI（2021年）", 0.5, 1.38, 5.7, 0.4,
         font_size=13, bold=True, color=WHITE)

left_items = [
    "農業省デジタル変革フレームワーク策定（2021年7月）",
    "政府間交流：ケニア農業DX経験共有（194名参加）",
    "Pinduoduo・DigitalGreen・Plug and Playとの対話",
    "農業-Govテック円卓会議（143名参加）",
    "農業ソリューションショーケース（161名参加）",
    "デジタル農業ハッカソン「Cultivhacktion」\n  参加者1,385名以上、30作品応募\n  上位3チーム: Neurafarm・PemPem・Teman Pasar",
]
add_bullet_box(slide, left_items, 0.5, 1.9, 5.7, 4.9, font_size=11.5, color=GRAY)

# Right: Phase II
add_rect(slide, 6.9, 1.35, 6.1, 5.7, fill_rgb=RGBColor(0xE8, 0xF4, 0xFF))
add_rect(slide, 6.9, 1.35, 6.1, 0.45, fill_rgb=DARK_BLUE)
add_text(slide, "フェーズII（2022-2023年）USD 200K追加拠出", 7.05, 1.38, 5.8, 0.4,
         font_size=12, bold=True, color=WHITE)

right_items = [
    "技術ノート①：農業向け直接給付（DBT）の国際経験\n  インド（PM Kisan）・EU（CAP）の事例研究",
    "技術ノート②：デジタル技術活用と農家の実態調査\n  ガルット・サンバス・コラカ東の3地域フィールド調査\n  農家を4タイプに類型化",
    "知識交流①：デジタル農業エコシステム構築\n  MoH「Satu Sehat」プラットフォーム経験共有",
    "知識交流②：Pre-Employment Card（Kartu Prakerja）から学ぶG2P給付実施",
    "知識交流③：肥料補助金デジタル化（インド・ケニア事例）\n  CMEA・MoF・MoA等50名参加",
    "ICARE農業デジタル化円卓会議（民間セクター参加）",
]
add_bullet_box(slide, right_items, 7.05, 1.9, 5.8, 4.9, font_size=11, color=GRAY)


# ─────────────────────────────────────────────
# SLIDE 8: Hackathon Stats Chart
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(BLANK)
slide_header(slide, "05  デジタル農業ハッカソン「Cultivhacktion」の成果",
             "ハッカソン参加状況と主要成果（2021年9月〜2022年1月）")

# Chart: Participation numbers
chart_data = ChartData()
chart_data.categories = ["開会式\n参加者数", "応募\n作品数", "次ラウンド\n進出チーム", "最終\n受賞チーム", "メディア\n掲載数"]
chart_data.add_series("件数", (1385, 30, 10, 3, 44))

chart = slide.shapes.add_chart(
    XL_CHART_TYPE.COLUMN_CLUSTERED,
    Inches(0.4), Inches(1.35), Inches(7.5), Inches(5.5),
    chart_data
).chart
chart.has_title = True
chart.chart_title.text_frame.text = "ハッカソン参加・成果指標"
chart.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(14)
chart.chart_title.text_frame.paragraphs[0].runs[0].font.bold = True
chart.chart_title.text_frame.paragraphs[0].runs[0].font.color.rgb = DARK_BLUE
chart.series[0].format.fill.solid()
chart.series[0].format.fill.fore_color.rgb = MID_BLUE
chart.has_legend = False

# Winners box
add_rect(slide, 8.2, 1.35, 4.8, 5.5, fill_rgb=RGBColor(0xFF, 0xF5, 0xE6))
add_text(slide, "上位3チームの受賞ソリューション", 8.4, 1.45, 4.4, 0.45,
         font_size=13, bold=True, color=ACCENT)

winners = [
    ("🥇 1位", "Neurafarm",
     "AIを活用した作物保護・\n管理プラットフォーム"),
    ("🥈 2位", "PemPem",
     "インフォーマル零細企業向け\nサプライチェーン管理ソフト"),
    ("🥉 3位", "Teman Pasar",
     "近隣の伝統的市場からの\n購買を支援するプラットフォーム"),
]
for i, (rank, name, desc) in enumerate(winners):
    y = 2.05 + i * 1.55
    add_rect(slide, 8.4, y, 4.4, 1.4, fill_rgb=WHITE)
    add_text(slide, rank, 8.5, y + 0.05, 1.1, 0.4,
             font_size=12, bold=True, color=ACCENT)
    add_text(slide, name, 9.5, y + 0.05, 3.1, 0.4,
             font_size=13, bold=True, color=DARK_BLUE)
    add_text(slide, desc, 8.5, y + 0.5, 4.1, 0.8,
             font_size=11, color=GRAY)

add_text(slide, "パートナー：GIZ・Microsoft・TaniHub・FAO・\nData Science Indonesia・Grow Asia・Plug and Play・\nIPB University・MDI Ventures・Planet",
         8.4, 6.55, 4.4, 0.6, font_size=9.5, color=GRAY)


# ─────────────────────────────────────────────
# SLIDE 9: Agriculture Vision 2045
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(BLANK)
slide_header(slide, "06  成果物⑤：農業ビジョン2045",
             "Elements of a Strategic Framework for the Agri-Food System")

# Vision statement box
add_rect(slide, 0.3, 1.35, 12.5, 1.2, fill_rgb=DARK_BLUE)
add_text(slide,
         "「2045年のインドネシアは、競争力があり、革新的で、強靭な農業部門を有し、"
         "農家・農業労働者に持続可能で尊厳ある就業機会を提供し、"
         "全国民に健康的な食事を保障する動的な農業食料システムを支え、環境持続性を高めている。」",
         0.5, 1.45, 12.1, 0.95, font_size=13, italic=True, color=WHITE)

# 5 Objectives
add_text(slide, "5つの政策目標", 0.3, 2.7, 3.0, 0.4,
         font_size=14, bold=True, color=DARK_BLUE)

objectives = [
    "農家の所得と強靭性の向上",
    "競争力と革新性の促進",
    "健康・安全・栄養的で手頃な食料の提供",
    "環境持続性の推進",
    "ショックへの強靭性の確保",
]
for i, obj in enumerate(objectives):
    x = 0.3 + (i % 3) * 4.3
    y = 3.2 + (i // 3) * 1.1
    add_rect(slide, x, y, 4.1, 0.9, fill_rgb=RGBColor(0xE8, 0xF4, 0xFF))
    add_rect(slide, x, y, 0.45, 0.9, fill_rgb=MID_BLUE)
    add_text(slide, str(i + 1), x + 0.05, y + 0.2, 0.38, 0.5,
             font_size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(slide, obj, x + 0.55, y + 0.15, 3.45, 0.6,
             font_size=12, bold=True, color=DARK_BLUE)

# Timeline
add_text(slide, "主要マイルストーン", 0.3, 5.55, 5.0, 0.35,
         font_size=13, bold=True, color=DARK_BLUE)
milestones = [
    "2023年3月21日：Bappenas・22機関45名参加の政策ワークショップ開催",
    "2023年5月19日：長期国家開発計画（RPJPN）2025-2045 草案 正式発表",
    "2023年5月：国家開発計画大臣・農業大臣・財務大臣等へ報告書共有",
]
add_bullet_box(slide, milestones, 0.3, 5.95, 12.5, 1.1,
               font_size=11.5, color=GRAY)


# ─────────────────────────────────────────────
# SLIDE 10: Policy Shifts
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(BLANK)
slide_header(slide, "07  政策提言：5つの政策転換",
             "Required Policy Shifts for Agri-Food System Transformation")

shifts = [
    ("①", "農業支援の改革", "競争力強化のため", MID_BLUE,
     "現行の市場価格支持・補助金中心の政策を見直し、\n市場競争力を高める農業支援体制へ転換する。"),
    ("②", "投入補助金の再設計", "R&D・農業普及へ", ACCENT,
     "肥料・種子補助金から、農業研究開発（R&D）・\n農業普及サービスへの公共投資にシフトする。"),
    ("③", "高付加価値農業への多様化", "加工・高収益作物", RGBColor(0x20, 0x8A, 0x40),
     "コメ偏重から高付加価値作物・農場後工程（加工・流通）\nへ農業支援を多様化する。"),
    ("④", "気候スマート農業政策の採用", "GHG削減と持続性", RGBColor(0x60, 0x30, 0x90),
     "温室効果ガス削減・農地のカーボンフットプリント縮小を\n目指す気候スマート農業を政策的に推進する。"),
    ("⑤", "食料システムの脆弱性への対応", "強靭性の確保", RGBColor(0xC0, 0x20, 0x20),
     "コメ以外の食料品目・国際サプライチェーンの\nリスクも含め、より広範な脆弱性に対処する。"),
]

for i, (num, title, subtitle, color, desc) in enumerate(shifts):
    y = 1.4 + i * 1.15
    add_rect(slide, 0.3, y, 0.6, 1.0, fill_rgb=color)
    add_text(slide, num, 0.3, y + 0.2, 0.6, 0.6,
             font_size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_rect(slide, 0.95, y, 3.0, 1.0, fill_rgb=RGBColor(0xF0, 0xF8, 0xFF))
    add_text(slide, title, 1.1, y + 0.05, 2.8, 0.45,
             font_size=13, bold=True, color=color)
    add_text(slide, subtitle, 1.1, y + 0.55, 2.8, 0.35,
             font_size=11, color=GRAY)
    add_rect(slide, 4.0, y, 9.0, 1.0, fill_rgb=LIGHT_GRAY)
    add_text(slide, desc, 4.15, y + 0.1, 8.7, 0.8,
             font_size=12, color=GRAY)


# ─────────────────────────────────────────────
# SLIDE 11: Assessment & Lessons Learned
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(BLANK)
slide_header(slide, "08  評価と教訓",
             "Assessment, Outcomes & Lessons Learned")

# Left: Outcomes
add_rect(slide, 0.3, 1.35, 6.1, 5.7, fill_rgb=LIGHT_GRAY)
add_rect(slide, 0.3, 1.35, 6.1, 0.45, fill_rgb=MID_BLUE)
add_text(slide, "主な成果", 0.5, 1.38, 5.7, 0.4,
         font_size=14, bold=True, color=WHITE)

outcomes = [
    "Bappenas・MoF・CMEA・MoA・NFA等との政策対話構築",
    "大統領宛食料安全保障ブリーフィングノートを提出・提言が政策に反映",
    "農業ビジョン2045の技術的インプットを主要閣僚に共有",
    "財務省がFAO-MAFAP予算タグ付け手法の内部採用を検討",
    "MoAがICARE事業でのデジタル農業推進に活用",
    "肥料補助金改革および農業デジタル化への継続支援継続中",
    "※2023年5月時点で直接の政策変更は未記録。今後の政策転換を引き続き支援",
]
add_bullet_box(slide, outcomes, 0.5, 1.9, 5.7, 4.9, font_size=12, color=GRAY)

# Right: Lessons Learned
add_rect(slide, 6.9, 1.35, 6.1, 5.7, fill_rgb=RGBColor(0xFF, 0xF5, 0xE6))
add_rect(slide, 6.9, 1.35, 6.1, 0.45, fill_rgb=ACCENT)
add_text(slide, "教訓", 7.05, 1.38, 5.8, 0.4,
         font_size=14, bold=True, color=WHITE)

lessons = [
    "複数省庁にわたる農食政策のため、\n各省庁の権限・境界を理解した関係構築が必須",
    "ジャストインタイム型支援が有効。\n政府ニーズに柔軟かつ迅速に対応",
    "メッセージの一貫性・整合性を\n複数の成果物間で確保することが重要",
    "政府の計画・予算サイクルを念頭に\n分析作業のタイミングを設定することが効果的",
    "省庁再編・人事異動・COVID-19等の\n外部要因による遅延を想定した余裕のあるスケジュール",
]
add_bullet_box(slide, lessons, 7.05, 1.9, 5.8, 4.9, font_size=12, color=GRAY)


# ─────────────────────────────────────────────
# SLIDE 12: Future Directions
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(BLANK)
slide_header(slide, "今後の展望と継続支援の方向性",
             "Potential Future Areas of Support")

add_rect(slide, 0.3, 1.35, 12.5, 0.7, fill_rgb=DARK_BLUE)
add_text(slide,
         "農業食料システム変革に向けた継続的政策エンゲージメントを通じ、"
         "農家所得向上・競争力強化・栄養改善・環境持続性・強靭性の実現を目指す",
         0.5, 1.42, 12.1, 0.55, font_size=13, color=WHITE)

future_areas = [
    ("中期・年次計画への落とし込みTA",
     "農業ビジョン2045を中期計画（RPJMN）・年次予算文書に具体化するための技術支援",
     MID_BLUE),
    ("農業食料システム予算の中期支出フレームワーク",
     "財務省向け：農業食料安全保障分野の中期歳出フレームワーク策定支援",
     ACCENT),
    ("肥料補助金改革ロードマップ策定TA",
     "間接補助金から農家直接補助（デジタル農民カード）への移行ロードマップ策定",
     RGBColor(0x20, 0x8A, 0x40)),
]

for i, (title, desc, color) in enumerate(future_areas):
    y = 2.3 + i * 1.5
    add_rect(slide, 0.3, y, 12.5, 1.3, fill_rgb=LIGHT_GRAY)
    add_rect(slide, 0.3, y, 0.25, 1.3, fill_rgb=color)
    add_text(slide, title, 0.7, y + 0.08, 11.8, 0.45,
             font_size=14, bold=True, color=DARK_BLUE)
    add_text(slide, desc, 0.7, y + 0.6, 11.8, 0.55,
             font_size=12, color=GRAY)

# Summary metrics
add_rect(slide, 0.3, 6.0, 12.5, 1.05, fill_rgb=RGBColor(0xE8, 0xF4, 0xFF))
metrics = [
    ("5", "成果物"),
    ("9+", "関与省庁・機関"),
    ("278名", "省庁間FGD参加者"),
    ("1,385名+", "ハッカソン参加者"),
    ("2045年", "農業ビジョン"),
]
for i, (val, label) in enumerate(metrics):
    x = 0.7 + i * 2.45
    add_text(slide, val, x, 6.1, 2.2, 0.45,
             font_size=20, bold=True, color=MID_BLUE, align=PP_ALIGN.CENTER)
    add_text(slide, label, x, 6.57, 2.2, 0.35,
             font_size=11, color=GRAY, align=PP_ALIGN.CENTER)


# ─────────────────────────────────────────────
# SLIDE 13: Closing
# ─────────────────────────────────────────────
slide = prs.slides.add_slide(BLANK)

add_rect(slide, 0, 0, 13.33, 7.5, fill_rgb=DARK_BLUE)
add_rect(slide, 0, 3.5, 13.33, 0.12, fill_rgb=ACCENT)

add_text(slide, "まとめ", 0.6, 1.0, 12.1, 0.8,
         font_size=40, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_text(slide,
         "インドネシアの農業食料システムは、農家所得・生産性・持続性・\n"
         "食料安全保障・気候変動適応という5つの課題を抱えている。\n"
         "世界銀行は本ASAを通じ、政策枠組みの再設計・公共支出の合理化・\n"
         "農業デジタル化の3テーマで政府の変革を継続支援する。",
         0.6, 2.1, 12.1, 1.5, font_size=16, color=LIGHT_BLUE, align=PP_ALIGN.CENTER)

add_text(slide, "世界銀行  |  Advisory Services and Analytics (ASA)",
         0.6, 4.2, 12.1, 0.5, font_size=14, color=WHITE, align=PP_ALIGN.CENTER)
add_text(slide, "Transforming Indonesia's Agri-Food System  —  P175446  —  Completion Report",
         0.6, 4.75, 12.1, 0.4, font_size=12, color=LIGHT_BLUE, align=PP_ALIGN.CENTER)


# ─────────────────────────────────────────────
# Save
# ─────────────────────────────────────────────
output_path = r"D:\Projects_2\claude_code\インドネシア農業食料システム変革_世界銀行報告書.pptx"
prs.save(output_path)
print(f"Saved: {output_path}")
