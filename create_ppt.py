# -*- coding: utf-8 -*-
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

PRIMARY    = RGBColor(0x2C, 0x5F, 0x6D)
ACCENT     = RGBColor(0xE8, 0x8D, 0x5C)
LIGHT_BG   = RGBColor(0xF7, 0xF5, 0xF0)
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
DARK_TEXT   = RGBColor(0x2D, 0x2D, 0x2D)
SOFT_TEXT   = RGBColor(0x6B, 0x6B, 0x6B)
GREEN      = RGBColor(0x5B, 0x8C, 0x5A)
RED_SOFT   = RGBColor(0xC0, 0x50, 0x50)
RED_BG     = RGBColor(0xFD, 0xF0, 0xF0)
GREEN_BG   = RGBColor(0xEF, 0xF7, 0xEF)
DEEP_TEAL  = RGBColor(0x3A, 0x72, 0x80)
WARM_CREAM = RGBColor(0xE8, 0xD5, 0xC0)
MUTED_GOLD = RGBColor(0xC0, 0xB8, 0xA8)
SOFT_GREY  = RGBColor(0xA0, 0x98, 0x88)
DARK_TEAL  = RGBColor(0x25, 0x50, 0x5E)
SLATE      = RGBColor(0x6B, 0x7B, 0x8D)

prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)

def add_bg(slide, color=LIGHT_BG):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

def txt_box(slide, left, top, width, height, text="", font_size=18,
            bold=False, color=DARK_TEXT, alignment=PP_ALIGN.LEFT,
            font_name="Microsoft YaHei"):
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top),
                                      Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.name = font_name
    p.alignment = alignment
    return tf

def add_para(tf, text, font_size=18, bold=False, color=DARK_TEXT,
             alignment=PP_ALIGN.LEFT, space_before=Pt(6), font_name="Microsoft YaHei"):
    p = tf.add_paragraph()
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.name = font_name
    p.alignment = alignment
    p.space_before = space_before
    return p

def add_rect(slide, left, top, width, height, color, alpha=None):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(left), Inches(top), Inches(width), Inches(height))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape

def add_circle(slide, left, top, size, color):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.OVAL,
        Inches(left), Inches(top), Inches(size), Inches(size))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape

def title_slide(slide, title, subtitle=""):
    add_bg(slide, WHITE)
    add_rect(slide, 0, 0, 0.12, 7.5, ACCENT)
    add_rect(slide, 0, 0, 13.333, 0.06, PRIMARY)
    tf = txt_box(slide, 1.0, 0.8, 11.5, 1.2, title, font_size=36, bold=True, color=PRIMARY)
    if subtitle:
        add_para(tf, subtitle, font_size=18, color=SOFT_TEXT, space_before=Pt(12))
    add_rect(slide, 1.0, 2.15, 2.5, 0.04, ACCENT)

# ===== Slide 1: Cover =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, PRIMARY)
add_rect(sl, 0, 0, 13.333, 7.5, PRIMARY)
shape = sl.shapes.add_shape(MSO_SHAPE.OVAL, Inches(9.5), Inches(1.5), Inches(5), Inches(5))
shape.fill.solid(); shape.fill.fore_color.rgb = DEEP_TEAL
shape.line.fill.background()

txt_box(sl, 1.2, 1.8, 10, 1.2, "HTP 房树人AI", font_size=60, bold=True, color=WHITE)
txt_box(sl, 1.2, 3.2, 10, 0.8, "当经典投射测验遇见智能时代", font_size=26, color=WARM_CREAM)
add_rect(sl, 1.2, 4.2, 3.0, 0.05, ACCENT)
txt_box(sl, 1.2, 4.7, 10, 0.6, "心理咨询师的数字化协同伙伴", font_size=20, color=MUTED_GOLD)
txt_box(sl, 1.2, 6.5, 10, 0.5, "分享给心理咨询师团队  ·  2026年6月", font_size=14, color=SOFT_GREY)

# ===== Slide 2: Why HTP =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
title_slide(sl, "为什么是“房树人”？", "经典投射测验的独特价值")

cards = [
    ("\U0001f58c️ 低门槛",
     "一支笔、一张纸，任何人都能参与\n不需要语言表达能力\n尤其适合不善言辞的青少年"),
    ("\U0001f6e1️ 非侵入",
     "画画比“你最近怎么样”更让人放松\n绕过心理防御，自然流露内在状态\n一种安全的自我表达方式"),
    ("\U0001f50d 投射性强",
     "画面的每一处选择——大小、位置、\n线条、细节——都是一扇观察内心\n的窗口，承载丰富心理信息"),
]
for i, (title, desc) in enumerate(cards):
    x = 1.0 + i * 3.9
    add_rect(sl, x, 2.8, 3.5, 3.8, LIGHT_BG)
    tf = txt_box(sl, x + 0.3, 3.0, 3.0, 0.7, title, font_size=22, bold=True, color=PRIMARY)
    add_para(tf, desc, font_size=15, color=SOFT_TEXT, space_before=Pt(14))

txt_box(sl, 1.0, 6.9, 11, 0.5,
        "\U0001f4a1 传统瓶颈：解读高度依赖施测者个人经验，难以规模化，难以让更多普通人受益  →  AI的介入正是为此而来",
        font_size=14, color=ACCENT)

# ===== Slide 3: AI Role =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
title_slide(sl, "AI 在这里扮演什么角色？", "识别 + 整合，而非诊断")

# Left: AI does
add_rect(sl, 1.0, 2.8, 5.5, 0.55, PRIMARY)
txt_box(sl, 1.2, 2.85, 5, 0.5, "✅  AI 做什么", font_size=20, bold=True, color=WHITE)
do_items = [
    "从画面中提取客观特征：大小、位置、线条、细节",
    "基于心理学投射理论，交叉印证多维度信息",
    "形成温和、有依据的自我探索报告",
    "用概率性语言描述可能性，而非下结论",
]
for i, item in enumerate(do_items):
    y = 3.55 + i * 0.55
    add_rect(sl, 1.0, y, 5.5, 0.45, LIGHT_BG)
    txt_box(sl, 1.3, y + 0.05, 5, 0.4, f"•  {item}", font_size=15, color=DARK_TEXT)

# Right: AI doesn't do
add_rect(sl, 6.8, 2.8, 5.5, 0.55, RED_SOFT)
txt_box(sl, 7.0, 2.85, 5, 0.5, "❌  AI 不做什么", font_size=20, bold=True, color=WHITE)
dont_items = [
    "不输出任何临床诊断（如“抑郁症”“焦虑障碇”）",
    "不给用户贴标签或做负面定性",
    "不停止分析、不发出强烈警告（避免压迫感）",
    "不代替专业人士——报告末尾引导寻求专业帮助",
]
for i, item in enumerate(dont_items):
    y = 3.55 + i * 0.55
    add_rect(sl, 6.8, y, 5.5, 0.45, RED_BG)
    txt_box(sl, 7.1, y + 0.05, 5, 0.4, f"•  {item}", font_size=15, color=DARK_TEXT)

# ===== Slide 4: AI-Counselor Synergy =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
title_slide(sl, "AI 与咨询师的协同关系", "不是替代，而是前沿哨兵 + 扩音器")

# Left: Sentinel
add_rect(sl, 1.0, 2.8, 5.3, 4.2, LIGHT_BG)
tf = txt_box(sl, 1.4, 3.0, 4.5, 0.6, "\U0001f9ed 前沿哨兵", font_size=24, bold=True, color=PRIMARY)
add_para(tf, "帮更多人迈出“了解自己”的第一步", font_size=16, color=SOFT_TEXT, space_before=Pt(4))
for item in [
    "画一幅画 → 获得有温度的报告 → “被看见”的体验",
    "用户在最有求助动机的时刻看到咨询入口",
    "当用户带着报告走进咨询室，已经完成初步自我觉察",
    "你们的对话可以从更具体、更有方向的地方开始",
]:
    add_para(tf, f"▸ {item}", font_size=15, color=DARK_TEXT, space_before=Pt(14))

# Right: Amplifier
add_rect(sl, 7.0, 2.8, 5.3, 4.2, LIGHT_BG)
tf = txt_box(sl, 7.4, 3.0, 4.5, 0.6, "\U0001f4e3 扩音器", font_size=24, bold=True, color=PRIMARY)
add_para(tf, "让专业价值触及更多人", font_size=16, color=SOFT_TEXT, space_before=Pt(4))
for item in [
    "中国持证咨询师远不足以覆盖需要心理支持的人群",
    "AI报告承载心理学投射测验的专业框架",
    "用去病理化的人文态度帮助普通人理解自己",
    "让更多人对心理咨询产生信任和兴趣",
]:
    add_para(tf, f"▸ {item}", font_size=15, color=DARK_TEXT, space_before=Pt(14))

# ===== Slide 5: Report Structure =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
title_slide(sl, "报告长什么样？", "三段式结构  ·  450-550字  ·  温暖但有分量")

struct_data = [
    ("一", "你的内在气质画像",
     ["2个正向关键词",
      "结合画面的整体描述",
      "让用户先感到“被看见”"],
     ACCENT),
    ("二", "深入探索",
     ["家庭与安全感（房子）",
      "生命力与情绪能量（树）",
      "自我认知与人际模式（人）"],
     PRIMARY),
    ("三", "继续生长",
     ["小而具体的行动建议",
      "温暖的指引方向收尾",
      "自然嵌入心理咨询入口"],
     GREEN),
]
for i, (num, s_title, items, color) in enumerate(struct_data):
    x = 1.0 + i * 3.9
    circ = add_circle(sl, x + 1.1, 2.6, 0.7, color)
    tf = circ.text_frame; tf.word_wrap = False
    p = tf.paragraphs[0]; p.text = num; p.font.size = Pt(26); p.font.bold = True
    p.font.color.rgb = WHITE; p.alignment = PP_ALIGN.CENTER; p.font.name = "Microsoft YaHei"

    add_rect(sl, x, 3.5, 3.5, 3.2, LIGHT_BG)
    txt_box(sl, x + 0.3, 3.65, 3.0, 0.5, s_title, font_size=20, bold=True, color=color)
    for j, item in enumerate(items):
        txt_box(sl, x + 0.5, 4.3 + j * 0.65, 2.8, 0.5,
                f"•  {item}", font_size=14, color=DARK_TEXT)

txt_box(sl, 1.0, 6.95, 11, 0.4,
        "\U0001f5e3️  语言风格：概率性表达（“或许”“倾向于”） ·  成长导向（“向内积蓄能量”） ·  去病理化（不贴标签）",
        font_size=14, color=SOFT_TEXT)

# ===== Slide 6: Safety & Ethics =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
title_slide(sl, "安全与伦理：我们和你们站在同一阵线", "产品层面和AI层面的双重约束")

commitments = [
    ("\U0001f6e1️ 零诊断承诺",
     "AI在提示词层面和输出过滤层面双重确保——不出现疾病名称、不出现临床诊断色彩表述。报告固定前置声明：“不构成任何临床诊断”。"),
    ("\U0001f331 去病理化语言",
     "所有诊断意味词汇替换为状态描述。“抑郁状态”→“低情感能量状态”，将行为解读为“心理策略/倾向”而非定性结论，使用动态发展式语言。"),
    ("\U0001f507 禁止危险推断",
     "即使画面出现强烈意象，报告也不做直接行为推断。高风险画面不区分处理，统一在页面底部自然嵌入咨询入口和援助资源。"),
    ("\U0001f6e7 永不越界",
     "报告不会说“你需要治疗”或“你应该去看医生”。核心定位是“自我探索工具”而非“心理测评工具”，专业判断是咨询师的领域。"),
]
for i, (title, desc) in enumerate(commitments):
    x = 1.0 + (i % 2) * 6.0
    y = 2.7 + (i // 2) * 2.25
    add_rect(sl, x, y, 5.6, 1.95, LIGHT_BG)
    txt_box(sl, x + 0.3, y + 0.15, 5.0, 0.5, title, font_size=20, bold=True, color=PRIMARY)
    txt_box(sl, x + 0.3, y + 0.7, 5.1, 1.1, desc, font_size=14, color=DARK_TEXT)

# ===== Slide 7: Use Cases =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
title_slide(sl, "典型场景：AI 报告如何为咨询赋能", "")

scenarios = [
    ("青少年咨询",
     "孩子不愿说、不会说\n初次访谈难打开局面",
     "一幅画 + 一份报告 →\n咨询师和孩子之间的“第三方话题”\n降低防御，自然展开对话"),
    ("家长咨询",
     "家长焦虑\n不确定孩子“有没有问题”",
     "报告以稳定、专业的语气\n确认正常发展差异\n缓解焦虑，为咨询师工作铺垫"),
    ("自我探索型来访者",
     "目标模糊\n不知道想探索什么",
     "报告的洞察点 →\n首次访谈的议题清单\n帮助双方共同聚焦"),
]
for i, (scene, pain, value) in enumerate(scenarios):
    x = 1.0 + i * 4.0
    add_rect(sl, x, 2.7, 3.6, 0.55, PRIMARY)
    txt_box(sl, x, 2.72, 3.6, 0.5, f"  {scene}", font_size=20, bold=True, color=WHITE)
    add_rect(sl, x, 3.35, 3.6, 1.5, LIGHT_BG)
    txt_box(sl, x + 0.3, 3.45, 3.0, 1.3, f"\U0001f623 传统困境\n{pain}", font_size=14, color=SOFT_TEXT)
    txt_box(sl, x + 0.3, 4.8, 3.0, 0.4, "⬇", font_size=22, color=ACCENT, alignment=PP_ALIGN.CENTER)
    add_rect(sl, x, 5.15, 3.6, 2.0, GREEN_BG)
    txt_box(sl, x + 0.3, 5.25, 3.0, 1.8, f"\U0001f31f AI报告的协同价值\n{value}", font_size=14, color=DARK_TEXT)

# ===== Slide 8: Product Positioning =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
title_slide(sl, "产品定位与核心理念", "")

four = [
    ("专业", "基于心理学投射测验理论\n非娱乐化解读", PRIMARY),
    ("真诚", "不夸大、不贴标签\n不制造焦虑", ACCENT),
    ("帮助", "以帮助用户理解自我为目标\n提供可落地的自我觉察入口", GREEN),
    ("安全", "隐私保护、高危兜底\n不提供诊断内容", SLATE),
]
for i, (word, desc, color) in enumerate(four):
    x = 1.0 + i * 3.0
    circ = add_circle(sl, x + 0.25, 2.8, 2.0, color)
    tf = circ.text_frame; tf.word_wrap = False
    p = tf.paragraphs[0]; p.text = word; p.font.size = Pt(32); p.font.bold = True
    p.font.color.rgb = WHITE; p.alignment = PP_ALIGN.CENTER; p.font.name = "Microsoft YaHei"
    txt_box(sl, x, 5.1, 2.5, 1.5, desc, font_size=15, color=DARK_TEXT, alignment=PP_ALIGN.CENTER)

txt_box(sl, 1.0, 6.6, 11, 0.6,
        "为用户提供：温和真诚的自我探索路径  ·  对心理状态的解释与共鸣  ·  一种“被理解”的体验",
        font_size=18, color=PRIMARY, bold=True, alignment=PP_ALIGN.CENTER)

# ===== Slide 9: Closing =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, PRIMARY)

txt_box(sl, 1.5, 1.5, 10, 1.0, "我们想邀请你们一起", font_size=42, bold=True, color=WHITE)
add_rect(sl, 1.5, 2.7, 2.5, 0.05, ACCENT)

closing = (
    "房树人AI仍在持续迭代中。\n\n"
    "我们深知，AI永远无法替代一位训练有素的咨询师在咨询室里的\n"
    "临在、直觉和专业判断。\n\n"
    "但我们相信，AI可以成为那个在咨询室之外、在更多人需要的时刻，\n"
    "先说出“我理解你”的声音。\n\n"
    "如果你有兴趣了解更多，或者愿意在临床视角上给我们反馈——\n"
    "我们非常期待与你交流。"
)
txt_box(sl, 1.5, 3.1, 10, 3.2, closing, font_size=20, color=WARM_CREAM)

add_rect(sl, 0, 6.3, 13.333, 1.2, DARK_TEAL)
txt_box(sl, 1.5, 6.45, 10, 0.8,
        "房树人AI · 用一幅画开启理解之旅 · 心理咨询师的数字化协同伙伴",
        font_size=22, color=ACCENT, bold=True, alignment=PP_ALIGN.CENTER)

# Save
out_dir = r"D:\产品\HTP 2.0"
out_name = "房树人AI产品介绍-心理咨询师版.pptx"
output_path = out_dir + "\\" + out_name
prs.save(output_path)
print(f"Done! {len(prs.slides)} slides saved.")
print(output_path)
