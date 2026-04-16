import argparse
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


ROOT = Path(__file__).resolve().parent
DEFAULT_OUTFILE = ROOT / "内部人才市场的完善与发展.pptx"

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

NAVY = RGBColor(10, 47, 104)
BLUE = RGBColor(27, 86, 187)
BRIGHT = RGBColor(55, 132, 255)
SKY = RGBColor(118, 179, 255)
LIGHT = RGBColor(233, 242, 255)
PALE = RGBColor(245, 249, 255)
TEXT = RGBColor(29, 44, 71)
MUTED = RGBColor(96, 116, 148)
WHITE = RGBColor(255, 255, 255)
ACCENT = RGBColor(34, 197, 94)
AMBER = RGBColor(251, 191, 36)


def set_bg(slide, dark=False):
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = NAVY if dark else PALE
    if dark:
        for x, y, w, h, color in [
            (0, 0, 13.333, 1.1, BLUE),
            (9.8, 0.5, 3.2, 6.3, BRIGHT),
            (10.9, 1.0, 1.7, 5.4, SKY),
        ]:
            shape = slide.shapes.add_shape(
                MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h)
            )
            shape.fill.solid()
            shape.fill.fore_color.rgb = color
            shape.fill.transparency = 0.12 if color != BLUE else 0.25
            shape.line.fill.background()
    else:
        band = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.55)
        )
        band.fill.solid()
        band.fill.fore_color.rgb = NAVY
        band.line.fill.background()
        footer = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0.35), Inches(7.0), Inches(12.63), Inches(0.18)
        )
        footer.fill.solid()
        footer.fill.fore_color.rgb = SKY
        footer.fill.transparency = 0.45
        footer.line.fill.background()


def add_box(slide, x, y, w, h, fill, line=None, radius=True, transparency=0):
    shape_type = MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE if radius else MSO_AUTO_SHAPE_TYPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.fill.transparency = transparency
    if line:
        shape.line.color.rgb = line
        shape.line.width = Pt(1.2)
    else:
        shape.line.fill.background()
    return shape


def add_text(slide, x, y, w, h, text, size=18, color=TEXT, bold=False, align=PP_ALIGN.LEFT, font="Microsoft YaHei", margin=0.08):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(margin)
    tf.margin_right = Inches(margin)
    tf.margin_top = Inches(margin / 1.5)
    tf.margin_bottom = Inches(margin / 1.5)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    font_obj = run.font
    font_obj.name = font
    font_obj.size = Pt(size)
    font_obj.bold = bold
    font_obj.color.rgb = color
    return box


def add_bullets(slide, x, y, w, h, items, size=15, color=TEXT):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.1)
    tf.margin_right = Inches(0.05)
    for idx, item in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.text = item
        p.level = 0
        p.bullet = True
        p.space_after = Pt(8)
        p.font.name = "Microsoft YaHei"
        p.font.size = Pt(size)
        p.font.color.rgb = color
    return box


def add_title(slide, idx, title, subtitle):
    add_text(slide, 0.55, 0.1, 0.75, 0.28, f"{idx:02d}", 13, WHITE, True, PP_ALIGN.CENTER)
    add_text(slide, 0.55, 0.62, 6.3, 0.45, title, 26, NAVY, True)
    add_text(slide, 0.58, 1.02, 6.5, 0.35, subtitle, 11.5, MUTED)


def add_label(slide, x, y, w, text, fill=LIGHT, color=BLUE):
    add_box(slide, x, y, w, 0.34, fill, None)
    add_text(slide, x, y + 0.01, w, 0.28, text, 10.5, color, True, PP_ALIGN.CENTER)


def slide_cover(prs, report_date, company_name):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, dark=True)
    add_text(slide, 0.7, 0.75, 6.6, 1.05, "内部人才市场的完善与发展", 27, WHITE, True)
    add_text(slide, 0.72, 1.75, 5.9, 0.48, "集团化人才发展工作计划", 16, RGBColor(217, 233, 255), False)
    add_text(slide, 0.72, 2.35, 4.9, 1.2, "让人才在集团内流动起来，\n让岗位与能力真正匹配", 20, WHITE, True)
    for x, txt in [(0.75, "统一标准"), (2.2, "顺畅流动"), (3.65, "真实机会")]:
        add_box(slide, x, 3.95, 1.2, 0.42, RGBColor(255, 255, 255), None, transparency=0.15)
        add_text(slide, x, 3.99, 1.2, 0.28, txt, 11, NAVY, True, PP_ALIGN.CENTER)
    add_text(slide, 0.72, 5.95, 2.8, 0.28, f"日期：{report_date}", 10.5, RGBColor(217, 233, 255))
    add_text(slide, 0.72, 6.22, 3.2, 0.28, f"公司名称：{company_name}", 10.5, RGBColor(217, 233, 255))

    add_box(slide, 7.35, 1.0, 4.9, 5.2, RGBColor(255, 255, 255), None, transparency=0.08)
    add_text(slide, 7.65, 1.2, 4.25, 0.35, "底层逻辑：组织活力来自“可见、可比、可流动”", 15, WHITE, True)
    stages = [
        ("标准", "岗位标准化"),
        ("盘点", "人才市场化"),
        ("流动", "发展任务化"),
        ("增值", "考核闭环化"),
    ]
    y = 1.8
    for idx, (title, desc) in enumerate(stages):
        fill = [SKY, BRIGHT, WHITE, RGBColor(173, 216, 255)][idx]
        text_color = NAVY if fill == WHITE else WHITE
        add_box(slide, 7.75, y, 3.9, 0.72, fill, None)
        add_text(slide, 7.95, y + 0.08, 0.7, 0.25, title, 13, text_color, True, PP_ALIGN.CENTER)
        add_text(slide, 8.75, y + 0.08, 2.55, 0.25, desc, 13, text_color, True)
        if idx < len(stages) - 1:
            add_text(slide, 9.58, y + 0.59, 0.5, 0.22, "↓", 18, WHITE, True, PP_ALIGN.CENTER)
        y += 0.95
    add_text(slide, 7.85, 5.55, 3.7, 0.35, "以统一标准搭建内部“人才集市”，形成岗位与人才的双向选择。", 12.5, WHITE)


def slide_why_now(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    add_title(slide, 1, "为什么现在必须做内部人才市场", "Why now | 先解决增长中的组织配置效率")
    summary = add_box(slide, 0.62, 1.45, 12.05, 0.72, WHITE, SKY)
    summary.fill.transparency = 0.03
    add_text(slide, 0.9, 1.62, 11.45, 0.32, "一个关键词：让人才供给不再依赖“碰运气”，而是依赖一套可经营的内部市场机制。", 15.5, NAVY, True)
    cards = [
        ("岗位补位更快", "关键岗位先内部找人，再外部补充，缩短招聘周期。", ACCENT),
        ("关键人才更稳", "员工看见路径和机会，降低高潜人才因看不到未来而流失。", BRIGHT),
        ("组织协同更强", "跨子公司共享人才池，避免“局部最优、集团失配”。", AMBER),
    ]
    x_positions = [0.72, 4.35, 7.98]
    for (title, body, accent), x in zip(cards, x_positions):
        add_box(slide, x, 2.45, 3.08, 2.15, WHITE, SKY)
        add_box(slide, x + 0.18, 2.66, 0.42, 0.42, accent, None)
        add_text(slide, x + 0.7, 2.59, 2.0, 0.35, title, 17, NAVY, True)
        add_text(slide, x + 0.18, 3.17, 2.7, 1.02, body, 13.5, TEXT)
    add_box(slide, 1.2, 5.18, 10.85, 1.05, LIGHT, None)
    add_text(slide, 1.42, 5.34, 2.0, 0.32, "组织收益公式", 13.5, BLUE, True)
    add_text(slide, 3.1, 5.28, 7.95, 0.38, "统一标准  ×  透明机会  ×  真实任务  =  更快补位 + 更强活力 + 更低错配成本", 18, NAVY, True, PP_ALIGN.CENTER)
    add_text(slide, 3.18, 5.76, 7.8, 0.22, "本质不是多做一套培训，而是把“人岗匹配”变成组织经营动作。", 11.5, MUTED, False, PP_ALIGN.CENTER)


def slide_positioning(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    add_title(slide, 2, "部门定位：从培训支持走向人才做市", "Positioning | 从职能支持升级为组织配置引擎")
    add_box(slide, 0.7, 1.55, 3.0, 2.15, WHITE, SKY)
    add_label(slide, 0.95, 1.78, 1.2, "过去")
    add_text(slide, 0.95, 2.18, 2.25, 0.38, "培训支持中心", 22, NAVY, True)
    add_text(slide, 0.95, 2.72, 2.45, 0.7, "关注课程、项目和执行质量，更多承担保障与运营职责。", 13.5, TEXT)
    add_text(slide, 3.92, 2.33, 1.0, 0.6, "→", 28, BRIGHT, True, PP_ALIGN.CENTER)
    add_box(slide, 5.0, 1.42, 3.45, 2.42, BLUE, None)
    add_label(slide, 5.24, 1.67, 1.1, "未来", RGBColor(255, 255, 255), BLUE)
    add_text(slide, 5.25, 2.08, 2.55, 0.4, "人才做市商 / 内部猎头", 21, WHITE, True)
    add_text(slide, 5.25, 2.65, 2.75, 0.82, "对人才供给、岗位机会、组织流动节奏进行统一经营和撮合。", 13.5, WHITE)
    add_box(slide, 8.82, 1.45, 3.75, 2.4, WHITE, SKY)
    add_text(slide, 9.06, 1.74, 2.8, 0.32, "四项关键价值", 15, NAVY, True)
    values = ["降低外部猎头依赖", "加快关键岗位填补", "统一人才评价标准", "串起选育用留闭环"]
    add_bullets(slide, 9.0, 2.08, 3.2, 1.45, values, 13.3)

    loop_x = [0.92, 3.15, 5.38, 7.61]
    loop_titles = [("选", "定义高潜"), ("育", "围绕缺口"), ("用", "用任务验证"), ("留", "给发展路径")]
    for x, (a, b) in zip(loop_x, loop_titles):
        add_box(slide, x, 4.65, 2.02, 1.28, WHITE, SKY)
        add_text(slide, x + 0.1, 4.84, 0.52, 0.34, a, 20, BRIGHT, True, PP_ALIGN.CENTER)
        add_text(slide, x + 0.62, 4.76, 1.15, 0.46, b, 14.5, NAVY, True)
    for x in [2.72, 4.95, 7.18]:
        add_text(slide, x, 5.07, 0.35, 0.28, "→", 18, SKY, True, PP_ALIGN.CENTER)
    add_box(slide, 9.82, 4.62, 2.3, 1.36, LIGHT, None)
    add_text(slide, 10.08, 4.84, 1.8, 0.32, "TD的角色定义", 13.5, BLUE, True, PP_ALIGN.CENTER)
    add_text(slide, 10.04, 5.18, 1.9, 0.45, "资源配置中心\n流动效率中枢", 15.5, NAVY, True, PP_ALIGN.CENTER)


def slide_challenges(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    add_title(slide, 3, "核心要解决的三大问题", "3 Key Challenges | 表象问题背后是同一套底层断裂")
    challenges = [
        ("01", "流动性枯竭", "老员工占岗不动、年轻人难以上升，岗位和人才都在“局部沉淀”。"),
        ("02", "人才错配", "子公司之间信息不对称，适合的人看不见岗位，岗位也找不到人。"),
        ("03", "培养脱节", "培训动作多，但无法进入真实任务和关键岗位，投入难以兑现。"),
    ]
    y = 1.55
    for idx, title, body in challenges:
        add_box(slide, 0.8, y, 11.7, 1.2, WHITE, SKY)
        add_box(slide, 1.02, y + 0.16, 0.95, 0.84, NAVY, None)
        add_text(slide, 1.04, y + 0.35, 0.86, 0.28, idx, 18, WHITE, True, PP_ALIGN.CENTER)
        add_text(slide, 2.2, y + 0.16, 2.2, 0.32, title, 18, NAVY, True)
        add_text(slide, 4.18, y + 0.17, 7.7, 0.55, body, 14.5, TEXT)
        add_label(slide, 10.6, y + 0.18, 1.2, "表象问题", LIGHT, BLUE)
        y += 1.38
    add_box(slide, 1.1, 5.96, 11.15, 0.72, BLUE, None)
    add_text(slide, 1.42, 6.16, 10.5, 0.28, "底层问题本质：组织缺少统一标准、透明信息和真实机会，导致人才无法高效配置。", 15, WHITE, True, PP_ALIGN.CENTER)
    for x, title in [(2.15, "标准断裂"), (5.57, "信息断裂"), (8.99, "机会断裂")]:
        add_box(slide, x, 5.18, 2.45, 0.46, LIGHT, None)
        add_text(slide, x, 5.23, 2.45, 0.2, title, 11.5, BLUE, True, PP_ALIGN.CENTER)


def slide_market_model(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    add_title(slide, 4, "二级模块与底层逻辑：做市商机制", "Modules I & II | 先统一“定价标准”，再搭建“交易平台”")
    steps = [
        ("岗位标准", "统一职级与胜任力"),
        ("人才盘点", "九宫格识别高潜/冗余"),
        ("机会发布", "内部招聘统一上架"),
        ("内部竞聘", "人才择岗、岗位择人"),
        ("组织调配", "轮岗 / 继任 / 战训项目"),
    ]
    x = 0.62
    widths = [2.2, 2.2, 2.2, 2.2, 2.45]
    for i, ((title, body), w) in enumerate(zip(steps, widths)):
        shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.CHEVRON, Inches(x), Inches(1.85), Inches(w), Inches(1.1))
        shape.fill.solid()
        shape.fill.fore_color.rgb = [NAVY, BLUE, BRIGHT, SKY, ACCENT][i]
        shape.line.fill.background()
        add_text(slide, x + 0.12, 2.0, w - 0.25, 0.28, title, 16, WHITE, True, PP_ALIGN.CENTER)
        add_text(slide, x + 0.12, 2.36, w - 0.3, 0.32, body, 10.8, WHITE, False, PP_ALIGN.CENTER)
        x += w - 0.08
    add_text(slide, 2.8, 3.14, 7.5, 0.28, "标准化盘点让人才“可比”，平台化流动让机会“可见”，任务化调配让成长“可证”。", 12.5, MUTED, False, PP_ALIGN.CENTER)

    modules = [
        ("模块一：人才标准与盘点", ["统一职级/胜任力模型", "定期九宫格盘点", "识别关键岗位与冗余岗位"]),
        ("模块二：内部人才市场平台", ["内部招聘统一发布", "转会规则与节奏管理", "定向轮岗与重点调配"]),
        ("模块三：发展任务化", ["项目制培养绑定真实业务", "关键任务驱动轮岗历练", "培养结果进入继任池"]),
    ]
    x_positions = [0.78, 4.38, 7.98]
    for (title, bullets), x in zip(modules, x_positions):
        add_box(slide, x, 3.78, 3.02, 2.1, WHITE, SKY)
        add_text(slide, x + 0.18, 4.0, 2.58, 0.38, title, 15.5, NAVY, True)
        add_bullets(slide, x + 0.12, 4.42, 2.6, 1.1, bullets, 12.5)
    add_box(slide, 10.9, 3.78, 1.55, 2.1, LIGHT, None)
    add_text(slide, 11.05, 4.02, 1.25, 0.38, "关键结果", 13.5, BLUE, True, PP_ALIGN.CENTER)
    add_text(slide, 11.03, 4.58, 1.3, 0.86, "机会可见\n人才可比\n流动可追踪", 15.5, NAVY, True, PP_ALIGN.CENTER)


def slide_development(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    add_title(slide, 5, "模块三 & 四：发展干预与文化闭环", "Modules III & IV | 让培养与流动真正形成飞轮")
    add_box(slide, 0.72, 1.55, 5.3, 4.75, WHITE, SKY)
    add_text(slide, 0.95, 1.8, 2.4, 0.35, "发展干预：任务化培养引擎", 17, NAVY, True)
    pyramid = [
        (1.2, 5.15, 3.75, 0.95, BRIGHT, "70% 在岗任务 / 战训项目"),
        (1.65, 4.1, 2.85, 0.82, SKY, "20% 跨部门辅导 / 轮岗带教"),
        (2.15, 3.2, 1.85, 0.7, LIGHT, "10% 课程与方法输入"),
    ]
    for x, y, w, h, fill, text in pyramid:
        shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ISOSCELES_TRIANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        shape.rotation = 180
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill
        shape.line.fill.background()
        add_text(slide, x + 0.1, y + h / 2 - 0.13, w - 0.2, 0.26, text, 12.5, NAVY if fill == LIGHT else WHITE, True, PP_ALIGN.CENTER)
    add_text(slide, 0.98, 5.82, 4.7, 0.34, "培养不再停留在课堂，而是直接绑定业务任务和继任场景。", 12.5, TEXT)

    add_box(slide, 6.28, 1.55, 6.25, 4.75, WHITE, SKY)
    add_text(slide, 6.55, 1.8, 2.95, 0.35, "机制与文化：从“守人”到“成就人才”", 17, NAVY, True)
    wheel_nodes = [
        (7.0, 3.1, "KPI", "人才贡献度"),
        (9.25, 2.25, "激励", "奖励输出人才"),
        (9.6, 4.3, "案例", "宣传成功流动"),
        (7.15, 4.55, "反馈", "纳入管理考核"),
    ]
    center = add_box(slide, 8.1, 3.2, 2.15, 1.0, BLUE, None)
    add_text(slide, 8.22, 3.45, 1.9, 0.4, "管理者\n行为重塑", 18, WHITE, True, PP_ALIGN.CENTER)
    for x, y, title, body in wheel_nodes:
        add_box(slide, x, y, 1.9, 0.95, LIGHT, None)
        add_text(slide, x, y + 0.12, 1.9, 0.2, title, 12, BLUE, True, PP_ALIGN.CENTER)
        add_text(slide, x + 0.08, y + 0.38, 1.74, 0.26, body, 11, NAVY, True, PP_ALIGN.CENTER)
    add_text(slide, 7.75, 5.82, 3.18, 0.28, "把输出人才从“损失”改写为“组织贡献”。", 12.5, TEXT, False, PP_ALIGN.CENTER)


def slide_formula(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    add_title(slide, 6, "内部人才市场公式", "Formula | 三个支点缺一不可")
    add_box(slide, 0.8, 1.55, 11.75, 0.85, BLUE, None)
    add_text(slide, 1.2, 1.78, 11.0, 0.32, "有效的人才发展 = 清晰的标准 × 顺畅的流动 × 真实的岗位", 21, WHITE, True, PP_ALIGN.CENTER)
    pillars = [
        ("标准", "没有盘点，市场无法定价", ["职级模型", "胜任力标准", "关键岗位地图"]),
        ("流动", "没有流动，培养难以生效", ["内部竞聘", "轮岗规则", "节奏管理"]),
        ("岗位", "没有任务，价值无法兑现", ["战训项目", "关键任务", "继任场景"]),
    ]
    x_positions = [1.05, 4.52, 8.0]
    colors = [NAVY, BRIGHT, ACCENT]
    for (title, desc, items), x, color in zip(pillars, x_positions, colors):
        add_box(slide, x, 2.8, 2.85, 2.85, WHITE, SKY)
        add_box(slide, x + 0.18, 3.0, 0.48, 0.48, color, None)
        add_text(slide, x + 0.78, 2.96, 1.7, 0.28, title, 19, NAVY, True)
        add_text(slide, x + 0.18, 3.58, 2.45, 0.42, desc, 13.5, TEXT)
        add_bullets(slide, x + 0.12, 4.1, 2.35, 1.15, items, 12.5)
    add_text(slide, 3.75, 3.92, 0.6, 0.35, "×", 24, SKY, True, PP_ALIGN.CENTER)
    add_text(slide, 7.2, 3.92, 0.6, 0.35, "×", 24, SKY, True, PP_ALIGN.CENTER)
    add_box(slide, 1.4, 6.0, 10.55, 0.52, LIGHT, None)
    add_text(slide, 1.6, 6.12, 10.15, 0.22, "逻辑链条：标准建立信任，流动产生匹配，岗位完成价值兑现。", 12.5, NAVY, True, PP_ALIGN.CENTER)


def slide_role_shift(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    add_title(slide, 7, "集团TD角色变化", "Role Shift | 从培训执行者转向组织人才配置者")
    add_box(slide, 1.0, 1.7, 4.35, 3.9, WHITE, SKY)
    add_label(slide, 1.22, 1.98, 1.0, "过去")
    add_text(slide, 1.28, 2.38, 2.6, 0.35, "培训班主任", 24, NAVY, True)
    add_text(slide, 1.3, 2.95, 3.4, 0.8, "负责日常培训管理，更强调执行、运营和项目落地。", 14.5, TEXT)
    add_bullets(slide, 1.28, 4.02, 3.45, 1.2, ["课程管理", "项目执行", "培训运营"], 13.5)

    add_text(slide, 5.55, 3.05, 1.0, 0.58, "升级", 18, BRIGHT, True, PP_ALIGN.CENTER)
    add_text(slide, 5.48, 3.55, 1.15, 0.38, "→", 28, BRIGHT, True, PP_ALIGN.CENTER)

    add_box(slide, 6.7, 1.55, 5.0, 4.2, BLUE, None)
    add_label(slide, 6.95, 1.82, 1.0, "未来", RGBColor(255, 255, 255), BLUE)
    add_text(slide, 7.0, 2.22, 3.4, 0.35, "内部猎头顾问 / 人才流动做市商", 22, WHITE, True)
    add_text(slide, 7.0, 2.78, 4.1, 0.7, "在岗位、人才和组织节奏之间做撮合、校准和经营。", 14.5, WHITE)
    capability_cards = [
        ("看见全局", "掌握集团人才池与岗位池"),
        ("懂得定价", "统一标准和价值判断"),
        ("推动流动", "协调竞聘、轮岗与继任"),
        ("经营结果", "用数据证明配置价值"),
    ]
    positions = [(7.0, 3.65), (9.35, 3.65), (7.0, 4.73), (9.35, 4.73)]
    for (title, body), (x, y) in zip(capability_cards, positions):
        add_box(slide, x, y, 1.95, 0.82, RGBColor(255, 255, 255), None, transparency=0.18)
        add_text(slide, x + 0.06, y + 0.08, 1.83, 0.2, title, 11.5, NAVY, True, PP_ALIGN.CENTER)
        add_text(slide, x + 0.08, y + 0.36, 1.78, 0.24, body, 10.3, NAVY, False, PP_ALIGN.CENTER)


def slide_roadmap(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    add_title(slide, 8, "年度一句话行动计划", "2026 Action | 盘点 → 流动 → 增值 → 考核")
    add_box(slide, 0.78, 1.5, 11.8, 0.88, WHITE, SKY)
    add_text(slide, 1.03, 1.73, 11.25, 0.34, "依托年度盘点，建立集团内部人才集市，推动10%的关键岗位实施内部竞聘，并用跨部门战训项目倒逼人才流动。", 15, NAVY, True, PP_ALIGN.CENTER)
    quarters = [
        ("Q1", "年度盘点", "统一标准与关键岗位地图"),
        ("Q2", "内部竞聘", "10%关键岗位开放竞聘"),
        ("Q3", "跨部门战训", "以真实项目驱动轮岗与培养"),
        ("Q4", "人才贡献率", "将输出人才纳入经营考核"),
    ]
    x_positions = [0.95, 3.95, 6.95, 9.95]
    fills = [NAVY, BLUE, BRIGHT, ACCENT]
    for (q, title, body), x, fill in zip(quarters, x_positions, fills):
        add_box(slide, x, 2.85, 2.35, 2.55, WHITE, SKY)
        add_box(slide, x + 0.2, 3.06, 0.65, 0.5, fill, None)
        add_text(slide, x + 0.2, 3.16, 0.65, 0.2, q, 13, WHITE, True, PP_ALIGN.CENTER)
        add_text(slide, x + 0.95, 3.1, 1.1, 0.25, title, 15.5, NAVY, True)
        add_text(slide, x + 0.22, 3.8, 1.88, 0.72, body, 13.2, TEXT, False, PP_ALIGN.CENTER)
    for x in [3.28, 6.28, 9.28]:
        add_text(slide, x, 4.0, 0.4, 0.25, "→", 18, SKY, True, PP_ALIGN.CENTER)
    metrics = [
        ("关键岗位内部填补率", "≥ 10%"),
        ("高潜人才跨组织流动率", "持续提升"),
        ("人才贡献率纳入经营考核", "100%覆盖核心业务"),
    ]
    y = 5.82
    for idx, (title, value) in enumerate(metrics):
        add_box(slide, 1.1 + idx * 3.85, y, 3.25, 0.78, LIGHT, None)
        add_text(slide, 1.22 + idx * 3.85, y + 0.12, 1.95, 0.18, title, 11.5, BLUE, True)
        add_text(slide, 2.8 + idx * 3.85, y + 0.08, 1.2, 0.28, value, 16, NAVY, True, PP_ALIGN.RIGHT)


def slide_close(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, dark=True)
    add_text(slide, 0.8, 1.05, 5.8, 0.5, "结论：把人才发展从“培训动作”升级为“组织配置能力”", 24, WHITE, True)
    add_text(slide, 0.82, 1.75, 5.6, 0.72, "当岗位标准统一、机会持续发布、任务真实存在时，\n内部人才市场就会成为集团组织活力的发动机。", 17, RGBColor(220, 235, 255))
    add_box(slide, 0.88, 3.1, 5.3, 2.25, RGBColor(255, 255, 255), None, transparency=0.1)
    add_text(slide, 1.18, 3.35, 2.2, 0.28, "建议立刻启动的三件事", 15.5, WHITE, True)
    add_bullets(
        slide,
        1.08,
        3.75,
        4.65,
        1.25,
        ["建立统一关键岗位地图", "发布内部竞聘节奏表", "把战训项目纳入继任与轮岗机制"],
        14,
        WHITE,
    )
    add_box(slide, 7.15, 1.55, 4.65, 4.25, RGBColor(255, 255, 255), None, transparency=0.08)
    add_text(slide, 7.45, 1.95, 3.95, 0.3, "一句话总结", 14, WHITE, True, PP_ALIGN.CENTER)
    add_text(slide, 7.5, 2.55, 3.8, 1.15, "盘点先行，\n让标准可见；\n流动跟进，\n让人才增值。", 25, WHITE, True, PP_ALIGN.CENTER)
    add_text(slide, 7.55, 4.65, 3.7, 0.42, "内部人才市场不是“多一个项目”，而是“多一套配置引擎”。", 13.5, RGBColor(220, 235, 255), False, PP_ALIGN.CENTER)


def build(output_path: Path, report_date: str, company_name: str):
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    slide_cover(prs, report_date, company_name)
    slide_why_now(prs)
    slide_positioning(prs)
    slide_challenges(prs)
    slide_market_model(prs)
    slide_development(prs)
    slide_formula(prs)
    slide_role_shift(prs)
    slide_roadmap(prs)
    slide_close(prs)
    prs.save(str(output_path))
    print(f"saved {output_path}")


def parse_args():
    parser = argparse.ArgumentParser(description="Generate the internal talent market PPTX.")
    parser.add_argument(
        "--output",
        type=Path,
        default=DEFAULT_OUTFILE,
        help="Output .pptx path. Defaults to the repository root presentation file.",
    )
    parser.add_argument(
        "--date",
        default="2026年4月16日",
        help="Report date shown on the cover slide.",
    )
    parser.add_argument(
        "--company",
        default="待填写",
        help="Company name shown on the cover slide.",
    )
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    build(args.output, args.date, args.company)
