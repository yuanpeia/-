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


def add_kv_list(slide, x, y, w, rows, row_h=0.42, label_w=0.9, fill=LIGHT, label_fill=BLUE, text_color=TEXT, size=12):
    for idx, (label, value) in enumerate(rows):
        yy = y + idx * (row_h + 0.08)
        add_box(slide, x, yy, w, row_h, fill, None)
        add_box(slide, x + 0.08, yy + 0.05, label_w, row_h - 0.1, label_fill, None)
        add_text(slide, x + 0.1, yy + 0.09, label_w - 0.04, 0.18, label, 10.5, WHITE, True, PP_ALIGN.CENTER)
        add_text(slide, x + label_w + 0.18, yy + 0.07, w - label_w - 0.3, row_h - 0.12, value, size, text_color)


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
    add_text(slide, 0.7, 0.82, 6.5, 0.82, "内部人才市场的完善与发展", 29, WHITE, True)
    add_text(slide, 0.72, 1.6, 6.0, 0.42, "集团化人才发展工作计划", 16.5, RGBColor(217, 233, 255), False)
    add_text(slide, 0.72, 2.18, 5.4, 1.1, "把人才发展从“培训活动”\n升级为“组织配置能力”", 21, WHITE, True)
    add_box(slide, 0.74, 3.55, 5.65, 1.55, RGBColor(255, 255, 255), None, transparency=0.12)
    add_text(slide, 0.98, 3.8, 5.1, 0.28, "核心命题", 13.5, WHITE, True)
    add_text(
        slide,
        0.98,
        4.15,
        5.0,
        0.62,
        "以统一标准做“定价”，以内部竞聘做“撮合”，以战训项目做“增值”，以经营考核做“闭环”。",
        15,
        WHITE,
        True,
    )
    for x, txt in [(0.75, "统一标准"), (2.15, "顺畅流动"), (3.55, "真实岗位"), (4.95, "经营闭环")]:
        add_box(slide, x, 5.38, 1.08, 0.42, RGBColor(255, 255, 255), None, transparency=0.15)
        add_text(slide, x, 5.42, 1.08, 0.24, txt, 10.5, NAVY, True, PP_ALIGN.CENTER)
    add_text(slide, 0.72, 6.02, 2.8, 0.28, f"日期：{report_date}", 10.5, RGBColor(217, 233, 255))
    add_text(slide, 0.72, 6.28, 3.3, 0.28, f"公司名称：{company_name}", 10.5, RGBColor(217, 233, 255))

    add_box(slide, 7.15, 1.02, 5.0, 5.28, RGBColor(255, 255, 255), None, transparency=0.08)
    add_text(slide, 7.45, 1.25, 4.35, 0.3, "管理层可直接关注的四个成果", 15, WHITE, True)
    outcomes = [
        ("补位速度", "关键岗位优先内部供给，缩短外招等待期"),
        ("组织活力", "打破板结岗位，形成动态流动"),
        ("人才保留", "给高潜人才清晰发展路径"),
        ("集团协同", "跨子公司共享人才与项目机会"),
    ]
    y = 1.78
    for idx, (title, desc) in enumerate(outcomes):
        fill = [SKY, BRIGHT, WHITE, RGBColor(173, 216, 255)][idx]
        color = NAVY if fill == WHITE else WHITE
        add_box(slide, 7.48, y, 4.28, 0.78, fill, None)
        add_text(slide, 7.66, y + 0.09, 1.0, 0.24, f"0{idx + 1}", 12.5, color, True, PP_ALIGN.CENTER)
        add_text(slide, 8.55, y + 0.07, 1.05, 0.24, title, 13.5, color, True)
        add_text(slide, 9.55, y + 0.07, 1.95, 0.38, desc, 10.8, color)
        y += 0.93
    add_text(slide, 7.52, 5.68, 4.05, 0.3, "关键词：标准统一、机会透明、流动可追踪、贡献可考核。", 12.5, WHITE)


def slide_positioning(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    add_title(slide, 2, "部门定位：从“成本中心”到“内部猎头与做市商”", "Positioning | 让人才发展部成为集团资源配置中心")
    add_box(slide, 0.72, 1.5, 5.2, 2.55, BLUE, None)
    add_text(slide, 0.98, 1.75, 1.55, 0.28, "集团视角定位", 14, WHITE, True)
    add_text(slide, 0.98, 2.12, 4.4, 0.42, "人才发展部 = 内部猎头 + 人才做市商 + 关键岗位继任调度台", 18, WHITE, True)
    add_kv_list(
        slide,
        0.95,
        2.72,
        4.55,
        [
            ("核心价值", "降低外部猎头依赖，提升关键岗位填补速度与标准一致性"),
            ("关键动作", "制定规则、搭建平台、监控人才饱和度、干预关键岗位继任"),
        ],
        row_h=0.54,
        label_w=0.95,
        fill=RGBColor(255, 255, 255),
        label_fill=NAVY,
        text_color=NAVY,
        size=11.5,
    )

    add_box(slide, 6.1, 1.5, 6.48, 2.55, WHITE, SKY)
    add_text(slide, 6.38, 1.76, 2.2, 0.26, "人力全链路视角", 14, NAVY, True)
    chain = [
        ("选", "定义高潜基因", "明确高潜画像、招聘输入标准"),
        ("育", "精准培养供给", "围绕能力缺口设计战训/轮岗"),
        ("用", "真实岗位验证", "项目历练、轮岗增值、继任补位"),
        ("留", "发展路径可见", "让员工看到上升机会与内部市场规则"),
    ]
    x_positions = [6.35, 7.92, 9.49, 11.06]
    for (title, sub, body), x in zip(chain, x_positions):
        add_box(slide, x, 2.2, 1.32, 1.48, LIGHT, None)
        add_box(slide, x + 0.12, 2.36, 0.42, 0.42, BRIGHT, None)
        add_text(slide, x + 0.14, 2.46, 0.38, 0.18, title, 17, WHITE, True, PP_ALIGN.CENTER)
        add_text(slide, x + 0.58, 2.3, 0.65, 0.28, sub, 11.5, NAVY, True, PP_ALIGN.CENTER)
        add_text(slide, x + 0.12, 2.82, 1.08, 0.55, body, 9.8, TEXT, False, PP_ALIGN.CENTER)

    add_box(slide, 0.9, 4.45, 11.85, 1.65, WHITE, SKY)
    add_text(slide, 1.2, 4.7, 2.0, 0.28, "部门升级后的工作重心", 14.5, NAVY, True)
    add_text(
        slide,
        1.2,
        5.12,
        11.15,
        0.48,
        "不再只管理培训项目，而是经营“岗位池 + 人才池 + 流动规则 + 干预机制”，让选、育、用、留形成真正闭环。",
        17,
        NAVY,
        True,
        PP_ALIGN.CENTER,
    )
    metrics = [("对外猎头替代", "优先内部供给"), ("关键岗补位", "速度更快"), ("人才标准", "口径统一"), ("跨组织流动", "效率提升")]
    for idx, (title, body) in enumerate(metrics):
        x = 1.15 + idx * 2.9
        add_box(slide, x, 5.58, 2.45, 0.38, LIGHT, None)
        add_text(slide, x, 5.61, 2.45, 0.18, f"{title}｜{body}", 10.5, BLUE, True, PP_ALIGN.CENTER)


def slide_challenges(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    add_title(slide, 3, "核心要解决的三大问题", "Three Issues | 组织板结、信息错配、培养失真")
    cards = [
        (
            "01",
            "流动性枯竭（板结问题）",
            [("现象", "老员工占岗不动，年轻人看不到上升通道"), ("风险", "组织活力下降，关键岗位后备不足"), ("破局点", "建立内部竞聘和强制流动场景")],
        ),
        (
            "02",
            "人才错配（信息不对称）",
            [("现象", "子公司之间岗位需求与人才信息不流通"), ("风险", "适合的人看不见机会，岗位长期空转"), ("破局点", "统一岗位发布和集团人才池管理")],
        ),
        (
            "03",
            "培养与任用脱节（虚假繁荣）",
            [("现象", "培训项目很多，但优秀学员未进入关键任务"), ("风险", "培养投入无法转化为业务产出"), ("破局点", "把培养结果直接接入轮岗、项目和继任")],
        ),
    ]
    x_positions = [0.72, 4.25, 7.78]
    for (idx, title, rows), x in zip(cards, x_positions):
        add_box(slide, x, 1.7, 3.05, 3.95, WHITE, SKY)
        add_box(slide, x + 0.18, 1.93, 0.62, 0.46, NAVY, None)
        add_text(slide, x + 0.18, 2.02, 0.62, 0.18, idx, 13.5, WHITE, True, PP_ALIGN.CENTER)
        add_text(slide, x + 0.92, 1.92, 1.85, 0.42, title, 16.2, NAVY, True)
        add_kv_list(slide, x + 0.16, 2.65, 2.72, rows, row_h=0.6, label_w=0.7, size=10.8)
    add_box(slide, 1.0, 5.92, 11.35, 0.64, BLUE, None)
    add_text(slide, 1.28, 6.08, 10.8, 0.24, "三类问题的共同根因：标准不统一、机会不透明、培养不绑定真实岗位，最终导致人才无法被有效配置。", 14, WHITE, True, PP_ALIGN.CENTER)


def slide_market_model(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    add_title(slide, 4, "二级模块与底层逻辑（做市商机制）", "Modules I & II | 先“定价”，再“撮合”，最后“调配”")
    add_box(slide, 0.72, 1.58, 3.85, 4.62, WHITE, SKY)
    add_text(slide, 0.98, 1.82, 2.6, 0.32, "模块一：人才标准与盘点", 17, NAVY, True)
    add_kv_list(
        slide,
        0.95,
        2.32,
        3.18,
        [
            ("目标", "统一标准，识别关键岗位与高潜/冗余人群"),
            ("关键动作", "制定职级体系、胜任力模型、九宫格盘点、岗位饱和度分析"),
            ("输出物", "关键岗位地图、人才池名单、待调整岗位清单"),
            ("底层逻辑", "通过强制排名与组织对标，打破“温床”，制造适度张力"),
        ],
        row_h=0.7,
        label_w=0.82,
        size=10.8,
    )

    add_box(slide, 4.74, 1.58, 3.85, 4.62, WHITE, SKY)
    add_text(slide, 5.0, 1.82, 2.8, 0.32, "模块二：内部人才市场平台", 17, NAVY, True)
    add_kv_list(
        slide,
        4.97,
        2.32,
        3.18,
        [
            ("目标", "建立内部招聘制度，促进岗位与人才双向流动"),
            ("关键动作", "内部招聘发布、转会规则、定向轮岗、重点岗位强制竞聘"),
            ("经营抓手", "集团TD担任中介，平衡业务缺口、人才意愿与组织节奏"),
            ("底层逻辑", "让岗位公开、规则透明，鼓励员工凭能力竞聘新岗位"),
        ],
        row_h=0.7,
        label_w=0.82,
        size=10.8,
    )

    add_box(slide, 8.76, 1.58, 3.82, 4.62, BLUE, None)
    add_text(slide, 9.03, 1.84, 2.6, 0.3, "做市商机制运行路径", 16.5, WHITE, True)
    steps = [
        ("1", "定标准", "统一职级、任职资格、岗位价值"),
        ("2", "做盘点", "识别高潜、冗余、关键岗位风险"),
        ("3", "发机会", "内部招聘统一上架，形成岗位供给"),
        ("4", "促流动", "竞聘、轮岗、继任调配同步推进"),
        ("5", "看结果", "追踪补位速度、流动率与贡献产出"),
    ]
    y = 2.28
    for idx, title, body in steps:
        add_box(slide, 9.0, y, 3.3, 0.56, RGBColor(255, 255, 255), None, transparency=0.12)
        add_box(slide, 9.14, y + 0.08, 0.38, 0.38, WHITE, None)
        add_text(slide, 9.14, y + 0.15, 0.38, 0.15, idx, 11.5, NAVY, True, PP_ALIGN.CENTER)
        add_text(slide, 9.62, y + 0.08, 0.75, 0.16, title, 11.5, WHITE, True)
        add_text(slide, 10.25, y + 0.08, 1.82, 0.24, body, 9.8, WHITE)
        y += 0.72
    add_text(slide, 8.98, 5.92, 3.28, 0.22, "结果导向：机会可见、人才可比、流动可追踪、风险可预警。", 11.5, WHITE, False, PP_ALIGN.CENTER)


def slide_development(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    add_title(slide, 5, "模块三 & 四：发展干预与机制文化", "Modules III & IV | 让培养和任用真正接上业务")
    add_box(slide, 0.72, 1.58, 5.52, 4.62, WHITE, SKY)
    add_text(slide, 0.98, 1.82, 2.55, 0.32, "模块三：发展干预", 17, NAVY, True)
    add_text(slide, 1.0, 2.18, 2.2, 0.22, "目标：通过 70-20-10 法则，提供“任务驱动型培养”。", 12.3, MUTED, False)
    pyramid = [
        (1.18, 4.95, 3.95, 1.02, BRIGHT, "70%｜战训营 / 项目制 / 在岗攻坚"),
        (1.63, 3.9, 3.05, 0.86, SKY, "20%｜跨部门辅导 / 轮岗带教"),
        (2.12, 3.02, 2.08, 0.68, LIGHT, "10%｜课程 / 方法 / 复盘"),
    ]
    for x, y, w, h, fill, text in pyramid:
        shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ISOSCELES_TRIANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        shape.rotation = 180
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill
        shape.line.fill.background()
        add_text(slide, x + 0.1, y + h / 2 - 0.13, w - 0.2, 0.26, text, 12.5, NAVY if fill == LIGHT else WHITE, True, PP_ALIGN.CENTER)
    add_kv_list(
        slide,
        3.65,
        2.62,
        2.15,
        [
            ("关键动作", "战训营、继任者计划、关键岗位影子项目"),
            ("底层逻辑", "人才在任务中增长，通过项目制筛选将才"),
        ],
        row_h=0.82,
        label_w=0.72,
        size=10.5,
    )

    add_box(slide, 6.4, 1.58, 6.12, 4.62, WHITE, SKY)
    add_text(slide, 6.66, 1.82, 2.95, 0.32, "模块四：机制与文化", 17, NAVY, True)
    add_text(slide, 6.68, 2.18, 3.3, 0.22, "目标：用激励与文化驱动管理者从“占山为王”转向“为我所用”。", 12.3, MUTED, False)
    items = [
        ("考核", "将“人才贡献度”纳入业务一把手 KPI"),
        ("激励", "奖励输出人才、培养继任者的部门负责人"),
        ("文化", "宣传标杆案例，公开成功流动故事"),
        ("治理", "建立争议岗位协调机制，避免部门截留人才"),
    ]
    y = 2.7
    for idx, (title, body) in enumerate(items):
        x = 6.7 if idx % 2 == 0 else 9.55
        yy = y if idx < 2 else y + 1.33
        add_box(slide, x, yy, 2.45, 1.05, LIGHT if idx != 1 else WHITE, SKY)
        add_text(slide, x, yy + 0.14, 2.45, 0.2, title, 12.5, BLUE, True, PP_ALIGN.CENTER)
        add_text(slide, x + 0.12, yy + 0.42, 2.18, 0.38, body, 10.8, NAVY, True, PP_ALIGN.CENTER)
    add_box(slide, 7.42, 5.42, 4.08, 0.46, BLUE, None)
    add_text(slide, 7.58, 5.52, 3.78, 0.18, "最终目标：让“输出人才”成为组织贡献，而不是部门损失。", 11.8, WHITE, True, PP_ALIGN.CENTER)


def slide_formula(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    add_title(slide, 6, "内部人才市场公式", "Formula | 标准 × 流动 × 岗位 = 有效人才发展")
    add_box(slide, 0.8, 1.55, 11.75, 0.85, BLUE, None)
    add_text(slide, 1.2, 1.78, 11.0, 0.32, "有效的人才发展 = 清晰的标准 × 顺畅的流动 × 真实的岗位", 21, WHITE, True, PP_ALIGN.CENTER)
    pillars = [
        ("标准", "没有盘点，市场无法定价", ["职级模型", "九宫格盘点", "关键岗位地图", "统一评价口径"]),
        ("流动", "没有流动，培养难以生效", ["内部竞聘", "轮岗规则", "流动节奏管理", "跨组织匹配"]),
        ("岗位", "没有真实任务，价值无法兑现", ["战训项目", "关键任务", "继任场景", "项目制锻炼"]),
    ]
    x_positions = [1.05, 4.52, 8.0]
    colors = [NAVY, BRIGHT, ACCENT]
    for (title, desc, items), x, color in zip(pillars, x_positions, colors):
        add_box(slide, x, 2.8, 2.85, 3.05, WHITE, SKY)
        add_box(slide, x + 0.18, 3.0, 0.48, 0.48, color, None)
        add_text(slide, x + 0.78, 2.96, 1.7, 0.28, title, 19, NAVY, True)
        add_text(slide, x + 0.18, 3.58, 2.45, 0.42, desc, 13.5, TEXT)
        add_bullets(slide, x + 0.12, 4.05, 2.35, 1.45, items, 11.8)
    add_text(slide, 3.75, 3.92, 0.6, 0.35, "×", 24, SKY, True, PP_ALIGN.CENTER)
    add_text(slide, 7.2, 3.92, 0.6, 0.35, "×", 24, SKY, True, PP_ALIGN.CENTER)
    add_box(slide, 1.4, 6.0, 10.55, 0.52, LIGHT, None)
    add_text(slide, 1.6, 6.12, 10.15, 0.22, "逻辑链条：标准建立信任，流动产生匹配，岗位完成增值；三者缺一，人才发展都会失真。", 12.2, NAVY, True, PP_ALIGN.CENTER)


def slide_role_shift(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    add_title(slide, 7, "集团TD角色变化", "Role Shift | 从培训班主任到人才配置经营者")
    add_box(slide, 1.0, 1.7, 4.35, 3.9, WHITE, SKY)
    add_label(slide, 1.22, 1.98, 1.0, "过去")
    add_text(slide, 1.28, 2.38, 2.6, 0.35, "培训班主任", 24, NAVY, True)
    add_text(slide, 1.3, 2.95, 3.4, 0.8, "负责日常培训管理，更强调执行、运营和项目落地。", 14.5, TEXT)
    add_bullets(slide, 1.28, 4.02, 3.45, 1.2, ["课程管理", "培训执行", "项目运营", "过程跟催"], 13.2)

    add_text(slide, 5.55, 3.05, 1.0, 0.58, "升级", 18, BRIGHT, True, PP_ALIGN.CENTER)
    add_text(slide, 5.48, 3.55, 1.15, 0.38, "→", 28, BRIGHT, True, PP_ALIGN.CENTER)

    add_box(slide, 6.7, 1.55, 5.0, 4.2, BLUE, None)
    add_label(slide, 6.95, 1.82, 1.0, "未来", RGBColor(255, 255, 255), BLUE)
    add_text(slide, 7.0, 2.22, 3.4, 0.35, "内部猎头顾问 + 人才流动做市商", 21, WHITE, True)
    add_text(slide, 7.0, 2.78, 4.1, 0.7, "同时承担组织活力搅动者角色，在岗位、人才和节奏之间做撮合、校准和经营。", 13.5, WHITE)
    capability_cards = [
        ("看见全局", "掌握集团人才池、岗位池和风险点"),
        ("懂得定价", "统一标准、校准价值判断"),
        ("推动流动", "协调竞聘、轮岗与继任"),
        ("经营结果", "用数据证明配置价值"),
    ]
    positions = [(7.0, 3.65), (9.35, 3.65), (7.0, 4.73), (9.35, 4.73)]
    for (title, body), (x, y) in zip(capability_cards, positions):
        add_box(slide, x, y, 1.95, 0.82, RGBColor(255, 255, 255), None, transparency=0.18)
        add_text(slide, x + 0.06, y + 0.08, 1.83, 0.2, title, 11.5, NAVY, True, PP_ALIGN.CENTER)
        add_text(slide, x + 0.08, y + 0.36, 1.78, 0.24, body, 10.3, NAVY, False, PP_ALIGN.CENTER)
    add_box(slide, 2.05, 5.88, 9.3, 0.45, LIGHT, None)
    add_text(slide, 2.2, 5.98, 9.0, 0.18, "角色本质变化：从“办培训”转为“经营人才供给、岗位机会与组织活力”。", 11.8, NAVY, True, PP_ALIGN.CENTER)


def slide_roadmap(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    add_title(slide, 8, "年度一句话行动计划", "2026 Action | 盘点 → 流动 → 增值 → 考核")
    add_box(slide, 0.78, 1.5, 11.8, 0.88, WHITE, SKY)
    add_text(slide, 1.03, 1.73, 11.25, 0.34, "依托年度盘点，建立集团内部人才集市，强制要求10%的关键岗位实施内部竞聘，通过跨部门战训项目倒逼人才流动，并将“人才贡献率”纳入业务一把手考核。", 14.2, NAVY, True, PP_ALIGN.CENTER)
    quarters = [
        ("Q1", "年度盘点", "统一标准、识别关键岗位、建人才池"),
        ("Q2", "内部竞聘", "至少10%关键岗位开放竞聘"),
        ("Q3", "跨部门战训", "用真实项目驱动轮岗与培养"),
        ("Q4", "经营考核", "将人才贡献率纳入业务考核"),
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
        ("高潜人才跨组织流动率", "同比提升"),
        ("人才贡献率纳入经营考核", "核心业务100%覆盖"),
    ]
    y = 5.82
    for idx, (title, value) in enumerate(metrics):
        add_box(slide, 1.1 + idx * 3.85, y, 3.25, 0.78, LIGHT, None)
        add_text(slide, 1.22 + idx * 3.85, y + 0.12, 1.95, 0.18, title, 11.5, BLUE, True)
        add_text(slide, 2.8 + idx * 3.85, y + 0.08, 1.2, 0.28, value, 16, NAVY, True, PP_ALIGN.RIGHT)


def build(output_path: Path, report_date: str, company_name: str):
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    slide_cover(prs, report_date, company_name)
    slide_positioning(prs)
    slide_challenges(prs)
    slide_market_model(prs)
    slide_development(prs)
    slide_formula(prs)
    slide_role_shift(prs)
    slide_roadmap(prs)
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
