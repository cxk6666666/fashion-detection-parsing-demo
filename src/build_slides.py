# -*- coding: utf-8 -*-
"""生成 12 页《基于预训练模型的时尚图像服装检测与解析演示系统》答辩 PPT。"""

from __future__ import annotations

import json
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

PROJECT = Path(__file__).resolve().parents[1]
DOCS = PROJECT / "docs"
RESULTS = PROJECT / "results"
EXAMPLES = PROJECT / "examples"
OUT = DOCS / "时尚智能课程论文答辩.pptx"
LOGO = DOCS / "university_logo.png"

SUMMARY = json.loads((RESULTS / "summary.json").read_text(encoding="utf-8"))
MANIFEST = json.loads((EXAMPLES / "manifest.json").read_text(encoding="utf-8"))
TOTAL_SLIDES = 12

# 视觉规范 -----------------------------------------------------------------
BG = RGBColor(0xF7, 0xF4, 0xEE)
INK = RGBColor(0x22, 0x31, 0x3F)
MUTED = RGBColor(0x6B, 0x72, 0x80)
BERRY = RGBColor(0xB5, 0x49, 0x5B)
BERRY_DARK = RGBColor(0x7A, 0x2F, 0x3E)
TEAL = RGBColor(0x2A, 0x9D, 0x8F)
PINK = RGBColor(0xFB, 0xE8, 0xED)
MINT = RGBColor(0xE5, 0xF4, 0xF1)
YELLOW = RGBColor(0xFF, 0xF5, 0xDD)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LINE = RGBColor(0xD9, 0xD3, 0xC6)
GREEN = RGBColor(0x6A, 0x99, 0x4E)
DARK = RGBColor(0x1E, 0x2A, 0x32)
CODE_TEXT = RGBColor(0xE8, 0xEE, 0xF2)

FONT = "Microsoft YaHei"
CODE_FONT = "Consolas"


# 基础工具 -----------------------------------------------------------------
def set_font(
    run,
    size: float,
    color: RGBColor = INK,
    bold: bool = False,
    font: str = FONT,
    ea_font: str | None = None,
) -> None:
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    r_pr = run._r.get_or_add_rPr()
    latin = r_pr.find(qn("a:latin"))
    ea_name = ea_font or font
    ea = r_pr.find(qn("a:ea"))
    if ea is None:
        ea = r_pr.makeelement(qn("a:ea"), {"typeface": ea_name})
        if latin is not None:
            latin.addnext(ea)
        else:
            r_pr.append(ea)
    else:
        ea.set("typeface", ea_name)


def add_text(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str,
    size: float = 14,
    color: RGBColor = INK,
    bold: bool = False,
    align=PP_ALIGN.LEFT,
    anchor=MSO_ANCHOR.TOP,
    font: str = FONT,
    ea_font: str | None = None,
    line_spacing: float = 1.12,
    name: str | None = None,
):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        shape.name = name
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = anchor
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    lines = text.split("\n")
    for index, line in enumerate(lines):
        paragraph = tf.paragraphs[0] if index == 0 else tf.add_paragraph()
        paragraph.alignment = align
        paragraph.line_spacing = line_spacing
        paragraph.space_before = Pt(0)
        paragraph.space_after = Pt(0)
        run = paragraph.add_run()
        run.text = line
        set_font(run, size, color, bold, font, ea_font)
    return shape


def add_rect(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    fill: RGBColor,
    line: RGBColor | None = None,
    radius: float | None = 0.04,
    shape=MSO_SHAPE.ROUNDED_RECTANGLE,
    line_width: float = 0.8,
    name: str | None = None,
):
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE and radius is None:
        radius = 0.04
    item = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        item.name = name
    item.fill.solid()
    item.fill.fore_color.rgb = fill
    if line is None:
        item.line.fill.background()
    else:
        item.line.color.rgb = line
        item.line.width = Pt(line_width)
    item.shadow.inherit = False
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE and radius is not None:
        try:
            item.adjustments[0] = radius
        except Exception:
            pass
    return item


def add_pill(slide, x, y, w, h, text, fill, color, size=10.5, bold=True):
    add_rect(slide, x, y, w, h, fill, line=None, radius=0.5, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    add_text(
        slide,
        x,
        y + 0.01,
        w,
        h - 0.02,
        text,
        size=size,
        color=color,
        bold=bold,
        align=PP_ALIGN.CENTER,
        anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.0,
    )


def add_line(slide, x1, y1, x2, y2, color=LINE, width=0.8):
    from pptx.enum.shapes import MSO_CONNECTOR

    line = slide.shapes.add_connector(
        1, Inches(x1), Inches(y1), Inches(x2), Inches(y2)
    )
    line.line.color.rgb = color
    line.line.width = Pt(width)
    return line


def add_picture_fit(slide, path: Path, x, y, w, h):
    with Image.open(path) as image:
        width, height = image.size
    scale = min(w / width, h / height)
    display_w = width * scale
    display_h = height * scale
    left = x + (w - display_w) / 2
    top = y + (h - display_h) / 2
    return slide.shapes.add_picture(
        str(path),
        Inches(left),
        Inches(top),
        Inches(display_w),
        Inches(display_h),
    )


def add_picture_cover(slide, path: Path, x, y, w, h):
    with Image.open(path) as image:
        width, height = image.size
    picture = slide.shapes.add_picture(
        str(path), Inches(x), Inches(y), Inches(w), Inches(h)
    )
    image_ratio = width / height
    box_ratio = w / h
    if image_ratio > box_ratio:
        crop = (1 - box_ratio / image_ratio) / 2
        picture.crop_left = crop
        picture.crop_right = crop
    elif image_ratio < box_ratio:
        crop = (1 - image_ratio / box_ratio) / 2
        picture.crop_top = crop
        picture.crop_bottom = crop
    return picture


# 页面骨架 -----------------------------------------------------------------
def new_content_slide(prs, kicker: str, title: str, page: int):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background.fill
    background.solid()
    background.fore_color.rgb = BG

    add_rect(
        slide,
        0.58,
        0.68,
        0.065,
        0.52,
        BERRY,
        line=None,
        radius=None,
        shape=MSO_SHAPE.RECTANGLE,
    )
    add_text(
        slide,
        0.72,
        0.35,
        10.7,
        0.28,
        kicker,
        size=10,
        color=BERRY,
        bold=True,
        line_spacing=1.0,
    )
    add_text(
        slide,
        0.72,
        0.62,
        11.8,
        0.6,
        title,
        size=24,
        color=INK,
        bold=True,
        line_spacing=1.05,
    )
    add_text(
        slide,
        10.85,
        0.35,
        1.8,
        0.25,
        "FASHION AI · 2026",
        size=8.5,
        color=MUTED,
        align=PP_ALIGN.RIGHT,
        line_spacing=1.0,
    )
    add_line(slide, 0.7, 1.43, 12.65, 1.43, color=LINE, width=0.75)
    add_line(slide, 0.7, 7.07, 12.65, 7.07, color=LINE, width=0.75)
    add_text(
        slide,
        0.7,
        7.14,
        8.5,
        0.2,
        "武汉纺织大学 · 《时尚智能》课程论文答辩",
        size=8,
        color=MUTED,
        line_spacing=1.0,
    )
    add_text(
        slide,
        11.65,
        7.14,
        1.0,
        0.2,
        f"{page:02d} / {TOTAL_SLIDES}",
        size=8,
        color=BERRY,
        bold=True,
        align=PP_ALIGN.RIGHT,
        line_spacing=1.0,
    )
    return slide


def set_notes(slide, text: str) -> None:
    slide.notes_slide.notes_text_frame.text = text


# 1 封面 -------------------------------------------------------------------
def slide_cover(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background.fill
    background.solid()
    background.fore_color.rgb = BG

    add_picture_cover(
        slide, RESULTS / "01_street_shorts_combined.png", 8.12, 0.0, 5.213, 7.5
    )
    add_rect(
        slide,
        8.02,
        0.0,
        0.07,
        7.5,
        BERRY,
        line=None,
        radius=None,
        shape=MSO_SHAPE.RECTANGLE,
    )

    add_rect(slide, 0.48, 0.33, 4.78, 0.94, WHITE, LINE)
    slide.shapes.add_picture(str(LOGO), Inches(0.62), Inches(0.45), width=Inches(4.45))
    add_rect(
        slide,
        0.62,
        1.45,
        0.45,
        0.035,
        TEAL,
        line=None,
        radius=None,
        shape=MSO_SHAPE.RECTANGLE,
    )
    add_text(
        slide,
        1.2,
        1.36,
        5.5,
        0.28,
        "《时尚智能》课程论文答辩",
        size=12.5,
        color=BERRY,
        bold=True,
        line_spacing=1.0,
    )
    add_text(
        slide,
        0.62,
        1.82,
        7.15,
        1.6,
        "基于预训练模型的时尚图像\n服装检测与解析演示系统",
        size=30,
        color=INK,
        bold=True,
        line_spacing=1.15,
    )
    add_text(
        slide,
        0.65,
        3.18,
        7.0,
        0.35,
        "Faster R-CNN × DeepLabV3 · 5 张时尚图片的检测与解析",
        size=16,
        color=TEAL,
        line_spacing=1.0,
    )
    add_rect(
        slide,
        0.65,
        3.78,
        2.25,
        0.035,
        BERRY,
        line=None,
        radius=None,
        shape=MSO_SHAPE.RECTANGLE,
    )
    add_text(
        slide,
        0.65,
        4.02,
        6.8,
        0.35,
        "汇报人：杨宪彬　李毅恒",
        size=15,
        color=INK,
        bold=True,
        line_spacing=1.0,
    )
    add_text(
        slide,
        0.65,
        4.5,
        6.8,
        0.32,
        "武汉纺织大学 计算机与人工智能学院",
        size=12,
        color=MUTED,
        line_spacing=1.0,
    )
    add_text(
        slide,
        0.65,
        4.86,
        6.8,
        0.32,
        "课程：时尚智能　指导教师：杨凯",
        size=12,
        color=MUTED,
        line_spacing=1.0,
    )
    add_text(
        slide,
        0.65,
        5.22,
        6.8,
        0.32,
        "2026 年 12 月",
        size=12,
        color=MUTED,
        line_spacing=1.0,
    )

    labels = [("检测", BERRY), ("分割", TEAL), ("可视化", GREEN)]
    for index, (label, color) in enumerate(labels):
        add_pill(
            slide,
            0.65 + index * 1.28,
            6.28,
            1.1,
            0.36,
            label,
            WHITE,
            color,
            size=11,
        )
    add_pill(
        slide,
        8.55,
        6.74,
        3.2,
        0.34,
        "示例结果 01 街拍短裤",
        BG,
        MUTED,
        size=9.5,
        bold=False,
    )
    set_notes(
        slide,
        "各位老师好，我是杨宪彬。我们组的课程论文题目是《基于预训练模型的时尚图像服装检测与解析演示系统》。"
        "本次汇报大约 6 分钟，依次介绍选题与课程对应、系统流程、关键实现、演示结果、不足与改进。"
        "汇报的重点不是展示一个多复杂的模型，而是说明预训练模型在时尚任务里能做什么、不能做什么。",
    )
    return slide


# 2 选题与课程对应 ---------------------------------------------------------
def slide_course(prs):
    slide = new_content_slide(
        prs,
        "01 / 选题与课程对应",
        "选题：把课程第 3 章的两条主线接起来",
        2,
    )
    cards = [
        (
            0.65,
            "3.1  服装检测",
            "Faster R-CNN",
            "边界框 + 类别 + 置信度\n本示例：5/5 检出人物，1 个手提包",
            RESULTS / "04_studio_dress_detection.png",
            PINK,
            BERRY,
        ),
        (
            6.78,
            "3.2  服装解析",
            "DeepLabV3",
            "像素级语义分割；本示例只得到\n背景与 person 两类",
            RESULTS / "04_studio_dress_segmentation.png",
            MINT,
            TEAL,
        ),
    ]
    for x, chip, model, detail, image, chip_fill, accent in cards:
        add_rect(slide, x, 1.6, 5.91, 2.65, WHITE, LINE)
        add_pill(slide, x + 0.28, 1.82, 1.55, 0.32, chip, chip_fill, accent, size=10)
        add_text(slide, x + 0.28, 2.22, 3.35, 0.45, model, size=21, color=INK, bold=True)
        add_text(
            slide,
            x + 0.28,
            2.75,
            3.35,
            0.9,
            detail,
            size=11.3,
            color=MUTED,
            line_spacing=1.35,
        )
        add_picture_fit(slide, image, x + 3.75, 1.82, 1.95, 2.2)

    bottom = [
        (
            "题目要求",
            "调用 PPT 第 3 章的预训练模型，对 3–5 张时尚图片做检测和分割，并可视化",
            BERRY,
        ),
        (
            "本系统",
            "输入 1 张图片 → 检测图、分割图、叠加图、四联面板与统计文件",
            TEAL,
        ),
        (
            "先说边界",
            "COCO/VOC 权重没有服装子类，最终输出的是 person 区域，不是 T 恤或裙子",
            GREEN,
        ),
    ]
    positions = [0.65, 4.73, 8.81]
    for (title, body, accent), x in zip(bottom, positions):
        add_rect(slide, x, 4.58, 3.74, 1.7, WHITE, LINE)
        add_rect(
            slide,
            x,
            4.58,
            0.08,
            1.7,
            accent,
            line=None,
            radius=None,
            shape=MSO_SHAPE.RECTANGLE,
        )
        add_text(slide, x + 0.27, 4.75, 3.25, 0.3, title, size=13, color=accent, bold=True)
        add_text(
            slide,
            x + 0.27,
            5.1,
            3.25,
            0.95,
            body,
            size=11.5,
            color=MUTED,
            line_spacing=1.3,
        )
    set_notes(
        slide,
        "课程第 3 章有两条主线：3.1 服装检测和 3.2 服装解析。检测回答“在哪里”，解析回答“每个像素是什么”。"
        "我们选择把两者接成一个演示系统。需要先说明：PPT 给出的 COCO/VOC 预训练模型没有服装子类，"
        "所以本系统更准确地说是人物定位和人物区域分割，这也是后面分析的重点。"
        "我们把它理解为一次把课程概念落地的练习：既要有可运行的流程，也要能解释结果为什么是这样。",
    )
    return slide


# 3 任务目标 ---------------------------------------------------------------
def slide_goal(prs):
    slide = new_content_slide(
        prs,
        "02 / 任务目标",
        "目标：一张时尚图，三种可视化输出",
        3,
    )
    add_rect(slide, 0.65, 1.6, 5.78, 1.72, WHITE, LINE)
    add_text(
        slide,
        0.88,
        1.6,
        0.7,
        0.8,
        "“",
        size=48,
        color=BERRY,
        bold=True,
        line_spacing=0.8,
    )
    add_text(
        slide,
        1.46,
        1.82,
        4.65,
        0.85,
        "只需调用预训练模型，对若干张时尚图片进行检测和分割，并将结果可视化。",
        size=16.5,
        color=INK,
        line_spacing=1.35,
    )
    add_text(
        slide,
        3.55,
        2.95,
        2.55,
        0.25,
        "—— 课程论文要求",
        size=9.5,
        color=MUTED,
        align=PP_ALIGN.RIGHT,
        line_spacing=1.0,
    )
    add_text(
        slide,
        0.65,
        3.55,
        5.7,
        0.25,
        "5 张不同风格的演示图片",
        size=10,
        color=MUTED,
        line_spacing=1.0,
    )
    for index, item in enumerate(MANIFEST["items"]):
        add_picture_fit(
            slide,
            EXAMPLES / item["file"],
            0.65 + index * 1.12,
            3.82,
            0.98,
            1.32,
        )

    goals = [
        ("01", "检测", "Faster R-CNN → 边界框、类别、置信度", BERRY, PINK),
        (
            "02",
            "解析",
            "DeepLabV3 → 21 类语义分割；本示例只出现 person 与背景",
            TEAL,
            MINT,
        ),
        (
            "03",
            "可视化",
            "检测图、分割图、叠加图、四联面板，以及 summary.json / csv",
            GREEN,
            YELLOW,
        ),
    ]
    for index, (number, title, body, accent, fill) in enumerate(goals):
        y = 1.6 + index * 1.28
        add_rect(slide, 6.73, y, 5.92, 1.12, WHITE, LINE)
        add_rect(
            slide,
            6.73,
            y,
            0.9,
            1.12,
            fill,
            line=None,
            radius=None,
            shape=MSO_SHAPE.RECTANGLE,
        )
        add_text(
            slide,
            6.73,
            y + 0.18,
            0.9,
            0.4,
            number,
            size=21,
            color=accent,
            bold=True,
            align=PP_ALIGN.CENTER,
            line_spacing=1.0,
        )
        add_text(
            slide,
            7.83,
            y + 0.15,
            4.45,
            0.3,
            title,
            size=14,
            color=ink_color(accent),
            bold=True,
            line_spacing=1.0,
        )
        add_text(
            slide,
            7.83,
            y + 0.5,
            4.5,
            0.5,
            body,
            size=11.2,
            color=MUTED,
            line_spacing=1.25,
        )

    add_rect(slide, 0.65, 5.52, 12.0, 0.95, PINK, line=None)
    add_rect(
        slide,
        0.65,
        5.52,
        0.08,
        0.95,
        BERRY,
        line=None,
        radius=None,
        shape=MSO_SHAPE.RECTANGLE,
    )
    add_text(
        slide,
        0.95,
        5.66,
        11.35,
        0.68,
        "边界说明：COCO/VOC 权重没有服装子类，本系统输出 person 掩码，不是“T 恤/裙子”；"
        "本次做可视化演示，不报告 AP/mIoU。",
        size=13,
        color=BERRY_DARK,
        bold=True,
        line_spacing=1.25,
    )
    set_notes(
        slide,
        "任务本身很具体：输入一张图，输出检测框、分割掩码和叠加图。评价上我们不做 AP/mIoU 竞赛，"
        "因为没有人工标注；重点是流程跑通、结果可看，并且如实说明适用边界。"
        "这里先亮明边界：本系统输出的是 person 掩码，不是细粒度服装类别。"
        "因此后面所有结果，我们都用目视复核和统计数字来判断，不做没有依据的精度宣称。",
    )
    return slide


def ink_color(color: RGBColor) -> RGBColor:
    return INK


# 4 技术路线 ---------------------------------------------------------------
def slide_pipeline(prs):
    slide = new_content_slide(
        prs,
        "03 / 系统流程",
        "技术路线：先检测定位，再分割区域，最后叠加",
        4,
    )
    add_picture_fit(slide, RESULTS / "fig_pipeline.png", 0.65, 1.58, 12.02, 5.34)
    set_notes(
        slide,
        "这是系统流程。图片先做统一预处理，然后分成两条分支：Faster R-CNN 输出检测框、类别和置信度；"
        "DeepLabV3 输出每个像素的语义类别。两条分支分别后处理后，在融合环节叠加成检测图、分割图、"
        "叠加图和四联面板，并写入统计文件。这里的检测和分割是两个独立模型，没有做端到端联合训练；"
        "融合只发生在后处理和可视化层。",
    )
    return slide


# 5 关键实现 ---------------------------------------------------------------
def slide_models(prs):
    slide = new_content_slide(
        prs,
        "04 / 模型与实现",
        "关键实现：两个冻结的预训练模型 + 四步后处理",
        5,
    )
    model_cards = [
        (
            0.65,
            "DETECTION",
            "Faster R-CNN",
            "4176 万参数 · 159.7 MB",
            [
                "ResNet-50 FPN 骨干",
                "RPN 生成候选框 + NMS",
                "只保留 7 个服装相关类别",
            ],
            BERRY,
            PINK,
        ),
        (
            6.8,
            "SEGMENTATION",
            "DeepLabV3",
            "3964 万参数 · 160.5 MB",
            [
                "ResNet-50 骨干",
                "ASPP 聚合多尺度上下文",
                "COCO 训练 / VOC 21 类",
            ],
            TEAL,
            MINT,
        ),
    ]
    for x, chip, title, metric, bullets, accent, fill in model_cards:
        add_rect(slide, x, 1.6, 5.85, 2.38, WHITE, LINE)
        add_pill(slide, x + 0.28, 1.82, 1.55, 0.29, chip, fill, accent, size=8.5)
        add_text(slide, x + 0.28, 2.18, 5.2, 0.45, title, size=22, color=INK, bold=True)
        add_text(slide, x + 0.28, 2.66, 5.2, 0.28, metric, size=10.5, color=MUTED)
        for index, bullet in enumerate(bullets):
            add_text(
                slide,
                x + 0.28,
                3.03 + index * 0.24,
                5.15,
                0.24,
                "•  " + bullet,
                size=11.2,
                color=MUTED,
                line_spacing=1.0,
            )

    add_rect(slide, 0.65, 4.18, 12.0, 1.5, DARK, line=None)
    add_text(
        slide,
        0.9,
        4.32,
        10.5,
        0.25,
        "核心代码（src/fashion_core.py，节选）",
        size=9.5,
        color=RGBColor(0xAD, 0xBF, 0xCB),
        line_spacing=1.0,
    )
    add_text(
        slide,
        0.9,
        4.63,
        11.5,
        1.0,
        "detector = fasterrcnn_resnet50_fpn(weights=FasterRCNN_ResNet50_FPN_Weights.DEFAULT)\n"
        "segmenter = deeplabv3_resnet50(weights=DeepLabV3_ResNet50_Weights.DEFAULT)\n"
        "# 阈值 0.5 · 7 类过滤 · 同类别嵌套框合并 · 掩码上采样",
        size=10.2,
        color=CODE_TEXT,
        font=CODE_FONT,
        ea_font=FONT,
        line_spacing=1.35,
    )
    post_steps = [
        ("01", "阈值过滤", "0.5", BERRY),
        ("02", "类别过滤", "7 个服装相关类别", TEAL),
        ("03", "嵌套框合并", "同类别 IoM > 0.8", GREEN),
        ("04", "掩码上采样", "最近邻 + 面积占比", BERRY_DARK),
    ]
    for index, (number, title, detail, accent) in enumerate(post_steps):
        x = 0.65 + index * 3.0
        add_rect(slide, x, 5.88, 2.82, 0.72, WHITE, LINE)
        add_rect(
            slide,
            x,
            5.88,
            0.06,
            0.72,
            accent,
            radius=None,
            shape=MSO_SHAPE.RECTANGLE,
        )
        add_text(
            slide,
            x + 0.18,
            5.97,
            0.35,
            0.25,
            number,
            size=9,
            color=accent,
            bold=True,
            line_spacing=1.0,
        )
        add_text(
            slide,
            x + 0.58,
            5.94,
            2.1,
            0.27,
            title,
            size=10.8,
            color=INK,
            bold=True,
            line_spacing=1.0,
        )
        add_text(
            slide,
            x + 0.58,
            6.23,
            2.05,
            0.25,
            detail,
            size=8.8,
            color=MUTED,
            line_spacing=1.0,
        )
    set_notes(
        slide,
        "模型都是 torchvision 的预训练权重，没有训练。检测模型 4176 万参数，分割模型 3964 万参数。"
        "实现里补了四个细节：只保留 7 个服装相关类别；对同类别嵌套框做合并；分割 mask 上采样后统计人物面积；"
        "用 eval 和 inference_mode 关闭梯度，保证 CPU 上也能跑。其中同类别嵌套框合并是我们针对实际输出加的小修正，"
        "避免同一个人被重复框两次。",
    )
    return slide


# 6 演示方式 ---------------------------------------------------------------
def slide_demo(prs):
    slide = new_content_slide(
        prs,
        "05 / 演示方式",
        "演示系统：一条命令，生成四类图和一整份统计",
        6,
    )
    add_rect(slide, 0.65, 1.6, 6.15, 4.5, DARK, line=None)
    add_rect(slide, 0.88, 1.82, 0.1, 0.1, RGBColor(0xE0, 0x6C, 0x75), radius=None, shape=MSO_SHAPE.OVAL)
    add_rect(slide, 1.04, 1.82, 0.1, 0.1, RGBColor(0xE5, 0xC0, 0x7B), radius=None, shape=MSO_SHAPE.OVAL)
    add_rect(slide, 1.2, 1.82, 0.1, 0.1, RGBColor(0x98, 0xC3, 0x79), radius=None, shape=MSO_SHAPE.OVAL)
    add_text(
        slide,
        1.43,
        1.75,
        3.5,
        0.22,
        "PowerShell / 项目根目录",
        size=8.5,
        color=RGBColor(0x94, 0xA5, 0xB1),
        font=CODE_FONT,
        ea_font=FONT,
        line_spacing=1.0,
    )
    add_text(
        slide,
        0.9,
        2.22,
        5.55,
        0.55,
        "PS> python src/run_demo.py --input examples --output results",
        size=10.5,
        color=RGBColor(0x98, 0xC3, 0x79),
        bold=True,
        font=CODE_FONT,
        ea_font=FONT,
        line_spacing=1.2,
    )
    add_text(
        slide,
        0.9,
        2.88,
        5.5,
        2.8,
        "模型加载完成：1.3 s\n"
        "[1/5] 01_street_shorts.jpg   人物 15.7%\n"
        "[2/5] 02_studio_sweater.jpg  人物 44.0%\n"
        "[3/5] 03_studio_romper.jpg   人物 45.6%\n"
        "[4/5] 04_studio_dress.jpg    人物 17.7%\n"
        "[5/5] 05_maxi_dress.jpg      人物 17.7%\n"
        "\n"
        "完成：5 张图片，9 个目标",
        size=11.2,
        color=CODE_TEXT,
        font=CODE_FONT,
        ea_font=FONT,
        line_spacing=1.45,
    )
    add_text(
        slide,
        0.9,
        5.55,
        5.5,
        0.25,
        "单图只需把 --input 换成某个图片文件",
        size=9.5,
        color=RGBColor(0xAD, 0xBF, 0xCB),
        line_spacing=1.0,
    )

    labels = [
        ("检测图", RESULTS / "04_studio_dress_detection.png"),
        ("分割图", RESULTS / "04_studio_dress_segmentation.png"),
        ("叠加图", RESULTS / "04_studio_dress_combined.png"),
        ("四联面板", RESULTS / "04_studio_dress_panel.png"),
    ]
    for index, (label, image) in enumerate(labels):
        col, row = index % 2, index // 2
        x = 7.0 + col * 2.98
        y = 1.6 + row * 2.18
        add_rect(slide, x, y, 2.76, 2.02, WHITE, LINE)
        add_text(
            slide,
            x + 0.16,
            y + 0.1,
            2.4,
            0.25,
            label,
            size=10,
            color=INK,
            bold=True,
            line_spacing=1.0,
        )
        add_picture_fit(slide, image, x + 0.14, y + 0.38, 2.48, 1.5)

    add_text(
        slide,
        0.65,
        6.35,
        12.0,
        0.35,
        "单图 / 批量　·　阈值可调　·　CPU / CUDA 自动　·　首次自动下载权重　·　结果 JSON + CSV",
        size=11.5,
        color=MUTED,
        line_spacing=1.0,
    )
    set_notes(
        slide,
        "演示入口是一条命令，支持单图和目录批量。第一次运行自动下载权重，后面用缓存。"
        "输出包括 detection、segmentation、combined、panel 四类图片，以及 summary.json 和 csv，"
        "课堂展示时直接打开图片即可。这一步更接近课程作业的“可演示”要求：不需要准备额外数据，一条命令即可复现。",
    )
    return slide


# 7 单图结果 ---------------------------------------------------------------
def slide_single(prs):
    slide = new_content_slide(
        prs,
        "06 / 单图细看",
        "单图细看：检测框和掩码对上了，但掩码不是“连衣裙”",
        7,
    )
    add_picture_fit(
        slide, RESULTS / "04_studio_dress_panel.png", 0.65, 1.56, 4.25, 5.32
    )
    add_text(
        slide,
        5.25,
        1.65,
        4.0,
        0.95,
        "17.7%",
        size=54,
        color=BERRY,
        bold=True,
        line_spacing=1.0,
    )
    add_text(
        slide,
        5.28,
        2.55,
        4.0,
        0.3,
        "人物掩码面积占比",
        size=12,
        color=MUTED,
        line_spacing=1.0,
    )
    add_text(
        slide,
        9.35,
        1.74,
        2.8,
        0.65,
        "person 1.00",
        size=30,
        color=TEAL,
        bold=True,
        line_spacing=1.0,
    )
    add_text(
        slide,
        9.38,
        2.42,
        2.8,
        0.28,
        "检测置信度",
        size=12,
        color=MUTED,
        line_spacing=1.0,
    )

    observations = [
        "检测：画面中只有一个人物框，没有配件误检",
        "分割：背景 + 人物两类，其他 19 个通道没有胜出",
        "掩码：覆盖头发、皮肤、衣服和鞋，不是服装类别",
        "好处：白底让轮廓边界更清楚；但它仍不是“连衣裙”",
    ]
    for index, text in enumerate(observations):
        y = 3.18 + index * 0.67
        add_rect(
            slide,
            5.25,
            y + 0.06,
            0.1,
            0.1,
            BERRY if index == 0 else TEAL,
            radius=None,
            shape=MSO_SHAPE.OVAL,
        )
        add_text(
            slide,
            5.48,
            y,
            6.95,
            0.5,
            text,
            size=13,
            color=INK,
            line_spacing=1.15,
        )

    add_rect(slide, 5.25, 6.05, 7.0, 0.7, MINT, line=None)
    add_text(
        slide,
        5.48,
        6.18,
        6.55,
        0.45,
        "定位到了人 ≠ 解析了裙子",
        size=18,
        color=TEAL,
        bold=True,
        line_spacing=1.0,
    )
    set_notes(
        slide,
        "以 04 号格纹连衣裙为例。Faster R-CNN 的 person 框置信度 1.00，DeepLabV3 的人物掩码占 17.7%。"
        "叠加后框和掩码基本对齐，但掩码包含头发、皮肤、衣服和鞋，并不是“连衣裙”这个服装类别。"
        "这正是通用分割与服装解析之间的差距。这里用 04 号图作为干净样例，是因为它没有配件误检，"
        "可以更清楚地看到框和掩码的关系。",
    )
    return slide


# 8 多图结果 ---------------------------------------------------------------
def slide_multi(prs):
    slide = new_content_slide(
        prs,
        "07 / 多图对比",
        "多图结果：5 张都找到人，配件出现 3 处误检",
        8,
    )
    add_picture_fit(
        slide, RESULTS / "fig_contact_sheet.png", 0.55, 1.55, 8.25, 5.35
    )

    stats = [
        ("5 / 5", "人物检出", BERRY),
        ("9", "检测框总数", TEAL),
        ("1", "手提包检出", TEAL),
        ("3", "误检：2 领带 + 1 行李箱", BERRY),
    ]
    for index, (number, label, accent) in enumerate(stats):
        y = 1.62 + index * 1.2
        add_rect(slide, 9.05, y, 3.58, 1.05, WHITE, LINE)
        add_rect(
            slide,
            9.05,
            y,
            0.07,
            1.05,
            accent,
            radius=None,
            shape=MSO_SHAPE.RECTANGLE,
        )
        add_text(
            slide,
            9.3,
            y + 0.16,
            1.4,
            0.55,
            number,
            size=27,
            color=accent,
            bold=True,
            line_spacing=1.0,
        )
        add_text(
            slide,
            10.35,
            y + 0.3,
            2.1,
            0.45,
            label,
            size=10.5 if len(label) > 8 else 12,
            color=MUTED,
            line_spacing=1.1,
        )
    add_text(
        slide,
        9.1,
        6.42,
        3.5,
        0.35,
        "误检均经目视复核",
        size=9.5,
        color=MUTED,
        line_spacing=1.0,
    )
    set_notes(
        slide,
        "五张图的结果。五张都检出了人物，街拍图还检出了手提包；但 02、03 号各出现一个领带框，"
        "01 号把手提包误检成行李箱。我们进行了目视复核，这三处是误检。它们很直观地说明通用类别体系"
        "和服装域之间的差异。如果去掉这三处误检，系统其实只完成了人物定位和手提包识别，"
        "这也说明服装细类还需要专用模型。",
    )
    return slide


# 9 统计与性能 -------------------------------------------------------------
def slide_stats(prs):
    slide = new_content_slide(
        prs,
        "08 / 性能与统计",
        "统计观察：速度够用，类别体系才是短板",
        9,
    )
    metrics = [
        ("1.99 s", "Faster R-CNN 单张检测", BERRY),
        ("1.83 s", "DeepLabV3 单张分割", TEAL),
        ("28.1%", "平均人物掩码占比", GREEN),
    ]
    for index, (number, label, accent) in enumerate(metrics):
        y = 1.62 + index * 1.5
        add_rect(slide, 0.65, y, 4.0, 1.3, WHITE, LINE)
        add_rect(
            slide,
            0.65,
            y,
            0.07,
            1.3,
            accent,
            radius=None,
            shape=MSO_SHAPE.RECTANGLE,
        )
        add_text(
            slide,
            0.95,
            y + 0.18,
            2.8,
            0.6,
            number,
            size=30,
            color=accent,
            bold=True,
            line_spacing=1.0,
        )
        add_text(
            slide,
            0.97,
            y + 0.83,
            3.4,
            0.28,
            label,
            size=10.5,
            color=MUTED,
            line_spacing=1.0,
        )
    add_text(
        slide,
        0.65,
        6.15,
        4.0,
        0.35,
        "5 张合计 ≈ 19.1 s；缓存后模型加载 1.3 s",
        size=10,
        color=MUTED,
        line_spacing=1.0,
    )
    add_picture_fit(
        slide, RESULTS / "fig_statistics.png", 4.88, 1.55, 7.78, 5.4
    )
    set_notes(
        slide,
        "性能方面，单张平均检测 1.99 秒、分割 1.83 秒，合计约 3.8 秒；五张图总推理约 19 秒。"
        "缓存后模型加载 1.3 秒。这个速度可以支撑课堂演示和离线批处理，但还不到实时交互。"
        "图表里还能看到误检分布：领带 2 个，行李箱 1 个。这张图里最值得注意的不是速度，"
        "而是类别分布：人物之外只有领带、手提包和行李箱，缺少服装子类。",
    )
    return slide


# 10 优点、不足与改进 -------------------------------------------------------
def slide_review(prs):
    slide = new_content_slide(
        prs,
        "09 / 优点与不足",
        "评价：预训练让演示变快，领域差异让结果变浅",
        10,
    )
    columns = [
        (
            0.65,
            "做得好的",
            "EFFECTIVE",
            GREEN,
            "EEF5E8",
            [
                "不训练也能跑通完整流程",
                "检测 + 分割 + 叠加 + 统计",
                "模块化，可替换模型",
            ],
        ),
        (
            4.72,
            "要正视的不足",
            "LIMITS",
            BERRY,
            "FBE8ED",
            [
                "没有服装子类，只有 person / 配饰",
                "掩码是人物，不是“上衣/裙子”",
                "无人工标注，无法报 AP/mIoU",
            ],
        ),
        (
            8.79,
            "下一步",
            "NEXT",
            TEAL,
            "E5F4F1",
            [
                "DeepFashion / Fashionpedia 微调",
                "Mask R-CNN / DeepLabV3+",
                "人工标注 + 定量评估 + Web 界面",
            ],
        ),
    ]
    for x, title, tag, accent, fill_hex, bullets in columns:
        add_rect(slide, x, 1.6, 3.88, 4.35, WHITE, LINE)
        add_text(
            slide,
            x + 0.26,
            1.82,
            3.3,
            0.3,
            tag,
            size=9,
            color=accent,
            bold=True,
            line_spacing=1.0,
        )
        add_text(
            slide,
            x + 0.26,
            2.12,
            3.35,
            0.45,
            title,
            size=20,
            color=INK,
            bold=True,
            line_spacing=1.0,
        )
        add_rect(
            slide,
            x + 0.26,
            2.66,
            1.1,
            0.035,
            accent,
            radius=None,
            shape=MSO_SHAPE.RECTANGLE,
        )
        for index, bullet in enumerate(bullets):
            add_text(
                slide,
                x + 0.26,
                2.9 + index * 0.9,
                3.3,
                0.75,
                "•  " + bullet,
                size=11.5,
                color=MUTED,
                line_spacing=1.3,
            )
    add_rect(slide, 0.65, 6.18, 12.0, 0.55, YELLOW, line=None)
    add_text(
        slide,
        0.88,
        6.29,
        11.55,
        0.32,
        "关键认识：能跑通 ≠ 能解释 ≠ 能用于真实业务",
        size=14,
        color=BERRY_DARK,
        bold=True,
        align=PP_ALIGN.CENTER,
        line_spacing=1.0,
    )
    set_notes(
        slide,
        "优点是不需要训练数据，结构清楚，输出完整，CPU 也能演示；不足是类别体系不匹配、掩码较粗、"
        "有误检，而且没有定量评价。改进方向是服装专用数据集和细粒度模型、Mask R-CNN 或 DeepLabV3+、"
        "人工标注与 AP/mIoU 评估，以及 Web 界面和部署优化。我们不会把通用模型的输出包装成专业的服装解析结论，"
        "这也是课程报告里反复强调的限制。",
    )
    return slide


# 11 总结与体会 -------------------------------------------------------------
def slide_summary(prs):
    slide = new_content_slide(
        prs,
        "10 / 总结与体会",
        "总结：从“跑通”到“解释”，再到“改进”",
        11,
    )
    items = [
        (
            "01",
            "预训练降低了门槛",
            "无需训练数据，先把检测、分割和可视化跑起来",
            BERRY,
        ),
        (
            "02",
            "类别体系决定能力边界",
            "COCO/VOC 里没有服装子类，输出再漂亮也不是真正的服装解析",
            TEAL,
        ),
        (
            "03",
            "工程细节影响结论",
            "阈值、类别过滤、NMS、掩码叠加和评价口径都要交代清楚",
            GREEN,
        ),
    ]
    for index, (number, title, body, accent) in enumerate(items):
        y = 1.65 + index * 1.22
        add_rect(slide, 0.65, y, 8.35, 1.03, WHITE, LINE)
        add_text(
            slide,
            0.9,
            y + 0.22,
            0.65,
            0.45,
            number,
            size=22,
            color=accent,
            bold=True,
            line_spacing=1.0,
        )
        add_text(
            slide,
            1.6,
            y + 0.14,
            6.9,
            0.32,
            title,
            size=15,
            color=INK,
            bold=True,
            line_spacing=1.0,
        )
        add_text(
            slide,
            1.6,
            y + 0.51,
            6.9,
            0.38,
            body,
            size=11.3,
            color=MUTED,
            line_spacing=1.1,
        )

    add_rect(slide, 9.35, 1.65, 3.28, 2.9, BERRY_DARK, line=None)
    add_text(
        slide,
        9.62,
        1.95,
        2.75,
        0.7,
        "谢谢聆听",
        size=28,
        color=WHITE,
        bold=True,
        line_spacing=1.0,
    )
    add_text(
        slide,
        9.64,
        2.78,
        2.7,
        0.55,
        "敬请各位老师\n批评指正",
        size=13,
        color=RGBColor(0xF5, 0xD7, 0xDC),
        line_spacing=1.35,
    )
    add_text(
        slide,
        9.64,
        3.75,
        2.7,
        0.5,
        "下一步：服装专用数据\n+ 细粒度标签 + 定量评价",
        size=11,
        color=WHITE,
        line_spacing=1.3,
    )
    add_rect(slide, 0.65, 5.85, 12.0, 0.55, MINT, line=None)
    add_text(
        slide,
        0.88,
        5.96,
        11.55,
        0.32,
        "本次最大的收获：不是把代码跑通，而是理解了预训练模型的边界",
        size=14,
        color=TEAL,
        bold=True,
        align=PP_ALIGN.CENTER,
        line_spacing=1.0,
    )
    set_notes(
        slide,
        "总结一下，这次最大的收获不是把代码跑通，而是理解了预训练模型的边界。模型能稳定找到人，"
        "却不能回答穿的是什么；工程细节和评价口径也会影响结论。下一步我们希望用服装专用数据做"
        "真正的服装解析。如果后续继续做，我会先从数据入手，把服装类别和像素级标注补齐，再谈模型结构。"
        "我的汇报到这里，谢谢各位老师，欢迎批评指正。",
    )
    return slide


# 12 参考文献 ---------------------------------------------------------------
def slide_references(prs):
    slide = new_content_slide(prs, "11 / 参考资料", "参考文献", 12)
    references = [
        "[1] 杨凯. 时尚智能：理论、技术及应用[Z]. 武汉纺织大学, 2026.",
        "[2] GOODFELLOW I, BENGIO Y, COURVILLE A. Deep learning[M]. MIT Press, 2016.",
        "[3] LECUN Y, BENGIO Y, HINTON G. Deep learning[J]. Nature, 2015, 521(7553): 436-444.",
        "[4] REN S, HE K, GIRSHICK R, et al. Faster R-CNN[J]. IEEE TPAMI, 2017, 39(6): 1137-1149.",
        "[5] HE K, ZHANG X, REN S, et al. Deep residual learning[C]//CVPR, 2016: 770-778.",
        "[6] CHEN L C, PAPANDREOU G, SCHROFF F, et al. Rethinking atrous convolution[EB/OL]. arXiv:1706.05587, 2017.",
        "[7] LIN T Y, MAIRE M, BELONGIE S, et al. Microsoft COCO[C]//ECCV, 2014: 740-755.",
        "[8] LIU Z, LUO P, QIU S, et al. DeepFashion[C]//CVPR, 2016: 1096-1104.",
        "[9] YAMAGUCHI K, KIAPOUR M H, ORTIZ L E, et al. Parsing clothing in fashion photographs[C]//CVPR, 2012: 3570-3577.",
        "[10] PASZKE A, GROSS S, MASSA F, et al. PyTorch[C]//NeurIPS 32, 2019: 8024-8035.",
    ]
    left = "\n".join(references[:5])
    right = "\n".join(references[5:])
    add_text(
        slide,
        0.7,
        1.62,
        5.75,
        4.75,
        left,
        size=11.2,
        color=INK,
        line_spacing=1.45,
    )
    add_text(
        slide,
        6.75,
        1.62,
        5.75,
        4.75,
        right,
        size=11.2,
        color=INK,
        line_spacing=1.45,
    )
    add_line(slide, 6.55, 1.76, 6.55, 6.42, color=LINE, width=0.75)
    add_text(
        slide,
        0.7,
        6.48,
        11.8,
        0.3,
        "完整推导、实验统计与成员分工见课程论文；代码、示例和结果保存在项目仓库。",
        size=10,
        color=MUTED,
        line_spacing=1.0,
    )
    set_notes(
        slide,
        "这是主要参考文献。再次感谢各位老师，欢迎批评指正。",
    )
    return slide


# 主流程 -------------------------------------------------------------------
def build() -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "基于预训练模型的时尚图像服装检测与解析演示系统"
    prs.core_properties.author = "杨宪彬；李毅恒"
    prs.core_properties.subject = "《时尚智能》课程论文答辩"

    slide_cover(prs)
    slide_course(prs)
    slide_goal(prs)
    slide_pipeline(prs)
    slide_models(prs)
    slide_demo(prs)
    slide_single(prs)
    slide_multi(prs)
    slide_stats(prs)
    slide_review(prs)
    slide_summary(prs)
    slide_references(prs)

    DOCS.mkdir(parents=True, exist_ok=True)
    prs.save(OUT)
    return OUT


if __name__ == "__main__":
    output = build()
    print(f"已生成：{output}")
