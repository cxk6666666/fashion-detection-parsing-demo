# -*- coding: utf-8 -*-
"""生成《基于预训练模型的时尚图像服装检测与解析演示系统》课程论文。"""

from __future__ import annotations

import json
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from doc_helpers import (
    BODY_CN,
    HEAD_CN,
    add_body,
    add_bullet,
    add_caption,
    add_code_block,
    add_figure,
    add_heading,
    add_page_field,
    add_rich_body,
    add_table,
    border_paragraph,
    no_split,
    set_cell_margins,
    set_run_font,
    set_table_borders,
    set_table_width,
    set_update_fields,
    shade_cell,
)

PROJECT = Path(__file__).resolve().parents[1]
DOCS = PROJECT / "docs"
RESULTS = PROJECT / "results"
EDOCX = DOCS / "时尚智能课程论文.docx"
LOGO = DOCS / "university_logo.png"
SUMMARY = json.loads((RESULTS / "summary.json").read_text(encoding="utf-8"))


def body(doc, text: str, indent: bool = True):
    return add_body(doc, text, indent=indent, size=12, space_after=4, line_spacing=1.5)


def setup_document() -> Document:
    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(2.6)
    section.right_margin = Cm(2.4)
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.4)
    section.header_distance = Cm(1.3)
    section.footer_distance = Cm(1.2)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)

    doc.core_properties.title = "基于预训练模型的时尚图像服装检测与解析演示系统"
    doc.core_properties.author = "杨宪彬；李毅恒"
    doc.core_properties.subject = "《时尚智能》课程论文"
    doc.core_properties.keywords = "时尚智能, 服装检测, 服装解析, Faster R-CNN, DeepLabV3"
    return doc


def add_cover(doc: Document) -> None:
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(10)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.add_run().add_picture(str(LOGO), width=Cm(12.6))

    for _ in range(2):
        paragraph = doc.add_paragraph()
        paragraph.paragraph_format.space_after = Pt(0)

    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(10)
    paragraph.paragraph_format.space_after = Pt(2)
    run = paragraph.add_run("课  程  论  文")
    set_run_font(run, size=34, cn=HEAD_CN, en="Times New Roman", bold=True)
    r_pr = run._element.get_or_add_rPr()
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:val"), "80")
    r_pr.append(spacing)

    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_after = Pt(12)
    run = paragraph.add_run("（ 2026 / 2027 学年   第 1 学期 ）")
    set_run_font(run, size=14, cn="宋体")

    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(4)
    paragraph.paragraph_format.space_after = Pt(16)
    run = paragraph.add_run("基于预训练模型的时尚图像服装检测与解析演示系统")
    set_run_font(run, size=18, cn=HEAD_CN, bold=True)

    rows = [
        ("课程名称", "时尚智能"),
        ("论文题目", "基于预训练模型的时尚图像服装检测与解析演示系统"),
        ("团队成员", "杨宪彬、李毅恒"),
        ("学　　号", "2404300128、2404300124"),
        ("学院（系）", "计算机与人工智能学院"),
        ("专　　业", "人工智能"),
        ("指导教师", "杨凯"),
        ("完成日期", "2026 年 12 月"),
    ]
    table = doc.add_table(rows=len(rows), cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    set_table_width(table, 15.2)
    set_table_borders(table, color="BFBFBF", size=4)
    for index, (label, value) in enumerate(rows):
        row = table.rows[index]
        row.height = Cm(1.06 if index != 1 else 1.25)
        no_split(row)
        c0, c1 = row.cells
        c0.width, c1.width = Cm(4.4), Cm(10.8)
        for cell in (c0, c1):
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top=60, bottom=60, left=120, right=120)
        shade_cell(c0, "F2F2F2")
        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(label)
        set_run_font(r0, size=11.5, cn="宋体", bold=True)
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(value)
        set_run_font(r1, size=10.8 if index in (1, 2) else 11.5, cn="宋体")

    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    paragraph.paragraph_format.space_before = Pt(22)
    run = paragraph.add_run("二〇二六年十二月")
    set_run_font(run, size=11, cn="宋体")


def add_body_section(doc: Document) -> None:
    section = doc.add_section(WD_SECTION.NEW_PAGE)
    section.left_margin = Cm(2.6)
    section.right_margin = Cm(2.4)
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.4)
    section.header_distance = Cm(1.3)
    section.footer_distance = Cm(1.2)

    pg_num = OxmlElement("w:pgNumType")
    pg_num.set(qn("w:start"), "1")
    section._sectPr.append(pg_num)

    header = section.header
    header.is_linked_to_previous = False
    hp = header.paragraphs[0]
    hp.text = ""
    hp.paragraph_format.tab_stops.add_tab_stop(Cm(16.0), WD_TAB_ALIGNMENT.RIGHT)
    hp.paragraph_format.space_after = Pt(3)
    run = hp.add_run("武汉纺织大学 · 《时尚智能》课程论文")
    set_run_font(run, size=9, cn="宋体", color=(89, 89, 89))
    run = hp.add_run("\t基于预训练模型的服装检测与解析")
    set_run_font(run, size=9, cn="宋体", color=(89, 89, 89))
    border_paragraph(hp, color="BFBFBF", size=4, edges=("bottom",))

    footer = section.footer
    footer.is_linked_to_previous = False
    fp = footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = fp.add_run("第 ")
    set_run_font(r1, size=9, cn="宋体", color=(89, 89, 89))
    add_page_field(fp)
    r2 = fp.add_run(" 页")
    set_run_font(r2, size=9, cn="宋体", color=(89, 89, 89))


def add_title_block(doc: Document) -> None:
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(6)
    run = paragraph.add_run("基于预训练模型的时尚图像服装检测与解析演示系统")
    set_run_font(run, size=18, cn="黑体", bold=True)

    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_after = Pt(2)
    run = paragraph.add_run("杨宪彬，李毅恒")
    set_run_font(run, size=11.5, cn="宋体")

    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_after = Pt(2)
    run = paragraph.add_run("武汉纺织大学 计算机与人工智能学院　课程：时尚智能　指导教师：杨凯")
    set_run_font(run, size=9.8, cn="宋体", color=(89, 89, 89))

    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.space_after = Pt(6)
    border_paragraph(paragraph, color="D0D0D0", size=4, edges=("bottom",))


def add_abstract(doc: Document) -> None:
    abstract = (
        "时尚分析是计算机视觉与服装产业结合的重要方向，服装检测与服装解析分别回答“衣服在哪里”"
        "和“每个像素属于什么”的问题。本文依据《时尚智能：理论、技术及应用》第 3 章的内容，实现了一个"
        "不需要训练参数的演示系统：以 torchvision 提供的 Faster R-CNN（ResNet-50 FPN，COCO 预训练"
        "权重）定位图片中的人物与配饰，以 DeepLabV3（ResNet-50，COCO/VOC 预训练权重）生成像素级语义"
        "分割结果，再将检测框与人物区域掩码叠加到原图上。系统在 5 张不同风格的时尚图片上完成演示，"
        "输出检测图、分割图、叠加图和四联面板，并记录目标数、置信度、掩码占比和推理耗时。全部实验"
        "在 CPU 上完成，缓存权重后模型加载约 1.3 s，单张图片平均检测 1.99 s、分割 1.83 s。结果显示，"
        "5 张图片中的人物均被检出，街拍图中的手提包也被识别；但通用 COCO 权重缺乏衬衫、连衣裙等服装"
        "子类，DeepLabV3 在这些图片上只给出人物与背景，且出现了领带、行李箱等误检。本文进一步讨论了"
        "预训练模型在时尚领域的迁移边界、后处理与可视化的作用，以及使用服装专用数据和细粒度模型进行"
        "改进的方向。"
    )
    paragraph = add_rich_body(
        doc,
        [("摘要：", True, None), (abstract, False, None)],
        indent=False,
        size=10.6,
        space_after=3,
    )
    paragraph.paragraph_format.line_spacing = 1.35

    paragraph = add_rich_body(
        doc,
        [
            ("关键词：", True, None),
            (
                "时尚智能；服装检测；服装解析；Faster R-CNN；DeepLabV3；预训练模型",
                False,
                None,
            ),
        ],
        indent=False,
        size=10.6,
        space_after=8,
    )
    paragraph.paragraph_format.line_spacing = 1.35


def add_reference(doc: Document, text: str) -> None:
    paragraph = doc.add_paragraph()
    pf = paragraph.paragraph_format
    pf.left_indent = Cm(0.75)
    pf.first_line_indent = Cm(-0.75)
    pf.space_before = Pt(0)
    pf.space_after = Pt(2)
    pf.line_spacing = 1.25
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = paragraph.add_run(text)
    set_run_font(run, size=10.5, cn="宋体")


def build() -> Path:
    doc = setup_document()
    add_cover(doc)
    add_body_section(doc)
    add_title_block(doc)
    add_abstract(doc)

    # 1 引言 -----------------------------------------------------------------
    add_heading(doc, "1  引言", 1)
    body(
        doc,
        "服装是图像中最常见的前景对象之一，也是计算机视觉在消费、零售和社交场景中最早落地的对象"
        "之一。随着深度学习的推进，时尚分析逐渐从“给商品分一个类别”扩展到服装检测、服装解析、服装"
        "属性预测、时尚检索等更细粒度的任务[1]。这些任务看似分散，实际上都围绕着同一个问题展开："
        "如何让机器理解人的穿着。早期方法依赖人工特征和姿态先验，面对姿态变化、遮挡、复杂背景和庞大"
        "的服装类别时往往力不从心；深度学习的出现，使模型可以从数据中自动学习从边缘、纹理到语义的"
        "层次特征[2-3]。",
    )
    body(
        doc,
        "《时尚智能：理论、技术及应用》第 3 章把基础时尚智能技术分成服装检测与服装解析两条主线。"
        "服装检测关注“在哪里”，通常输出边界框、类别和置信度；服装解析关注“是什么”，需要给图像中的"
        "像素分配服装类别，可以理解为对人物穿着进行像素级分类[1]。课程材料给出了两类代表性模型的"
        "示例代码：Faster R-CNN 与 DeepLabV3。它们都在通用视觉数据集上做过预训练，因此即使没有专门的"
        "服装训练集，也可以较快搭起一个能运行、能展示的流程。这正好对应本课程论文题目所要求的"
        "“演示系统”：以预训练模型为核心，对若干张时尚图片进行检测和分割，并把结果可视化。",
    )
    body(
        doc,
        "需要先说明本系统的适用边界。Faster R-CNN 的 COCO 权重只认识 person、handbag、tie 等通用"
        "类别，并没有 T 恤、连衣裙、半身裙这样的细粒度服装类别；DeepLabV3 的 COCO/VOC 权重也只有"
        "21 个粗类别，其中与服装最接近的只有 person。因此，本文实现的“服装解析”更准确地说是"
        "“人物区域语义分割 + 服装相关配饰检测”的演示，它可以帮助理解检测和分割的差异，但不能"
        "等同于真正的服装解析。把这一限制讲清楚，比把人体掩码直接称作“服装分割”更有意义，也更能"
        "暴露通用预训练模型迁移到时尚领域的真实问题。",
    )
    body(
        doc,
        "本文的工作包括：梳理服装检测、服装解析与预训练迁移的相关概念；在 torchvision 的基础上实现"
        "一个可单图、可批量的检测与分割流程；在 5 张不同风格的时尚图片上生成真实结果，并统计目标数、"
        "置信度和人物掩码占比；结合可视化结果分析模型的有效性和误检来源；最后讨论使用服装专用数据集、"
        "更细粒度模型和工程化部署的改进方向。全文安排如下：第 2 节介绍相关技术，第 3 节说明系统实现，"
        "第 4 节展示并分析实验结果，第 5 节总结全文，最后给出成员分工和参考文献。",
    )

    # 2 相关技术介绍 -----------------------------------------------------------
    add_heading(doc, "2  相关技术介绍", 1)
    add_heading(doc, "2.1  服装检测", 2)
    body(
        doc,
        "服装检测的任务是判断图片中是否存在服装或与穿着相关的物体，并给出它们的位置。按照课程"
        "讲义的划分，基于边界框的检测以矩形框表示目标，常见方法可分为一阶段和二阶段两类：一阶段"
        "方法直接在特征图上回归类别和位置，代表有 YOLO、FCOS 等；二阶段方法先生成候选区域，再对"
        "候选区域分类和回归，代表是 R-CNN 系列[1]。本文采用 Faster R-CNN，它属于二阶段检测的"
        "经典代表。",
    )
    body(
        doc,
        "Faster R-CNN 的核心部件包括骨干网络、区域建议网络（RPN）、区域特征提取和检测头[4]。"
        "本文使用 ResNet-50 作为骨干，并加入 FPN 做多尺度特征融合[5]。RPN 在特征图的每个位置生成"
        "候选框，判断其是否包含目标并修正位置；随后 RoI 池化或 RoI Align 把不同大小的候选区域映射"
        "成固定尺寸的特征，分类头输出类别和置信度，回归头修正边界框，最后通过非极大值抑制（NMS）"
        "去除重叠框。与课程 PPT 中展示的一阶段示例相比，二阶段方法多了一次候选区域筛选，通常速度"
        "稍慢，但对较小目标和复杂背景往往更稳定。本文的模型在 COCO 数据集上预训练[7]，推理时只保留"
        "课程讲义列出的 7 个服装相关类别，即 person、backpack、umbrella、handbag、tie、suitcase 和 "
        "bottle。",
    )
    add_heading(doc, "2.2  服装解析", 2)
    body(
        doc,
        "服装解析是对图像中的服装、配件和人体区域做像素级理解。与检测框不同，解析结果需要说明"
        "每个像素属于 T 恤、短裤、裙子还是背景，因而更接近语义分割或实例分割。课程讲义指出，服装"
        "解析的难点不仅在于姿态和外观变化，还在于服装类别内部的差异可能大于类别之间的差异，例如"
        "西装裤和羊毛衫、长袜和紧身衣之间的边界并不总是清晰[1]。传统方法常用超像素、条件随机场"
        "（CRF）和人体姿态先验来约束标签，深度学习方法则直接学习像素级特征[9]。",
    )
    body(
        doc,
        "本文使用 DeepLabV3 完成语义分割[6]。DeepLabV3 在传统卷积中引入空洞卷积，在不显著降低"
        "特征图分辨率的情况下扩大感受野，并通过空洞空间金字塔池化（ASPP）聚合不同尺度的上下文。"
        "它的输出是每个像素在全部类别上的得分，取最大得分对应的类别即可得到分割图。torchvision 的"
        " DeepLabV3 ResNet-50 权重采用 COCO 训练、VOC 的 21 类标签，包含背景、人物、车辆、动物、"
        "家具等通用类别，没有服装子类。因此，本文输出的分割图主要用于展示“像素级区域”和“人物掩码”"
        "的概念，不能直接承担课程中真正的服装类别解析任务。",
    )
    add_heading(doc, "2.3  预训练模型与迁移", 2)
    body(
        doc,
        "预训练模型先在 ImageNet、COCO 等大规模数据上学习通用视觉表示，再迁移到下游任务。对于"
        "课程演示来说，这种方式有三个直接好处：第一，不需要准备大规模服装标注数据；第二，模型"
        "已经具备较强的边缘、纹理和物体级特征；第三，可以快速把精力放在任务理解、流程搭建和结果"
        "分析上。本文没有对模型做任何微调，只使用了 torchvision 提供的默认权重[10]。Faster R-CNN "
        "与 DeepLabV3 的参数量分别约为 4176 万和 3964 万，对应权重文件约 159.7 MB 和 160.5 MB。",
    )
    body(
        doc,
        "预训练也带来明显的领域差异。COCO 的检测类别主要是通用物体，服装在这些类别中只以 person "
        "和若干配饰的形式出现；VOC 的 21 类中也没有服装细分标签。因此，本系统可以较为稳定地找到"
        "“人”，却无法回答“她穿的是毛衣还是衬衫”。这正是需要服装专用数据集（如 DeepFashion[8]）"
        "和细粒度模型的原因。本文把这个限制作为结果分析的一部分，而不是把通用模型的输出包装成"
        "专业的服装解析结论。",
    )

    # 3 系统实现 ---------------------------------------------------------------
    add_heading(doc, "3  系统实现", 1)
    add_heading(doc, "3.1  运行环境与项目结构", 2)
    body(
        doc,
        "系统在 Windows 11 家庭版上开发，Python 版本为 3.14.2，PyTorch 为 2.15.0+cpu，torchvision "
        "为 0.29.2+cpu。机器没有 CUDA 设备，CPU 为 AMD Ryzen 7 8845H，推理时使用 8 个 CPU 线程；"
        "因此本文的所有耗时都来自 CPU，不能直接代表 GPU 环境的速度。项目中保留了 requirements.txt、"
        "examples/、results/ 和 docs/ 等目录，具体模块职责见表 1。",
    )
    add_table(
        doc,
        ["文件或目录", "主要职责"],
        [
            ["src/fashion_core.py", "加载预训练模型，完成检测、分割、后处理和可视化"],
            ["src/run_demo.py", "命令行演示入口，支持单图和目录批量处理"],
            ["src/make_report_assets.py", "生成流程图、统计图和输入/结果拼图"],
            ["src/build_paper.py", "生成本课程论文 DOCX"],
            ["src/build_slides.py", "生成答辩 PPTX"],
            ["src/check_project.py", "检查论文、PPT、图片和 README 的完整性"],
            ["examples/", "5 张演示图片及清单，最长边统一为 1600 像素"],
            ["results/", "模型输出的图片、统计文件与报告素材"],
            ["docs/", "课程论文、答辩 PPT、PDF 和校徽"],
        ],
        [5.0, 10.6],
        caption="表 1  项目主要文件与职责",
        font_size=8.8,
    )
    body(
        doc,
        "项目采用“核心推理模块 + 命令行入口 + 报告生成脚本”的组织方式。核心模块不依赖命令行，"
        "因此写论文、做 PPT 时可以复用同一套推理结果；命令行入口只负责解析参数、遍历图片和写汇总"
        "文件；报告脚本集中处理排版，避免把文档生成逻辑混进推理代码。",
    )

    add_heading(doc, "3.2  模型加载与预处理", 2)
    body(
        doc,
        "系统在启动时加载两个模型。检测模型使用 Faster R-CNN ResNet-50 FPN 的 COCO 默认权重，"
        "分割模型使用 DeepLabV3 ResNet-50 的 COCO/VOC 默认权重；两个模型都切换到 eval() 模式，"
        "推理过程放在 torch.inference_mode() 中，以减少不必要的梯度和内存开销。由于模型权重不随"
        "仓库提交，第一次运行会自动从 PyTorch 模型库下载；缓存后再次运行只需加载本地权重。",
    )
    add_code_block(
        doc,
        'detector = fasterrcnn_resnet50_fpn(\n'
        '    weights=FasterRCNN_ResNet50_FPN_Weights.DEFAULT)\n'
        'segmenter = deeplabv3_resnet50(\n'
        '    weights=DeepLabV3_ResNet50_Weights.DEFAULT)\n'
        'detector.eval()\n'
        'segmenter.eval()',
        caption="代码 1  预训练模型加载（节选）",
    )
    body(
        doc,
        "输入图片先经过 ImageOps.exif_transpose 校正方向并统一转为 RGB，再把最长边缩放到不超过"
        " 1600 像素。这样做一方面控制 CPU 推理时间，另一方面保持长宽比例，不会把人物拉变形。检测"
        "模型接收 [0, 1] 范围的 RGB 张量，内部完成缩放和归一化；分割模型使用 torchvision 权重自带的"
        "预处理，短边缩放到 520 像素，并按 ImageNet 的均值、标准差做归一化。两个模型看到的是同一张"
        "图，但各自的内部输入分辨率不同。",
    )

    add_heading(doc, "3.3  推理与后处理", 2)
    body(
        doc,
        "检测阶段先得到所有候选框的坐标、类别和置信度，然后按置信度阈值过滤，再按课程讲义列出的"
        " 7 个服装相关类别过滤。默认阈值取 0.5，与课程 PPT 示例中的设置一致；这个阈值可以在命令行"
        "里调整。实际观察发现，Faster R-CNN 有时会对同一个人输出一个全身框和一个躯干框，两者类别"
        "相同、小框几乎完全落在大框内部，但标准 NMS 按 IoU 计算时可能不会把它们合并。为此，代码"
        "额外增加了同类别嵌套框合并：如果两个同类别框的交集占较小框面积的比例超过 0.8，就保留"
        "置信度较高的那个。这个处理只在同类内部进行，不会把不同配饰相互抑制。",
    )
    body(
        doc,
        "分割阶段取 DeepLabV3 输出在每个像素上的最大类别，得到与原图对应的 21 类掩码。模型在小"
        "分辨率上输出的掩码会先用最近邻插值恢复到原图大小，再统计每个类别的像素占比。本文所说的"
        "“人物掩码占比”就是 person 类像素数除以图像总像素数。该指标可以粗略反映人物在画面中占据的"
        "面积，但它不等同于分割精度：它没有与人工标注比较，也不能说明服装类别是否正确。",
    )

    add_heading(doc, "3.4  可视化与演示方式", 2)
    body(
        doc,
        "系统为每个输入图片保存四类图片：检测图在检测框上叠加类别和置信度；分割图用固定配色显示"
        "语义类别，并在右侧列出非背景类别及像素占比；叠加图把 person 掩码以半透明青绿色铺在原图上，"
        "同时保留检测框；四联面板按“原图—检测—分割—叠加”的顺序排成 2×2，便于在论文和 PPT 中引用。"
        "为避免标签互相遮挡，绘制框标签时会记录已占用的矩形，并在上下方向寻找空位。",
    )
    body(
        doc,
        "演示入口是一条命令：",
    )
    add_code_block(
        doc,
        "python src/run_demo.py --input examples --output results",
        caption="代码 2  批量演示命令",
    )
    body(
        doc,
        "单张图片也可以把 --input 指向 examples/ 下的某个文件。程序会把检测结果、分割结果和叠加结果"
        "写到 results/，同时生成 summary.json 和 summary.csv，记录类别、置信度、掩码占比与耗时。"
        "为了验证流程，本文最终运行了 5 张图片；相关统计和图片见第 4 节。系统流程如图 1 所示。",
    )
    add_figure(
        doc,
        RESULTS / "fig_pipeline.png",
        15.3,
        "图 1  基于预训练模型的时尚图像检测与解析流程",
    )

    # 4 演示结果与分析 ---------------------------------------------------------
    add_heading(doc, "4  演示结果与分析", 1)
    add_heading(doc, "4.1  演示设置", 2)
    body(
        doc,
        "演示图片取自课程提供的 Fashion images 10 数据集，共 5 张，覆盖城市街拍和白底棚拍两种"
        "场景，既有近景上衣，也有全身连衣裙。为了让结果具有可比性，所有图片都统一处理为 RGB、最长"
        "边不超过 1600 像素，并使用相同的置信度阈值 0.5 和相同的 CPU 推理环境。图片信息见表 2，"
        "输入图与检测、分割叠加结果的对照见图 2。",
    )
    add_table(
        doc,
        ["编号", "风格说明", "主要服装/配饰", "来源类别"],
        [
            ["01", "城市街拍，复杂背景", "短裤、手提包", "Shorts"],
            ["02", "白底棚拍，近景", "印花针织上衣", "Sweater"],
            ["03", "白底棚拍，近景", "蕾丝连体短裤", "Romper"],
            ["04", "白底棚拍，全身", "格纹连衣裙", "Dress"],
            ["05", "白底棚拍，全身", "渐变抹胸长裙", "Dress"],
        ],
        [1.2, 5.5, 5.0, 4.0],
        caption="表 2  五张演示图片",
        font_size=9.0,
    )
    add_figure(
        doc,
        RESULTS / "fig_contact_sheet.png",
        15.0,
        "图 2  五张图片的输入（上）与检测、分割叠加结果（下）",
    )
    body(
        doc,
        "需要强调的是，这 5 张图片是课程演示样本，不是正式的测试集。图片的原始类别来自数据集目录，"
        "仅用于描述图片来源；本文没有把目录标签当作检测框或像素级真值，因此第 4 节的结果以目视检查、"
        "目标计数、置信度和掩码占比为主，不计算 AP、mIoU 等需要真值的指标。",
    )

    add_heading(doc, "4.2  检测结果", 2)
    body(
        doc,
        "在阈值 0.5 下，5 张图片共保留 9 个检测结果：person 5 个、tie 2 个、handbag 1 个、"
        "suitcase 1 个。5 张图都检出了人物，且 person 的置信度均为 1.00；街拍图中的蓝色手提包被"
        "以 0.88 的置信度检出。人物框与人物掩码大致对齐，能够覆盖从头部到脚部的范围。与课程 PPT 中"
        "“仅保留服装相关类别”的过滤方式相比，本文复用类别清单的同时增加了嵌套框合并，因此 01 号图"
        "中原本重复出现的人物躯干框不会重复显示。",
    )
    body(
        doc,
        "检测结果中也存在明显的误检。02 号图和 03 号图分别出现了一个 tie 框，置信度为 0.65 和"
        "0.84；01 号图在手提包附近出现了一个 suitcase 框，置信度为 0.55。目视检查表明，这两件衣服"
        "并没有领带，手提包也不是行李箱。误检的原因可能与 COCO 中 tie、suitcase 与人物、深色织物、"
        "包状物体的视觉相似性有关：上衣的纵向花纹和连体短裤的版型被模型当成了领带，手提包与行李箱"
        "的轮廓和颜色又比较接近。另外，通用模型没有“上衣”“连衣裙”等服装细类，所有衣服只能被"
        "“人物”框间接覆盖，这也是检测结果看起来“只找到一个框”的原因。",
    )
    add_table(
        doc,
        ["图片", "检测结果（类别: 置信度）", "人物掩码占比", "检测/s", "分割/s"],
        [
            ["01 街拍短裤", "person:1.00, handbag:0.88, suitcase:0.55", "15.7%", "2.10", "2.10"],
            ["02 印花针织上衣", "person:1.00, tie:0.65", "44.0%", "2.15", "1.98"],
            ["03 蕾丝连体短裤", "person:1.00, tie:0.84", "45.6%", "2.16", "2.01"],
            ["04 格纹连衣裙", "person:1.00", "17.7%", "1.90", "1.65"],
            ["05 抹胸长裙", "person:1.00", "17.7%", "1.63", "1.41"],
        ],
        [3.0, 6.0, 2.4, 2.1, 2.1],
        caption="表 3  五张图片的检测与分割统计",
        font_size=8.3,
    )
    body(
        doc,
        "从逐图结果看，05 号图只保留一个 person 框，检测置信度满分但模型并没有给出“抹胸长裙”"
        "这一类别；04 号图同样只有 person，说明模型对全身服装图的输出高度依赖人物检测。02、03 号"
        "近景图的领带框都落在上衣区域，提示模型把领带这种“窄长、位于躯干前部”的先验迁移到了服装"
        "纹理上。这些错误不是代码层面的错误，而是预训练类别体系和服装域之间的错位。",
    )

    add_heading(doc, "4.3  分割结果", 2)
    body(
        doc,
        "DeepLabV3 在 5 张图片上都只识别出了背景和人物两类，没有出现其他非背景类别。人物掩码"
        "面积占比分别为 15.7%、44.0%、45.6%、17.7% 和 17.7%，平均为 28.1%。02、03 号是近景，人物"
        "占据画面的比例接近一半；01、04、05 号是全身图，人物占比较低。这个结果与构图直观一致，说明"
        "模型确实在按“人”这一类别工作。",
    )
    add_figure(
        doc,
        RESULTS / "04_studio_dress_panel.png",
        9.6,
        "图 3  单张图片的检测、分割与叠加示例（04 格纹连衣裙）",
    )
    body(
        doc,
        "图 3 展示了 04 号图的四联结果：原图中的人被 Faster R-CNN 用 person 框完整包围，DeepLabV3 "
        "的掩码覆盖了人物的整体轮廓，叠加图把两者放在同一张图上。由于背景是白色，掩码边界在鞋子、"
        "手臂等位置比较清楚；同时也能看到，掩码没有把衣服和皮肤分开，这正是通用分割与服装解析之间"
        "的差距。",
    )
    body(
        doc,
        "但人物掩码并不等于服装解析。青绿色区域把头发、皮肤、衣服、鞋子和包都包括在内，它回答的是"
        "“哪里是人”，而不是“哪里是毛衣”“哪里是半身裙”。此外，DeepLabV3 的权重只在 VOC 的 21 类"
        "上训练，论文前面提到的服装子类在这里根本没有对应的输出通道。因此，本文不把“人物掩码占"
        "比”解释为服装面积，也不把分割结果当作服装类别的识别结果；它的价值在于展示像素级区域的"
        "生成与可视化，以及为后续的服装专用模型做铺垫。",
    )

    add_heading(doc, "4.4  性能与可用性", 2)
    body(
        doc,
        "在本机 CPU 上，5 张图片的检测耗时合计约 9.9 s，分割耗时合计约 9.1 s，两者合计约 19.1 s；"
        "单张图片平均检测 1.99 s、分割 1.83 s，单张合计约 3.82 s。缓存权重后模型加载约 1.3 s；"
        "首次运行需要从 PyTorch 模型库下载两个权重文件，本次首次运行连同下载和加载共约 71.6 s，"
        "后续直接使用本地缓存。相关统计见图 4。",
    )
    add_figure(
        doc,
        RESULTS / "fig_statistics.png",
        14.6,
        "图 4  五张图片的检测类别、人物掩码占比、推理耗时与检测置信度统计",
    )
    body(
        doc,
        "从可用性看，这个速度足以支撑若干张图片的课程演示和离线批处理，但达不到严格意义上的实时"
        "交互。模型本身参数较多，CPU 推理需要约 3.8 s/张；如果换到 GPU，延迟会明显下降，代码也已"
        "保留自动选择设备的能力。系统把结果保存为 PNG、JSON 和 CSV，既可以在课堂上打开图片，也可以"
        "直接作为论文和 PPT 的素材。由于没有训练过程，整个演示的复现成本很低，主要时间花在第一次"
        "下载权重上。",
    )

    add_heading(doc, "4.5  优点、不足与改进", 2)
    body(
        doc,
        "本系统的主要优点是：完全使用预训练模型，无需服装标注数据；人脸、服装、配饰等对象的"
        "检测框和像素级区域可以同时输出；命令行支持单图和批量，输出结构清晰；关键模块解耦，便于"
        "替换模型或把结果接入其他界面。对课程学习而言，它把 PPT 中的检测与分割原理变成了可以运行、"
        "可以检查、可以讨论的流程，也让人直观看到通用模型在专业领域的边界。",
    )
    add_bullet(
        doc,
        "类别体系不匹配。Faster R-CNN 只有 person、tie、handbag 等粗类别，DeepLabV3 只有 21 个"
        "VOC 类别，无法给出 T 恤、衬衫、半身裙等服装子类。",
    )
    add_bullet(
        doc,
        "误检与漏检。领带、行李箱等误检来自跨域外观相似；小目标、遮挡和复杂背景下的漏检虽然"
        "在本次 5 张图上不明显，但仍是通用检测器的常见问题。",
    )
    add_bullet(
        doc,
        "评价不充分。没有人工标注框和像素标签，因此只能报告目标数、置信度和掩码占比，不能给出"
        "AP、mIoU 等严格的精度指标；5 张图片也不足以支撑统计显著性结论。",
    )
    add_bullet(
        doc,
        "交互和部署形式有限。系统目前是命令行程序，没有图形界面；CPU 推理速度对实时交互仍偏慢，"
        "模型权重也需要首次联网下载。",
    )
    body(
        doc,
        "针对这些问题，可以从四个方向改进。第一，使用服装专用数据集和标签体系，例如 DeepFashion、"
        "Fashionpedia 或 ModaNet，对检测头或分割头做微调，让模型具备服装子类；第二，尝试 Mask R-CNN、"
        "DeepLabV3+ 等实例级或更强解码器模型，把人物、上衣、下装和配饰分开；第三，引入关键点、属性"
        "预测和姿态信息，把检测、解析和属性识别串成更完整的时尚理解流程；第四，在工程上增加"
        "Gradio/Web 界面、批量队列、ONNX 或量化部署，并补齐标注与评价流程。对课程演示而言，"
        "先用通用预训练模型跑通流程、再用服装专用数据迭代，是比较自然的学习路径。",
    )

    # 5 总结 -------------------------------------------------------------------
    add_heading(doc, "5  总结", 1)
    body(
        doc,
        "本文围绕课程第 3 章的服装检测与服装解析，实现了一个基于 Faster R-CNN 和 DeepLabV3 的"
        "时尚图像检测、分割与可视化演示系统。系统在 5 张不同风格的图片上生成了检测框、语义分割掩码"
        "和叠加结果，并记录了类别、置信度、掩码占比和 CPU 推理耗时。实验表明，预训练模型可以快速"
        "搭建一个可运行的演示流程：5 张图片的人物都被检出，街拍中的手提包也被识别；但模型对服装"
        "细类没有输出，人物掩码也只解决了“人物在哪里”，并不能替代真正的服装解析。",
    )
    body(
        doc,
        "这次实践最重要的收获，是认识到“能跑通”和“能解释”之间的距离。检测、分割、后处理、可视化"
        "看似都是工程步骤，但每一步都会影响最终结果：阈值的选取会改变误检数量，类别过滤决定系统"
        "“认识”什么，掩码的叠加方式会影响读者对结果的判断，评价指标的选择则决定我们能否诚实地"
        "说明系统能力。课程 PPT 中的模型和代码示例提供了起点，真正把这些概念串起来，还需要理解"
        "数据、模型和任务之间的关系。",
    )
    body(
        doc,
        "后续如果继续完善，我会优先考虑服装专用数据和细粒度标签，把“人物掩码”升级为真正的服装"
        "类别掩码；同时补充人工标注和定量评价，避免只凭几张图判断模型好坏。在工程层面，可以增加"
        "Web 演示界面和 GPU/ONNX 推理，让系统更接近课堂之外的实际使用场景。",
    )

    # 6 成员分工 ---------------------------------------------------------------
    add_heading(doc, "6  成员分工", 1)
    body(
        doc,
        "本课程论文由杨宪彬和李毅恒共同完成，主要分工如表 4 所示。",
    )
    add_table(
        doc,
        ["成员", "主要分工"],
        [
            [
                "杨宪彬\n（2404300128）",
                "选题分析、技术路线设计、模型调用与推理管线、可视化与结果统计、论文第 1～4 章及实验部分",
            ],
            [
                "李毅恒\n（2404300124）",
                "文献检索与整理、相关技术章节资料核对、结果复核、答辩 PPT 制作与讲稿准备",
            ],
        ],
        [4.4, 11.2],
        caption="表 4  团队成员分工",
        font_size=9.2,
        first_col_left=False,
    )

    # 参考文献 -----------------------------------------------------------------
    add_heading(doc, "参考文献", 1, new_page=True)
    references = [
        "[1] 杨凯. 时尚智能：理论、技术及应用[Z]. 武汉: 武汉纺织大学计算机与人工智能学院, 2026.",
        "[2] GOODFELLOW I, BENGIO Y, COURVILLE A. Deep learning[M]. Cambridge, MA: MIT Press, 2016.",
        "[3] LECUN Y, BENGIO Y, HINTON G. Deep learning[J]. Nature, 2015, 521(7553): 436-444.",
        "[4] REN S, HE K, GIRSHICK R, et al. Faster R-CNN: towards real-time object detection with "
        "region proposal networks[J]. IEEE Transactions on Pattern Analysis and Machine Intelligence, "
        "2017, 39(6): 1137-1149.",
        "[5] HE K, ZHANG X, REN S, et al. Deep residual learning for image recognition[C]//Proceedings "
        "of the IEEE Conference on Computer Vision and Pattern Recognition. 2016: 770-778.",
        "[6] CHEN L C, PAPANDREOU G, SCHROFF F, et al. Rethinking atrous convolution for semantic image "
        "segmentation[EB/OL]. arXiv:1706.05587, 2017.",
        "[7] LIN T Y, MAIRE M, BELONGIE S, et al. Microsoft COCO: common objects in context[C]//"
        "Computer Vision – ECCV 2014. Cham: Springer, 2014: 740-755.",
        "[8] LIU Z, LUO P, QIU S, et al. DeepFashion: powering robust clothes recognition and retrieval "
        "with rich annotations[C]//Proceedings of the IEEE Conference on Computer Vision and Pattern "
        "Recognition. 2016: 1096-1104.",
        "[9] YAMAGUCHI K, KIAPOUR M H, ORTIZ L E, et al. Parsing clothing in fashion photographs[C]//"
        "2012 IEEE Conference on Computer Vision and Pattern Recognition. 2012: 3570-3577.",
        "[10] PASZKE A, GROSS S, MASSA F, et al. PyTorch: an imperative style, high-performance deep "
        "learning library[C]//Advances in Neural Information Processing Systems 32. 2019: 8024-8035.",
    ]
    for reference in references:
        add_reference(doc, reference)

    set_update_fields(doc)
    DOCS.mkdir(parents=True, exist_ok=True)
    doc.save(EDOCX)
    return EDOCX


if __name__ == "__main__":
    output = build()
    print(f"已生成：{output}")
