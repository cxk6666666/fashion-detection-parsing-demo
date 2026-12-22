# -*- coding: utf-8 -*-
"""课程交付物确定性检查：不重新运行模型，只检查已有成果。"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path

from docx import Document
from pptx import Presentation

PROJECT = Path(__file__).resolve().parents[1]
DOCS = PROJECT / "docs"
RESULTS = PROJECT / "results"
EXAMPLES = PROJECT / "examples"

REQUIRED_FILES = [
    "README.md",
    "requirements.txt",
    "examples/manifest.json",
    "docs/时尚智能课程论文.docx",
    "docs/时尚智能课程论文.pdf",
    "docs/时尚智能课程论文答辩.pptx",
    "docs/university_logo.png",
    "src/fashion_core.py",
    "src/run_demo.py",
    "src/make_report_assets.py",
    "src/build_paper.py",
    "src/build_slides.py",
]

REQUIRED_SECTIONS = [
    "摘要：",
    "关键词：",
    "1  引言",
    "2  相关技术介绍",
    "3  系统实现",
    "4  演示结果与分析",
    "5  总结",
    "6  成员分工",
    "参考文献",
]


def cjk_count(text: str) -> int:
    return len(re.findall(r"[\u4e00-\u9fff]", text))


def check() -> bool:
    errors: list[str] = []
    checks: list[tuple[str, bool, str]] = []

    def add(
        name: str,
        condition: bool,
        detail: str = "",
        pass_detail: str = "",
    ) -> None:
        checks.append((name, bool(condition), pass_detail if condition else detail))
        if not condition:
            errors.append(f"{name}：{detail}")

    for relative in REQUIRED_FILES:
        path = PROJECT / relative
        add(f"文件存在 {relative}", path.exists() and path.stat().st_size > 0, "文件缺失或为空")

    summary = json.loads((RESULTS / "summary.json").read_text(encoding="utf-8"))
    images = summary["images"]
    add("示例图片数", len(images) == 5, f"实际 {len(images)} 张", f"{len(images)} 张")
    add(
        "记录使用的设备",
        summary["config"].get("device") == "cpu",
        str(summary["config"].get("device")),
        str(summary["config"].get("device")),
    )
    for item in images:
        for key, filename in item["outputs"].items():
            path = RESULTS / filename
            add(
                f"输出 {filename}",
                path.exists() and path.stat().st_size > 0,
                f"{key} 输出缺失",
            )
    for name in ["fig_pipeline.png", "fig_contact_sheet.png", "fig_statistics.png"]:
        path = RESULTS / name
        add(f"报告图 {name}", path.exists() and path.stat().st_size > 0, "图缺失")

    # 论文 ------------------------------------------------------------------
    paper = Document(DOCS / "时尚智能课程论文.docx")
    paragraphs = [paragraph.text for paragraph in paper.paragraphs]
    text = "\n".join(paragraphs)
    table_text = "\n".join(
        cell.text
        for table in paper.tables
        for row in table.rows
        for cell in row.cells
    )
    document_text = text + "\n" + table_text
    add(
        "论文汉字数",
        cjk_count(text) >= 3500,
        f"实际 {cjk_count(text)}（要求 ≥ 3500）",
        f"{cjk_count(text)} 个汉字",
    )
    for section in REQUIRED_SECTIONS:
        add(f"论文包含 {section}", any(section in paragraph for paragraph in paragraphs), "章节缺失")
    for name in ("杨宪彬", "李毅恒"):
        add(f"论文包含成员 {name}", name in document_text, "作者姓名缺失")
    add("论文包含第二成员学号", "2404300124" in document_text, "第二成员学号缺失")
    add("论文无待补占位符", "待补" not in document_text, "仍有待补占位符")
    reference_count = sum(1 for paragraph in paragraphs if re.match(r"^\[\d+\]", paragraph.strip()))
    add(
        "参考文献不少于 6 篇",
        reference_count >= 6,
        f"实际 {reference_count} 篇",
        f"{reference_count} 篇",
    )
    add(
        "论文含 5 张插图",
        len(paper.inline_shapes) >= 5,
        f"实际 {len(paper.inline_shapes)}",
        f"{len(paper.inline_shapes)} 张",
    )
    add(
        "论文含 4 个以上表格",
        len(paper.tables) >= 4,
        f"实际 {len(paper.tables)}",
        f"{len(paper.tables)} 个",
    )
    for figure in ["图 1", "图 2", "图 3", "图 4"]:
        add(f"论文含 {figure}", figure in text, "图题缺失")

    pdf_path = DOCS / "时尚智能课程论文.pdf"
    if pdf_path.exists():
        signature = pdf_path.read_bytes()[:5]
        add("PDF 文件头", signature == b"%PDF-", repr(signature))

    # 答辩 PPT ----------------------------------------------------------------
    presentation = Presentation(DOCS / "时尚智能课程论文答辩.pptx")
    slides = list(presentation.slides)
    add(
        "PPT 页数 8–12",
        8 <= len(slides) <= 12,
        f"实际 {len(slides)}",
        f"{len(slides)} 页",
    )
    slide_texts: list[str] = []
    notes_texts: list[str] = []
    for slide in slides:
        texts = []
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False):
                texts.append(shape.text_frame.text)
        slide_texts.append("\n".join(texts))
        notes_texts.append(slide.notes_slide.notes_text_frame.text)
    all_slides = "\n".join(slide_texts)
    for topic in ["选题", "关键实现", "技术路线", "多图结果", "总结", "参考文献"]:
        add(f"PPT 覆盖 {topic}", topic in all_slides, "主题缺失")
    add("PPT 包含成员姓名", all(name in all_slides for name in ("杨宪彬", "李毅恒")), "成员姓名缺失")
    add("PPT 无待补占位符", "待补" not in all_slides, "仍有待补占位符")
    add("PPT 每页都有讲稿备注", all(note.strip() for note in notes_texts), "存在空备注")
    note_chars = cjk_count("\n".join(notes_texts))
    add(
        "PPT 讲稿篇幅",
        600 <= note_chars <= 2200,
        f"实际 {note_chars} 个汉字（建议 600～2200）",
        f"{note_chars} 个汉字",
    )
    slide_notes_minutes = note_chars / 220
    checks.append(
        (
            "PPT 备注估算时长",
            True,
            f"{note_chars} 个汉字，约 {slide_notes_minutes:.1f} 分钟（按 220 字/分钟）",
        )
    )

    # README ------------------------------------------------------------------
    readme = (PROJECT / "README.md").read_text(encoding="utf-8")
    for keyword in ["安装", "运行", "结果", "requirements.txt", "Faster R-CNN", "DeepLabV3"]:
        add(f"README 含 {keyword}", keyword in readme, "关键字缺失")
    add("README 嵌入结果图", "results/fig_contact_sheet.png" in readme, "缺少结果截图引用")
    add("README 包含成员姓名", all(name in readme for name in ("杨宪彬", "李毅恒")), "成员姓名缺失")

    print("=" * 72)
    print("项目检查结果")
    print("=" * 72)
    for name, passed, detail in checks:
        mark = "PASS" if passed else "FAIL"
        line = f"[{mark}] {name}"
        if detail:
            line += f"  ({detail})"
        print(line)
    print("-" * 72)
    print(f"检查项：{len(checks)}，失败：{len(errors)}")
    if errors:
        print("未通过项：")
        for error in errors:
            print(" -", error)
        return False
    print("全部通过。")
    return True


if __name__ == "__main__":
    raise SystemExit(0 if check() else 1)
