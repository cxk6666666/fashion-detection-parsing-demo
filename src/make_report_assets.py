# -*- coding: utf-8 -*-
"""根据真实推理结果生成论文和答辩 PPT 使用的公共素材。"""

from __future__ import annotations

import json
import random
from pathlib import Path

import matplotlib

matplotlib.use("Agg")

import matplotlib.pyplot as plt
from matplotlib.patches import FancyArrowPatch, FancyBboxPatch
from PIL import Image, ImageDraw, ImageFont, ImageOps

PROJECT = Path(__file__).resolve().parents[1]
RESULTS = PROJECT / "results"
EXAMPLES = PROJECT / "examples"
SUMMARY = json.loads((RESULTS / "summary.json").read_text(encoding="utf-8"))
MANIFEST = json.loads(
    (EXAMPLES / "manifest.json").read_text(encoding="utf-8")
)
ITEMS = {item["id"]: item for item in MANIFEST["items"]}

LABEL_CN = {
    "person": "人物",
    "backpack": "背包",
    "umbrella": "雨伞",
    "handbag": "手提包",
    "tie": "领带",
    "suitcase": "行李箱",
    "bottle": "瓶子",
}
LABEL_COLOR = {
    "person": "#D63654",
    "handbag": "#1FA090",
    "tie": "#6A994E",
    "suitcase": "#5C7CFA",
    "backpack": "#F4A261",
    "umbrella": "#7B61FF",
    "bottle": "#8D6E63",
}

CREAM = "#F7F4EE"
INK = "#22313F"
BERRY = "#B5495B"
TEAL = "#2A9D8F"
MUTED = "#6B7280"


# ---------------------------------------------------------------------------
# 中文字体
# ---------------------------------------------------------------------------
FONT_CANDIDATES = [
    Path(r"C:\Windows\Fonts\msyh.ttc"),
    Path(r"C:\Windows\Fonts\simhei.ttf"),
    Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"),
    Path("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"),
]


def find_font_path() -> Path | None:
    for candidate in FONT_CANDIDATES:
        if candidate.exists():
            return candidate
    return None


CJK_FONT = find_font_path()


def cjk_font(size: int, bold: bool = False):
    if CJK_FONT is not None:
        if bold and Path(r"C:\Windows\Fonts\msyhbd.ttc").exists():
            return ImageFont.truetype(r"C:\Windows\Fonts\msyhbd.ttc", size)
        return ImageFont.truetype(str(CJK_FONT), size)
    try:
        return ImageFont.load_default(size=size)
    except TypeError:
        return ImageFont.load_default()


plt.rcParams["font.sans-serif"] = [
    "Microsoft YaHei",
    "SimHei",
    "Noto Sans CJK SC",
    "DejaVu Sans",
]
plt.rcParams["axes.unicode_minus"] = False


# ---------------------------------------------------------------------------
# 系统流程图
# ---------------------------------------------------------------------------
def add_box(ax, xy, width, height, title, lines, face, edge, text_color=INK):
    box = FancyBboxPatch(
        xy,
        width,
        height,
        boxstyle="round,pad=0.6,rounding_size=1.2",
        linewidth=1.5,
        edgecolor=edge,
        facecolor=face,
        zorder=2,
    )
    ax.add_patch(box)
    x, y = xy
    ax.text(
        x + width / 2,
        y + height * 0.68,
        title,
        ha="center",
        va="center",
        fontsize=12.5,
        fontweight="bold",
        color=text_color,
        zorder=3,
    )
    ax.text(
        x + width / 2,
        y + height * 0.32,
        lines,
        ha="center",
        va="center",
        fontsize=9.8,
        color=text_color,
        linespacing=1.25,
        zorder=3,
    )


def arrow(ax, start, end, rad=0.0, color=MUTED):
    ax.add_patch(
        FancyArrowPatch(
            start,
            end,
            arrowstyle="-|>",
            mutation_scale=15,
            linewidth=1.6,
            color=color,
            connectionstyle=f"arc3,rad={rad}",
            zorder=1,
        )
    )


def make_pipeline() -> Path:
    fig, ax = plt.subplots(figsize=(16, 7.6), facecolor=CREAM)
    ax.set_facecolor(CREAM)
    ax.set_xlim(0, 180)
    ax.set_ylim(0, 86)
    ax.axis("off")

    ax.text(
        90,
        80,
        "基于预训练模型的时尚图像检测与解析流程",
        ha="center",
        va="center",
        fontsize=20,
        fontweight="bold",
        color=INK,
    )
    ax.text(
        90,
        74.5,
        "Faster R-CNN 负责定位，DeepLabV3 负责像素级区域，最后统一可视化",
        ha="center",
        va="center",
        fontsize=11,
        color=MUTED,
    )

    add_box(
        ax,
        (5, 34),
        24,
        21,
        "输入图片",
        "5 张不同风格\nRGB / EXIF 校正",
        "#E8F1F1",
        "#8AB6BA",
    )
    add_box(
        ax,
        (39, 34),
        29,
        21,
        "预处理",
        "最长边 ≤ 1600\n等比缩放 / 转 RGB",
        "#E8F1F1",
        "#8AB6BA",
    )
    add_box(
        ax,
        (78, 50),
        30,
        16,
        "Faster R-CNN",
        "ResNet-50 FPN\nCOCO 预训练",
        "#FBE8ED",
        "#D6A2AE",
    )
    add_box(
        ax,
        (78, 12),
        30,
        16,
        "DeepLabV3",
        "ResNet-50\nCOCO/VOC 预训练",
        "#E5F4F1",
        "#8FC4BA",
    )
    add_box(
        ax,
        (119, 50),
        28,
        16,
        "检测后处理",
        "阈值 0.5\n服装相关类别过滤",
        "#FBE8ED",
        "#D6A2AE",
    )
    add_box(
        ax,
        (119, 12),
        28,
        16,
        "分割后处理",
        "上采样到原图\n提取人物区域",
        "#E5F4F1",
        "#8FC4BA",
    )
    add_box(
        ax,
        (153, 32),
        22,
        22,
        "融合与输出",
        "框 + 掩码\n绘制 4 类图片\n写入统计 JSON",
        "#EFE9F7",
        "#B5A5D4",
    )

    arrow(ax, (30, 44.5), (38, 44.5))
    arrow(ax, (68, 51), (77, 56), rad=-0.1)
    arrow(ax, (68, 38), (77, 30), rad=0.1)
    arrow(ax, (108, 58), (118, 58))
    arrow(ax, (108, 20), (118, 20))
    arrow(ax, (148, 58), (152, 48), rad=-0.12)
    arrow(ax, (148, 20), (152, 36), rad=0.12)

    ax.text(
        90,
        5,
        "输出：*_detection.png、*_segmentation.png、*_combined.png、*_panel.png 与 summary.json / summary.csv",
        ha="center",
        va="center",
        fontsize=11,
        color=INK,
        bbox=dict(boxstyle="round,pad=0.5", facecolor="#FFFFFF", edgecolor="#D9D4C8"),
    )

    output = RESULTS / "fig_pipeline.png"
    fig.savefig(output, dpi=180, bbox_inches="tight", facecolor=fig.get_facecolor())
    plt.close(fig)
    return output


# ---------------------------------------------------------------------------
# 统计图
# ---------------------------------------------------------------------------
def style_axis(ax):
    ax.set_facecolor("white")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#C9C3B7")
    ax.spines["bottom"].set_color("#C9C3B7")
    ax.tick_params(colors="#495057", labelsize=10)
    ax.grid(axis="y", color="#E9E4D8", linewidth=0.8)
    ax.set_axisbelow(True)


def make_statistics() -> Path:
    fig, axes = plt.subplots(2, 2, figsize=(13, 9), facecolor=CREAM)
    fig.suptitle(
        "5 张示例图片的实际推理统计",
        fontsize=20,
        fontweight="bold",
        color=INK,
        y=0.98,
    )
    fig.text(
        0.5,
        0.935,
        "全部结果在 CPU 上运行；检测阈值为 0.5",
        ha="center",
        fontsize=10.5,
        color=MUTED,
    )

    # (a) 检出类别数量
    ax = axes[0, 0]
    style_axis(ax)
    counts = SUMMARY["totals"]["label_counts"]
    order = [label for label in ["person", "tie", "handbag", "suitcase"] if label in counts]
    labels = [LABEL_CN[item] for item in order]
    values = [counts[item] for item in order]
    colors = [LABEL_COLOR[item] for item in order]
    bars = ax.bar(labels, values, color=colors, width=0.58)
    ax.set_title("(a) 检出的服装相关目标类别", fontsize=13, color=INK, pad=10)
    ax.set_ylabel("数量", fontsize=10.5, color=INK)
    ax.set_ylim(0, max(values) * 1.25 + 0.5)
    for bar, value in zip(bars, values):
        ax.text(
            bar.get_x() + bar.get_width() / 2,
            bar.get_height() + 0.08,
            str(value),
            ha="center",
            va="bottom",
            fontsize=12,
            color=INK,
        )

    # (b) 人物分割掩码占比
    ax = axes[0, 1]
    style_axis(ax)
    images = SUMMARY["images"]
    titles = [ITEMS[item["id"]]["title"] for item in images]
    ratios = [item["person_ratio"] * 100 for item in images]
    bars = ax.bar(
        range(len(titles)),
        ratios,
        color=[BERRY, "#D96C7B", "#E08F9A", TEAL, "#4BAFA2"][: len(titles)],
        width=0.62,
    )
    ax.set_xticks(range(len(titles)), titles, rotation=18, ha="right")
    ax.set_title("(b) DeepLabV3 人物掩码面积占比", fontsize=13, color=INK, pad=10)
    ax.set_ylabel("占图像面积（%）", fontsize=10.5, color=INK)
    ax.set_ylim(0, max(ratios) * 1.25 + 2)
    for bar, value in zip(bars, ratios):
        ax.text(
            bar.get_x() + bar.get_width() / 2,
            bar.get_height() + 1.0,
            f"{value:.1f}",
            ha="center",
            va="bottom",
            fontsize=10.5,
            color=INK,
        )

    # (c) 每张图片推理耗时
    ax = axes[1, 0]
    style_axis(ax)
    detection_times = [item["detection_seconds"] for item in images]
    segmentation_times = [item["segmentation_seconds"] for item in images]
    bars1 = ax.bar(
        range(len(titles)),
        detection_times,
        color="#D63654",
        width=0.55,
        label="Faster R-CNN 检测",
    )
    bars2 = ax.bar(
        range(len(titles)),
        segmentation_times,
        bottom=detection_times,
        color="#2A9D8F",
        width=0.55,
        label="DeepLabV3 分割",
    )
    ax.set_xticks(range(len(titles)), titles, rotation=18, ha="right")
    ax.set_title("(c) 每张图片的 CPU 推理耗时", fontsize=13, color=INK, pad=10)
    ax.set_ylabel("秒", fontsize=10.5, color=INK)
    ax.set_ylim(0, max(a + b for a, b in zip(detection_times, segmentation_times)) * 1.25 + 0.5)
    ax.legend(frameon=False, fontsize=9, loc="upper left")
    for index, total in enumerate(
        a + b for a, b in zip(detection_times, segmentation_times)
    ):
        ax.text(index, total + 0.1, f"{total:.1f}s", ha="center", fontsize=9.5, color=INK)

    # (d) 置信度散点
    ax = axes[1, 1]
    style_axis(ax)
    rng = random.Random(42)
    for x, label in enumerate(order):
        scores = [
            detection["score"]
            for item in images
            for detection in item["detections"]
            if detection["label"] == label
        ]
        jitter = [x + rng.uniform(-0.16, 0.16) for _ in scores]
        ax.scatter(
            jitter,
            scores,
            s=70,
            color=LABEL_COLOR[label],
            edgecolor="white",
            linewidth=1.2,
            zorder=3,
        )
    ax.set_xticks(range(len(order)), [LABEL_CN[item] for item in order])
    ax.set_title("(d) 各类别检测置信度", fontsize=13, color=INK, pad=10)
    ax.set_ylabel("置信度", fontsize=10.5, color=INK)
    ax.set_ylim(0.45, 1.08)
    ax.grid(axis="x", visible=False)

    fig.tight_layout(rect=(0.02, 0.02, 0.98, 0.91))
    output = RESULTS / "fig_statistics.png"
    fig.savefig(output, dpi=180, bbox_inches="tight", facecolor=fig.get_facecolor())
    plt.close(fig)
    return output


# ---------------------------------------------------------------------------
# 输入/结果拼图
# ---------------------------------------------------------------------------
def fit_into(image: Image.Image, max_w: int, max_h: int) -> Image.Image:
    scale = min(max_w / image.width, max_h / image.height, 1.0)
    if scale >= 1.0:
        return image.copy()
    return image.resize(
        (max(1, round(image.width * scale)), max(1, round(image.height * scale))),
        Image.Resampling.LANCZOS,
    )


def make_contact_sheet() -> Path:
    margin, gap = 30, 18
    cell_w, cell_h = 360, 520
    header_h, caption_h = 52, 56
    width = margin * 2 + cell_w * 5 + gap * 4
    height = (
        margin
        + header_h + cell_h
        + gap + 10
        + header_h + cell_h
        + caption_h
        + margin
    )
    canvas = Image.new("RGB", (width, height), (250, 249, 246))
    draw = ImageDraw.Draw(canvas)
    header_font = cjk_font(26, bold=True)
    caption_font = cjk_font(21)
    title_font = cjk_font(20)

    headers = ["输入图像", "检测 + 分割结果"]
    row_headers = [margin, margin + header_h + cell_h + gap + 10]
    for header, top in zip(headers, row_headers):
        draw.text((margin, top + 8), header, font=header_font, fill=INK)
        draw.line(
            (margin, top + header_h - 12, width - margin, top + header_h - 12),
            fill="#D9D3C6",
            width=2,
        )

    image_top = [row_headers[0] + header_h, row_headers[1] + header_h]
    for column, item in enumerate(MANIFEST["items"]):
        x = margin + column * (cell_w + gap)
        original = Image.open(EXAMPLES / item["file"]).convert("RGB")
        combined = Image.open(
            RESULTS / f"{item['id']}_combined.png"
        ).convert("RGB")
        for image, top in [(original, image_top[0]), (combined, image_top[1])]:
            fitted = fit_into(image, cell_w, cell_h)
            px = x + (cell_w - fitted.width) // 2
            py = top + (cell_h - fitted.height) // 2
            canvas.paste(fitted, (px, py))
        caption = f"{item['id'][:2]}  {item['title']}"
        bbox = draw.textbbox((0, 0), caption, font=caption_font)
        draw.text(
            (x + (cell_w - (bbox[2] - bbox[0])) / 2, row_headers[1] + header_h + cell_h + 12),
            caption,
            font=caption_font,
            fill="#515A62",
        )

    output = RESULTS / "fig_contact_sheet.png"
    canvas.save(output, optimize=True)
    return output


def main() -> None:
    RESULTS.mkdir(parents=True, exist_ok=True)
    outputs = [
        make_pipeline(),
        make_statistics(),
        make_contact_sheet(),
    ]
    for path in outputs:
        print(f"已生成：{path.relative_to(PROJECT)}")


if __name__ == "__main__":
    main()
