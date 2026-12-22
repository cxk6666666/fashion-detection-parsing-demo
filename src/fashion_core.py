# -*- coding: utf-8 -*-
"""时尚图像检测与分割演示系统的核心实现。

本模块只负责两件事：调用 torchvision 的 COCO 预训练 Faster R-CNN 与
DeepLabV3 做推理，以及把检测框、语义分割掩码画成便于展示的图片。
"""

from __future__ import annotations

import csv
import json
import platform
import sys
import time
from dataclasses import asdict, dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

import numpy as np
import torch
from PIL import Image, ImageDraw, ImageFont, ImageOps
from torchvision import __version__ as torchvision_version
from torchvision.models.detection import (
    FasterRCNN_ResNet50_FPN_Weights,
    fasterrcnn_resnet50_fpn,
)
from torchvision.models.segmentation import (
    DeepLabV3_ResNet50_Weights,
    deeplabv3_resnet50,
)
from torchvision.transforms import functional as TF


# 课程 PPT 第 3 章示例中使用的服装相关 COCO 类别。模型实际只会输出这
# 些通用类别；它没有 T 恤、半身裙等细粒度服装类别。
FASHION_LABELS = (
    "person",
    "backpack",
    "umbrella",
    "handbag",
    "tie",
    "suitcase",
    "bottle",
)

DETECTION_CN = {
    "person": "人物",
    "backpack": "背包",
    "umbrella": "雨伞",
    "handbag": "手提包",
    "tie": "领带",
    "suitcase": "行李箱",
    "bottle": "瓶子",
}

# DeepLabV3 权重采用 VOC 的 21 个类别（含背景）。
SEGMENTATION_CN = {
    "background": "背景",
    "aeroplane": "飞机",
    "bicycle": "自行车",
    "bird": "鸟",
    "boat": "船",
    "bottle": "瓶子",
    "bus": "公交车",
    "car": "汽车",
    "cat": "猫",
    "chair": "椅子",
    "cow": "牛",
    "diningtable": "餐桌",
    "dog": "狗",
    "horse": "马",
    "motorbike": "摩托车",
    "person": "人物",
    "pottedplant": "盆栽",
    "sheep": "羊",
    "sofa": "沙发",
    "train": "火车",
    "tvmonitor": "电视",
}

DETECTION_COLORS = {
    "person": (214, 54, 84),
    "backpack": (244, 162, 97),
    "umbrella": (123, 97, 255),
    "handbag": (31, 160, 144),
    "tie": (106, 153, 78),
    "suitcase": (92, 124, 250),
    "bottle": (141, 110, 99),
}

# 背景用浅灰，其余 20 类使用区分度较高的固定调色板。
SEGMENTATION_COLORS = [
    (238, 238, 238),
    (31, 119, 180),
    (174, 199, 232),
    (255, 127, 14),
    (255, 187, 120),
    (44, 160, 44),
    (152, 223, 138),
    (214, 39, 40),
    (255, 152, 150),
    (148, 103, 189),
    (197, 176, 213),
    (140, 86, 75),
    (196, 156, 148),
    (227, 119, 194),
    (247, 182, 210),
    (42, 157, 143),
    (199, 199, 199),
    (188, 189, 34),
    (219, 219, 141),
    (23, 190, 207),
    (158, 218, 229),
]

SUPPORTED_SUFFIXES = {".jpg", ".jpeg", ".png", ".webp", ".bmp"}


# ---------------------------------------------------------------------------
# 数据记录
# ---------------------------------------------------------------------------
@dataclass
class Detection:
    label: str
    label_cn: str
    score: float
    box: list[float]


@dataclass
class SegmentationClass:
    class_id: int
    label: str
    label_cn: str
    ratio: float


@dataclass
class ImageResult:
    id: str
    file: str
    width: int
    height: int
    detection_seconds: float
    segmentation_seconds: float
    detections: list[Detection]
    segmentation_classes: list[SegmentationClass]
    person_ratio: float
    outputs: dict[str, str]


# ---------------------------------------------------------------------------
# 字体与绘图小工具
# ---------------------------------------------------------------------------
_CJK_FONT_CANDIDATES = [
    Path(r"C:\Windows\Fonts\msyh.ttc"),
    Path(r"C:\Windows\Fonts\msyhbd.ttc"),
    Path(r"C:\Windows\Fonts\simhei.ttf"),
    Path(r"C:\Windows\Fonts\simsun.ttc"),
    Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"),
    Path("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"),
    Path("/System/Library/Fonts/PingFang.ttc"),
]


def _find_cjk_font(bold: bool = False) -> Path | None:
    candidates = []
    if bold:
        candidates.append(Path(r"C:\Windows\Fonts\msyhbd.ttc"))
    candidates.extend(_CJK_FONT_CANDIDATES)
    for candidate in candidates:
        if candidate.exists():
            return candidate
    return None


HAS_CJK_FONT = _find_cjk_font() is not None


def _font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    path = _find_cjk_font(bold=bold)
    if path is not None:
        return ImageFont.truetype(str(path), size=size)
    try:
        return ImageFont.load_default(size=size)
    except TypeError:  # Pillow 较旧时 load_default 不接受 size
        return ImageFont.load_default()


def _cn_or_en(cn: str, en: str) -> str:
    return cn if HAS_CJK_FONT else en


def _hex_from_rgb(rgb: tuple[int, int, int]) -> tuple[int, int, int]:
    return rgb


def _clamp_box(box: list[float], width: int, height: int) -> tuple[int, int, int, int]:
    x1, y1, x2, y2 = box
    x1 = max(0, min(width - 1, int(round(x1))))
    y1 = max(0, min(height - 1, int(round(y1))))
    x2 = max(0, min(width - 1, int(round(x2))))
    y2 = max(0, min(height - 1, int(round(y2))))
    return x1, y1, x2, y2


def _draw_label(
    draw: ImageDraw.ImageDraw,
    xy: tuple[int, int],
    text: str,
    font: ImageFont.FreeTypeFont,
    background: tuple[int, int, int],
    foreground: tuple[int, int, int] = (255, 255, 255),
) -> None:
    x, y = xy
    bbox = draw.textbbox((0, 0), text, font=font)
    text_w = bbox[2] - bbox[0]
    text_h = bbox[3] - bbox[1]
    pad_x, pad_y = 8, 4
    draw.rectangle(
        (x, y, x + text_w + pad_x * 2, y + text_h + pad_y * 2),
        fill=background,
    )
    draw.text((x + pad_x, y + pad_y - bbox[1]), text, font=font, fill=foreground)


def _box_area(box: list[float]) -> float:
    return max(0.0, box[2] - box[0]) * max(0.0, box[3] - box[1])


def _intersection_area(first: list[float], second: list[float]) -> float:
    x1 = max(first[0], second[0])
    y1 = max(first[1], second[1])
    x2 = min(first[2], second[2])
    y2 = min(first[3], second[3])
    return max(0.0, x2 - x1) * max(0.0, y2 - y1)


def _suppress_nested_same_class(detections: list[Detection]) -> list[Detection]:
    """去掉同一类别里被高分检测框完全包住的重复小框。

    标准 Faster R-CNN 已做 NMS（按 IoU），但同一个人有时会被重复检出一个
    躯干框和一个全身框；两者 IoU 可能不高，按“交集占较小框面积的比例”
    判断可以稳定合并这类嵌套重复框。
    """
    kept: list[Detection] = []
    for detection in sorted(detections, key=lambda item: item.score, reverse=True):
        is_duplicate = False
        for previous in kept:
            if previous.label != detection.label:
                continue
            smaller = min(_box_area(previous.box), _box_area(detection.box))
            if smaller <= 0:
                continue
            overlap = _intersection_area(previous.box, detection.box)
            if overlap / smaller >= 0.8:
                is_duplicate = True
                break
        if not is_duplicate:
            kept.append(detection)
    return kept


def _rects_overlap(
    first: tuple[float, float, float, float],
    second: tuple[float, float, float, float],
    padding: int = 3,
) -> bool:
    return not (
        first[2] + padding < second[0]
        or second[2] + padding < first[0]
        or first[3] + padding < second[1]
        or second[3] + padding < first[1]
    )


def _draw_detections(
    image: Image.Image,
    detections: list[Detection],
) -> Image.Image:
    result = image.copy()
    if not detections:
        return result
    draw = ImageDraw.Draw(result)
    width, height = result.size
    font_size = max(18, round(min(width, height) * 0.022))
    font = _font(font_size)
    line_width = max(3, round(min(width, height) * 0.0045))
    prepared = []
    for det in detections:
        x1, y1, x2, y2 = _clamp_box(det.box, width, height)
        color = DETECTION_COLORS.get(det.label, (214, 54, 84))
        draw.rectangle((x1, y1, x2, y2), outline=color, width=line_width)
        text = (
            f"{det.label_cn} {det.score:.2f}"
            if HAS_CJK_FONT
            else f"{det.label} {det.score:.2f}"
        )
        prepared.append((det, (x1, y1, x2, y2), color, text))

    occupied: list[tuple[float, float, float, float]] = []
    for det, (x1, y1, x2, y2), color, text in prepared:
        bbox = draw.textbbox((0, 0), text, font=font)
        text_w = bbox[2] - bbox[0]
        text_h = bbox[3] - bbox[1]
        label_w, label_h = text_w + 16, text_h + 8
        label_x = max(2, min(x1, width - label_w - 2))
        candidates = [
            y1 - label_h - 4,
            y2 + 4,
        ]
        for shift in range(1, 8):
            candidates.append(y1 - label_h - 4 - shift * (label_h + 4))
        candidates.extend(
            y2 + 4 + shift * (label_h + 4) for shift in range(1, 5)
        )
        chosen_y = None
        for candidate_y in candidates:
            if candidate_y < 2 or candidate_y + label_h > height - 2:
                continue
            rect = (label_x, candidate_y, label_x + label_w, candidate_y + label_h)
            if not any(_rects_overlap(rect, other) for other in occupied):
                chosen_y = candidate_y
                break
        if chosen_y is None:
            chosen_y = max(2, min(height - label_h - 2, y1 - label_h - 4))
        label_rect = (label_x, chosen_y, label_x + label_w, chosen_y + label_h)
        occupied.append(label_rect)
        _draw_label(draw, (label_x, chosen_y), text, font, color)
    return result


def _segmentation_rgb(mask: np.ndarray) -> np.ndarray:
    palette = np.asarray(SEGMENTATION_COLORS, dtype=np.uint8)
    clipped = np.clip(mask.astype(np.int64), 0, len(palette) - 1)
    return palette[clipped]


def _blend_person_mask(
    image: Image.Image,
    mask: np.ndarray,
    person_id: int,
    alpha: float = 0.35,
) -> Image.Image:
    arr = np.asarray(image, dtype=np.float32).copy()
    person = (mask == person_id).astype(np.float32)
    mask_alpha = person[..., None] * alpha
    color = np.asarray((42, 157, 143), dtype=np.float32)
    arr = arr * (1.0 - mask_alpha) + color * mask_alpha
    return Image.fromarray(np.clip(arr, 0, 255).astype(np.uint8))


def _make_segmentation_output(
    original: Image.Image,
    mask: np.ndarray,
    seg_classes: list[SegmentationClass],
) -> Image.Image:
    """分割结果图：左侧彩色类别图，右侧列出非背景类别及像素占比。"""
    width, height = original.size
    seg_img = Image.fromarray(_segmentation_rgb(mask))
    panel_w = max(420, int(width * 0.32))
    canvas = Image.new("RGB", (width + panel_w, height), (247, 245, 240))
    canvas.paste(seg_img, (0, 0))
    draw = ImageDraw.Draw(canvas)

    title_size = max(22, round(height * 0.022))
    item_size = max(17, round(height * 0.017))
    title_font = _font(title_size, bold=True)
    item_font = _font(item_size)
    x = width + 24
    y = 24
    draw.text(
        (x, y),
        _cn_or_en("DeepLabV3 语义分割", "DeepLabV3 segmentation"),
        font=title_font,
        fill=(30, 38, 48),
    )
    y += title_size + 18
    draw.line((x, y, width + panel_w - 24, y), fill=(200, 196, 188), width=2)
    y += 18

    visible = [
        item
        for item in seg_classes
        if item.class_id != 0 and item.ratio >= 0.001
    ]
    visible.sort(key=lambda item: item.ratio, reverse=True)
    if not visible:
        draw.text(
            (x, y),
            _cn_or_en("仅检测到背景", "background only"),
            font=item_font,
            fill=(90, 90, 90),
        )
        return canvas

    max_items = max(1, min(12, (height - y - 20) // (item_size + 16)))
    for item in visible[:max_items]:
        color = SEGMENTATION_COLORS[item.class_id]
        swatch = 22
        draw.rounded_rectangle(
            (x, y + 2, x + swatch, y + 2 + swatch),
            radius=4,
            fill=color,
            outline=(190, 190, 190),
        )
        label = item.label_cn if HAS_CJK_FONT else item.label
        draw.text(
            (x + swatch + 12, y - 2),
            f"{label}  {item.ratio * 100:.1f}%",
            font=item_font,
            fill=(40, 44, 52),
        )
        y += item_size + 16
    if len(visible) > max_items:
        draw.text(
            (x, y),
            _cn_or_en(f"其余 {len(visible) - max_items} 类略", "more classes omitted"),
            font=item_font,
            fill=(110, 110, 110),
        )
    return canvas


def _fit_image(image: Image.Image, max_w: int, max_h: int) -> Image.Image:
    scale = min(max_w / image.width, max_h / image.height, 1.0)
    if scale >= 1.0:
        return image.copy()
    return image.resize(
        (max(1, round(image.width * scale)), max(1, round(image.height * scale))),
        Image.Resampling.LANCZOS,
    )


def make_panel(
    original: Image.Image,
    detection_img: Image.Image,
    segmentation_plain: Image.Image,
    combined_img: Image.Image,
) -> Image.Image:
    """把原图、检测、分割、叠加四张图排成 2×2 面板。"""
    cell_w, cell_h = 760, 900
    title_h, gap, margin = 58, 24, 24
    canvas_w = margin * 2 + cell_w * 2 + gap
    canvas_h = margin * 2 + (cell_h + title_h) * 2 + gap
    canvas = Image.new("RGB", (canvas_w, canvas_h), (250, 249, 246))
    draw = ImageDraw.Draw(canvas)
    title_font = _font(30, bold=True)
    items = [
        (original, _cn_or_en("原图", "Input")),
        (detection_img, _cn_or_en("Faster R-CNN 检测", "Faster R-CNN detection")),
        (
            segmentation_plain,
            _cn_or_en("DeepLabV3 语义分割", "DeepLabV3 segmentation"),
        ),
        (
            combined_img,
            _cn_or_en("检测 + 分割叠加", "Detection + segmentation"),
        ),
    ]
    for index, (image, title) in enumerate(items):
        row, col = divmod(index, 2)
        cell_x = margin + col * (cell_w + gap)
        cell_y = margin + row * (cell_h + title_h + gap)
        bbox = draw.textbbox((0, 0), title, font=title_font)
        title_w = bbox[2] - bbox[0]
        draw.text(
            (cell_x + (cell_w - title_w) / 2, cell_y + 10),
            title,
            font=title_font,
            fill=(34, 40, 49),
        )
        fitted = _fit_image(image, cell_w, cell_h)
        image_x = cell_x + (cell_w - fitted.width) // 2
        image_y = cell_y + title_h + (cell_h - fitted.height) // 2
        canvas.paste(fitted, (image_x, image_y))
    return canvas


# ---------------------------------------------------------------------------
# 模型与推理
# ---------------------------------------------------------------------------
def load_rgb_image(path: Path, max_side: int = 1600) -> Image.Image:
    with Image.open(path) as raw:
        image = ImageOps.exif_transpose(raw).convert("RGB")
    if max_side and max(image.size) > max_side:
        scale = max_side / max(image.size)
        image = image.resize(
            (max(1, round(image.width * scale)), max(1, round(image.height * scale))),
            Image.Resampling.LANCZOS,
        )
    return image


class FashionAnalyzer:
    """加载两个 COCO 预训练模型并完成单图推理。"""

    def __init__(
        self,
        device: str = "auto",
        score_threshold: float = 0.5,
        max_side: int = 1600,
    ) -> None:
        if device == "auto":
            resolved_device = "cuda" if torch.cuda.is_available() else "cpu"
        else:
            resolved_device = device
        self.device = torch.device(resolved_device)
        self.score_threshold = float(score_threshold)
        self.max_side = int(max_side)

        self.detection_weights = FasterRCNN_ResNet50_FPN_Weights.DEFAULT
        self.segmentation_weights = DeepLabV3_ResNet50_Weights.DEFAULT
        self.detection_categories = list(
            self.detection_weights.meta["categories"]
        )
        self.segmentation_categories = list(
            self.segmentation_weights.meta["categories"]
        )
        self.person_seg_id = self.segmentation_categories.index("person")

        started = time.perf_counter()
        self.detector = fasterrcnn_resnet50_fpn(
            weights=self.detection_weights
        ).to(self.device).eval()
        detector_loaded = time.perf_counter()
        self.segmenter = deeplabv3_resnet50(
            weights=self.segmentation_weights
        ).to(self.device).eval()
        finished = time.perf_counter()
        self.model_load_seconds = {
            "detector": detector_loaded - started,
            "segmenter": finished - detector_loaded,
            "total": finished - started,
        }
        self.seg_transform = self.segmentation_weights.transforms()

    def analyze(
        self,
        image_path: Path,
        output_dir: Path,
        image_id: str | None = None,
    ) -> ImageResult:
        image_path = Path(image_path)
        output_dir = Path(output_dir)
        output_dir.mkdir(parents=True, exist_ok=True)
        image = load_rgb_image(image_path, max_side=self.max_side)
        width, height = image.size

        # 检测：Faster R-CNN 接收 [0, 1] 范围的 RGB 张量，内部完成缩放和
        # 均值方差归一化。
        detection_input = TF.to_tensor(image).to(self.device)
        started = time.perf_counter()
        with torch.inference_mode():
            detection_output = self.detector([detection_input])[0]
        detection_seconds = time.perf_counter() - started

        detections: list[Detection] = []
        for box, label, score in zip(
            detection_output["boxes"].detach().cpu().tolist(),
            detection_output["labels"].detach().cpu().tolist(),
            detection_output["scores"].detach().cpu().tolist(),
        ):
            if score < self.score_threshold:
                continue
            label_name = self.detection_categories[int(label)]
            if label_name not in FASHION_LABELS:
                continue
            detections.append(
                Detection(
                    label=label_name,
                    label_cn=DETECTION_CN.get(label_name, label_name),
                    score=float(score),
                    box=[float(value) for value in box],
                )
            )
        detections = _suppress_nested_same_class(detections)

        # 分割：DeepLabV3 的 VOC 权重默认把图像短边缩到 520，再做归一化。
        segmentation_input = self.seg_transform(image).unsqueeze(0).to(
            self.device
        )
        started = time.perf_counter()
        with torch.inference_mode():
            segmentation_output = self.segmenter(segmentation_input)["out"][0]
        segmentation_seconds = time.perf_counter() - started
        small_mask = (
            segmentation_output.argmax(dim=0).detach().cpu().numpy().astype(np.uint8)
        )
        mask_image = Image.fromarray(small_mask).resize(
            (width, height), Image.Resampling.NEAREST
        )
        mask = np.asarray(mask_image, dtype=np.uint8)

        counts = np.bincount(mask.ravel(), minlength=len(self.segmentation_categories))
        total = float(mask.size)
        seg_classes = []
        for class_id, count in enumerate(counts):
            if count == 0:
                continue
            label = self.segmentation_categories[class_id]
            seg_classes.append(
                SegmentationClass(
                    class_id=class_id,
                    label=label,
                    label_cn=SEGMENTATION_CN.get(label, label),
                    ratio=float(count / total),
                )
            )
        seg_classes.sort(key=lambda item: item.ratio, reverse=True)
        person_ratio = next(
            (item.ratio for item in seg_classes if item.label == "person"), 0.0
        )

        stem = image_id or image_path.stem
        detection_image = _draw_detections(image, detections)
        segmentation_plain = Image.fromarray(_segmentation_rgb(mask))
        segmentation_image = _make_segmentation_output(image, mask, seg_classes)
        combined_image = _blend_person_mask(
            image, mask, self.person_seg_id, alpha=0.35
        )
        combined_image = _draw_detections(combined_image, detections)
        panel_image = make_panel(
            image, detection_image, segmentation_plain, combined_image
        )

        file_names = {
            "detection": f"{stem}_detection.png",
            "segmentation": f"{stem}_segmentation.png",
            "combined": f"{stem}_combined.png",
            "panel": f"{stem}_panel.png",
        }
        detection_image.save(output_dir / file_names["detection"], optimize=True)
        segmentation_image.save(
            output_dir / file_names["segmentation"], optimize=True
        )
        combined_image.save(output_dir / file_names["combined"], optimize=True)
        panel_image.save(output_dir / file_names["panel"], optimize=True)

        return ImageResult(
            id=stem,
            file=image_path.name,
            width=width,
            height=height,
            detection_seconds=round(detection_seconds, 4),
            segmentation_seconds=round(segmentation_seconds, 4),
            detections=detections,
            segmentation_classes=seg_classes,
            person_ratio=round(person_ratio, 6),
            outputs=file_names,
        )


# ---------------------------------------------------------------------------
# 环境信息、汇总与 JSON/CSV 输出
# ---------------------------------------------------------------------------
def collect_environment() -> dict[str, Any]:
    return {
        "python": sys.version.split()[0],
        "platform": platform.platform(),
        "processor": platform.processor() or platform.machine(),
        "cpu_count": torch.get_num_threads(),
        "torch": torch.__version__,
        "torchvision": torchvision_version,
        "cuda_available": bool(torch.cuda.is_available()),
    }


def build_summary(
    analyzer: FashionAnalyzer,
    results: list[ImageResult],
    input_path: Path,
) -> dict[str, Any]:
    label_counts: dict[str, int] = {}
    for result in results:
        for detection in result.detections:
            label_counts[detection.label] = label_counts.get(detection.label, 0) + 1
    total_detections = sum(label_counts.values())
    person_counts = [
        sum(1 for det in result.detections if det.label == "person")
        for result in results
    ]
    return {
        "project": "Project19_AI_时尚服装检测解析",
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "input": str(input_path),
        "environment": collect_environment(),
        "models": {
            "detector": {
                "name": "fasterrcnn_resnet50_fpn",
                "weights": str(analyzer.detection_weights),
                "url": analyzer.detection_weights.url,
            },
            "segmenter": {
                "name": "deeplabv3_resnet50",
                "weights": str(analyzer.segmentation_weights),
                "url": analyzer.segmentation_weights.url,
            },
        },
        "config": {
            "score_threshold": analyzer.score_threshold,
            "max_side": analyzer.max_side,
            "device": str(analyzer.device),
            "fashion_labels": list(FASHION_LABELS),
        },
        "model_load_seconds": {
            key: round(value, 4)
            for key, value in analyzer.model_load_seconds.items()
        },
        "images": [asdict(result) for result in results],
        "totals": {
            "images": len(results),
            "detections": total_detections,
            "label_counts": label_counts,
            "images_with_person": int(sum(1 for count in person_counts if count > 0)),
            "mean_person_ratio": round(
                sum(result.person_ratio for result in results) / max(1, len(results)),
                6,
            ),
            "mean_detection_seconds": round(
                sum(result.detection_seconds for result in results)
                / max(1, len(results)),
                4,
            ),
            "mean_segmentation_seconds": round(
                sum(result.segmentation_seconds for result in results)
                / max(1, len(results)),
                4,
            ),
        },
    }


def write_summary(
    summary: dict[str, Any],
    output_dir: Path,
) -> tuple[Path, Path]:
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    json_path = output_dir / "summary.json"
    csv_path = output_dir / "summary.csv"
    json_path.write_text(
        json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    fieldnames = [
        "id",
        "file",
        "detected_objects",
        "person_count",
        "handbag_count",
        "max_person_score",
        "person_ratio",
        "detection_seconds",
        "segmentation_seconds",
    ]
    with csv_path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames)
        writer.writeheader()
        for item in summary["images"]:
            detections = item["detections"]
            person_scores = [
                detection["score"]
                for detection in detections
                if detection["label"] == "person"
            ]
            writer.writerow(
                {
                    "id": item["id"],
                    "file": item["file"],
                    "detected_objects": "; ".join(
                        f"{det['label']}:{det['score']:.2f}" for det in detections
                    ),
                    "person_count": sum(
                        1 for det in detections if det["label"] == "person"
                    ),
                    "handbag_count": sum(
                        1 for det in detections if det["label"] == "handbag"
                    ),
                    "max_person_score": (
                        f"{max(person_scores):.4f}" if person_scores else ""
                    ),
                    "person_ratio": f"{item['person_ratio']:.4f}",
                    "detection_seconds": item["detection_seconds"],
                    "segmentation_seconds": item["segmentation_seconds"],
                }
            )
    return json_path, csv_path


def collect_images(path: Path) -> list[Path]:
    path = Path(path)
    if path.is_file():
        return [path]
    if not path.is_dir():
        raise FileNotFoundError(f"输入路径不存在：{path}")
    files = sorted(
        (
            item
            for item in path.iterdir()
            if item.is_file() and item.suffix.lower() in SUPPORTED_SUFFIXES
        ),
        key=lambda item: item.name.lower(),
    )
    if not files:
        raise FileNotFoundError(f"目录中没有可处理的图片：{path}")
    return files
