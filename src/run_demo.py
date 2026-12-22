# -*- coding: utf-8 -*-
"""命令行演示系统：输入一张或一个目录的时尚图片，输出检测框和分割结果。

示例：
    python src/run_demo.py --input examples --output results
    python src/run_demo.py --input examples/01_street_shorts.jpg --output results
"""

from __future__ import annotations

import argparse
import sys
import time
from pathlib import Path

from fashion_core import (
    FashionAnalyzer,
    build_summary,
    collect_images,
    write_summary,
)

PROJECT_ROOT = Path(__file__).resolve().parents[1]


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="基于 Faster R-CNN 与 DeepLabV3 的时尚图像检测/分割演示"
    )
    parser.add_argument(
        "--input",
        type=Path,
        default=PROJECT_ROOT / "examples",
        help="单张图片或图片目录（默认 examples）",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=PROJECT_ROOT / "results",
        help="结果输出目录（默认 results）",
    )
    parser.add_argument(
        "--threshold",
        type=float,
        default=0.5,
        help="检测置信度阈值（默认 0.5）",
    )
    parser.add_argument(
        "--device",
        choices=("auto", "cpu", "cuda"),
        default="auto",
        help="推理设备（默认 auto）",
    )
    parser.add_argument(
        "--max-side",
        type=int,
        default=1600,
        help="输入图片最长边上限，0 表示不缩放（默认 1600）",
    )
    return parser.parse_args()


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8")
        except Exception:
            pass
    args = parse_args()
    input_path = args.input.resolve()
    output_dir = args.output.resolve()
    try:
        images = collect_images(input_path)
    except Exception as exc:
        print(f"[错误] {exc}", file=sys.stderr)
        return 1

    print("=" * 68)
    print("时尚图像服装检测与解析演示系统")
    print("=" * 68)
    print(f"输入：{input_path}")
    print(f"输出：{output_dir}")
    print(f"图片数：{len(images)}，阈值：{args.threshold}")
    print("首次运行会自动下载预训练权重，请稍候……")
    started = time.perf_counter()
    try:
        analyzer = FashionAnalyzer(
            device=args.device,
            score_threshold=args.threshold,
            max_side=args.max_side,
        )
    except Exception as exc:
        print(
            f"[错误] 模型加载失败：{exc}\n"
            "请确认已安装 torchvision，并且可以访问 "
            "https://download.pytorch.org/models/。",
            file=sys.stderr,
        )
        return 1
    load_seconds = time.perf_counter() - started
    print(
        f"模型加载完成：{load_seconds:.1f}s，设备：{analyzer.device}，"
        f"阈值：{args.threshold}"
    )

    results = []
    try:
        for index, image_path in enumerate(images, start=1):
            print(f"[{index}/{len(images)}] 处理 {image_path.name} ……", flush=True)
            result = analyzer.analyze(image_path, output_dir)
            results.append(result)
            det_text = ", ".join(
                f"{det.label}:{det.score:.2f}" for det in result.detections
            ) or "无"
            print(
                f"    检测：{det_text} | 人物面积占比：{result.person_ratio * 100:.1f}% "
                f"| 耗时：检测 {result.detection_seconds:.2f}s，"
                f"分割 {result.segmentation_seconds:.2f}s"
            )
    except Exception as exc:
        print(f"[错误] 推理失败：{exc}", file=sys.stderr)
        return 1

    summary = build_summary(analyzer, results, input_path)
    json_path, csv_path = write_summary(summary, output_dir)
    totals = summary["totals"]
    print("-" * 68)
    print(
        f"完成：{totals['images']} 张图片，{totals['detections']} 个目标；"
        f"含人物图片 {totals['images_with_person']} 张。"
    )
    print(f"结果图片：{output_dir}")
    print(f"汇总文件：{json_path}")
    print(f"汇总表格：{csv_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
