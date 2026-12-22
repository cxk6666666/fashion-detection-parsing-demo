# Project19_AI_时尚服装检测解析

基于预训练模型的时尚图像服装检测与解析演示系统。项目对应《时尚智能：理论、技术及应用》第 3 章的服装检测与服装解析，使用 torchvision 提供的 **Faster R-CNN** 和 **DeepLabV3** 对 5 张不同风格的时尚图片完成目标检测、语义分割与可视化。

![五张图片的输入与检测、分割叠加结果](results/fig_contact_sheet.png)

## 结果概览

| 指标 | 实际结果 |
| --- | --- |
| 演示图片 | 5 张（街拍 1 张、白底棚拍 4 张） |
| 人物检出 | 5 / 5 |
| 检测框总数 | 9 个 |
| 人物检测置信度 | 5 张均为 1.00 |
| 手提包检出 | 1 个（街拍图，置信度 0.88） |
| 目视复核的误检 | 3 处（领带 2 处、行李箱 1 处） |
| 人物掩码占比 | 15.7%～45.6%，平均 28.1% |
| CPU 推理耗时 | 检测平均 1.99 s，分割平均 1.83 s |
| 模型加载 | 缓存后约 1.3 s；首次含下载约 71.6 s |

> 这是 5 张图的课程演示结果，不是正式测试集，也没有人工标注的框或像素标签，因此不报告 AP、mIoU 等指标。误检是结果分析的一部分，详见课程论文第 4 节。

单张图片的四联输出（原图、检测、分割、叠加）：

![单图四联示例](results/04_studio_dress_panel.png)

## 项目对应关系

- **服装检测（课程 3.1）**：Faster R-CNN 定位人物与配饰，输出边界框、类别和置信度。
- **服装解析（课程 3.2）**：DeepLabV3 生成像素级语义分割。需要强调：COCO/VOC 权重只有 21 个通用类别，没有上衣、连衣裙等服装子类，因此本演示输出的是 `person` 掩码，不是真正的服装类别解析。
- **可视化**：检测框、语义分割图、检测+分割叠加图、2×2 四联面板，以及 `summary.json` / `summary.csv` 统计。
- **课程论文与答辩**：`docs/` 中提供 Word、PDF 和 12 页答辩 PPT。

## 目录结构

```text
Project19_AI_时尚服装检测解析/
├── src/
│   ├── fashion_core.py          # 模型加载、检测/分割、后处理与可视化
│   ├── run_demo.py              # 单图/批量命令行入口
│   ├── make_report_assets.py    # 流程图、统计图、输入/结果拼图
│   ├── doc_helpers.py           # Word 排版函数
│   ├── build_paper.py           # 生成课程论文 DOCX
│   ├── build_slides.py          # 生成 12 页答辩 PPTX
│   └── check_project.py         # 交付物检查
├── examples/                    # 5 张演示图片、来源清单
├── results/                     # 检测/分割/叠加/面板、图表与统计
├── docs/
│   ├── 时尚智能课程论文.docx
│   ├── 时尚智能课程论文.pdf
│   ├── 时尚智能课程论文答辩.pptx
│   └── university_logo.png
├── requirements.txt
└── README.md
```

## 环境与安装

已验证环境：

- Windows 11（AMD Ryzen 7 8845H，8 个 CPU 线程；无 CUDA）
- Python 3.14.2
- PyTorch 2.15.0+cpu、torchvision 0.29.2+cpu
- Pillow、numpy、matplotlib、python-docx、python-pptx

```powershell
python -m pip install -r requirements.txt
```

如果只需要运行演示，也可以先安装 CPU 版 PyTorch/torchvision，再安装其余依赖。完整依赖见 [`requirements.txt`](requirements.txt)。

模型权重不随仓库提交。第一次运行会自动从 PyTorch 模型库下载：

- `fasterrcnn_resnet50_fpn_coco-258fb6c6.pth`（约 159.7 MB）
- `deeplabv3_resnet50_coco-cd0a2569.pth`（约 160.5 MB）

缓存位置默认为 `%USERPROFILE%\.cache\torch\hub\checkpoints`。下载完成后，后续运行不需要联网。

## 使用

### 1. 批量处理示例图片

```powershell
python src/run_demo.py --input examples --output results
```

也可以只处理一张图片：

```powershell
python src/run_demo.py --input examples/04_studio_dress.jpg --output results
```

可用参数：

```text
--input       单张图片或图片目录（默认 examples）
--output      输出目录（默认 results）
--threshold   检测置信度阈值（默认 0.5）
--device      auto / cpu / cuda（默认 auto）
--max-side    输入图片最长边上限，0 表示不缩放（默认 1600）
```

每张图片输出四类文件：

```text
<id>_detection.png     # 检测框、类别和置信度
<id>_segmentation.png  # 语义分割图 + 类别图例
<id>_combined.png      # 检测框 + 人物掩码叠加
<id>_panel.png         # 原图 / 检测 / 分割 / 叠加四联图
```

同时生成 `results/summary.json` 和 `results/summary.csv`，记录图片、类别、置信度、人物掩码占比与推理耗时。

### 2. 重新生成报告素材

```powershell
python src/make_report_assets.py
python src/build_paper.py
python src/build_slides.py
```

### 3. 检查交付物

```powershell
python src/check_project.py
```

该脚本会检查图片数量、论文汉字数、必需章节、参考文献数、PPT 页数/备注和 README 关键内容。

## 模型说明与局限

- **Faster R-CNN**：ResNet-50 FPN 骨干，COCO 预训练，参数量约 4176 万。只保留 `person、backpack、umbrella、handbag、tie、suitcase、bottle` 7 个与穿着相关的类别；使用置信度 0.5 阈值，并对同类别嵌套框做合并。
- **DeepLabV3**：ResNet-50 骨干，COCO 训练、VOC 21 类标签，参数量约 3964 万。输出 21 类语义掩码，但本次 5 张图只出现了背景和 `person`。
- **不是服装子类解析**：没有 T 恤、衬衫、裙子等服装类别；叠加图中的青绿色区域是人物掩码，包含头发、皮肤、衣服和鞋。
- **误检**：02、03 号图各出现一个 `tie` 框（0.65 / 0.84），01 号图出现一个 `suitcase` 框（0.55）；这些均经目视复核为误检。
- **评价口径**：5 张图片仅用于演示，没有人工标注真值，因此没有计算 AP、mIoU 等定量指标。

## 示例图片

5 张图片来自课程提供的 `Fashion images 10` 数据集，统一转为 RGB、最长边缩放到 1600 像素后保存在 `examples/`。来源、原始文件名和风格见 [`examples/README.md`](examples/README.md) 与 [`examples/manifest.json`](examples/manifest.json)。

图片仅用于课程学习演示；若公开发布，请确认原数据的使用要求，或替换为拥有使用权的图片。

## 课程文档

- [课程论文 DOCX](docs/时尚智能课程论文.docx)（正文汉字数约 5900，含摘要、关键词、正文、10 篇参考文献和成员分工）
- [课程论文 PDF](docs/时尚智能课程论文.pdf)
- [答辩 PPTX](docs/时尚智能课程论文答辩.pptx)（12 页，含约 6 分钟讲稿备注）

## 成员分工

| 成员 | 主要分工 |
| --- | --- |
| 杨宪彬（2404300128） | 选题分析、技术路线、模型调用与推理管线、可视化与结果统计、论文第 1～4 章及实验 |
| 李毅恒（2404300124） | 文献检索与整理、相关技术资料核对、结果复核、答辩 PPT 与讲稿准备 |

## 说明

- 本项目只做推理演示，不训练或微调模型；示例结果和文档已随项目保存，可直接查看。
- 课程 PPT 第 3 章的示例代码给出了模型调用方式；本项目在其基础上增加了统一预处理、类别过滤、嵌套框合并、批量命令行、统计输出和完整文档。
- 更深入的模型分析、误检讨论和改进方向见课程论文。
