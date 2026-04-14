<div align="center">

# PDF2PPT

**PDF 智能转换 PowerPoint**

*Intelligent PDF to editable PowerPoint converter with table detection, text preservation, and dual conversion modes*

[![Python](https://img.shields.io/badge/Python-3.x-3776AB?logo=python)](https://python.org/)
[![PyMuPDF](https://img.shields.io/badge/PyMuPDF-PDF_Engine-CC0000)](https://pymupdf.readthedocs.io/)
[![python-pptx](https://img.shields.io/badge/python--pptx-PPTX_Gen-B7472A)](https://python-pptx.readthedocs.io/)
[![License](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

</div>

---

## Overview

PDF 转 PPT 的常见痛点：要么整页截图丢失可编辑性，要么文本错位、表格破碎、格式全丢。

PDF2PPT 提供 **Element Mode** 和 **Image Mode** 双模式转换。Element Mode 通过三阶段解析（表格 → 文本 → 图片）智能提取 PDF 中的每个元素，重建为原生 PowerPoint 对象，保留字体大小、颜色、位置信息，表格可直接编辑。Image Mode 则以高 DPI 渲染页面为图片，确保像素级还原。

```
┌─────────────────────────────────────────────────────────────┐
│                        PDF Input                             │
├─────────────────────────────────────────────────────────────┤
│                    PyMuPDF Parse Engine                       │
├──────────────┬──────────────────┬────────────────────────────┤
│  Table       │  Text Block      │  Image                     │
│  Detection   │  Extraction      │  Extraction                │
├──────────────┴──────────────────┴────────────────────────────┤
│                python-pptx Generator                          │
├─────────────────────────────────────────────────────────────┤
│                    PPTX Output                                │
└─────────────────────────────────────────────────────────────┘
```

## Key Features

### Dual Conversion Modes

| Feature | Element Mode (默认) | Image Mode (`-i`) |
|---------|--------------------|--------------------|
| 可编辑性 | 完全可编辑 | 不可编辑（图片） |
| 表格 | 原生 PPT 表格，可编辑单元格 | 图片形式 |
| 文本 | 保留字体、大小、颜色、位置 | 图片形式 |
| 图片 | 原始提取 | 高 DPI 渲染 |
| 保真度 | 高（元素级还原） | 极高（像素级还原） |
| 适用场景 | 需要二次编辑的场景 | 需要精确还原的场景 |

### Intelligent Table Detection
基于 PyMuPDF 表格检测 API，自动识别 PDF 中的表格区域，按单元格重建为原生 PPT 表格。支持合并单元格、边框样式。

### Text Preservation
通过 "dict" 格式逐块提取文本，保留字体大小、颜色、坐标位置。基于矩形空间分析自动排除表格区域内的文本，避免重复。

### Auto Slide Sizing
根据 PDF 页面实际尺寸自动设置 PPT 幻灯片大小，确保宽高比一致，无黑边无裁切。

### Three-Phase Processing
严格按 **表格 → 文本 → 图片** 顺序处理每页元素，通过空间坐标排除已被表格覆盖的文本区域，确保零重复。

## Tech Stack

```
PDF Parsing                       PPTX Generation                  Image Processing
─────────────────                 ─────────────────               ─────────────────
PyMuPDF (fitz)                    python-pptx                     Pillow (PIL)
Table Detection API               Slide Layout Engine              DPI Rendering
Dict-Format Text Extract          Table/TextBox/Image Gen          Format Conversion
xref Image Extraction             Auto Slide Sizing
```

## Architecture

```
┌──────────────────────────────────────────────────────────────────┐
│                         pdf2ppt.py                                │
│                    (PdfToPptConverter Class)                       │
│                                                                    │
│  ┌─────────────────────────────────────────────────────────────┐  │
│  │                    Mode Selection                            │  │
│  │         Element Mode (default)    Image Mode (-i)            │  │
│  └──────────┬────────────────────────────────┬─────────────────┘  │
│             │                                │                     │
│  ┌──────────▼──────────────────────┐  ┌─────▼─────────────────┐  │
│  │  Phase 1: Table Detection       │  │  Render Page as       │  │
│  │  PyMuPDF find_tables()          │  │  High-DPI Image       │  │
│  ├─────────────────────────────────┤  │  (300 DPI default)    │  │
│  │  Phase 2: Text Extraction       │  └─────┬─────────────────┘  │
│  │  Dict blocks (exclude tables)   │        │                     │
│  ├─────────────────────────────────┤        │                     │
│  │  Phase 3: Image Extraction      │        │                     │
│  │  xref-based identification      │        │                     │
│  └──────────┬──────────────────────┘        │                     │
│             └────────────────┬───────────────┘                    │
│                              │                                     │
│                    ┌─────────▼──────────┐                         │
│                    │  python-pptx       │                         │
│                    │  PPTX Generator    │                         │
│                    └─────────┬──────────┘                         │
│                              │                                     │
│                    ┌─────────▼──────────┐                         │
│                    │   Output .pptx     │                         │
│                    └────────────────────┘                         │
└──────────────────────────────────────────────────────────────────┘
```

## Quick Start

```bash
# 1. Clone
git clone https://github.com/854875058/pdf2ppt.git
cd pdf2ppt

# 2. Install dependencies
pip install -r requirements.txt

# 3. Convert (Element Mode - editable)
python pdf2ppt.py input.pdf

# 4. Convert (Image Mode - pixel-perfect)
python pdf2ppt.py input.pdf -i

# 5. Specify output path
python pdf2ppt.py input.pdf -o presentation.pptx
```

## Project Structure

```
pdf2ppt/
├── pdf2ppt.py                 # Main converter (PdfToPptConverter)
├── requirements.txt           # Dependencies (PyMuPDF, python-pptx, Pillow)
└── LICENSE
```

## Usage

```bash
python pdf2ppt.py <input.pdf> [-o output.pptx] [-i] [--dpi 300]
```

| Option | Description | Default |
|--------|-------------|---------|
| `<input.pdf>` | 输入 PDF 文件路径 | (必填) |
| `-o, --output` | 输出 PPTX 文件路径 | `<input>.pptx` |
| `-i, --image` | 使用 Image Mode（整页图片） | Element Mode |
| `--dpi` | Image Mode 渲染 DPI | `300` |

## License

MIT
