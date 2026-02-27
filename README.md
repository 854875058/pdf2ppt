# pdf2ppt

A Python tool that converts PDF files into editable PowerPoint presentations. It intelligently extracts tables, text, and images from each PDF page and reconstructs them as native PowerPoint elements.

## Features

- **Element Mode** (default): Extracts tables, text blocks, and images separately, producing fully editable slides.
- **Image Mode** (`-i`): Renders each PDF page as a high-fidelity image — pixel-perfect layout but not editable.
- Automatic slide size matching based on PDF page dimensions.
- Table detection and reconstruction with cell-level formatting.
- Font size, color, and position preservation for text blocks.

## Installation

```bash
pip install -r requirements.txt
```

### Dependencies

- [PyMuPDF](https://pymupdf.readthedocs.io/) — PDF parsing and rendering
- [python-pptx](https://python-pptx.readthedocs.io/) — PowerPoint file generation
- [Pillow](https://pillow.readthedocs.io/) — Image processing

## Usage

```bash
# Basic conversion (element mode, editable output)
python pdf2ppt.py input.pdf

# Specify output path
python pdf2ppt.py input.pdf -o output.pptx

# Image mode (high fidelity, non-editable)
python pdf2ppt.py input.pdf -i

# Image mode with custom DPI (default: 300)
python pdf2ppt.py input.pdf -i -d 200
```

### Arguments

| Argument | Description |
|----------|-------------|
| `pdf_path` | Path to the input PDF file |
| `-o`, `--output` | Output PPTX file path (default: same name as input) |
| `-i`, `--images` | Use image mode — render pages as images |
| `-d`, `--dpi` | Image DPI, only effective with `-i` (default: 300) |

## How It Works

1. Opens the PDF and sets the slide dimensions to match the first page.
2. For each page:
   - **Element mode**: Detects tables first, then extracts text blocks (skipping table regions), and finally embeds images.
   - **Image mode**: Renders the entire page as a high-resolution image.
3. Saves the resulting PPTX file.

## License

MIT
