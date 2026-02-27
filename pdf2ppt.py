import os
import fitz  # PyMuPDF库，用于读取PDF
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from PIL import Image
import io


# 辅助函数：检查一个矩形是否在任何其他矩形区域内
def is_rect_inside_any(rect, container_rects):
    """检查 rect 是否被 container_rects中的任何一个所包含"""
    for container in container_rects:
        if container.contains(rect):
            return True
    return False


class PdfToPptConverter:
    def __init__(self, pdf_path, ppt_path=None):
        """初始化转换器"""
        self.pdf_path = pdf_path
        if ppt_path:
            self.ppt_path = ppt_path
        else:
            base = os.path.splitext(pdf_path)[0]
            self.ppt_path = f"{base}.pptx"

        self.pdf_document = fitz.open(pdf_path)
        self.prs = Presentation()

        if len(self.pdf_document) > 0:
            first_page = self.pdf_document.load_page(0)
            page_rect = first_page.rect
            width_in = page_rect.width / 72
            height_in = page_rect.height / 72
            self.prs.slide_width = Inches(width_in)
            self.prs.slide_height = Inches(height_in)

        self.blank_layout = self.prs.slide_layouts[6]

    def convert(self, use_images=False, image_dpi=300):
        """
        【全新流程】执行转换：
        1. 将页面转为图片（如果用户选择）
        2. 否则，先处理表格
        3. 再处理表格之外的文本
        4. 最后处理图片
        """
        print("开始转换...")
        for page_num in range(len(self.pdf_document)):
            page = self.pdf_document.load_page(page_num)
            print(f"处理第 {page_num + 1}/{len(self.pdf_document)} 页...")

            slide = self.prs.slides.add_slide(self.blank_layout)

            if use_images:
                # 模式一：整个页面转为图片，最简单保真，但完全不可编辑
                pix = page.get_pixmap(dpi=image_dpi)
                img_byte_arr = io.BytesIO(pix.tobytes())
                slide.shapes.add_picture(img_byte_arr, Inches(0), Inches(0), height=self.prs.slide_height)
            else:
                # 模式二：分别处理元素，保持可编辑性

                # 1. 优先处理表格，并获取其区域
                table_areas = self._add_tables_to_slide(slide, page)

                # 2. 处理文本，但跳过表格区域内的文本
                self._add_text_to_slide(slide, page, table_areas)

                # 3. 处理图片
                self._add_images_to_slide(slide, page)

        self.prs.save(self.ppt_path)
        print(f"转换完成，PPT已保存至: {self.ppt_path}")

    def _add_tables_to_slide(self, slide, page):
        table_areas = []
        try:
            # 查找页面上的所有表格
            tables = page.find_tables()
            print(f"  - 在第 {page.number + 1} 页找到 {len(tables.tables)} 个表格。")

            for tbl_finder in tables:
                bbox = fitz.Rect(tbl_finder.bbox)  # 获取表格的包围盒
                table_areas.append(bbox)

                # 提取表格内容
                rows_data = tbl_finder.extract()
                if not rows_data:
                    continue

                num_rows = len(rows_data)
                num_cols = len(rows_data[0]) if num_rows > 0 else 0
                if num_rows == 0 or num_cols == 0:
                    continue

                # 在PPT中创建表格
                left = Inches(bbox.x0 / 72)
                top = Inches(bbox.y0 / 72)
                width = Inches(bbox.width / 72)
                height = Inches(bbox.height / 72)

                shape = slide.shapes.add_table(num_rows, num_cols, left, top, width, height)
                ppt_table = shape.table

                # 填充内容并设置样式
                for r_idx, row_data in enumerate(rows_data):
                    for c_idx, cell_text in enumerate(row_data):
                        cell = ppt_table.cell(r_idx, c_idx)
                        cell.text = str(cell_text) if cell_text else ""

                        # 基础样式设置
                        para = cell.text_frame.paragraphs[0]
                        para.font.size = Pt(9)  # 可以设置一个默认字体大小
                        para.font.name = 'Calibri'  # 默认字体
                        cell.vertical_anchor = MSO_ANCHOR.MIDDLE  # 垂直居中
                        para.alignment = PP_ALIGN.CENTER  # 水平居中

        except Exception as e:
            print(f"  - 处理表格时出错: {e}")

        return table_areas

    def _add_text_to_slide(self, slide, page, table_areas):
        blocks = page.get_text("dict", flags=fitz.TEXTFLAGS_TEXT)["blocks"]

        for block in blocks:
            if block['type'] != 0 or "lines" not in block:
                continue

            block_rect = fitz.Rect(block["bbox"])

            if is_rect_inside_any(block_rect, table_areas):
                continue

            x1, y1, x2, y2 = block_rect
            left = Inches(x1 / 72)
            top = Inches(y1 / 72)
            width = Inches(((x2 - x1) + 2) / 72)  # 保留宽度缓冲
            height = Inches((y2 - y1) / 72)

            txBox = slide.shapes.add_textbox(left, top, width, height)
            tf = txBox.text_frame
            tf.word_wrap = True
            tf.margin_top = Pt(0)
            tf.margin_bottom = Pt(0)
            tf.margin_left = Pt(0)
            tf.margin_right = Pt(0)
            tf.clear()

            p = tf.add_paragraph()
            p.alignment = PP_ALIGN.LEFT

            for i, line in enumerate(block["lines"]):
                for span in line["spans"]:
                    run = p.add_run()
                    run.text = span["text"]

                    font = run.font
                    font.name = span["font"]
                    font.size = Pt(span["size"])

                    is_bold = (span['flags'] & (1 << 4)) != 0
                    is_italic = (span['flags'] & (1 << 1)) != 0
                    font.bold = is_bold
                    font.italic = is_italic

                    color_int = span['color']
                    r, g, b = (color_int >> 16) & 0xFF, (color_int >> 8) & 0xFF, color_int & 0xFF
                    font.color.rgb = RGBColor(r, g, b)

                if i < len(block["lines"]) - 1:
                    p.add_run().text = ' '

    def _add_images_to_slide(self, slide, page):
        """将PDF中的图片添加到幻灯片"""
        image_list = page.get_images(full=True)
        for img_index, img in enumerate(image_list):
            xref = img[0]
            try:
                base_image = self.pdf_document.extract_image(xref)
                image_bytes = base_image["image"]

                img_rects = page.get_image_rects(xref)
                for rect in img_rects:
                    left_in, top_in = Inches(rect.x0 / 72), Inches(rect.y0 / 72)
                    width_in = Inches(rect.width / 72)

                    img_stream = io.BytesIO(image_bytes)
                    slide.shapes.add_picture(img_stream, left_in, top_in, width=width_in)
            except Exception as e:
                print(f"  - 插入图片 xref={xref} 时出错: {e}")


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description='将PDF智能转换为可编辑的PPT，优先处理表格')
    parser.add_argument('pdf_path', help='PDF文件路径')
    parser.add_argument('-o', '--output', help='输出PPT文件路径')
    parser.add_argument('-i', '--images', action='store_true',
                        help='将PDF页面转为图片插入PPT（文本不可编辑，但布局最精确）')
    parser.add_argument('-d', '--dpi', type=int, default=300,
                        help='图片DPI，仅当使用-i选项时有效')

    args = parser.parse_args()

    converter = PdfToPptConverter(args.pdf_path, args.output)
    converter.convert(use_images=args.images, image_dpi=args.dpi)