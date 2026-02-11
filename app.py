#!/usr/bin/env python3
"""
Ethan's Tool Kingdom - PDF 工具箱后端服务
"""

import os
import uuid
import tempfile
import shutil
import zipfile
import io
from flask import Flask, request, send_file, jsonify, render_template
from werkzeug.utils import secure_filename
import fitz  # PyMuPDF
from pptx import Presentation
from pptx.util import Emu
from PIL import Image
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

app = Flask(__name__, static_folder='static', template_folder='templates')
app.config['MAX_CONTENT_LENGTH'] = 200 * 1024 * 1024  # 200MB
app.config['UPLOAD_FOLDER'] = tempfile.mkdtemp()

ALLOWED_EXTENSIONS = {'pdf', 'doc', 'docx', 'ppt', 'pptx', 'xls', 'xlsx',
                      'jpg', 'jpeg', 'png', 'gif', 'bmp', 'webp', 'html', 'htm'}


def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


def get_temp_path(ext=''):
    return os.path.join(app.config['UPLOAD_FOLDER'], f"{uuid.uuid4().hex}{ext}")


# ======================== PDF 转换功能 ========================

def pdf_to_pptx_convert(pdf_path, output_path):
    """PDF 转 PPTX"""
    doc = fitz.open(pdf_path)
    prs = Presentation()
    mat = fitz.Matrix(2.0, 2.0)
    with tempfile.TemporaryDirectory() as tmp_dir:
        for i in range(len(doc)):
            page = doc[i]
            pix = page.get_pixmap(matrix=mat)
            img_path = os.path.join(tmp_dir, f"page_{i}.png")
            pix.save(img_path)
            if i == 0:
                prs.slide_width = Emu(int(page.rect.width * 12700))
                prs.slide_height = Emu(int(page.rect.height * 12700))
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            slide.shapes.add_picture(img_path, Emu(0), Emu(0), prs.slide_width, prs.slide_height)
    doc.close()
    prs.save(output_path)


def pdf_to_word_convert(pdf_path, output_path):
    """PDF 转 Word - 提取文本和图片"""
    doc = fitz.open(pdf_path)
    word_doc = Document()
    for i in range(len(doc)):
        page = doc[i]
        # 提取文本
        text = page.get_text("text")
        if text.strip():
            for line in text.split('\n'):
                if line.strip():
                    word_doc.add_paragraph(line)
        # 提取图片
        mat = fitz.Matrix(2.0, 2.0)
        pix = page.get_pixmap(matrix=mat)
        img_path = get_temp_path('.png')
        pix.save(img_path)
        word_doc.add_picture(img_path, width=Inches(6.5))
        if i < len(doc) - 1:
            word_doc.add_page_break()
        try:
            os.remove(img_path)
        except:
            pass
    doc.close()
    word_doc.save(output_path)


def pdf_to_jpg_convert(pdf_path, output_dir):
    """PDF 转 JPG - 每页一张图"""
    doc = fitz.open(pdf_path)
    mat = fitz.Matrix(2.0, 2.0)
    paths = []
    for i in range(len(doc)):
        page = doc[i]
        pix = page.get_pixmap(matrix=mat)
        img_path = os.path.join(output_dir, f"page_{i + 1}.jpg")
        # 先保存为 PNG 再转 JPG
        png_path = os.path.join(output_dir, f"page_{i + 1}.png")
        pix.save(png_path)
        img = Image.open(png_path).convert('RGB')
        img.save(img_path, 'JPEG', quality=95)
        os.remove(png_path)
        paths.append(img_path)
    doc.close()
    return paths


def pdf_to_excel_convert(pdf_path, output_path):
    """PDF 转 Excel - 提取表格数据"""
    import xlsxwriter
    doc = fitz.open(pdf_path)
    workbook = xlsxwriter.Workbook(output_path)
    for i in range(len(doc)):
        page = doc[i]
        worksheet = workbook.add_worksheet(f"Page_{i + 1}")
        # 提取文本并尝试按行列整理
        text = page.get_text("text")
        lines = text.split('\n')
        for row_idx, line in enumerate(lines):
            cells = line.split('\t') if '\t' in line else [line]
            for col_idx, cell in enumerate(cells):
                worksheet.write(row_idx, col_idx, cell.strip())
    doc.close()
    workbook.close()


def pdf_to_pdfa_convert(pdf_path, output_path):
    """PDF 转 PDF/A（简化版 - 重新保存）"""
    doc = fitz.open(pdf_path)
    doc.save(output_path, deflate=True, garbage=4)
    doc.close()


# ======================== 转换为 PDF ========================

def jpg_to_pdf_convert(image_paths, output_path):
    """图片转 PDF"""
    doc = fitz.open()
    for img_path in image_paths:
        img = fitz.open(img_path)
        rect = img[0].rect
        pdf_bytes = img.convert_to_pdf()
        img.close()
        img_pdf = fitz.open("pdf", pdf_bytes)
        page = doc.new_page(width=rect.width, height=rect.height)
        page.show_pdf_page(page.rect, img_pdf, 0)
        img_pdf.close()
    doc.save(output_path)
    doc.close()


def word_to_pdf_convert(word_path, output_path):
    """Word 转 PDF - 使用文本渲染"""
    word_doc = Document(word_path)
    doc = fitz.open()
    # 提取所有文本内容
    page_height = 842  # A4
    page_width = 595
    margin = 50
    y_pos = margin
    page = doc.new_page(width=page_width, height=page_height)
    font_size = 11
    line_height = font_size * 1.5

    for para in word_doc.paragraphs:
        text = para.text
        if not text.strip():
            y_pos += line_height
            if y_pos > page_height - margin:
                page = doc.new_page(width=page_width, height=page_height)
                y_pos = margin
            continue

        # 自动换行
        words = text
        max_chars_per_line = int((page_width - 2 * margin) / (font_size * 0.5))
        lines = []
        while len(words) > max_chars_per_line:
            lines.append(words[:max_chars_per_line])
            words = words[max_chars_per_line:]
        if words:
            lines.append(words)

        for line in lines:
            if y_pos > page_height - margin:
                page = doc.new_page(width=page_width, height=page_height)
                y_pos = margin
            page.insert_text((margin, y_pos), line, fontsize=font_size)
            y_pos += line_height

    doc.save(output_path)
    doc.close()


def pptx_to_pdf_convert(pptx_path, output_path):
    """PPTX 转 PDF - 将每页渲染为图片再转 PDF"""
    prs = Presentation(pptx_path)
    doc = fitz.open()
    slide_width = prs.slide_width
    slide_height = prs.slide_height
    # 转换 EMU 到点
    w_pt = slide_width / 12700
    h_pt = slide_height / 12700

    for i, slide in enumerate(prs.slides):
        page = doc.new_page(width=w_pt, height=h_pt)
        # 提取幻灯片中的文本
        y_offset = 50
        for shape in slide.shapes:
            if hasattr(shape, "text") and shape.text.strip():
                page.insert_text((50, y_offset), shape.text, fontsize=12)
                y_offset += 20
            if shape.shape_type == 13:  # Picture
                try:
                    img_data = shape.image.blob
                    img_path = get_temp_path('.png')
                    with open(img_path, 'wb') as f:
                        f.write(img_data)
                    img_rect = fitz.Rect(shape.left / 12700, shape.top / 12700,
                                         (shape.left + shape.width) / 12700,
                                         (shape.top + shape.height) / 12700)
                    page.insert_image(img_rect, filename=img_path)
                    os.remove(img_path)
                except:
                    pass

    doc.save(output_path)
    doc.close()


def excel_to_pdf_convert(excel_path, output_path):
    """Excel 转 PDF - 读取数据并渲染"""
    import openpyxl
    wb = openpyxl.load_workbook(excel_path)
    doc = fitz.open()
    page_width = 842  # A4 横向
    page_height = 595
    margin = 40

    for sheet in wb.worksheets:
        page = doc.new_page(width=page_width, height=page_height)
        page.insert_text((margin, margin), f"Sheet: {sheet.title}", fontsize=14)
        y_pos = margin + 30
        for row in sheet.iter_rows(values_only=True):
            if y_pos > page_height - margin:
                page = doc.new_page(width=page_width, height=page_height)
                y_pos = margin
            row_text = "  |  ".join([str(cell) if cell is not None else "" for cell in row])
            page.insert_text((margin, y_pos), row_text[:120], fontsize=9)
            y_pos += 15

    doc.save(output_path)
    doc.close()


def html_to_pdf_convert(html_path, output_path):
    """HTML 转 PDF"""
    with open(html_path, 'r', encoding='utf-8', errors='ignore') as f:
        html_content = f.read()
    # 使用 fitz 的 Story 或简单文本提取
    import re
    text = re.sub(r'<[^>]+>', '\n', html_content)
    text = re.sub(r'\n{3,}', '\n\n', text)
    doc = fitz.open()
    page_width = 595
    page_height = 842
    margin = 50
    page = doc.new_page(width=page_width, height=page_height)
    y_pos = margin
    for line in text.split('\n'):
        line = line.strip()
        if not line:
            y_pos += 10
            continue
        if y_pos > page_height - margin:
            page = doc.new_page(width=page_width, height=page_height)
            y_pos = margin
        max_chars = int((page_width - 2 * margin) / 5)
        while len(line) > max_chars:
            page.insert_text((margin, y_pos), line[:max_chars], fontsize=10)
            y_pos += 14
            line = line[max_chars:]
            if y_pos > page_height - margin:
                page = doc.new_page(width=page_width, height=page_height)
                y_pos = margin
        page.insert_text((margin, y_pos), line, fontsize=10)
        y_pos += 14
    doc.save(output_path)
    doc.close()


# ======================== 组织 PDF ========================

def merge_pdfs(pdf_paths, output_path):
    """合并 PDF"""
    result = fitz.open()
    for pdf_path in pdf_paths:
        doc = fitz.open(pdf_path)
        result.insert_pdf(doc)
        doc.close()
    result.save(output_path)
    result.close()


def split_pdf(pdf_path, output_dir):
    """拆分 PDF - 每页一个文件"""
    doc = fitz.open(pdf_path)
    paths = []
    for i in range(len(doc)):
        new_doc = fitz.open()
        new_doc.insert_pdf(doc, from_page=i, to_page=i)
        out_path = os.path.join(output_dir, f"page_{i + 1}.pdf")
        new_doc.save(out_path)
        new_doc.close()
        paths.append(out_path)
    doc.close()
    return paths


def remove_pages(pdf_path, pages_to_remove, output_path):
    """删除指定页"""
    doc = fitz.open(pdf_path)
    pages_to_remove = sorted(set(pages_to_remove), reverse=True)
    for p in pages_to_remove:
        if 0 <= p < len(doc):
            doc.delete_page(p)
    doc.save(output_path)
    doc.close()


def extract_pages(pdf_path, pages_to_extract, output_path):
    """提取指定页"""
    doc = fitz.open(pdf_path)
    new_doc = fitz.open()
    for p in sorted(pages_to_extract):
        if 0 <= p < len(doc):
            new_doc.insert_pdf(doc, from_page=p, to_page=p)
    new_doc.save(output_path)
    new_doc.close()
    doc.close()


def organize_pdf(pdf_path, page_order, output_path):
    """重排 PDF 页面"""
    doc = fitz.open(pdf_path)
    new_doc = fitz.open()
    for p in page_order:
        if 0 <= p < len(doc):
            new_doc.insert_pdf(doc, from_page=p, to_page=p)
    new_doc.save(output_path)
    new_doc.close()
    doc.close()


# ======================== 优化 PDF ========================

def compress_pdf(pdf_path, output_path):
    """压缩 PDF"""
    doc = fitz.open(pdf_path)
    doc.save(output_path, deflate=True, garbage=4, clean=True)
    doc.close()


def repair_pdf(pdf_path, output_path):
    """修复 PDF"""
    doc = fitz.open(pdf_path)
    doc.save(output_path, garbage=4, deflate=True, clean=True)
    doc.close()


def ocr_pdf(pdf_path, output_path):
    """OCR PDF（基础版 - 重新保存并优化文本层）"""
    doc = fitz.open(pdf_path)
    doc.save(output_path, garbage=4, deflate=True)
    doc.close()


# ======================== 编辑 PDF ========================

def rotate_pdf(pdf_path, rotation, output_path):
    """旋转 PDF"""
    doc = fitz.open(pdf_path)
    for page in doc:
        page.set_rotation(rotation)
    doc.save(output_path)
    doc.close()


def add_page_numbers(pdf_path, output_path):
    """添加页码"""
    doc = fitz.open(pdf_path)
    for i, page in enumerate(doc):
        rect = page.rect
        text = f"- {i + 1} -"
        point = fitz.Point(rect.width / 2 - 15, rect.height - 30)
        page.insert_text(point, text, fontsize=10, color=(0.3, 0.3, 0.3))
    doc.save(output_path)
    doc.close()


def add_watermark(pdf_path, watermark_text, output_path):
    """添加水印"""
    doc = fitz.open(pdf_path)
    for page in doc:
        rect = page.rect
        # 在页面中央添加半透明水印
        point = fitz.Point(rect.width / 2 - 100, rect.height / 2)
        page.insert_text(point, watermark_text, fontsize=40,
                         color=(0.8, 0.8, 0.8), rotate=45)
    doc.save(output_path)
    doc.close()


def crop_pdf(pdf_path, margin_pct, output_path):
    """裁剪 PDF"""
    doc = fitz.open(pdf_path)
    for page in doc:
        rect = page.rect
        dx = rect.width * margin_pct / 100
        dy = rect.height * margin_pct / 100
        new_rect = fitz.Rect(rect.x0 + dx, rect.y0 + dy,
                             rect.x1 - dx, rect.y1 - dy)
        page.set_cropbox(new_rect)
    doc.save(output_path)
    doc.close()


# ======================== API 路由 ========================

@app.route('/')
def index():
    return render_template('index.html')


@app.route('/tool/<tool_name>')
def tool_page(tool_name):
    return render_template('tool.html', tool_name=tool_name)


@app.route('/api/convert', methods=['POST'])
def convert():
    tool = request.form.get('tool', '')
    files = request.files.getlist('files')

    if not files or not files[0].filename:
        return jsonify({'error': '请上传文件'}), 400

    try:
        if tool == 'pdf-to-pptx':
            f = files[0]
            input_path = get_temp_path('.pdf')
            output_path = get_temp_path('.pptx')
            f.save(input_path)
            pdf_to_pptx_convert(input_path, output_path)
            return send_file(output_path, as_attachment=True,
                             download_name=f.filename.rsplit('.', 1)[0] + '.pptx')

        elif tool == 'pdf-to-word':
            f = files[0]
            input_path = get_temp_path('.pdf')
            output_path = get_temp_path('.docx')
            f.save(input_path)
            pdf_to_word_convert(input_path, output_path)
            return send_file(output_path, as_attachment=True,
                             download_name=f.filename.rsplit('.', 1)[0] + '.docx')

        elif tool == 'pdf-to-jpg':
            f = files[0]
            input_path = get_temp_path('.pdf')
            f.save(input_path)
            output_dir = get_temp_path()
            os.makedirs(output_dir, exist_ok=True)
            paths = pdf_to_jpg_convert(input_path, output_dir)
            if len(paths) == 1:
                return send_file(paths[0], as_attachment=True,
                                 download_name='page_1.jpg')
            # 多个文件打包为 zip
            zip_path = get_temp_path('.zip')
            with zipfile.ZipFile(zip_path, 'w') as zf:
                for p in paths:
                    zf.write(p, os.path.basename(p))
            return send_file(zip_path, as_attachment=True,
                             download_name=f.filename.rsplit('.', 1)[0] + '_images.zip')

        elif tool == 'pdf-to-excel':
            f = files[0]
            input_path = get_temp_path('.pdf')
            output_path = get_temp_path('.xlsx')
            f.save(input_path)
            pdf_to_excel_convert(input_path, output_path)
            return send_file(output_path, as_attachment=True,
                             download_name=f.filename.rsplit('.', 1)[0] + '.xlsx')

        elif tool == 'pdf-to-pdfa':
            f = files[0]
            input_path = get_temp_path('.pdf')
            output_path = get_temp_path('.pdf')
            f.save(input_path)
            pdf_to_pdfa_convert(input_path, output_path)
            return send_file(output_path, as_attachment=True,
                             download_name=f.filename.rsplit('.', 1)[0] + '_pdfa.pdf')

        elif tool == 'jpg-to-pdf':
            input_paths = []
            for f in files:
                p = get_temp_path('.' + f.filename.rsplit('.', 1)[1].lower())
                f.save(p)
                input_paths.append(p)
            output_path = get_temp_path('.pdf')
            jpg_to_pdf_convert(input_paths, output_path)
            return send_file(output_path, as_attachment=True,
                             download_name='converted.pdf')

        elif tool == 'word-to-pdf':
            f = files[0]
            input_path = get_temp_path('.docx')
            output_path = get_temp_path('.pdf')
            f.save(input_path)
            word_to_pdf_convert(input_path, output_path)
            return send_file(output_path, as_attachment=True,
                             download_name=f.filename.rsplit('.', 1)[0] + '.pdf')

        elif tool == 'pptx-to-pdf':
            f = files[0]
            input_path = get_temp_path('.pptx')
            output_path = get_temp_path('.pdf')
            f.save(input_path)
            pptx_to_pdf_convert(input_path, output_path)
            return send_file(output_path, as_attachment=True,
                             download_name=f.filename.rsplit('.', 1)[0] + '.pdf')

        elif tool == 'excel-to-pdf':
            f = files[0]
            input_path = get_temp_path('.xlsx')
            output_path = get_temp_path('.pdf')
            f.save(input_path)
            excel_to_pdf_convert(input_path, output_path)
            return send_file(output_path, as_attachment=True,
                             download_name=f.filename.rsplit('.', 1)[0] + '.pdf')

        elif tool == 'html-to-pdf':
            f = files[0]
            input_path = get_temp_path('.html')
            output_path = get_temp_path('.pdf')
            f.save(input_path)
            html_to_pdf_convert(input_path, output_path)
            return send_file(output_path, as_attachment=True,
                             download_name=f.filename.rsplit('.', 1)[0] + '.pdf')

        elif tool == 'merge-pdf':
            input_paths = []
            for f in files:
                p = get_temp_path('.pdf')
                f.save(p)
                input_paths.append(p)
            output_path = get_temp_path('.pdf')
            merge_pdfs(input_paths, output_path)
            return send_file(output_path, as_attachment=True,
                             download_name='merged.pdf')

        elif tool == 'split-pdf':
            f = files[0]
            input_path = get_temp_path('.pdf')
            f.save(input_path)
            output_dir = get_temp_path()
            os.makedirs(output_dir, exist_ok=True)
            paths = split_pdf(input_path, output_dir)
            zip_path = get_temp_path('.zip')
            with zipfile.ZipFile(zip_path, 'w') as zf:
                for p in paths:
                    zf.write(p, os.path.basename(p))
            return send_file(zip_path, as_attachment=True,
                             download_name=f.filename.rsplit('.', 1)[0] + '_split.zip')

        elif tool == 'remove-pages':
            f = files[0]
            pages = request.form.get('pages', '')
            pages_list = [int(p.strip()) - 1 for p in pages.split(',') if p.strip().isdigit()]
            input_path = get_temp_path('.pdf')
            output_path = get_temp_path('.pdf')
            f.save(input_path)
            remove_pages(input_path, pages_list, output_path)
            return send_file(output_path, as_attachment=True,
                             download_name=f.filename.rsplit('.', 1)[0] + '_removed.pdf')

        elif tool == 'extract-pages':
            f = files[0]
            pages = request.form.get('pages', '')
            pages_list = [int(p.strip()) - 1 for p in pages.split(',') if p.strip().isdigit()]
            input_path = get_temp_path('.pdf')
            output_path = get_temp_path('.pdf')
            f.save(input_path)
            extract_pages(input_path, pages_list, output_path)
            return send_file(output_path, as_attachment=True,
                             download_name=f.filename.rsplit('.', 1)[0] + '_extracted.pdf')

        elif tool == 'organize-pdf':
            f = files[0]
            order = request.form.get('order', '')
            order_list = [int(p.strip()) - 1 for p in order.split(',') if p.strip().isdigit()]
            input_path = get_temp_path('.pdf')
            output_path = get_temp_path('.pdf')
            f.save(input_path)
            organize_pdf(input_path, order_list, output_path)
            return send_file(output_path, as_attachment=True,
                             download_name=f.filename.rsplit('.', 1)[0] + '_organized.pdf')

        elif tool == 'compress-pdf':
            f = files[0]
            input_path = get_temp_path('.pdf')
            output_path = get_temp_path('.pdf')
            f.save(input_path)
            compress_pdf(input_path, output_path)
            return send_file(output_path, as_attachment=True,
                             download_name=f.filename.rsplit('.', 1)[0] + '_compressed.pdf')

        elif tool == 'repair-pdf':
            f = files[0]
            input_path = get_temp_path('.pdf')
            output_path = get_temp_path('.pdf')
            f.save(input_path)
            repair_pdf(input_path, output_path)
            return send_file(output_path, as_attachment=True,
                             download_name=f.filename.rsplit('.', 1)[0] + '_repaired.pdf')

        elif tool == 'ocr-pdf':
            f = files[0]
            input_path = get_temp_path('.pdf')
            output_path = get_temp_path('.pdf')
            f.save(input_path)
            ocr_pdf(input_path, output_path)
            return send_file(output_path, as_attachment=True,
                             download_name=f.filename.rsplit('.', 1)[0] + '_ocr.pdf')

        elif tool == 'rotate-pdf':
            f = files[0]
            rotation = int(request.form.get('rotation', 90))
            input_path = get_temp_path('.pdf')
            output_path = get_temp_path('.pdf')
            f.save(input_path)
            rotate_pdf(input_path, rotation, output_path)
            return send_file(output_path, as_attachment=True,
                             download_name=f.filename.rsplit('.', 1)[0] + '_rotated.pdf')

        elif tool == 'add-page-numbers':
            f = files[0]
            input_path = get_temp_path('.pdf')
            output_path = get_temp_path('.pdf')
            f.save(input_path)
            add_page_numbers(input_path, output_path)
            return send_file(output_path, as_attachment=True,
                             download_name=f.filename.rsplit('.', 1)[0] + '_numbered.pdf')

        elif tool == 'add-watermark':
            f = files[0]
            watermark = request.form.get('watermark', 'WATERMARK')
            input_path = get_temp_path('.pdf')
            output_path = get_temp_path('.pdf')
            f.save(input_path)
            add_watermark(input_path, watermark, output_path)
            return send_file(output_path, as_attachment=True,
                             download_name=f.filename.rsplit('.', 1)[0] + '_watermarked.pdf')

        elif tool == 'crop-pdf':
            f = files[0]
            margin_pct = float(request.form.get('margin', 10))
            input_path = get_temp_path('.pdf')
            output_path = get_temp_path('.pdf')
            f.save(input_path)
            crop_pdf(input_path, margin_pct, output_path)
            return send_file(output_path, as_attachment=True,
                             download_name=f.filename.rsplit('.', 1)[0] + '_cropped.pdf')

        elif tool == 'scan-to-pdf':
            # 扫描件转 PDF - 就是图片转 PDF
            input_paths = []
            for f in files:
                p = get_temp_path('.' + f.filename.rsplit('.', 1)[1].lower())
                f.save(p)
                input_paths.append(p)
            output_path = get_temp_path('.pdf')
            jpg_to_pdf_convert(input_paths, output_path)
            return send_file(output_path, as_attachment=True,
                             download_name='scanned.pdf')

        elif tool == 'edit-pdf':
            # 编辑 PDF - 添加文本注释
            f = files[0]
            text = request.form.get('text', '')
            page_num = int(request.form.get('page', 1)) - 1
            x = float(request.form.get('x', 50))
            y = float(request.form.get('y', 50))
            input_path = get_temp_path('.pdf')
            output_path = get_temp_path('.pdf')
            f.save(input_path)
            doc = fitz.open(input_path)
            if 0 <= page_num < len(doc):
                page = doc[page_num]
                page.insert_text((x, y), text, fontsize=12, color=(0, 0, 0))
            doc.save(output_path)
            doc.close()
            return send_file(output_path, as_attachment=True,
                             download_name=f.filename.rsplit('.', 1)[0] + '_edited.pdf')

        else:
            return jsonify({'error': f'不支持的工具: {tool}'}), 400

    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/translate', methods=['POST'])
def translate_text():
    """使用 Google Translate 免费 API 翻译文本"""
    import urllib.request
    import urllib.parse
    import json as json_mod

    data = request.get_json()
    text = data.get('text', '')
    source = data.get('source', 'auto')
    target = data.get('target', 'en')

    if not text:
        return jsonify({'error': 'No text provided'}), 400

    try:
        encoded_text = urllib.parse.quote(text)
        url = f"https://translate.googleapis.com/translate_a/single?client=gtx&sl={source}&tl={target}&dt=t&q={encoded_text}"
        req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
        with urllib.request.urlopen(req, timeout=30) as resp:
            result = json_mod.loads(resp.read().decode('utf-8'))
        translated = ''.join([item[0] for item in result[0] if item[0]])
        return jsonify({'translated': translated})
    except Exception as e:
        return jsonify({'error': str(e)}), 500


def _google_translate(text, source, target):
    """内部翻译函数，使用 Google Translate 免费 API"""
    import urllib.request
    import urllib.parse
    import json as json_mod
    import time

    if not text or not text.strip():
        return text

    # 分段翻译（Google 单次最大约 5000 字符）
    max_len = 4500
    if len(text) <= max_len:
        segments = [text]
    else:
        segments = []
        remaining = text
        while remaining:
            if len(remaining) <= max_len:
                segments.append(remaining)
                break
            # 在换行符处分割
            cut = remaining[:max_len].rfind('\n')
            if cut < max_len // 2:
                cut = max_len
            segments.append(remaining[:cut])
            remaining = remaining[cut:].lstrip('\n')

    results = []
    for seg in segments:
        encoded = urllib.parse.quote(seg)
        url = f"https://translate.googleapis.com/translate_a/single?client=gtx&sl={source}&tl={target}&dt=t&q={encoded}"
        req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
        with urllib.request.urlopen(req, timeout=60) as resp:
            data = json_mod.loads(resp.read().decode('utf-8'))
        translated = ''.join([item[0] for item in data[0] if item[0]])
        results.append(translated)
        if len(segments) > 1:
            time.sleep(0.3)  # 避免频率限制

    return '\n'.join(results)


def _translate_desk_workflow(workflow, source, target):
    """翻译 Desk 工作流的所有文本字段"""
    import copy
    wf = copy.deepcopy(workflow)

    def t(text):
        return _google_translate(text, source, target)

    # 翻译顶层 name
    if wf.get('name'):
        wf['name'] = t(wf['name'])

    # startNode
    for node in wf.get('startNode', []):
        if node.get('name'):
            node['name'] = t(node['name'])
        nd = node.get('nodeData', {})
        if nd.get('nodeName'):
            nd['nodeName'] = t(nd['nodeName'])
        if nd.get('desc'):
            nd['desc'] = t(nd['desc'])
        if nd.get('intentions'):
            nd['intentions'] = [t(i) for i in nd['intentions']]
        for edge in node.get('outEdges', []):
            if edge.get('name'):
                edge['name'] = t(edge['name'])

    # branchNode
    for node in wf.get('branchNode', []):
        if node.get('name'):
            node['name'] = t(node['name'])
        nd = node.get('nodeData', {})
        if nd.get('nodeName'):
            nd['nodeName'] = t(nd['nodeName'])
        if nd.get('tip'):
            nd['tip'] = t(nd['tip'])
        for br in nd.get('branches', []):
            if br.get('content'):
                br['content'] = t(br['content'])
        for edge in node.get('outEdges', []):
            if edge.get('name'):
                edge['name'] = t(edge['name'])

    # replyMessageNode
    for node in wf.get('replyMessageNode', []):
        if node.get('name'):
            node['name'] = t(node['name'])
        nd = node.get('nodeData', {})
        if nd.get('nodeName'):
            nd['nodeName'] = t(nd['nodeName'])
        if nd.get('content'):
            nd['content'] = t(nd['content'])

    # transToHumanNode
    for node in wf.get('transToHumanNode', []):
        if node.get('name'):
            node['name'] = t(node['name'])
        nd = node.get('nodeData', {})
        if nd.get('nodeName'):
            nd['nodeName'] = t(nd['nodeName'])

    # formSaveNode
    for node in wf.get('formSaveNode', []):
        if node.get('name'):
            node['name'] = t(node['name'])
        nd = node.get('nodeData', {})
        if nd.get('nodeName'):
            nd['nodeName'] = t(nd['nodeName'])
        if nd.get('tip'):
            nd['tip'] = t(nd['tip'])
        for iv in nd.get('inputVariables', []):
            if iv.get('name'):
                iv['name'] = t(iv['name'])
            if iv.get('placeholder'):
                iv['placeholder'] = t(iv['placeholder'])

    # messageNode (英文版 Desk 格式)
    for node in wf.get('messageNode', []):
        if node.get('name'):
            node['name'] = t(node['name'])
        nd = node.get('nodeData', {})
        if nd.get('nodeName'):
            nd['nodeName'] = t(nd['nodeName'])
        for reply in nd.get('replies', []):
            if reply.get('content'):
                reply['content'] = t(reply['content'])

    # endNode
    for node in wf.get('endNode', []):
        if node.get('name'):
            node['name'] = t(node['name'])
        nd = node.get('nodeData', {})
        if nd.get('nodeName'):
            nd['nodeName'] = t(nd['nodeName'])

    return wf


def _translate_voice_workflow(workflow, source, target):
    """翻译 Voice IVR 工作流的所有文本字段"""
    import copy
    wf = copy.deepcopy(workflow)

    def t(text):
        return _google_translate(text, source, target)

    ivr = wf.get('ivrData', wf)  # 有些可能没有 ivrData 包裹

    # startNode
    for node in ivr.get('startNode', []):
        if node.get('name'):
            node['name'] = t(node['name'])
        nd = node.get('nodeData', {})
        if nd.get('nodeName'):
            nd['nodeName'] = t(nd['nodeName'])

    # chatNode
    for node in ivr.get('chatNode', []):
        if node.get('name'):
            node['name'] = t(node['name'])
        nd = node.get('nodeData', {})
        if nd.get('welcomeText'):
            nd['welcomeText'] = t(nd['welcomeText'])
        if nd.get('content'):
            nd['content'] = t(nd['content'])
        for br in nd.get('branches', []):
            if br.get('content'):
                br['content'] = t(br['content'])
        for ent in nd.get('entities', []):
            if ent.get('description'):
                ent['description'] = t(ent['description'])
            if ent.get('name') and not ent['name'].startswith('$'):
                ent['name'] = t(ent['name'])

    # messageNode (Voice 也可能有)
    for node in ivr.get('messageNode', []):
        if node.get('name'):
            node['name'] = t(node['name'])
        nd = node.get('nodeData', {})
        if nd.get('nodeName'):
            nd['nodeName'] = t(nd['nodeName'])
        for reply in nd.get('replies', []):
            if reply.get('content'):
                reply['content'] = t(reply['content'])

    # endNode
    for node in ivr.get('endNode', []):
        if node.get('name'):
            node['name'] = t(node['name'])
        nd = node.get('nodeData', {})
        if nd.get('nodeName'):
            nd['nodeName'] = t(nd['nodeName'])

    # transferNode
    for node in ivr.get('transferNode', []):
        if node.get('name'):
            node['name'] = t(node['name'])
        nd = node.get('nodeData', {})
        if nd.get('nodeName'):
            nd['nodeName'] = t(nd['nodeName'])

    return wf


@app.route('/api/translate-workflow', methods=['POST'])
def translate_workflow():
    """翻译工作流 JSON 文件"""
    import json as json_mod

    f = request.files.get('file')
    mode = request.form.get('mode', 'desk')  # desk or voice
    source = request.form.get('source', 'auto')
    target = request.form.get('target', 'en')

    if not f or not f.filename:
        return jsonify({'error': 'No file provided'}), 400

    try:
        content = f.read().decode('utf-8')
        workflow = json_mod.loads(content)

        if mode == 'voice':
            translated = _translate_voice_workflow(workflow, source, target)
        else:
            translated = _translate_desk_workflow(workflow, source, target)

        # 保存翻译后的 JSON 文件
        output_path = get_temp_path('.json')
        with open(output_path, 'w', encoding='utf-8') as out:
            json_mod.dump(translated, out, ensure_ascii=False, indent=2)

        base_name = f.filename.rsplit('.', 1)[0] if '.' in f.filename else f.filename
        download_name = f"{base_name}_{target}.json"

        return send_file(output_path, as_attachment=True,
                         download_name=download_name,
                         mimetype='application/json')

    except json_mod.JSONDecodeError:
        return jsonify({'error': 'Invalid JSON file'}), 400
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/info', methods=['POST'])
def pdf_info():
    """获取 PDF 信息"""
    f = request.files.get('file')
    if not f:
        return jsonify({'error': '请上传文件'}), 400
    input_path = get_temp_path('.pdf')
    f.save(input_path)
    try:
        doc = fitz.open(input_path)
        info = {
            'pages': len(doc),
            'metadata': dict(doc.metadata) if doc.metadata else {},
        }
        doc.close()
        return jsonify(info)
    except Exception as e:
        return jsonify({'error': str(e)}), 500


if __name__ == '__main__':
    os.makedirs('templates', exist_ok=True)
    os.makedirs('static', exist_ok=True)
    port = int(os.environ.get('PORT', 5000))
    app.run(debug=False, port=port, host='0.0.0.0')
