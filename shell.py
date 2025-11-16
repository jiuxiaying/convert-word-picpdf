import os
import sys
from docx2pdf import convert
from pdf2image import convert_from_path
from fpdf import FPDF
import tempfile

# exe 打包后，PyInstaller 会把资源解压到临时目录
if getattr(sys, 'frozen', False):
    base_dir = sys._MEIPASS
else:
    base_dir = os.path.dirname(os.path.abspath(__file__))

POPPLER_PATH = os.path.join(base_dir, "poppler-25.11.0", "Library", "bin")

def word_to_image_pdf(word_path, output_pdf_path, dpi=200):
    """
    将 Word 文档转换为每页都是图片的 PDF
    """
    temp_pdf_path = os.path.join(tempfile.gettempdir(), "temp.pdf")

    # 1. Word -> PDF
    print(f"[INFO] 正在将 Word 转 PDF: {word_path}")
    convert(word_path, temp_pdf_path)

    # 2. PDF -> 图片
    print(f"[INFO] 正在将 PDF 转图片: {temp_pdf_path}")
    images = convert_from_path(temp_pdf_path, dpi=dpi, poppler_path=POPPLER_PATH)

    # 3. 图片 -> PDF
    print(f"[INFO] 正在将图片合成 PDF: {output_pdf_path}")
    first_img = images[0]
    pdf = FPDF(unit="pt", format=[first_img.width, first_img.height])

    for idx, img in enumerate(images):
        img_path = os.path.join(tempfile.gettempdir(), f"temp_img_{idx}.png")
        img.save(img_path, "PNG")
        pdf.add_page()
        pdf.image(img_path, 0, 0, first_img.width, first_img.height)
        os.remove(img_path)

    pdf.output(output_pdf_path)

    # 删除临时 PDF
    if os.path.exists(temp_pdf_path):
        os.remove(temp_pdf_path)

    print(f"[SUCCESS] 转换完成！生成的 PDF：{output_pdf_path}\n")


def batch_convert_word_to_pdf(word_dir):
    """
    批量处理目录下所有 Word 文件
    """
    for filename in os.listdir(word_dir):
        if filename.endswith(".docx") or filename.endswith(".doc"):
            word_path = os.path.join(word_dir, filename)
            pdf_name = os.path.splitext(filename)[0] + ".pdf"
            output_pdf_path = os.path.join(word_dir, pdf_name)
            try:
                word_to_image_pdf(word_path, output_pdf_path)
            except Exception as e:
                print(f"[ERROR] 转换失败: {word_path}，原因: {e}")


if __name__ == "__main__":
    # exe 运行时，使用当前工作目录
    batch_convert_word_to_pdf(os.getcwd())
