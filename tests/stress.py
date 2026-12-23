"""Build synthetic bilingual 100-page documents with embedded 4K pictures."""
from io import BytesIO
from pathlib import Path
from docx import Document
from docx.shared import Inches
from pptx import Presentation
from PIL import Image, ImageDraw

folder = Path(__file__).resolve().parents[1] / ".test"
folder.mkdir(exist_ok=True)
word, deck = Document(), Presentation()
for i in range(100):
    title = f"季度报告 / Quarterly report {i+1:03d}"
    slide = deck.slides.add_slide(deck.slide_layouts[5])
    slide.shapes.title.text = title
    if i:
        word.add_page_break()
    word.add_heading(title, 1)
    for j in range(6):
        word.add_paragraph(f"分组 {j+1} · Synthetic measurements. 记录每组实验结果并核对样本数量。")
    if i % 10 == 0:
        img = Image.new("RGB", (3840, 2160), "#eff6ff")
        draw = ImageDraw.Draw(img)
        for k in range(10):
            draw.rectangle((200+k*350, 400+(k*31+i*23)%1200, 470+k*350, 2000), "#1672bc")
        data = BytesIO()
        img.save(data, "JPEG", quality=93)
        word.add_picture(data, width=Inches(4.8))
        data.seek(0)
        slide.shapes.add_picture(data, Inches(1), Inches(1.9), width=Inches(8))
word.save(folder / "压力测试.docx")
deck.save(folder / "压力测试.pptx")
