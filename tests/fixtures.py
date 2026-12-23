"""Synthetic Office documents only. Never use a real document as a fixture."""
from pathlib import Path
import sys
from docx import Document
from docx.oxml import parse_xml
from docx.shared import Inches
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches as SlideInches
from PIL import Image, ImageDraw

root = Path(__file__).resolve().parents[1] / ".test"
root.mkdir(exist_ok=True)
image = Image.new("RGB", (800, 200), "#edf4fc")
draw = ImageDraw.Draw(image)
for i, height in enumerate([44, 70, 116, 89, 152, 131, 165]):
    draw.rounded_rectangle((35+i*110, 185-height, 110+i*110, 185), 6, "#2979b9")
image.save(root / "bars.png")
doc = Document()
doc.add_heading("季度复盘 · 测试版 | Quarterly Review", 0)
doc.add_paragraph("样例数据仅用于验证中文批注。")
doc.add_picture(str(root / "bars.png"), width=Inches(5))
table = doc.add_table(rows=2, cols=2)
table.style = "Table Grid"
for row, values in zip(table.rows, [["类别", "进度"], ["示例项目 / Demo", "75%"]]):
    for cell, text in zip(row.cells, values):
        cell.text = text
doc.add_page_break()
doc.add_heading("实验记录", 1)
doc.add_paragraph("结论待校对。 Conclusion pending.")
doc.add_paragraph()._p.append(parse_xml(
    '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
    '<m:f><m:num><m:r><m:t>1</m:t></m:r></m:num>'
    '<m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath>'))
if "--slides-only" not in sys.argv:
    doc.save(root / "中文 示例.docx")
deck = Presentation()
for i, title in enumerate(["季度复盘 / Overview", "下一步安排 / Next Steps"]):
    slide = deck.slides.add_slide(deck.slide_layouts[5])
    slide.shapes.title.text = title
    slide.shapes.add_picture(str(root / "bars.png"), SlideInches(1), SlideInches(2), width=SlideInches(8))
    slide.shapes.add_textbox(SlideInches(1), SlideInches(5), SlideInches(8),
                             SlideInches(1)).text = f"示例 {i+1} · 等待批注 | Review requested"
deck.save(root / "演示 示例.pptx")

# Native shapes must remain whole when Office exports them as many PDF paths.
wide = Presentation()
wide.slide_width = SlideInches(12)
wide.slide_height = SlideInches(6.75)
first = wide.slides.add_slide(wide.slide_layouts[5])
first.shapes.title.text = "季度趋势 / Quarterly Trend"
data = CategoryChartData()
data.categories = ["一月", "二月", "三月", "四月"]
data.add_series("销量 / Sales", [20, 30, 28, 42])
first.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, SlideInches(1), SlideInches(1.8),
                       SlideInches(7), SlideInches(4), data)
table = first.shapes.add_table(2, 2, SlideInches(8.3), SlideInches(2.1),
                               SlideInches(3), SlideInches(2)).table
for i, label in enumerate(["阶段", "数量", "初期", "42"]):
    table.cell(i // 2, i % 2).text = label
second = wide.slides.add_slide(wide.slide_layouts[5])
second.shapes.title.text = "阶段目标 / Goals"
group = second.shapes.add_group_shape()
for i, label in enumerate(["收集", "分析", "复核"]):
    shape = group.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, SlideInches(1 + i * 3.5),
                                   SlideInches(2), SlideInches(3), SlideInches(1.6))
    shape.text = label
second.shapes.add_picture(str(root / "bars.png"), SlideInches(2), SlideInches(4), width=SlideInches(8))
wide.save(root / "原生图表测试.pptx")
