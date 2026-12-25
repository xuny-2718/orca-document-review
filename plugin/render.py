"""Local Office fixed-layout export, PDFium text geometry and review crops."""
import base64
import ctypes
from contextlib import contextmanager
import json
import math
from io import BytesIO
import posixpath
import sys
import xml.etree.ElementTree as ET
from zipfile import BadZipFile, ZipFile
import uuid
from pathlib import Path

import pypdfium2 as pdfium
from PIL import Image, ImageDraw


def shape_rect(shape, width, height):
    w, h = shape.Width, shape.Height
    cx, cy = shape.Left + w / 2, shape.Top + h / 2
    angle = math.radians(shape.Rotation)
    c, s = abs(math.cos(angle)), abs(math.sin(angle))
    dx, dy = (w * c + h * s) / 2, (w * s + h * c) / 2
    x, y = max(0, (cx - dx) / width), max(0, (cy - dy) / height)
    rw, rh = min(1, (cx + dx) / width) - x, min(1, (cy + dy) / height) - y
    if rw * width >= 3 and rh * height >= 3:
        return [round(v, 6) for v in (x, y, rw, rh)]


def merged_tables(source, number=None):
    # PowerPoint COM exposes row/column sizes but not reliable merged cell bounds.
    # Match slide IDs via relationships: slide filenames need not follow display order.
    slides = {}
    try:
        with ZipFile(source) as deck:
            rels = ET.fromstring(deck.read("ppt/_rels/presentation.xml.rels"))
            targets = {r.get("Id"): r.get("Target") for r in rels
                       if r.get("Type", "").endswith("/slide") and r.get("TargetMode") != "External"}
            presentation = ET.fromstring(deck.read("ppt/presentation.xml"))
            order = presentation.findall("{*}sldIdLst/{*}sldId")
            for slide in order if number is None else order[number - 1:number]:
                rid = next((v for k, v in slide.attrib.items() if k.endswith("}id")), None)
                if rid not in targets:
                    continue
                part = posixpath.normpath(posixpath.join("ppt", targets[rid])).lstrip("/")
                xml = deck.read(part)
                if b"gridSpan" not in xml and b"rowSpan" not in xml:
                    continue
                for frame in ET.fromstring(xml).iterfind(".//{*}graphicFrame"):
                    props = frame.find("{*}nvGraphicFramePr/{*}cNvPr")
                    table = frame.find("{*}graphic/{*}graphicData/{*}tbl")
                    if props is None or table is None:
                        continue
                    spans = {}
                    for i, row in enumerate(table.findall("{*}tr")):
                        for j, cell in enumerate(row.findall("{*}tc")):
                            if any(cell.get(k) in ("1", "true") for k in ("hMerge", "vMerge")):
                                spans[i, j] = None
                            elif "rowSpan" in cell.attrib or "gridSpan" in cell.attrib:
                                spans[i, j] = (int(cell.get("rowSpan", 1)), int(cell.get("gridSpan", 1)))
                    if spans:
                        slides.setdefault(int(slide.get("id")), {})[int(props.get("id"))] = spans
    except (BadZipFile, OSError, KeyError, ValueError, TypeError, ET.ParseError):
        return {}
    return slides


def shape_parts(shape, width, height, tables):
    if shape.Type == 6:  # msoGroup
        for child in shape.GroupItems:
            if child.Visible:
                yield shape_rect(child, width, height)
                yield from shape_parts(child, width, height, tables)
    elif shape.HasTable and not shape.Rotation:
        table = shape.Table
        widths = [column.Width / width for column in table.Columns]
        heights = [row.Height / height for row in table.Rows]
        spans = tables.get(shape.Id, {}) if tables else {}
        y = shape.Top / height
        for i, row_height in enumerate(heights):
            x = shape.Left / width
            for j, column_width in enumerate(widths):
                span = spans.get((i, j), (1, 1))
                if span:
                    rows, cols = span
                    w = sum(widths[j:j + cols])
                    h = sum(heights[i:i + rows])
                    if x >= 0 and y >= 0 and x + w <= 1.000001 and y + h <= 1.000001:
                        yield [round(v, 6) for v in (x, y, w, h)]
                x += column_width
            y += row_height


def slide_regions(doc, merges, number):
    from pywintypes import com_error

    width, height = doc.PageSetup.SlideWidth, doc.PageSetup.SlideHeight
    slide = doc.Slides(number)
    regions = []
    tables = merges.get(slide.SlideID, {}) if merges else {}
    for shape in slide.Shapes:
        try:
            if not shape.Visible:
                continue
            rect = shape_rect(shape, width, height)
            if not rect or rect[2] * rect[3] > .94:
                continue
            kind = 'chart' if shape.HasChart else 'picture' if shape.Type in (11, 13) else 'shape'
            item = dict(rect=rect, kind=kind, parts=[])
            regions.append(item)
            item['parts'] = [r for r in shape_parts(shape, width, height, tables) if r and r != rect]
        except (com_error, AttributeError, TypeError):
            continue
    return regions


@contextmanager
def open_document(source):
    from win32com.client import DispatchEx
    from pywintypes import com_error

    word = source.suffix.lower() == ".docx"
    app = DispatchEx("Word.Application" if word else "PowerPoint.Application")
    doc = None
    previous = app.AutomationSecurity
    try:
        app.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
        if word:
            app.DisplayAlerts = 0
            options = app.Options
            old_links = options.UpdateLinksAtOpen
            options.UpdateLinksAtOpen = False
            try:
                doc = app.Documents.Open(str(source), ReadOnly=True, AddToRecentFiles=False,
                                         Visible=False, ConfirmConversions=False, PasswordDocument=" ")
            finally:
                options.UpdateLinksAtOpen = old_links
            yield doc, doc.ComputeStatistics(2)
        else:
            # PowerPoint may share an existing application. Never quit it.
            doc = app.Presentations.Open(str(source), ReadOnly=True, Untitled=True, WithWindow=False)
            app.AutomationSecurity = previous
            yield doc, doc.Slides.Count
    finally:
        if word:
            try:
                app.Quit(False)
            except (com_error, AttributeError):
                pass
        else:
            if doc is None:
                app.AutomationSecurity = previous
            else:
                doc.Close()


def export_page(doc, source, folder, number):
    pdf = folder / (uuid.uuid4().hex + ".pdf")
    items = None
    try:
        if source.suffix.lower() == ".docx":
            doc.ExportAsFixedFormat(str(pdf), 17, False, 0, 3, number, number)
        else:
            # Set ppPrintSlideRange before Add. Otherwise some PowerPoint builds
            # silently export the entire deck, even with an explicit PrintRange.
            options = doc.PrintOptions
            options.RangeType = 4
            ranges = options.Ranges
            ranges.ClearAll()
            ranges.Add(number, number)
            doc.ExportAsFixedFormat(str(pdf), 2, 2, 0, 1, 1, -1, ranges.Item(1), 4)
            items = slide_regions(doc, merged_tables(source, number), number)
        return render(folder, number, pdf, items)
    finally:
        pdf.unlink(missing_ok=True)


def graphic_regions(page, width, height):
    # Bounds use PDF points from the lower left. Ignore page fills and thin rules.
    regions = []
    for obj in page.get_objects(max_depth=1):
        if obj.type not in (2, 3, 4, 5):  # path / image / shading / form
            continue
        left, bottom, right, top = obj.get_bounds()
        x, y = max(0, left / width), max(0, 1 - top / height)
        w, h = min(1, right / width) - x, min(1, 1 - bottom / height) - y
        if w * width < 7 or h * height < 7 or w * h > .94:
            continue
        rect = [round(v, 6) for v in (x, y, w, h)]
        if rect not in regions:
            regions.append(rect)
    return sorted(regions, key=lambda r: r[2] * r[3])


def chart_parts(rect, graphics):
    # PowerPoint's headless chart API can return zero bounds for all points.
    x, y, w, h = rect
    return [[a, b, u, v] for a, b, u, v in graphics
            if a >= x - .002 and b >= y - .002 and a + u <= x + w + .002 and b + v <= y + h + .002
            and u < w * .86 and v < h * .86 and u * v < w * h * .45]


def picture_parts(image, rect):
    # Only split isolated solid blocks on a flat background, never arbitrary photo textures.
    from PIL import ImageChops
    x, y, w, h = rect
    tile = image.crop((x * image.width, y * image.height, (x+w) * image.width, (y+h) * image.height))
    tile.thumbnail((320, 320))
    width, height = tile.size
    if min(tile.size) < 25:
        return []
    bg = Image.new('RGB', tile.size, tile.getpixel((2, 2)))
    channels = ImageChops.difference(tile, bg).split()
    mask = ImageChops.lighter(ImageChops.lighter(*channels[:2]), channels[2]).point(
        lambda value: 255 if value > 50 else 0)
    if mask.histogram()[0] < width * height * .48:
        return []
    pixels = mask.load()
    parts = []
    for j in range(height):
        for i in range(width):
            if not pixels[i, j]:
                continue
            stack = [(i, j)]
            pixels[i, j] = 0
            left = right = i
            bottom, count = j, 0
            while stack:
                a, b = stack.pop()
                count += 1
                left, right, bottom = min(a, left), max(a, right), max(b, bottom)
                for u, v in ((a-1,b), (a+1,b), (a,b-1), (a,b+1)):
                    if 0 <= u < width and 0 <= v < height and pixels[u, v]:
                        pixels[u, v] = 0
                        stack.append((u, v))
            rw, rh = right - left + 1, bottom - j + 1
            if min(rw, rh) >= 6 and count > .78 * rw * rh:
                parts.append([round(v, 6) for v in (
                    x + w * left / width, y + h * j / height, w * rw / width, h * rh / height)])
    return parts if 2 <= len(parts) <= 60 else []


def word_charbox(text, index, box):
    # Some Word fonts report a PDFium loose box spanning several lines.
    # Only constrain outliers in horizontal text, preserving the actual glyph.
    left, bottom, right, top = box
    if top - bottom <= 2 * (right - left) or right <= left:
        return box
    matrix = pdfium.raw.FS_MATRIX()
    if not pdfium.raw.FPDFText_GetMatrix(text, index, matrix) or matrix.b or matrix.c:
        return box
    em = pdfium.raw.FPDFText_GetFontSize(text, index) * matrix.d
    if em <= 0 or top - bottom <= 2 * em or not bottom <= matrix.f <= top:
        return box
    _, ink_bottom, _, ink_top = text.get_charbox(index)
    bottom = max(bottom, min(ink_bottom, matrix.f - 0.2 * em))
    top = min(top, max(ink_top, matrix.f + 0.85 * em))
    return left, bottom, right, top


def formula_regions(glyphs, width, height):
    # Work in PDF points, joining nearby glyphs even across fraction baselines.
    groups = []
    for box in glyphs:
        x, y, r, b = box
        if groups:
            bounds, symbols = groups[-1]
            l, t, right, bottom = bounds
            gap = max(8, min(42, max(b-y, bottom-t) * 2.5))
            if max(x-right, l-r, y-bottom, t-b) <= gap:
                bounds[:] = [min(x, l), min(y, t), max(r, right), max(b, bottom)]
                symbols.append(box)
                continue
        groups.append([list(box), [box]])

    def normalize(box, pad=0):
        l, t, r, b = box
        x, y = max(0, l-pad), max(0, t-pad)
        return [round(v, 6) for v in (x / width, y / height,
                (min(width, r+pad)-x) / width, (min(height, b+pad)-y) / height)]

    return [dict(rect=normalize(bounds, 12), symbols=[normalize(box) for box in symbols])
            for bounds, symbols in groups]


def render(folder, number, pdf=None, items=None):
    with pdfium.PdfDocument(pdf or folder / "document.pdf") as document:
        if pdf and len(document) != 1:
            raise ValueError("Office did not export the requested page")
        page = document[0 if pdf else number - 1]
        width, height = page.get_size()
        bitmap = page.render(scale=min(1900 / max(width, height), 4))
        image = bitmap.to_pil().convert("RGB")
        image.save(folder / f"{number}.png")
        text = page.get_textpage()
        regions = folder / "shapes-v5.json"
        is_deck = items is not None if pdf else regions.exists()
        chars, glyphs = [], []
        font = ctypes.create_string_buffer(128)
        for i in range(text.count_chars()):
            char = text.get_text_range(i, 1)
            # PDFium drops some italic variables (unpaired UTF-16 surrogates).
            # Keep their ink bounds for visual selection without guessing a letter.
            is_math = (not char.isspace() and
                       pdfium.raw.FPDFText_GetFontInfo(text, i, font, len(font), None) and
                       b'math' in font.value.lower())
            if is_math:
                l, b, r, t = text.get_charbox(i)
                if 0 <= l < r <= width and 0 <= b < t <= height:
                    glyphs.append((l, height-t, r, height-b))
            if not char or char in ("\r", "\n"):
                if chars and chars[-1] != "\n":
                    chars.append("\n")
                continue
            box = text.get_charbox(i, loose=not is_math)
            left, bottom, right, top = box if is_deck else word_charbox(text, i, box)
            if char.isspace() and right <= left and chars and chars[-1] != "\n":
                _, x, y, w, h = chars[-1]
                chars.append([" ", x + w, y, h / 6, h])
            elif right > left and top > bottom:
                chars.append([char, *[round(v, 6) for v in (
                    left / width, 1 - top / height, (right - left) / width, (top - bottom) / height)]])
        formulas = formula_regions(glyphs, width, height)
        if is_deck:
            if not pdf:
                slides = json.loads(regions.read_text("utf-8"))
                items = slides[number - 1] if len(slides) == len(document) else []
            if items:
                graphics = graphic_regions(page, width, height) if any(
                    item['kind'] == 'chart' for item in items) else []
                for item in items:
                    if item['kind'] == 'chart':
                        item['parts'] = chart_parts(item['rect'], graphics)
                    elif item['kind'] == 'picture':
                        item['parts'] = picture_parts(image, item['rect'])
                return dict(size=[width, height], chars=chars, formulas=formulas, native=True, objects=[item['rect'] for item in items],
                            kinds=[item['kind'] for item in items], parts=[item['parts'] for item in items])
        return dict(size=[width, height], chars=chars, formulas=formulas, objects=graphic_regions(page, width, height))


def thumbnails(folder, start, count=12):
    images = []
    with pdfium.PdfDocument(folder / "document.pdf") as document:
        for i in range(start - 1, min(start - 1 + count, len(document))):
            page = document[i]
            bitmap = page.render(scale=192 / max(page.get_size()))
            stream = BytesIO()
            bitmap.to_pil().convert("RGB").save(stream, "JPEG", quality=78)
            images.append(base64.b64encode(stream.getvalue()).decode("ascii"))
            bitmap.close()
            page.close()
    return images


def crops(folder, batch, selection=None):
    def normalized(rect):
        return tuple(value / 10000 for value in rect)

    pages = {}
    if isinstance(selection, list):
        notes = selection
    elif selection is None:
        notes = json.loads((batch / "review.json").read_text("utf-8"))["notes"]
    else:
        notes = [dict(selection, screenshot="1.png")]
    for note in notes:
        targets = pages.setdefault(note["page"], {})
        # One annotated crop disambiguates tiny symbols without a second image.
        if note.get("parentRect") and not note.get("contextScreenshot"):
            targets[note["screenshot"]] = (normalized(note["parentRect"]), normalized(note["rect"]))
        else:
            targets[note["screenshot"]] = (normalized(note["rect"]), None)
            if note.get("parentRect"):
                targets[note["contextScreenshot"]] = (normalized(note["parentRect"]), None)

    # Decode each page once, including when many notes share one chart or table.
    for page, targets in pages.items():
        with Image.open(folder / f"{page}.png") as image:
            for name, ((x, y, w, h), mark) in targets.items():
                if not name.endswith(".png") or not name[:-4].isdecimal():
                    raise ValueError("Invalid crop filename")
                box = (max(0, int(x * image.width) - 16), max(0, int(y * image.height) - 16),
                       min(image.width, int((x + w) * image.width) + 16),
                       min(image.height, int((y + h) * image.height) + 16))
                crop = image.crop(box)
                if mark:
                    l, t, mw, mh = mark
                    left = round(l * image.width) - box[0]
                    top = round(t * image.height) - box[1]
                    ImageDraw.Draw(crop).rectangle(
                        (left - 3, top - 3, left + round(mw * image.width) + 2,
                         top + round(mh * image.height) + 2), outline="#147df5", width=2)
                crop.save(batch / name)


def serve(source, folder):
    # Only the local worker can write this pipe. EOF closes the read-only document.
    with open_document(source) as (doc, count):
        for line in sys.stdin:
            request = json.loads(line)
            number = min(count, max(1, request["page"]))
            if request.get("thumb"):
                width = 192
                height = round(width * doc.PageSetup.SlideHeight / doc.PageSetup.SlideWidth)
                doc.Slides(number).Export(str(folder / f"{number}.jpg"), "JPG", width, height)
                result = True
            else:
                geometry = export_page(doc, source, folder, number)
                result = dict(count=count, page=number, geometry=geometry)
            print(json.dumps(result, ensure_ascii=True, separators=(",", ":")), flush=True)


if __name__ == "__main__":
    action, first, second, *extra = sys.argv[1:]
    if action == "serve":
        serve(Path(first), Path(second))
        sys.exit(0)
    elif action == "page":
        result = render(Path(first), int(second))
    elif action == "thumbs":
        result = thumbnails(Path(first), int(second), int(extra[0]) if extra else 12)
    elif action == "crop":
        result = crops(Path(first), Path(second), json.loads(extra[0]) if extra else None)
    print(json.dumps(result, ensure_ascii=True, separators=(",", ":")))
