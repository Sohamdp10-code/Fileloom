"""Fileloom for Linux. Both interfaces use these routes and conversion functions."""
import csv
import gzip
import html
from functools import partial
import json
import os
from pathlib import Path
import shutil
import subprocess
import tempfile
import textwrap
import time
import zipfile
from xml.etree import ElementTree as ET

VERSION = "1.1.0"
WRITER = "doc docx odt rtf".split()
SLIDES = "ppt pptx odp".split()
SHEETS = "xlsx xls ods".split()
OFFICE = WRITER + SLIDES + SHEETS
TEXT = "txt md markdown log py js cs yaml yml ini sql".split()
DATA = "csv tsv json jsonl ndjson xml".split()
IMAGES = "png jpg jpeg webp gif bmp tif tiff ico".split()
AUDIO = "wav mp3 m4a flac ogg opus aac wma aiff".split()
VIDEO = "mp4 mkv mov avi webm m4v wmv mpg mpeg".split()
GROUPS = [
    ("Documents", WRITER + SLIDES + ["pdf"] + TEXT),
    ("Tables and data", SHEETS + DATA),
    ("Images", IMAGES), ("Audio", AUDIO), ("Video", VIDEO),
    ("Compression", ["gz", "zip"]),
]


class Cancelled(Exception):
    pass


def check(stop):
    if stop and stop.is_set():
        raise Cancelled("Stopped")


def targets(ext):
    ext = ext.lower().lstrip(".")
    out = []
    if ext in IMAGES:
        out = "png jpg webp gif bmp tiff ico pdf docx pptx".split()
    elif ext in VIDEO + AUDIO:
        out = ("mp4 webm mkv " if ext in VIDEO else "") + "mp3 wav m4a flac ogg opus"
        out = out.split()
    elif ext == "pdf":
        out = "docx pptx png jpg txt md".split()
    elif ext in OFFICE + TEXT + DATA:
        if ext in SHEETS + DATA:
            out = "csv json xlsx tsv jsonl xml".split()
        if ext in OFFICE:
            out += "pdf png jpg".split()
        if ext in WRITER:
            out += "docx odt rtf".split()
        if ext in SLIDES:
            out += "pptx odp".split()
        if ext in SHEETS:
            out += "xlsx ods".split()
        out += "pdf docx pptx txt md html csv json xlsx tsv jsonl xml".split()
    elif ext == "gz":
        out = ["unpack"]
    return [v for v in dict.fromkeys(out + ["zip", "gz"]) if v != ext]


def hint(ext, out, editable=False):
    if out in ("zip", "gz"):
        return "Compress the original file"
    if out == "unpack":
        return "Restore a single GZ stream"
    if ext == "pdf":
        if out in ("jpg", "png"):
            return "One image per page"
        if out in ("docx", "pptx") and not editable:
            return "One page image per " + ("slide" if out == "pptx" else "page")
        return "Selectable text only · no OCR"
    if ext in IMAGES:
        return "First frame only"
    if ext in AUDIO + VIDEO:
        return "Extract audio" if ext in VIDEO and out in AUDIO else "FFmpeg conversion"
    if ext in OFFICE and (out in ("pdf", "png", "jpg") or
                          any(ext in g and out in g for g in (WRITER, SLIDES, SHEETS))):
        return "Render with LibreOffice"
    if ext in SHEETS:
        return "First sheet · saved values"
    if ext in OFFICE:
        return "Text only · layout and images omitted"
    if ext in DATA and out in ("csv", "tsv", "xlsx"):
        return "Nested values become JSON text"
    return "Convert text and values"


def run(args, stop, timeout=300):
    check(stop)
    if not shutil.which(args[0]):
        raise RuntimeError("Missing tool: " + args[0] + ". See the Linux setup guide.")
    with tempfile.TemporaryFile() as log:
        with subprocess.Popen(args, stdin=subprocess.DEVNULL, stdout=log, stderr=log) as proc:
            start = time.monotonic()
            try:
                while proc.poll() is None:
                    check(stop)
                    if time.monotonic() - start > timeout:
                        raise TimeoutError(args[0] + " timed out")
                    time.sleep(0.08)
            finally:
                if proc.poll() is None:
                    proc.kill()
                    proc.wait()
            if proc.returncode:
                log.seek(max(0, log.tell() - 800))
                msg = log.read().decode(errors="replace").strip()
                raise ValueError(msg or args[0] + " could not read this file")


def office(src, fmt, tmp, stop):
    folder = Path(tempfile.mkdtemp(dir=tmp))
    profile = (tmp / "profile").as_uri()
    run(["libreoffice", "-env:UserInstallation=" + profile, "--headless",
         "--norestore", "--convert-to", fmt, "--outdir", folder, src], stop)
    result = folder / (src.stem + "." + fmt)
    if not result.is_file() or not result.stat().st_size:
        raise ValueError("LibreOffice could not export this document. Check the format and password.")
    return result


def dump(value):
    return json.dumps(value, ensure_ascii=False, allow_nan=False)


def cell(value):
    if value is None:
        return ""
    if isinstance(value, (dict, list, bool)):
        return dump(value)
    return str(value)


def records(rows):
    if not rows:
        return []
    names, used = [], set()
    for i in range(max(map(len, rows))):
        base = (rows[0][i] if i < len(rows[0]) else "") or f"column{i + 1}"
        name, n = base, 2
        while name in used:
            name, n = f"{base}_{n}", n + 1
        used.add(name)
        names.append(name)
    return [dict(zip(names, row)) for row in rows[1:]]


def table(data):
    items = data if isinstance(data, list) else [data]
    items = [v if isinstance(v, dict) else {"value": v} for v in items]
    keys = list(dict.fromkeys(k for obj in items for k in obj))
    if len(keys) * len(items) > 2_000_000:
        raise ValueError("Table exceeds two million cells")
    return [keys] + [[cell(obj.get(k)) for k in keys] for obj in items]


def xml_value(node):
    if not len(node) and not node.attrib:
        return node.text or ""
    result = {"@" + k: v for k, v in node.attrib.items()}
    if (node.text or "").strip():
        result["#text"] = node.text
    children = {}
    for child in node:
        children.setdefault(child.tag, []).append(xml_value(child))
    result.update({k: v[0] if len(v) == 1 else v for k, v in children.items()})
    return result


def write_xml(node, value):
    if isinstance(value, dict):
        for key, item in value.items():
            write_xml(ET.SubElement(node, "field", name=key), item)
    elif isinstance(value, list):
        for item in value:
            write_xml(ET.SubElement(node, "item"), item)
    else:
        node.text = cell(value)


def read(src, ext, tmp, stop):
    if ext in OFFICE:
        modern = "docx" if ext in WRITER else "pptx" if ext in SLIDES else "xlsx"
        if ext != modern:
            src = office(src, modern, tmp, stop)
        if modern == "xlsx":
            from openpyxl import load_workbook
            book = load_workbook(src, read_only=True, data_only=True, keep_links=False)
            try:
                page = book.worksheets[0]
                if (page.max_row or 0) * (page.max_column or 0) > 2_000_000:
                    raise ValueError("Sheet exceeds two million cells")
                rows = [[cell(v) for v in r] for r in page.values]
            finally:
                book.close()
            return rows, records(rows), None
        if modern == "docx":
            from docx import Document
            doc = Document(src)
            lines = [p.text for p in doc.paragraphs]
            lines += ["\t".join(c.text for c in row.cells) for t in doc.tables for row in t.rows]
        else:
            import re
            from defusedxml.ElementTree import fromstring
            lines = []
            with zipfile.ZipFile(src) as z:
                pages = [name for name in z.namelist() if re.fullmatch(r"ppt/slides/slide[0-9]+[.]xml", name)]
                for name in sorted(pages, key=lambda v: int(v[16:-4])):
                    root = fromstring(z.read(name))
                    for para in root.findall(".//{*}p"):
                        lines.append("".join(t.text or "" for t in para.findall(".//{*}t")))
        text = "\n".join(lines)
        if not text.strip():
            raise ValueError("No text found. Try a PDF or page image export.")
    else:
        if src.stat().st_size > 24_000_000:
            raise ValueError("Text input exceeds 24 MB")
        text = src.read_text(encoding="utf-8-sig")
    if ext in ("csv", "tsv"):
        with src.open(encoding="utf-8-sig", newline="") as handle:
            rows = list(csv.reader(handle, delimiter="," if ext == "csv" else "\t", strict=True))
        return rows, records(rows), None
    if ext == "json":
        data = json.loads(text)
    elif ext in ("jsonl", "ndjson"):
        data = [json.loads(line) for line in text.splitlines() if line.strip()]
    elif ext == "xml":
        from defusedxml.ElementTree import fromstring
        node = fromstring(text)
        data = {node.tag: xml_value(node)}
    else:
        return [[s] for s in text.splitlines()], text.splitlines(), text
    return table(data), data, text


def word(path, text=None, pictures=None):
    from docx import Document
    from docx.shared import Inches
    from PIL import Image
    doc = Document()
    if pictures:
        for i, picture in enumerate(pictures):
            if i:
                doc.add_page_break()
            with Image.open(picture) as im:
                doc.add_picture(str(picture), width=Inches(min(5.9, 8.2 * im.width / im.height)))
    else:
        for line in text.splitlines():
            doc.add_paragraph(line)
    doc.save(path)


def slides(path, stop, text=None, pictures=None):
    """Write flat OpenDocument XML then let Impress produce a native PPTX."""
    import base64
    from PIL import Image
    from xml.sax.saxutils import escape
    tmp = path.parent
    deck = tmp / "deck.fodp"
    with deck.open("w", encoding="utf-8") as f:
        f.write("""<?xml version="1.0" encoding="UTF-8"?>
<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
 xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
 xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
 xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
 xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
 xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
 office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.presentation">
<office:styles><style:style style:name="Content" style:family="paragraph">
<style:text-properties fo:font-size="18pt"/></style:style></office:styles>
<office:automatic-styles><style:page-layout style:name="PL">
<style:page-layout-properties fo:page-width="28cm" fo:page-height="21cm" style:print-orientation="landscape"/>
</style:page-layout></office:automatic-styles>
<office:master-styles><style:master-page style:name="Default" style:page-layout-name="PL"/>
</office:master-styles><office:body><office:presentation>""")
        def frame(n, w, h):
            f.write(f'<draw:page draw:name="Page {n}" draw:master-page-name="Default">'
                    f'<draw:frame svg:x="{(28-w)/2:.4f}cm" svg:y="{(21-h)/2:.4f}cm" '
                    f'svg:width="{w:.4f}cm" svg:height="{h:.4f}cm">')
        if pictures:
            for n, picture in enumerate(pictures, 1):
                check(stop)
                with Image.open(picture) as im:
                    k = min(28 / im.width, 21 / im.height)
                    frame(n, im.width * k, im.height * k)
                f.write("<draw:image><office:binary-data>")
                f.write(base64.b64encode(picture.read_bytes()).decode("ascii"))
                f.write("</office:binary-data></draw:image></draw:frame></draw:page>")
        else:
            lines = [s for line in text.splitlines() for s in
                     (textwrap.wrap(line, 53, replace_whitespace=False) or [""])]
            for i in range(0, max(1, len(lines)), 12):
                frame(1 + i // 12, 25, 18)
                f.write("<draw:text-box>")
                for line in lines[i:i + 12]:
                    f.write('<text:p text:style-name="Content">' + escape(line) + '</text:p>')
                f.write("</draw:text-box></draw:frame></draw:page>")
        f.write("</office:presentation></office:body></office:document>")
    office(deck, "pptx", tmp, stop).replace(path)


def write_content(src, ext, out, dest, tmp, stop):
    rows, data, text = read(src, ext, tmp, stop)
    if text is None:
        text = "\n".join("\t".join(r) for r in rows)
    if out in ("csv", "tsv"):
        with dest.open("w", encoding="utf-8", newline="") as handle:
            csv.writer(handle, delimiter="," if out == "csv" else "\t").writerows(rows)
    elif out == "xlsx":
        from openpyxl import Workbook
        from openpyxl.cell import WriteOnlyCell
        book = Workbook(write_only=True)
        sheet = book.create_sheet("Data")
        for row in rows:
            fields = []
            for v in row:
                if len(v) > 32767:
                    raise ValueError("An Excel cell exceeds 32,767 characters")
                c = WriteOnlyCell(sheet, value=v)
                c.data_type = "s"
                fields.append(c)
            sheet.append(fields)
        book.save(dest)
    elif out == "json":
        dest.write_text(dump(data) + "\n", encoding="utf-8")
    elif out == "jsonl":
        items = data if isinstance(data, list) else [data]
        dest.write_text("".join(dump(v) + "\n" for v in items), encoding="utf-8")
    elif out == "xml":
        root = ET.Element("data")
        write_xml(root, data)
        ET.ElementTree(root).write(dest, encoding="utf-8", xml_declaration=True)
    elif out == "html":
        dest.write_text('<!doctype html><meta charset="utf-8"><pre>' + html.escape(text) + "</pre>",
                        encoding="utf-8")
    elif out == "pptx":
        slides(dest, stop, text)
    elif out == "docx":
        word(dest, text)
    elif out == "pdf":
        doc = tmp / "text.docx"
        word(doc, text)
        return office(doc, "pdf", tmp, stop)
    elif out in ("txt", "md"):
        dest.write_text(text, encoding="utf-8")
    else:
        raise ValueError("Unsupported conversion")
    return dest


def pdf(src, out, dest, tmp, stop, editable):
    if out in ("txt", "md") or (editable and out in ("docx", "pptx")):
        txt = tmp / "pages.txt"
        run(["pdftotext", "-layout", "-enc", "UTF-8", src, txt], stop)
        text = txt.read_text(encoding="utf-8").replace("\f", "\n").strip()
        if not text:
            raise ValueError("No selectable text. Use page images for scanned documents.")
        if out in ("docx", "pptx"):
            (word if out == "docx" else partial(slides, stop=stop))(dest, text=text)
        else:
            dest.write_text(text, encoding="utf-8")
    else:
        pages = tmp / "pages"
        pages.mkdir()
        run(["pdftoppm", "-jpeg" if out == "jpg" else "-png", "-scale-to", "1800",
             src, pages / "Page"], stop)
        pics = sorted(pages.iterdir(), key=lambda p: int(p.stem.split("-")[-1]))
        if not pics:
            raise ValueError("PDF has no readable pages")
        if out in ("png", "jpg"):
            return pics[0] if len(pics) == 1 else pages
        (word if out == "docx" else partial(slides, stop=stop))(dest, pictures=pics)
    return dest


def image_file(src, out, dest, tmp, stop):
    from PIL import Image, ImageOps
    with Image.open(src) as original:
        if original.width * original.height > 80_000_000:
            raise ValueError("Image exceeds 80 megapixels")
        image = ImageOps.exif_transpose(original).convert("RGBA")
        if out in ("docx", "pptx"):
            pic = tmp / "image.png"
            image.save(pic)
            (word if out == "docx" else partial(slides, stop=stop))(dest, pictures=[pic])
        elif out in ("jpg", "pdf", "bmp"):
            bg = Image.new("RGB", image.size, "white")
            bg.paste(image, mask=image.getchannel("A"))
            bg.save(dest, quality=92)
        elif out == "ico":
            ImageOps.pad(image, (256, 256)).save(dest)
        else:
            image.save(dest)
    return dest


def convert(source, out, folder=None, editable=False, stop=None):
    """Stage the whole result on the destination filesystem, never replace a file."""
    src = Path(source).absolute()
    if not src.is_file():
        raise ValueError("Choose a regular file")
    ext = src.suffix.lower()[1:]
    out = out.lower().lstrip(".")
    if out not in targets(ext):
        raise ValueError(f"Choose an available output for {src.name}")
    base = Path(folder).absolute() if folder else src.parent
    base.mkdir(parents=True, exist_ok=True)
    check(stop)
    with tempfile.TemporaryDirectory(prefix=".fileloom-", dir=base) as stage:
        tmp = Path(stage)
        dest = tmp / ("result." + out)
        stem = src.name if out == "gz" else src.stem
        suffix = "." + out
        if out == "zip":
            with zipfile.ZipFile(dest, "w", compression=zipfile.ZIP_DEFLATED) as archive:
                archive.write(src, src.name)
        elif out == "gz":
            with src.open("rb") as inp, gzip.open(dest, "wb") as writer:
                shutil.copyfileobj(inp, writer)
        elif out == "unpack":
            suffix = Path(stem).suffix
            stem = Path(stem).stem
            if suffix.lower()[1:] not in IMAGES + VIDEO + AUDIO + DATA + OFFICE + ["txt", "tar", "zip", "pdf"]:
                suffix += ".bin"
            with gzip.open(src, "rb") as inp, dest.open("wb") as writer:
                while chunk := inp.read(1024 * 1024):
                    check(stop)
                    if writer.tell() + len(chunk) > 2**31:
                        raise ValueError("Unpacked size exceeds 2 GB")
                    writer.write(chunk)
        elif ext in VIDEO + AUDIO:
            opts = ["-vn"] if out in AUDIO else ["-pix_fmt", "yuv420p"]
            run(["ffmpeg", "-nostdin", "-v", "error", "-protocol_whitelist", "file,pipe",
                 "-i", src, "-map_metadata", "-1", *opts, dest], stop, timeout=3600)
        elif ext in IMAGES:
            dest = image_file(src, out, dest, tmp, stop)
        elif ext == "pdf":
            dest = pdf(src, out, dest, tmp, stop, editable)
        elif ext in OFFICE and out in ("png", "jpg"):
            dest = pdf(office(src, "pdf", tmp, stop), out, dest, tmp, stop, False)
        elif ext in OFFICE and (out == "pdf" or any(
                ext in g and out in g for g in (WRITER, SLIDES, SHEETS))):
            dest = office(src, out, tmp, stop)
        else:
            dest = write_content(src, ext, out, dest, tmp, stop)
        check(stop)
        if dest.is_dir():
            stem += " - " + out.upper()
            suffix = ""
        n = 0
        while True:
            output = base / (stem + (f" ({n})" if n else "") + suffix)
            try:
                if dest.is_dir():
                    output.mkdir()
                else:
                    os.link(dest, output)
                break
            except FileExistsError:
                n += 1
            except OSError as exc:
                if dest.is_dir() or exc.errno not in (1, 38, 95):
                    raise
                try:
                    writer = output.open("xb")
                except FileExistsError:
                    n += 1
                    continue
                try:
                    with writer, dest.open("rb") as reader:
                        shutil.copyfileobj(reader, writer)
                except Exception:
                    output.unlink()
                    raise
                break
        if dest.is_dir():
            try:
                os.replace(dest, output)
            except Exception:
                output.rmdir()
                raise
        return output
