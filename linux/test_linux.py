"""Exercise real conversion backends with generated files only."""
import csv
import io
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import threading
import time
import unittest
import zipfile

from PIL import Image
from docx import Document
from openpyxl import load_workbook
from engine import VERSION, Cancelled, convert, targets


class LinuxTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.text = self.root / "Brief with spaces.txt"
        self.text.write_text("Fileloom café\nSecond line", encoding="utf8")
        self.csv = self.root / "catalog.csv"
        self.csv.write_text('name,code,note\n"Doe, Jane",007,"line one\nline two"\nZoë,=3+4,"yes"\n', encoding="utf8")
        self.png = self.root / "icon.png"
        Image.new("RGBA", (120, 90), (96, 55, 200, 127)).save(self.png)

    def test_table_roundtrip(self):
        data = convert(self.csv, "json")
        result = json.loads(data.read_text())
        self.assertEqual(result[0]["name"], "Doe, Jane")
        self.assertEqual(result[0]["note"], "line one\nline two")
        xlsx = convert(data, "xlsx")
        wb = load_workbook(xlsx)
        self.assertEqual(wb.active["B3"].data_type, "s")
        self.assertEqual(wb.active["B2"].value, "007")
        wb.close()
        restored = convert(xlsx, "csv")
        self.assertEqual(list(csv.reader(io.StringIO(restored.read_text()))),
                         list(csv.reader(io.StringIO(self.csv.read_text()))))
        self.assertEqual(restored.name, "catalog (1).csv")
        self.assertEqual(json.loads(convert(convert(data, "jsonl"), "json").read_text()), result)
        self.assertIn("Zoë", convert(convert(data, "xml"), "json").read_text())

    def test_protected_outputs(self):
        bad = self.root / "bad.json"
        bad.write_text("{")
        with self.assertRaises(ValueError):
            convert(bad, "csv")
        with self.assertRaises(ValueError):
            convert(self.text, "../test")
        stop = threading.Event()
        stop.set()
        with self.assertRaises(Cancelled):
            convert(self.text, "json", stop=stop)
        self.assertFalse(list(self.root.glob(".fileloom-*")))
        self.assertFalse((self.root / "bad.csv").exists())
        self.assertNotIn("png", targets("png"))

    def test_compression(self):
        with zipfile.ZipFile(convert(self.text, "zip")) as z:
            self.assertEqual(z.read(self.text.name), self.text.read_bytes())
        self.assertEqual(convert(convert(self.text, "gz"), "unpack").read_bytes(), self.text.read_bytes())

    def test_images(self):
        for fmt in ["jpg", "bmp", "gif", "tiff", "webp", "ico"]:
            with self.subTest(fmt=fmt):
                with Image.open(convert(self.png, fmt)) as im:
                    im.load()
                    self.assertGreater(im.width, 0)
        self.assertEqual(len(Document(convert(self.png, "docx")).inline_shapes), 1)

    def test_writer_and_pdf(self):
        doc = convert(self.text, "docx")
        self.assertIn("café", convert(doc, "txt").read_text())
        pdf = convert(doc, "pdf")
        self.assertTrue(pdf.read_bytes().startswith(b"%PDF"))
        self.assertIn("Fileloom", convert(pdf, "txt").read_text())
        self.assertEqual(Document(convert(pdf, "docx", editable=True)).paragraphs[0].text, "Fileloom café")
        with Image.open(convert(pdf, "png")) as im:
            self.assertEqual(im.format, "PNG")

    def test_multipage(self):
        pdf = self.root / "pages.pdf"
        im = Image.new("RGB", (120, 180), "red")
        im.save(pdf, save_all=True, append_images=[Image.new("RGB", im.size, "blue")])
        for i in range(2):
            folder = convert(pdf, "jpg")
            self.assertEqual(len(list(folder.glob("*.jpg"))), 2)
        self.assertEqual(len(Document(convert(pdf, "docx")).inline_shapes), 2)
        with zipfile.ZipFile(convert(pdf, "pptx")) as z:
            for i in (1, 2):
                self.assertIn(b"p:pic", z.read(f"ppt/slides/slide{i}.xml"))

    def test_impress(self):
        slides = convert(self.text, "pptx")
        self.assertIn("Fileloom", convert(slides, "txt").read_text())
        pdf = convert(slides, "pdf")
        self.assertIn("Fileloom", convert(pdf, "txt").read_text())

    def test_calc(self):
        sheet = convert(self.csv, "xlsx")
        self.assertIn("Jane", convert(convert(sheet, "pdf"), "txt").read_text())

    def test_media(self):
        clip = self.root / "clip.mp4"
        subprocess.run(["ffmpeg", "-v", "error", "-f", "lavfi", "-i", "color=c=blue:s=160x120:d=1",
                        "-f", "lavfi", "-i", "sine=frequency=400:duration=1", "-c:v", "mpeg4",
                        "-c:a", "aac", clip], check=True)
        for fmt, kind in [("mp3", "audio"), ("webm", "video")]:
            with self.subTest(fmt=fmt):
                path = convert(clip, fmt)
                output = subprocess.check_output(["ffprobe", "-v", "error", "-show_entries",
                                                  "stream=codec_type", path], text=True)
                self.assertIn("codec_type=" + kind, output)

    def test_cli(self):
        cli = [sys.executable, str(Path(__file__).with_name("fileloom"))]
        self.assertIn(VERSION, subprocess.check_output(cli + ["--version"], text=True))
        self.assertIn("docx", subprocess.check_output(cli + ["--formats", "pdf"], text=True))
        run = subprocess.run(cli + ["--to", "json", self.png, self.csv], capture_output=True)
        self.assertEqual(run.returncode, 1)
        self.assertTrue(self.csv.with_suffix(".json").exists())

    def test_gtk_batch(self):
        from desktop import Window, GLib
        window = Window([self.csv, self.png])
        self.addCleanup(window.destroy)
        for view in ("History", "Formats", "Converter"):
            window.render(view)
        window.start()
        ctx = GLib.MainContext.default()
        until = time.monotonic() + 30
        while window.busy and time.monotonic() < until:
            ctx.iteration(False)
            time.sleep(.01)
        self.assertFalse(window.busy)
        self.assertEqual([p.suffix for p in window.history], [".json", ".jpg"])
        self.assertTrue(all(p.exists() for p in window.history))
        window.render("History")
        window.clear()
        self.assertEqual(window.jobs, [])


if __name__ == "__main__":
    unittest.main()
