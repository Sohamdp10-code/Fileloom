# Fileloom for Linux

Use the GTK 3 desktop to drop a mix of files into one queue, or run the same conversions from a terminal. All operations use local tools. No account or network service is required for conversion.

## Ubuntu 24.04 and compatible Debian systems

Download [the Debian package](https://github.com/Sohamdp10-code/Fileloom/releases/latest/download/fileloom_1.1.0_all.deb). In the download folder run

```bash
sudo apt install ./fileloom_1.1.0_all.deb
```

Open **Fileloom** from the desktop menu or run `fileloom`. Keep recommended packages enabled for LibreOffice and FFmpeg.

## Arch Linux and other distributions

Download [the Linux archive](https://github.com/Sohamdp10-code/Fileloom/releases/latest/download/Fileloom-Linux.tar.gz). The portable archive uses system libraries. On Arch Linux install the dependencies using your normal package update procedure.

```bash
sudo pacman -Syu --needed python python-gobject gtk3 librsvg python-pillow python-openpyxl python-docx python-defusedxml libreoffice-fresh poppler ffmpeg ttf-dejavu
```

Extract into a new directory and launch from there.

```bash
tar -xzf Fileloom-Linux.tar.gz
./Fileloom/fileloom
```

Other distributions need Python 3.10 or later, GTK 3 with PyGObject and SVG support, Pillow, openpyxl, python-docx and defusedxml. Install Poppler utilities for PDF import, LibreOffice Writer, Calc and Impress for document rendering and presentation export, and FFmpeg for media. Use system Python so it can find GTK.

## Command line

For the portable archive, replace `fileloom` below with `./Fileloom/fileloom`.

```bash
fileloom --formats pdf
fileloom --to csv catalog.json
fileloom --to pdf -o exports brief.docx slides.pptx
fileloom --to png report.pdf
fileloom --editable --to docx notes.pdf
fileloom --to mp3 recording.mp4
```

The CLI prints saved paths and exits with a nonzero status if any conversion fails. Existing names get a numbered suffix. Run without `--to` to open the desktop with an optional list of input files. Select **Formats** to see the available outputs for each extension.

- PDF to Word and PowerPoint uses page images unless editable text is selected. There is no OCR. PDF to PNG or JPG creates one file per page.
- LibreOffice layout can differ from Microsoft Office, especially when fonts are missing. Cross-format text extraction omits complex formatting. Spreadsheets use the first sheet's saved values. Markdown and source files are treated as text.
- Image conversions use the first frame. Actual media support depends on the installed FFmpeg codecs. Each archive contains one file.
- Use trusted inputs. Inspect unfamiliar CSV fields before opening them in spreadsheet software. Files placed in synced directories follow your sync settings.

## Development

From the source checkout, run `/usr/bin/python3 linux/fileloom`. Run the integration suite with `xvfb-run -a /usr/bin/python3 linux/test_linux.py -v` after installing the dependencies and Xvfb. Build both distributions with `/usr/bin/python3 linux/package.py`. Outputs go in `dist/`. The packages contain the application, desktop metadata, instructions and MIT license. They are unsigned.
