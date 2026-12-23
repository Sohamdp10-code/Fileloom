<p align="center">
  <img src="docs/wordmark.svg" width="286" alt="Fileloom">
</p>

<h1 align="center">One batch. A different format for every file.</h1>

<p align="center">
  A free, open-source file converter for Windows.<br>
  Drop in documents, data, photos, audio, and video. Convert them on your PC.
</p>

<p align="center">
  <a href="https://github.com/Sohamdp10-code/Fileloom/releases/latest/download/Fileloom-Windows-x64.zip"><img src="https://img.shields.io/badge/Download_for_Windows-x64_ZIP-6543DE?style=for-the-badge&amp;labelColor=31265B" alt="Download Fileloom for Windows x64 (ZIP)"></a>
</p>

<p align="center">
  <a href="https://github.com/Sohamdp10-code/Fileloom/releases/latest">Release notes</a> &nbsp;·&nbsp;
  <a href="#what-can-i-convert">Supported formats</a> &nbsp;·&nbsp;
  <a href="#build-from-source">Build from source</a> &nbsp;·&nbsp;
  <a href="LICENSE">MIT license</a>
</p>

![Fileloom queue with a Word brief going to PDF, a PDF going to Word, a JSON catalog going to CSV, and a JPG cover going to PNG](docs/batch.png)

## Try your first batch

1. **[Download the Windows ZIP](https://github.com/Sohamdp10-code/Fileloom/releases/latest/download/Fileloom-Windows-x64.zip)** and extract it. Open `Fileloom.exe`. No installer or Fileloom account is needed.
2. **Drop in a few files** or press <kbd>Ctrl</kbd> + <kbd>O</kbd>. Try a JPG photo and a JSON file containing an array of records.
3. **Choose PNG for the photo and CSV for the records.** Each row shows the available formats and what will change.
4. **Click Convert.** Fileloom saves results beside each original unless you choose a folder under **Save to**. If `Catalog.csv` already exists, the new file becomes `Catalog (1).csv`.

Use **Show in folder** to find a result, or **Convert again** to make another version. If one item fails, you can retry it without rerunning the successful conversions.

<details>
<summary><strong>See the home screen and quick conversions</strong></summary>

![Fileloom's drop area and shortcuts for Word, PowerPoint, Excel, PDF, JPG and JSON](docs/home.png)

</details>

## What can I convert?

Open **Formats** in the app to see the choices for a specific extension. These are a few starting points.

| Start with | Turn it into | What to expect |
| --- | --- | --- |
| PDF | Word, PowerPoint, PNG, JPG, TXT | Keep page appearance or extract selectable text. Multi-page image exports get their own folder. |
| Word, PowerPoint, Excel | PDF, PNG, JPG, TXT | Desktop Office preserves page layout. Modern Office files also have a text-only PDF option. |
| CSV, TSV, JSON, JSON Lines, XML, XLSX | CSV, JSON, XLSX, HTML, Markdown | Tables use the first row as field names. Nested values become JSON text inside cells. |
| TXT, RTF, HTML, Markdown, OpenDocument | DOCX, PPTX, PDF, TXT | Reuse the text. Complex styling and embedded objects may be lost. |
| JPG, PNG, GIF, BMP, TIFF, ICO | PNG, JPG, ICO, PDF, DOCX, PPTX | Uses the first frame. A single image can become a slide or document. |
| Audio and video | MP3, WAV, M4A, WMA, MP4, WMV | Extract audio from a video or transcode compatible streams using Windows codecs. |
| Individual files | ZIP or GZ | Make a separate archive for each file. Fileloom can also unpack a single GZ stream. |

### Should my PDF look the same or be editable?

**For a presentation**, leave editable text off. Each PDF page becomes a slide image, so charts, signatures, and page layout stay together. Word gets one image per page.

**For rewriting**, turn on **Settings → Make PDF text editable in Word and PowerPoint**. Fileloom imports selectable text and leaves the original layout behind. Scanned pages need OCR in another tool first.

### Where do my files go?

Fileloom processes files locally and has no upload service or telemetry. History clears when the window closes. Files saved in a synced folder still follow that folder’s sync settings. Use trusted inputs, especially with Office automation, and inspect unfamiliar CSV data before opening it in a spreadsheet.

## Windows requirements

Use **64-bit Windows 10 or 11** with **.NET Framework 4.8**. The portable build is unsigned. The [release page](https://github.com/Sohamdp10-code/Fileloom/releases/latest) includes the ZIP checksum.

| If you need… | You'll need… |
| --- | --- |
| Office page layout, page images, or legacy DOC, XLS and PPT | The corresponding desktop Microsoft Office app. For modern files, switch off **Preserve Office layout in PDFs** to export just the text. |
| Selectable PDF text | A trusted `pdftotext.exe` installation. Fileloom checks beside the executable and in `Git\mingw64\bin` under Program Files. PDF page images work without it. |
| HEIC, AVIF, WebP or audio and video conversion | Compatible Windows decoders and encoders. Support varies by device and the streams inside a file. |

<details>
<summary><strong>Conversion limits worth knowing</strong></summary>

- Spreadsheet table imports read saved values from the first sheet. Check dates, numbers, formulas, and leading zeros in the result.
- XML exports use a generic data structure. Markdown, YAML, and source code inputs are read as text.
- Plain text inputs are limited to 24 MB. Text-based PDF creation is limited to 500 pages.
- Video output is limited to 1920 pixels on the longer side. GZ unpacking is limited to 2 GB.
- **Stop** takes effect between conversion steps. An Office prompt can pause an export.

</details>

## Build from source

With Git for Windows and Windows PowerShell, run

```powershell
git clone https://github.com/Sohamdp10-code/Fileloom.git
cd Fileloom
.\build.ps1
.\dist\Fileloom.exe
```

Fileloom uses C# and WPF. The build uses the .NET Framework compiler and Windows metadata on your PC. There is no package restore step.

The [contributor guide](CONTRIBUTING.md) covers the source layout and how to run the [conversion tests](tests/Smoke.cs), [video test](tests/Video.cs), and optional desktop Office checks.

## Which conversion would save you time?

[Request a format](https://github.com/Sohamdp10-code/Fileloom/issues/new?template=format.md) with the input, the output, and the detail you need to keep. For example, “I want to turn a folder of PNGs into one PDF, in filename order.”

[Report a bug](https://github.com/Sohamdp10-code/Fileloom/issues/new?template=bug.md) with a small example made from invented data. Please keep personal files out of public issues.

If Fileloom earned a spot on your desktop, **star the repository** so you can find it again.

[MIT license](LICENSE) · [Sohamdp10-code](https://github.com/Sohamdp10-code)
