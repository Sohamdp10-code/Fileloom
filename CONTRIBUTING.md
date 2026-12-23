# Contributing to Fileloom

Want to add a conversion? Start with a [format request](https://github.com/Sohamdp10-code/Fileloom/issues/new?template=format.md). Explain what you need to preserve, such as cell types, page layout, transparency, or subtitles. A small example with invented data is useful.

## Build on Windows

Use 64-bit Windows 10 or 11 with .NET Framework 4.8 and Windows PowerShell. The build uses the compiler and Windows metadata already on the machine. Close a running copy of `dist\Fileloom.exe` before rebuilding it.

```powershell
.\build.ps1
.\tests.ps1
.\video-test.ps1
```

The smoke tests generate their own files in `build`. They require Windows media components and a working `pdftotext.exe` in the Git for Windows location or beside the test executable in `build`. The video check generates a short MP4 and transcodes it to WMV. The optional desktop Office checks require a signed-in, interactive Windows session with the corresponding app installed.

```powershell
.\tests.ps1 -OfficeFormat docx
.\tests.ps1 -OfficeFormat pptx
.\tests.ps1 -OfficeFormat xlsx
```

## Where to make changes

| File | Responsibility |
| --- | --- |
| `src/Engine.cs` | Supported routes, user-facing conversion hints, output naming, Office integration |
| `src/Content.cs` | Text, tables, structured data, PDF text extraction |
| `src/Packages.cs` | Office packages and OpenDocument input |
| `src/Media.cs` | Images, PDF pages, PDF writing, Windows media codecs |
| `src/Main.xaml` and `src/App.cs` | Window layout and queue behavior |

For each new route, add a test in `tests/Smoke.cs` that checks the result's content. Check a malformed input and an existing destination too. Preserve original files, keep conversion local, and tell people about any loss of information before conversion.

In your pull request, include the Windows version, test commands, results, and any optional codecs or Office apps used. Keep local files, build products, and private data out of commits.
