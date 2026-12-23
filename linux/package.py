"""Build reproducible, architecture-independent Linux packages using Python 3."""
import gzip
import io
from pathlib import Path
import tarfile

from engine import VERSION

HERE = Path(__file__).resolve().parent
DIST = HERE.parent / "dist"
DESKTOP = "io.github.sohamdp10code.Fileloom.desktop"
FILES = ["fileloom", "engine.py", "desktop.py", "fileloom.svg"]
DEPS = ("python3 (>= 3.10), python3-gi, gir1.2-gtk-3.0, librsvg2-common, python3-pil, "
        "python3-docx, python3-openpyxl, python3-defusedxml, poppler-utils")
CONTROL = f"""Package: fileloom
Version: {VERSION}
Architecture: all
Maintainer: Fileloom contributors <229631254+Sohamdp10-code@users.noreply.github.com>
Section: utils
Priority: optional
Depends: {DEPS}
Recommends: libreoffice-writer, libreoffice-calc, libreoffice-impress, ffmpeg
Homepage: https://github.com/Sohamdp10-code/Fileloom
Description: Local batch converter for documents, data, pictures and media
 Select different formats for individual files in the GTK interface or use
 the fileloom command. Office rendering needs LibreOffice and media needs FFmpeg.
"""


def archive(entries):
    output = io.BytesIO()
    with gzip.GzipFile(fileobj=output, mode="wb", mtime=0, compresslevel=0) as stream:
        with tarfile.open(fileobj=stream, mode="w", format=tarfile.GNU_FORMAT) as tar:
            for name, value in entries.items():
                item = tarfile.TarInfo(name)
                item.mode = 0o644
                if isinstance(value, tuple):
                    item.type, item.linkname, item.mode = tarfile.SYMTYPE, value[0], 0o777
                    tar.addfile(item)
                else:
                    if isinstance(value, Path):
                        value = value.read_text(encoding="utf-8").replace("\r\n", "\n").encode()
                    if name.endswith("/fileloom"):
                        item.mode = 0o755
                    item.size = len(value)
                    tar.addfile(item, io.BytesIO(value))
    return output.getvalue()


def build():
    DIST.mkdir(exist_ok=True)
    files = {"Fileloom/" + k: HERE / k for k in FILES + ["README.md", DESKTOP]}
    files["Fileloom/LICENSE"] = HERE.parent / "LICENSE"
    (DIST / "Fileloom-Linux.tar.gz").write_bytes(archive(files))
    data = {"./usr/lib/fileloom/" + k: HERE / k for k in FILES}
    data["./usr/bin/fileloom"] = ("../lib/fileloom/fileloom",)
    data["./usr/share/icons/hicolor/scalable/apps/fileloom.svg"] = HERE / "fileloom.svg"
    data["./usr/share/applications/" + DESKTOP] = HERE / DESKTOP
    data["./usr/share/doc/fileloom/copyright"] = HERE.parent / "LICENSE"
    data["./usr/share/doc/fileloom/README.md"] = HERE / "README.md"
    entries = [("debian-binary", b"2.0\n"), ("control.tar.gz", archive({"./control": CONTROL.encode()})),
               ("data.tar.gz", archive(data))]
    with (DIST / f"fileloom_{VERSION}_all.deb").open("wb") as f:
        f.write(b"!<arch>\n")
        for name, body in entries:
            f.write(f"{name:<16}{0:<12}{0:<6}{0:<6}{'100644':<8}{len(body):<10}\x60\n".encode())
            f.write(body)
            if len(body) % 2:
                f.write(b"\n")


if __name__ == "__main__":
    build()
