"""GTK 3 desktop for the Fileloom conversion engine."""
from pathlib import Path
from threading import Thread, Event
import gi

gi.require_version("Gtk", "3.0")
from gi.repository import Gtk, Gdk, GLib, Gio
from engine import GROUPS, VERSION, Cancelled, convert, hint, targets

CSS = b"""
window, .app {background: #f7f8fc; color: #20233a;}
label {color: #20233a; font-size: 14px;}
.bar, .card {background: white; border: 1px solid #e2e5ef;}
.card {border-radius: 13px; padding: 14px 16px;}
.bar {padding: 12px 22px;}
.brand {font-size: 22px; font-weight: bold;}
.title {font-size: 28px; font-weight: bold;}
.sub {font-size: 17px; font-weight: bold;}
.muted {color: #636c87; font-size: 13px;}
.good {color: #087354; font-size: 13px;}
.error {color: #ae3245; font-size: 13px;}
.drop {background: #f0edff; border: 2px dashed #b5a5f2; border-radius: 18px; padding: 16px;}
button {background-image: none; background-color: white; box-shadow: none; border: 1px solid #dce0ed;
        padding: 8px 13px; border-radius: 9px; text-shadow: none;}
button label {color: #53438a; font-weight: bold; font-size: 13px;}
button:hover, button.active {background-color: #eeeaff; border-color: #b8a9f2;}
button.primary {background-color: #6344d9; padding: 11px 23px; border: 0;}
button.primary:hover {background-color: #4e34c0;}
button.primary label {color: white; font-size: 15px;}
button:disabled {opacity: 0.55;}
.badge {background: #eee9ff; color: #5c3ec7; font-weight: bold; font-size: 12px;
        border-radius: 10px; padding: 13px 9px;}
.pdf {background: #ffeaed; color: #bd283e;}
.docx, .doc {background: #e5efff; color: #235fbf;}
.xlsx, .csv, .png {background: #dff6ec; color: #0d7655;}
.json, .pptx {background: #fff0d8; color: #a45100;}
"""

def style(widget, name):
    widget.get_style_context().add_class(name)
    return widget


def box(vertical=False, spacing=10):
    return Gtk.Box(orientation=Gtk.Orientation.VERTICAL if vertical else Gtk.Orientation.HORIZONTAL,
                   spacing=spacing)


def put(parent, widget, expand=False):
    parent.pack_start(widget, expand, True, 0)
    return widget


def label(text, kind="", center=False):
    item = Gtk.Label(label=text, xalign=.5 if center else 0)
    item.set_ellipsize(3)
    return style(item, kind) if kind else item


def button(title, action, kind=""):
    b = Gtk.Button.new_with_label(title)
    b.connect("clicked", lambda _button: action())
    b.set_valign(Gtk.Align.CENTER)
    return style(b, kind) if kind else b


def scroll(parent):
    area = put(parent, Gtk.ScrolledWindow(), True)
    area.set_policy(Gtk.PolicyType.NEVER, Gtk.PolicyType.AUTOMATIC)
    content = box(True)
    area.add(content)
    return content


def show_in_folder(path):
    Gio.AppInfo.launch_default_for_uri(Path(path).parent.as_uri(), None)


class Window(Gtk.Window):
    def __init__(self, files=(), output=None, editable=False):
        super().__init__(title="Fileloom · File Converter")
        self.set_default_size(980, 710)
        self.set_size_request(760, 550)
        self.set_position(Gtk.WindowPosition.CENTER)
        self.logo = str(Path(__file__).with_name("fileloom.svg"))
        self.set_icon_from_file(self.logo)
        css = Gtk.CssProvider()
        css.load_from_data(CSS)
        Gtk.StyleContext.add_provider_for_screen(self.get_screen(), css, 600)
        self.jobs, self.history = [], []
        self.output, self.editable = output, editable
        self.busy, self.stop = False, Event()
        self.connect("delete-event", self.closing)
        self.connect("key-press-event", self.keyboard)
        self.drag_dest_set(Gtk.DestDefaults.ALL, [], Gdk.DragAction.COPY)
        self.drag_dest_add_uri_targets()
        self.connect("drag-data-received", self.drop)
        self.add_files(files)

    def keyboard(self, window, event):
        if not self.busy and event.state & Gdk.ModifierType.CONTROL_MASK and event.keyval == Gdk.KEY_o:
            self.pick()
            return True
        return False

    def closing(self, *_):
        if self.busy:
            self.stop.set()
        return self.busy

    def drop(self, widget, context, x, y, selection, info, when):
        paths = [Gio.File.new_for_uri(uri).get_path() for uri in selection.get_uris()]
        if not self.busy:
            self.add_files(paths)
        Gtk.drag_finish(context, not self.busy, False, when)

    def pick(self, source=None, target=None):
        dlg = Gtk.FileChooserDialog(title="Choose files", transient_for=self,
                                    action=Gtk.FileChooserAction.OPEN)
        dlg.add_buttons("Cancel", Gtk.ResponseType.CANCEL, "Add files", Gtk.ResponseType.OK)
        dlg.set_select_multiple(True)
        dlg.set_local_only(True)
        if source:
            flt = Gtk.FileFilter()
            flt.set_name(source.upper())
            for ext in (source, source.upper()):
                flt.add_pattern("*." + ext)
            dlg.add_filter(flt)
        paths = dlg.get_filenames() if dlg.run() == Gtk.ResponseType.OK else []
        dlg.destroy()
        if paths:
            self.add_files(paths, target)

    def folder(self):
        dlg = Gtk.FileChooserDialog(title="Save converted files", transient_for=self,
                                    action=Gtk.FileChooserAction.SELECT_FOLDER)
        dlg.add_buttons("Cancel", Gtk.ResponseType.CANCEL, "Choose", Gtk.ResponseType.OK)
        if dlg.run() == Gtk.ResponseType.OK:
            self.output = dlg.get_filename()
        dlg.destroy()
        self.render()

    def add_files(self, files, target=None):
        skipped = 0
        for path in files:
            if not path or not Path(path).is_file():
                skipped += 1
                continue
            src = Path(path).absolute()
            ext = src.suffix.lower()[1:]
            options = targets(ext)
            fmt = target or {"png": "jpg", "csv": "json"}.get(ext, options[0])
            if fmt not in options:
                skipped += 1
                continue
            self.jobs.append(dict(src=src, ext=ext, fmt=fmt, result=None, error=None))
        self.render()
        if skipped:
            self.subtitle.set_text(f"Skipped {skipped} incompatible items. Choose local files.")

    def render(self, screen="Converter"):
        if self.get_child():
            self.get_child().destroy()
        root = style(box(True, 0), "app")
        self.add(root)
        bar = put(root, style(box(), "bar"))
        put(bar, Gtk.Image.new_from_file(self.logo))
        put(bar, label("Fileloom", "brand"), True)
        for name in ("Converter", "History", "Formats"):
            item = put(bar, button(name, lambda s=name: self.render(s), "active" if screen == name else ""))
            item.set_sensitive(not self.busy)
        local = put(bar, label("●  Local only", "good"))
        local.set_margin_start(28)
        body = put(root, box(True, 14), True)
        body.set_border_width(26)
        top = put(body, box())
        heading = put(top, box(True, 3), True)
        self.title = put(heading, label("Convert files" if screen == "Converter" else screen, "title"))
        self.subtitle = put(heading, label("Choose a different output for each file.", "muted"))
        if screen == "History":
            self.subtitle.set_text("Saved in this session · history clears when you close Fileloom.")
            items = scroll(body)
            if not self.history:
                put(items, label("Your completed conversions will appear here.", "muted"))
            for path in reversed(self.history):
                row = put(items, style(box(), "card"))
                put(row, label(str(path)), True)
                put(row, button("Show in folder", lambda p=path: show_in_folder(p)))
        elif screen == "Formats":
            self.subtitle.set_text("Select an input extension to see the available outputs.")
            items = scroll(body)
            for title, inputs in GROUPS:
                put(items, label(title, "sub"))
                for ext in inputs:
                    row = put(items, style(box(), "card"))
                    put(row, button(ext.upper(), lambda e=ext: self.pick(e)))
                    outputs = put(row, label("  ·  ".join(targets(ext)).upper(), "muted"), True)
                    outputs.set_line_wrap(True)
                    outputs.set_ellipsize(0)
                    outputs.set_max_width_chars(55)
        elif not self.jobs:
            drop = put(body, style(box(True, 12), "drop"), True)
            put(drop, box(), True)
            icons = put(drop, box())
            icons.set_halign(Gtk.Align.CENTER)
            for e in ["docx", "pdf", "png"]:
                put(icons, style(label(e.upper(), "badge", True), e))
            put(drop, label("Drop files here", "brand", True))
            put(drop, label("Documents, images, spreadsheets, audio, video and more", "muted", True))
            pick = put(drop, button("Choose files", self.pick, "primary"))
            pick.set_halign(Gtk.Align.CENTER)
            put(drop, box(), True)
            put(body, label("Quick conversions", "sub"))
            quick = put(body, Gtk.Grid(column_homogeneous=True, column_spacing=12, row_spacing=10))
            for i, (a, b) in enumerate([("docx", "pdf"), ("pdf", "docx"), ("pdf", "pptx"),
                                        ("jpg", "png"), ("json", "csv"), ("xlsx", "pdf")]):
                tile = button(f"{a.upper()}    →    {b.upper()}", lambda x=a, y=b: self.pick(x, y))
                tile.set_size_request(-1, 49)
                quick.attach(tile, i % 3, i // 3, 1, 1)
        else:
            self.queue_view(body, top)
        self.show_all()

    def queue_view(self, body, top):
        pending = sum(not j["result"] for j in self.jobs)
        if self.busy:
            self.title.set_text("Converting files")
        else:
            if not pending:
                self.title.set_text("Conversion complete")
                self.subtitle.set_text("Your originals are unchanged.")
            put(top, button("Clear", self.clear))
            put(top, button("+  Add files", self.pick))
        rows = scroll(body)
        for job in self.jobs:
            row = put(rows, style(box(False, 14), "card"))
            ext = job["ext"]
            badge = put(row, label((ext or "file").upper()[:5], "badge", True))
            if ext in ("pdf", "docx", "xlsx", "json", "pptx", "csv", "png"):
                style(badge, ext)
            names = put(row, box(True, 4), True)
            put(names, label(job["src"].name)).set_tooltip_text(str(job["src"]))
            msg = job["error"] or hint(ext, job["fmt"], self.editable)
            if job["result"]:
                msg = "Saved · " + job["result"].name
            job["status"] = put(names, label(msg, "good" if job["result"] else "error" if job["error"] else "muted"))
            job["status"].set_tooltip_text(msg)
            if job["result"]:
                put(row, button("Show in folder", lambda j=job: show_in_folder(j["result"])))
                put(row, button("Again", lambda j=job: self.again(j)))
            else:
                put(row, label("→", "sub"))
                combo = put(row, Gtk.ComboBoxText())
                for fmt in targets(ext):
                    combo.append(fmt, fmt.upper())
                combo.set_active_id(job["fmt"])
                combo.connect("changed", self.change, job)
            put(row, button("×", lambda j=job: self.remove_job(j)))
            row.set_sensitive(not self.busy)
        options = put(body, Gtk.CheckButton.new_with_label("Extract editable PDF text for Word and PowerPoint"))
        options.set_active(self.editable)
        options.connect("toggled", self.toggle)
        options.set_sensitive(not self.busy)
        footer = put(body, style(box(), "card"))
        if self.output:
            summary = Path(self.output).name or self.output
            if len(summary) > 32:
                summary = "…" + summary[-31:]
        else:
            summary = "Same folder as original"
        dest = put(footer, button("Save to   ·   " + summary, self.folder))
        dest.set_sensitive(not self.busy)
        if self.output:
            dest.set_tooltip_text(str(self.output))
            put(footer, button("Reset", self.reset)).set_sensitive(not self.busy)
        put(footer, box(), True)
        if self.busy:
            put(footer, button("Stop", self.stop.set, "primary"))
        elif pending:
            put(footer, button(f"Convert {pending} file" + ("s" if pending > 1 else ""), self.start, "primary"))
        else:
            put(footer, button("Start new batch", self.clear, "primary"))

    def clear(self):
        self.jobs.clear()
        self.render()

    def reset(self):
        self.output = None
        self.render()

    def toggle(self, widget):
        self.editable = widget.get_active()
        self.render()

    def again(self, job):
        job["result"] = None
        self.render()

    def remove_job(self, job):
        self.jobs.remove(job)
        self.render()

    def change(self, combo, job):
        job["fmt"] = combo.get_active_id()
        job["error"] = None
        msg = hint(job["ext"], job["fmt"], self.editable)
        job["status"].set_text(msg)
        job["status"].set_tooltip_text(msg)

    def start(self):
        self.stop.clear()
        self.busy = True
        self.render()
        Thread(target=self.worker, daemon=True).start()

    def worker(self):
        for job in self.jobs:
            if self.stop.is_set():
                break
            if job["result"]:
                continue
            GLib.idle_add(job["status"].set_text, "Converting…")
            try:
                result = convert(job["src"], job["fmt"], self.output, self.editable, self.stop)
                job.update(result=result, error=None)
                self.history.append(result)
                GLib.idle_add(job["status"].set_text, "Saved · " + result.name)
            except Cancelled:
                break
            except Exception as exc:
                job["error"] = str(exc)
                GLib.idle_add(job["status"].set_text, str(exc))
        GLib.idle_add(self.done)

    def done(self):
        self.busy = False
        self.render()


def launch(files, output, editable):
    window = Window(files, output, editable)
    window.connect("destroy", Gtk.main_quit)
    Gtk.main()
