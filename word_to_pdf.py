"""
Word to PDF Converter (offline)

What it does:
  - You add one or more .docx files.
  - It converts each one to PDF.
  - It tries Microsoft Word first. If Word is not usable, it tries LibreOffice.
  - Nothing is sent over the internet. Conversion happens on this computer.
"""

import os
import queue
import shutil
import subprocess
import sys
import tempfile
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

# When started with pythonw (no console window), sys.stdout and sys.stderr are None.
# Any library that prints a message would then crash. Send that output to nowhere instead.
if sys.stdout is None:
    sys.stdout = open(os.devnull, "w", encoding="utf-8")
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w", encoding="utf-8")

APP_TITLE = "Word to PDF Converter"

# Modern light colours
C = {
    "page": "#F3F4F8",
    "card": "#FFFFFF",
    "text": "#1F2937",
    "muted": "#6B7280",
    "border": "#E5E7EB",
    "accent": "#2563EB",
    "accent_hover": "#1D4ED8",
    "accent_off": "#A5B4FC",
    "accent_soft": "#DBEAFE",
    "hover": "#EEF2F7",
    "ok": "#15803D",
    "bad": "#B91C1C",
    "warn": "#B45309",
}

FONT_FAMILY = "Segoe UI"          # the clean Windows font
FONT_BODY = (FONT_FAMILY, 10)
FONT_SMALL = (FONT_FAMILY, 9)
FONT_HEAD = (FONT_FAMILY, 11, "bold")
FONT_TITLE = (FONT_FAMILY, 18, "bold")

LIBREOFFICE_CANDIDATES = [
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
]


# ---------------------------------------------------------------------------
# Conversion engines
# ---------------------------------------------------------------------------

def word_engine_ready():
    """True if the Python packages needed to talk to Microsoft Word are installed."""
    try:
        import pythoncom  # noqa: F401
        import win32com.client  # noqa: F401
        return True
    except Exception:
        return False


def find_libreoffice():
    """Return the path to LibreOffice's soffice program, or None."""
    found = shutil.which("soffice")
    if found:
        return found
    for path in LIBREOFFICE_CANDIDATES:
        if os.path.exists(path):
            return path
    return None


WD_FORMAT_PDF = 17  # Word's number for "save as PDF"


def convert_with_word(docx_path, pdf_path):
    """Ask Microsoft Word (through COM automation) to save a PDF."""
    import pythoncom
    import win32com.client

    # Word is a COM program. Each background thread must start COM first.
    pythoncom.CoInitialize()
    word = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0  # never stop to ask questions
        doc = word.Documents.Open(docx_path, ReadOnly=True)
        try:
            doc.SaveAs(pdf_path, FileFormat=WD_FORMAT_PDF)
        finally:
            doc.Close(SaveChanges=0)
    finally:
        if word is not None:
            word.Quit()
        pythoncom.CoUninitialize()


def convert_with_libreoffice(soffice_path, docx_path, out_dir):
    """Ask LibreOffice to save a PDF, without opening a window."""
    subprocess.run(
        [soffice_path, "--headless", "--convert-to", "pdf",
         "--outdir", out_dir, docx_path],
        check=True,
        timeout=300,
        capture_output=True,
        creationflags=subprocess.CREATE_NO_WINDOW,
    )


def unique_path(path):
    """If 'report.pdf' exists, return 'report (2).pdf', then (3), and so on."""
    if not os.path.exists(path):
        return path
    root, ext = os.path.splitext(path)
    number = 2
    while os.path.exists(f"{root} ({number}){ext}"):
        number += 1
    return f"{root} ({number}){ext}"


def convert_one(docx_path, out_dir):
    """
    Convert one .docx file. Returns (final_pdf_path, engine_name).
    Raises RuntimeError with the reasons if every engine fails.
    """
    docx_path = os.path.abspath(docx_path)
    base = os.path.splitext(os.path.basename(docx_path))[0]
    temp_dir = tempfile.mkdtemp(prefix="w2p_")
    try:
        temp_pdf = os.path.join(temp_dir, base + ".pdf")
        problems = []
        engine = None

        # Engine 1: Microsoft Word
        if word_engine_ready():
            try:
                convert_with_word(docx_path, temp_pdf)
                if os.path.exists(temp_pdf):
                    engine = "Microsoft Word"
                else:
                    problems.append("Microsoft Word: it did not create a PDF.")
            except Exception as err:
                problems.append(f"Microsoft Word: {err}")
        else:
            problems.append("Microsoft Word: Python packages are not installed.")

        # Engine 2: LibreOffice
        if engine is None:
            soffice = find_libreoffice()
            if soffice is None:
                problems.append("LibreOffice: not installed.")
            else:
                try:
                    convert_with_libreoffice(soffice, docx_path, temp_dir)
                    if os.path.exists(temp_pdf):
                        engine = "LibreOffice"
                    else:
                        problems.append("LibreOffice: it did not create a PDF.")
                except Exception as err:
                    problems.append(f"LibreOffice: {err}")

        if engine is None:
            raise RuntimeError(
                "\n    ".join(problems)
                + "\n    (Install Microsoft Word or LibreOffice, then try again.)"
            )

        os.makedirs(out_dir, exist_ok=True)
        final_path = unique_path(os.path.join(out_dir, base + ".pdf"))
        shutil.move(temp_pdf, final_path)
        return final_path, engine
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)


# ---------------------------------------------------------------------------
# Sharp display and styling
# ---------------------------------------------------------------------------

def make_display_sharp():
    """
    Tell Windows this app handles high-resolution screens itself.
    Without this, Windows blurs the window on screens scaled to 125%, 150%, etc.
    Must run before the window is created.
    """
    if sys.platform != "win32":
        return
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(2)  # per-monitor DPI aware
    except Exception:
        try:
            import ctypes
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def setup_styles(root, scale):
    """Give every widget a modern, flat look."""
    style = ttk.Style(root)
    style.theme_use("clam")

    style.configure(".", font=FONT_BODY, background=C["page"], foreground=C["text"])

    style.configure("Page.TFrame", background=C["page"])
    style.configure("Card.TFrame", background=C["card"])

    style.configure("Title.TLabel", font=FONT_TITLE, background=C["page"], foreground=C["text"])
    style.configure("Subtitle.TLabel", font=FONT_BODY, background=C["page"], foreground=C["muted"])
    style.configure("Chip.TLabel", font=FONT_SMALL, background=C["page"], foreground=C["muted"])
    style.configure("CardTitle.TLabel", font=FONT_HEAD, background=C["card"], foreground=C["text"])
    style.configure("CardText.TLabel", font=FONT_BODY, background=C["card"], foreground=C["muted"])
    style.configure("Status.TLabel", font=FONT_BODY, background=C["card"], foreground=C["text"])

    style.configure("TButton", font=FONT_BODY, padding=(14, 7), background=C["card"],
                    foreground=C["text"], bordercolor=C["border"], lightcolor=C["card"],
                    darkcolor=C["card"], focusthickness=0, relief="flat")
    style.map("TButton",
              background=[("active", C["hover"]), ("disabled", C["card"])],
              foreground=[("disabled", C["muted"])])

    style.configure("Accent.TButton", font=FONT_HEAD, padding=(18, 11), background=C["accent"],
                    foreground="#FFFFFF", bordercolor=C["accent"], lightcolor=C["accent"],
                    darkcolor=C["accent"], focusthickness=0, relief="flat")
    style.map("Accent.TButton",
              background=[("active", C["accent_hover"]), ("disabled", C["accent_off"])],
              foreground=[("disabled", "#FFFFFF")])

    style.configure("Accent.Horizontal.TProgressbar", background=C["accent"],
                    troughcolor=C["border"], bordercolor=C["border"],
                    lightcolor=C["accent"], darkcolor=C["accent"],
                    thickness=int(8 * scale))

    style.configure("Treeview", font=FONT_BODY, rowheight=int(30 * scale),
                    background=C["card"], fieldbackground=C["card"],
                    foreground=C["text"], bordercolor=C["border"], relief="flat")
    style.map("Treeview",
              background=[("selected", C["accent_soft"])],
              foreground=[("selected", C["text"])])
    style.configure("Treeview.Heading", font=FONT_SMALL, background=C["card"],
                    foreground=C["muted"], relief="flat", bordercolor=C["card"])
    style.map("Treeview.Heading", background=[("active", C["card"])])


# ---------------------------------------------------------------------------
# The window
# ---------------------------------------------------------------------------

class App:
    def __init__(self, root):
        self.root = root
        self.files = []              # full paths of the .docx files to convert
        self.output_dir = None       # None means: save next to each Word file
        self.last_output_dir = None  # where the most recent PDFs went
        self.messages = queue.Queue()
        self.working = False

        # 1.0 at normal 100% scaling, 1.5 at 150%, and so on
        self.scale = root.winfo_fpixels("1i") / 96

        root.title(APP_TITLE)
        root.configure(bg=C["page"])
        root.geometry(f"{int(780 * self.scale)}x{int(840 * self.scale)}")
        root.minsize(int(680 * self.scale), int(760 * self.scale))

        setup_styles(root, self.scale)

        page = ttk.Frame(root, style="Page.TFrame", padding=(28, 24))
        page.pack(fill="both", expand=True)

        self.build_header(page)
        self.build_files_card(page)
        self.build_output_card(page)
        self.build_convert_card(page)
        self.build_log_card(page)

        ttk.Button(page, text="Open output folder",
                   command=self.open_output_folder).pack(anchor="e", pady=(2, 0))

        self.refresh_engine_status()
        self.root.after(100, self.poll_messages)

    # ----- building the page -----------------------------------------------

    def build_header(self, page):
        header = ttk.Frame(page, style="Page.TFrame")
        header.pack(fill="x", pady=(0, 18))

        left = ttk.Frame(header, style="Page.TFrame")
        left.pack(side="left", anchor="n")
        ttk.Label(left, text=APP_TITLE, style="Title.TLabel").pack(anchor="w")
        ttk.Label(left, text="Turn Word (.docx) files into PDF files. Works offline.",
                  style="Subtitle.TLabel").pack(anchor="w", pady=(2, 0))

        chips = ttk.Frame(header, style="Page.TFrame")
        chips.pack(side="right", anchor="ne")
        self.word_chip = ttk.Label(chips, style="Chip.TLabel")
        self.word_chip.pack(anchor="e")
        self.libre_chip = ttk.Label(chips, style="Chip.TLabel")
        self.libre_chip.pack(anchor="e", pady=(4, 0))

    def make_card(self, page, title, subtitle=None, expand=False):
        card = ttk.Frame(page, style="Card.TFrame", padding=18)
        card.pack(fill="both" if expand else "x", expand=expand, pady=(0, 14))
        ttk.Label(card, text=title, style="CardTitle.TLabel").pack(anchor="w")
        if subtitle:
            ttk.Label(card, text=subtitle, style="CardText.TLabel").pack(anchor="w", pady=(2, 12))
        return card

    def build_files_card(self, page):
        card = self.make_card(page, "1.  Word files", "Add one or more .docx files.")

        body = ttk.Frame(card, style="Card.TFrame")
        body.pack(fill="both", expand=True)

        self.tree = ttk.Treeview(body, columns=("name", "location"), show="headings",
                                 selectmode="extended", height=6)
        self.tree.heading("name", text="File", anchor="w")
        self.tree.heading("location", text="Location", anchor="w")
        self.tree.column("name", width=int(250 * self.scale), anchor="w", stretch=False)
        self.tree.column("location", width=int(420 * self.scale), anchor="w", stretch=True)

        scroll = ttk.Scrollbar(body, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        row = ttk.Frame(card, style="Card.TFrame")
        row.pack(fill="x", pady=(12, 0))
        ttk.Button(row, text="Add files", command=self.add_files).pack(side="left")
        ttk.Button(row, text="Remove selected", command=self.remove_selected).pack(side="left", padx=8)
        ttk.Button(row, text="Clear all", command=self.clear_list).pack(side="left")
        self.file_count = ttk.Label(row, style="CardText.TLabel", text="No files yet")
        self.file_count.pack(side="right")

    def build_output_card(self, page):
        card = self.make_card(page, "2.  Save location", "Where the PDF files should go.")
        row = ttk.Frame(card, style="Card.TFrame")
        row.pack(fill="x")
        self.output_label = ttk.Label(row, style="CardText.TLabel",
                                      wraplength=int(480 * self.scale), justify="left")
        self.output_label.pack(side="left", fill="x", expand=True)
        ttk.Button(row, text="Choose folder", command=self.choose_output).pack(side="left", padx=(8, 0))
        ttk.Button(row, text="Same as originals", command=self.reset_output).pack(side="left", padx=(8, 0))
        self.update_output_label()

    def build_convert_card(self, page):
        card = self.make_card(page, "3.  Convert")
        self.convert_button = ttk.Button(card, text="Convert to PDF",
                                         style="Accent.TButton", command=self.start_convert)
        self.convert_button.pack(fill="x")

        self.progress = ttk.Progressbar(card, mode="determinate",
                                        style="Accent.Horizontal.TProgressbar")
        self.progress.pack(fill="x", pady=(16, 8))

        self.status_label = ttk.Label(card, text="Add files to begin.", style="Status.TLabel")
        self.status_label.pack(anchor="w")

    def build_log_card(self, page):
        card = self.make_card(page, "Activity", expand=True)
        frame = ttk.Frame(card, style="Card.TFrame")
        frame.pack(fill="both", expand=True)

        scroll = ttk.Scrollbar(frame, orient="vertical")
        self.log = tk.Text(frame, height=7, wrap="word", font=FONT_SMALL,
                           bg=C["card"], fg=C["text"], relief="flat", borderwidth=0,
                           highlightthickness=0, padx=4, pady=4,
                           yscrollcommand=scroll.set, state="disabled")
        scroll.config(command=self.log.yview)
        self.log.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        self.log.tag_configure("ok", foreground=C["ok"])
        self.log.tag_configure("bad", foreground=C["bad"])
        self.log.tag_configure("muted", foreground=C["muted"])
        self.log.tag_configure("head", font=(FONT_FAMILY, 9, "bold"))

    # ----- status and helpers ----------------------------------------------

    def refresh_engine_status(self):
        if word_engine_ready():
            self.word_chip.config(text="●  Microsoft Word: ready", foreground=C["ok"])
        else:
            self.word_chip.config(text="●  Microsoft Word: not set up", foreground=C["warn"])

        if find_libreoffice():
            self.libre_chip.config(text="●  LibreOffice: found", foreground=C["ok"])
        else:
            self.libre_chip.config(text="●  LibreOffice: not installed", foreground=C["muted"])

    def update_output_label(self):
        if self.output_dir:
            self.output_label.config(text=f"Saving to:  {self.output_dir}")
        else:
            self.output_label.config(text="Saving next to each Word file.")

    def update_file_count(self):
        count = len(self.files)
        if count == 0:
            self.file_count.config(text="No files yet")
        elif count == 1:
            self.file_count.config(text="1 file")
        else:
            self.file_count.config(text=f"{count} files")

    def set_status(self, text, color=None):
        self.status_label.config(text=text, foreground=color or C["text"])

    def write_log(self, text, tag=None):
        self.log.config(state="normal")
        if tag:
            self.log.insert("end", text + "\n", tag)
        else:
            self.log.insert("end", text + "\n")
        self.log.see("end")
        self.log.config(state="disabled")

    def set_busy(self, busy):
        self.working = busy
        if busy:
            self.convert_button.state(["disabled"])
        else:
            self.convert_button.state(["!disabled"])

    # ----- step 1: files --------------------------------------------------

    def add_files(self):
        paths = filedialog.askopenfilenames(
            title="Choose Word files",
            filetypes=[("Word documents", "*.docx")],
        )
        for path in paths:
            if path not in self.files:
                self.files.append(path)
                self.tree.insert("", "end", iid=path,
                                 values=(os.path.basename(path), os.path.dirname(path)))
        self.update_file_count()
        if self.files and not self.working:
            self.set_status(f"{len(self.files)} file(s) ready to convert.")

    def remove_selected(self):
        for iid in self.tree.selection():
            self.tree.delete(iid)
            self.files.remove(iid)
        self.update_file_count()
        if not self.files:
            self.set_status("Add files to begin.")

    def clear_list(self):
        self.files.clear()
        self.tree.delete(*self.tree.get_children())
        self.update_file_count()
        self.set_status("Add files to begin.")

    # ----- step 2: output -------------------------------------------------

    def choose_output(self):
        folder = filedialog.askdirectory(title="Choose the folder for the PDFs")
        if folder:
            self.output_dir = folder
            self.update_output_label()

    def reset_output(self):
        self.output_dir = None
        self.update_output_label()

    # ----- step 3: convert ------------------------------------------------

    def start_convert(self):
        if self.working:
            return
        if not self.files:
            messagebox.showwarning("No files", "Please add at least one Word file first.")
            return

        self.set_busy(True)
        self.progress.config(maximum=len(self.files), value=0)
        self.set_status("Converting... please wait.")
        self.write_log(f"Starting: {len(self.files)} file(s)", "head")

        worker = threading.Thread(
            target=self.worker,
            args=(list(self.files), self.output_dir),
            daemon=True,
        )
        worker.start()

    def worker(self, files, output_dir):
        """Runs in a background thread. It never touches the window directly."""
        ok_count = 0
        fail_count = 0
        used_dir = None
        for number, path in enumerate(files, start=1):
            name = os.path.basename(path)
            self.messages.put(("log", f"[{number}/{len(files)}]  {name}", None))
            target_dir = output_dir or os.path.dirname(path)
            try:
                final_path, engine = convert_one(path, target_dir)
                ok_count += 1
                used_dir = target_dir
                self.messages.put(("log", f"      Done: {os.path.basename(final_path)} "
                                          f"(made with {engine})", "ok"))
            except Exception as err:
                fail_count += 1
                self.messages.put(("log", f"      Failed: {err}", "bad"))
            self.messages.put(("progress", number))
        self.messages.put(("done", ok_count, fail_count, used_dir))

    def poll_messages(self):
        """Runs on the window's own thread. Moves messages from the worker into the window."""
        try:
            while True:
                message = self.messages.get_nowait()
                kind = message[0]
                if kind == "log":
                    self.write_log(message[1], message[2])
                elif kind == "progress":
                    self.progress["value"] = message[1]
                elif kind == "done":
                    self.finish(message[1], message[2], message[3])
        except queue.Empty:
            pass
        self.root.after(100, self.poll_messages)

    def finish(self, ok_count, fail_count, used_dir):
        self.set_busy(False)
        if used_dir:
            self.last_output_dir = used_dir
        self.write_log(f"Finished: {ok_count} converted, {fail_count} failed.", "head")
        self.refresh_engine_status()

        if fail_count:
            self.set_status(f"Finished with {fail_count} error(s). See the activity log.", C["bad"])
            messagebox.showwarning("Finished",
                                   f"{ok_count} converted, {fail_count} failed.\n"
                                   "Check the activity log for details.")
        else:
            self.set_status(f"All {ok_count} file(s) converted.", C["ok"])
            messagebox.showinfo("Finished", f"{ok_count} PDF file(s) created.")

    def open_output_folder(self):
        folder = self.output_dir or self.last_output_dir
        if not folder and self.files:
            folder = os.path.dirname(self.files[0])
        if not folder or not os.path.isdir(folder):
            messagebox.showinfo("No folder yet", "Convert a file first, then try again.")
            return
        os.startfile(folder)  # Windows: opens the folder in File Explorer


def main():
    make_display_sharp()          # must come before the window is created
    root = tk.Tk()
    # Make text size match the screen's real scaling (for example 150%)
    root.tk.call("tk", "scaling", root.winfo_fpixels("1i") / 72)
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
