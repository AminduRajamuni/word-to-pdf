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
FONT = ("Times New Roman", 11)
FONT_BOLD = ("Times New Roman", 11, "bold")
FONT_TITLE = ("Times New Roman", 16, "bold")
FG = "black"
BG = "white"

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

        root.title(APP_TITLE)
        root.geometry("660x600")
        root.minsize(620, 560)
        root.configure(bg=BG)

        # --- Title -----------------------------------------------------------
        tk.Label(root, text=APP_TITLE, font=FONT_TITLE, bg=BG, fg=FG).pack(pady=(14, 0))
        tk.Label(root, text="Turns Word (.docx) files into PDF files. Works offline.",
                 font=FONT, bg=BG, fg=FG).pack()

        self.engine_label = tk.Label(root, text=self.engine_status_text(),
                                     font=FONT, bg=BG, fg=FG, justify="center")
        self.engine_label.pack(pady=(6, 4))

        # --- Step 1: files ---------------------------------------------------
        self.section("1. Choose your Word files", pady=(8, 2))

        list_frame = tk.Frame(root, bg=BG)
        list_frame.pack(fill="both", expand=True, padx=20)
        scrollbar = tk.Scrollbar(list_frame)
        scrollbar.pack(side="right", fill="y")
        self.listbox = tk.Listbox(list_frame, font=FONT, height=7, fg=FG, bg=BG,
                                  selectmode="extended",
                                  yscrollcommand=scrollbar.set)
        self.listbox.pack(side="left", fill="both", expand=True)
        scrollbar.config(command=self.listbox.yview)

        row = tk.Frame(root, bg=BG)
        row.pack(pady=6)
        self.button(row, "Add Files", self.add_files, 0)
        self.button(row, "Remove Selected", self.remove_selected, 1)
        self.button(row, "Clear List", self.clear_list, 2)

        # --- Step 2: output folder -------------------------------------------
        self.section("2. Where should the PDFs be saved?", pady=(8, 2))
        self.output_label = tk.Label(root, text=self.output_text(), font=FONT,
                                     bg=BG, fg=FG)
        self.output_label.pack()

        row = tk.Frame(root, bg=BG)
        row.pack(pady=6)
        self.button(row, "Choose Output Folder", self.choose_output, 0)
        self.button(row, "Save Next to Each File", self.reset_output, 1)

        # --- Step 3: convert -------------------------------------------------
        self.section("3. Convert", pady=(8, 2))
        self.convert_button = tk.Button(root, text="Convert to PDF", font=FONT_BOLD,
                                        width=24, fg=FG, bg=BG,
                                        command=self.start_convert)
        self.convert_button.pack(pady=4)

        self.progress = ttk.Progressbar(root, mode="determinate", length=440)
        self.progress.pack(pady=4)

        self.status_label = tk.Label(root, text="Add files to begin.", font=FONT,
                                     bg=BG, fg=FG)
        self.status_label.pack()

        # --- Log -------------------------------------------------------------
        log_frame = tk.Frame(root, bg=BG)
        log_frame.pack(fill="both", expand=True, padx=20, pady=(8, 4))
        log_scroll = tk.Scrollbar(log_frame)
        log_scroll.pack(side="right", fill="y")
        self.log = tk.Text(log_frame, height=7, font=FONT, fg=FG, bg=BG, wrap="word",
                           yscrollcommand=log_scroll.set, state="disabled")
        self.log.pack(side="left", fill="both", expand=True)
        log_scroll.config(command=self.log.yview)

        self.open_button = tk.Button(root, text="Open Output Folder", font=FONT,
                                     fg=FG, bg=BG, command=self.open_output_folder)
        self.open_button.pack(pady=(4, 12))

        self.root.after(100, self.poll_messages)

    # ----- small helpers ----------------------------------------------------

    def section(self, text, pady):
        tk.Label(self.root, text=text, font=FONT_BOLD, bg=BG, fg=FG).pack(
            anchor="center", pady=pady)

    def button(self, parent, text, command, column):
        tk.Button(parent, text=text, font=FONT, width=18, fg=FG, bg=BG,
                  command=command).grid(row=0, column=column, padx=6)

    def engine_status_text(self):
        word = "ready" if word_engine_ready() else "not ready (run setup first)"
        soffice = find_libreoffice()
        libre = "found" if soffice else "not installed"
        return f"Microsoft Word: {word}     LibreOffice: {libre}"

    def output_text(self):
        if self.output_dir:
            return f"Saving to: {self.output_dir}"
        return "Saving next to each Word file."

    def write_log(self, text):
        self.log.config(state="normal")
        self.log.insert("end", text + "\n")
        self.log.see("end")
        self.log.config(state="disabled")

    def set_busy(self, busy):
        self.working = busy
        state = "disabled" if busy else "normal"
        self.convert_button.config(state=state)
        self.open_button.config(state=state)

    # ----- step 1: files ---------------------------------------------------

    def add_files(self):
        paths = filedialog.askopenfilenames(
            title="Choose Word files",
            filetypes=[("Word documents", "*.docx")],
        )
        added = 0
        for path in paths:
            if path not in self.files:
                self.files.append(path)
                self.listbox.insert("end", path)
                added += 1
        if added:
            self.status_label.config(text=f"{len(self.files)} file(s) ready to convert.")

    def remove_selected(self):
        for index in reversed(self.listbox.curselection()):
            self.listbox.delete(index)
            del self.files[index]
        self.status_label.config(text=f"{len(self.files)} file(s) ready to convert.")

    def clear_list(self):
        self.files.clear()
        self.listbox.delete(0, "end")
        self.status_label.config(text="Add files to begin.")

    # ----- step 2: output --------------------------------------------------

    def choose_output(self):
        folder = filedialog.askdirectory(title="Choose the folder for the PDFs")
        if folder:
            self.output_dir = folder
            self.output_label.config(text=self.output_text())

    def reset_output(self):
        self.output_dir = None
        self.output_label.config(text=self.output_text())

    # ----- step 3: convert -------------------------------------------------

    def start_convert(self):
        if self.working:
            return
        if not self.files:
            messagebox.showwarning("No files", "Please add at least one Word file first.")
            return

        self.set_busy(True)
        self.progress.config(maximum=len(self.files), value=0)
        self.status_label.config(text="Converting... please wait.")
        self.write_log("---- Starting conversion ----")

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
            self.messages.put(("log", f"[{number}/{len(files)}] {name}"))
            target_dir = output_dir or os.path.dirname(path)
            try:
                final_path, engine = convert_one(path, target_dir)
                ok_count += 1
                used_dir = target_dir
                self.messages.put(("log", f"    Done: {os.path.basename(final_path)} "
                                          f"(made with {engine})"))
            except Exception as err:
                fail_count += 1
                self.messages.put(("log", f"    FAILED: {err}"))
            self.messages.put(("progress", number))
        self.messages.put(("done", ok_count, fail_count, used_dir))

    def poll_messages(self):
        """Runs on the window's own thread. Moves messages from the worker into the window."""
        try:
            while True:
                message = self.messages.get_nowait()
                kind = message[0]
                if kind == "log":
                    self.write_log(message[1])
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
        self.write_log(f"---- Finished: {ok_count} converted, {fail_count} failed ----")
        if fail_count:
            self.status_label.config(text=f"Finished with {fail_count} error(s). See the log.")
        else:
            self.status_label.config(text=f"All {ok_count} file(s) converted.")
        if ok_count and not fail_count:
            messagebox.showinfo("Finished", f"{ok_count} PDF file(s) created.")
        elif fail_count:
            messagebox.showwarning("Finished",
                                   f"{ok_count} converted, {fail_count} failed.\n"
                                   "Check the log for details.")

    def open_output_folder(self):
        folder = self.output_dir or self.last_output_dir
        if not folder and self.files:
            folder = os.path.dirname(self.files[0])
        if not folder or not os.path.isdir(folder):
            messagebox.showinfo("No folder yet", "Convert a file first, then try again.")
            return
        os.startfile(folder)  # Windows: opens the folder in File Explorer


def main():
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
