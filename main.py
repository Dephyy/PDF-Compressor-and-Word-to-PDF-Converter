"""
PDF Compressor — Tkinter GUI with drag-and-drop, quality presets, and savings estimates.
Requires: pip install -r requirements.txt
"""

from __future__ import annotations

import io
import os
import re
import threading
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Callable, cast

import fitz
from PIL import Image

try:
    import win32com.client  # type: ignore[import-not-found]
except ImportError:  # pragma: no cover (depends on machine)
    win32com = None  # type: ignore[assignment]

try:
    import pythoncom  # type: ignore[import-not-found]
except ImportError:  # pragma: no cover (depends on machine)
    pythoncom = None  # type: ignore[assignment]

# Parallel estimate jobs (each loads one PDF + one quality). Cap to limit RAM on large files.
_ESTIMATE_MAX_WORKERS = 8

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except ImportError:
    TkinterDnD = None  # type: ignore[misc, assignment]
    DND_FILES = None  # type: ignore[misc, assignment]

# Presets: (label shown, JPEG quality 1–100)
QUALITY_PRESETS: list[tuple[str, int]] = [
    ("Maximum (95%) — least compression", 95),
    ("High (85%)", 85),
    ("Balanced (75%) — default", 75),
    ("Smaller (60%)", 60),
    ("Minimum (45%) — smallest files", 45),
]

STRINGS = {
    "title": "PDF Compressor",
    "add_files": "Add PDFs…",
    "add_word_files": "Add Word (.docx)…",
    "clear": "Clear list",
    "output_folder": "Output folder:",
    "browse": "Browse…",
    "prefix": "Output name suffix:",
    "prefix_hint": "_compressed",
    "estimate": "Estimate size (selected quality)",
    "compress": "Compress PDFs now",
    "drop_hint": "Drag and drop PDF files here, or use “Add PDFs”. Then choose quality and click “Compress PDFs now” under Actions.",
    "files_header": "Files",
    "size_header": "Size",
    "estimates_header": "Estimated size for selected quality only",
    "select_quality": "Select quality preset",
    "word_tab": "Word → PDF",
    "pdf_tab": "PDF Compressor",
    "word_drop_hint": "Drag and drop DOCX files here (Word must be installed).",
    "convert_word": "Convert DOCX to PDF",
    "word_est_note": "Only .docx files are accepted in the Word tab.",
    "ready": "Ready.",
    "working": "Working…",
}


def format_bytes(n: int) -> str:
    if n < 0:
        n = 0
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024.0 or unit == "GB":
            return f"{n:.1f} {unit}" if unit != "B" else f"{int(n)} {unit}"
        n /= 1024.0
    return f"{int(n)} B"


def parse_dnd_file_list(data: str) -> list[str]:
    """Parse paths from tkinterdnd2 (Windows often uses {path with spaces} tokens)."""
    data = data.strip()
    if not data:
        return []
    if "{" in data:
        paths = re.findall(r"\{([^}]*)\}", data)
        if paths:
            return [p for p in paths if p]
    return [p for p in data.split() if p]


def _pixmap_to_jpeg_bytes(pix: fitz.Pixmap, jpeg_quality: int) -> bytes | None:
    """
    Encode pixmap as JPEG. JPEG does not support transparency: when the image has an
    alpha channel, flatten onto white (paper) so transparent areas do not become black.
    """
    q = max(1, min(100, int(jpeg_quality)))
    derived: fitz.Pixmap | None = None
    try:
        if pix.alpha:
            # PyMuPDF's RGB conversion without matting often turns transparent pixels black;
            # composite onto white before JPEG.
            png = pix.tobytes("png")
            im = Image.open(io.BytesIO(png)).convert("RGBA")
            bg = Image.new("RGB", im.size, (255, 255, 255))
            bg.paste(im, mask=im.split()[3])
            out = io.BytesIO()
            bg.save(out, format="JPEG", quality=q, optimize=True)
            return out.getvalue()

        work = pix
        if pix.n not in (1, 3):
            # CMYK or other color spaces; convert to RGB for JPEG
            derived = fitz.Pixmap(fitz.csRGB, pix)
            work = derived
        return work.tobytes("jpeg", jpg_quality=q)
    except (RuntimeError, ValueError, OSError):
        return None
    finally:
        derived = None


def _recompress_images(doc: fitz.Document, jpeg_quality: int) -> None:
    """Recompress embedded images as JPEG at the given quality; skips problematic xrefs."""
    processed: set[int] = set()

    for page in doc:
        for info in page.get_images(full=True):
            xref = int(info[0])
            if xref in processed:
                continue
            processed.add(xref)

            try:
                pix = fitz.Pixmap(doc, xref)
            except (RuntimeError, ValueError):
                continue

            if pix.colorspace is None or pix.n == 0:
                pix = None
                continue

            try:
                img_bytes = _pixmap_to_jpeg_bytes(pix, jpeg_quality)
            finally:
                pix = None

            if not img_bytes:
                continue
            try:
                page.replace_image(xref, stream=img_bytes)
            except (RuntimeError, ValueError):
                continue


def _estimate_one_job(path: str, q: int) -> tuple[int, int]:
    """Single (preset quality, compressed size) pair for parallel storage estimates."""
    return q, len(compress_pdf_to_bytes(path, q))


def compute_estimate_totals_for_qualities(
    paths: list[str], qualities: list[int]
) -> dict[int, int]:
    """
    Total compressed size per requested quality only (not all presets).
    Runs (path, quality) jobs in parallel when multiple files or qualities are given.
    """
    if not qualities:
        return {}
    tasks = [(p, q) for p in paths for q in qualities]
    if not tasks:
        return dict.fromkeys(qualities, 0)

    n_tasks = len(tasks)
    cpu = os.cpu_count() or 4
    max_workers = min(n_tasks, max(4, cpu), _ESTIMATE_MAX_WORKERS)

    totals: dict[int, int] = defaultdict(int)
    with ThreadPoolExecutor(max_workers=max_workers) as ex:
        for q, size in ex.map(_estimate_one_job, *zip(*tasks)):
            totals[q] += size
    return dict(totals)


def compress_pdf_to_bytes(path: str, jpeg_quality: int) -> bytes:
    """Return full PDF bytes after image recompression and save optimization."""
    doc = fitz.open(path)
    try:
        _recompress_images(doc, jpeg_quality)
        buf = io.BytesIO()
        doc.save(
            buf,
            garbage=4,
            deflate=True,
            clean=True,
            no_new_id=True,
        )
        return buf.getvalue()
    finally:
        doc.close()


def total_original_size(paths: list[str]) -> int:
    return sum(os.path.getsize(p) for p in paths if os.path.isfile(p))


class PdfCompressorApp:
    def __init__(self) -> None:
        if TkinterDnD is not None:
            self.root = TkinterDnD.Tk()
        else:
            self.root = tk.Tk()
            messagebox.showwarning(
                "Drag and drop unavailable",
                "Install tkinterdnd2 for drag-and-drop:\n  pip install tkinterdnd2\n\n"
                "You can still add files with the button.",
            )

        self.root.title(STRINGS["title"])
        self.root.minsize(680, 560)
        self.root.geometry("980x720")

        self.file_paths: list[str] = []
        self.word_file_paths: list[str] = []
        self._estimate_results: dict[int, int] = {}  # quality -> total compressed bytes
        self._busy = False

        self._apply_dark_theme()
        self._build_ui()
        self._set_status(STRINGS["ready"])

        if TkinterDnD is not None and DND_FILES is not None:
            # Bind drag-and-drop only to the tab drop areas (PDF vs DOCX).
            if hasattr(self, "pdf_drop_frame"):
                self.pdf_drop_frame.drop_target_register(DND_FILES)
                self.pdf_drop_frame.dnd_bind("<<Drop>>", self._on_drop)
            if hasattr(self, "word_drop_frame"):
                self.word_drop_frame.drop_target_register(DND_FILES)
                self.word_drop_frame.dnd_bind("<<Drop>>", self._on_word_drop)

    def _apply_dark_theme(self) -> None:
        """Apply a dark, modern ttk theme to improve readability/contrast."""
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")  # better customizability than 'default' on Windows
        except tk.TclError:
            pass

        bg = "#1e1e1e"
        panel = "#252526"
        panel2 = "#2d2d2d"
        fg = "#f0f0f0"
        muted = "#bdbdbd"
        border = "#3c3c3c"
        accent = "#4f9dff"

        self.root.configure(bg=bg)

        style.configure("TFrame", background=bg)
        style.configure("TLabel", background=bg, foreground=fg, font=("Segoe UI", 10))
        style.configure("TLabelFrame", background=bg, foreground=fg)
        style.configure("TLabelframe", background=panel, foreground=fg)

        style.configure(
            "TNotebook",
            background=bg,
            padding=2,
        )
        style.configure(
            "TNotebook.Tab",
            background=panel2,
            foreground=muted,
            padding=(14, 7),
            borderwidth=0,
        )
        style.map(
            "TNotebook.Tab",
            background=[("selected", panel), ("active", panel)],
            foreground=[("selected", fg), ("active", fg)],
        )

        style.configure(
            "TButton",
            font=("Segoe UI", 10),
            padding=(10, 6),
            relief="flat",
        )
        style.map(
            "TButton",
            background=[("active", panel2), ("pressed", panel)],
            foreground=[("disabled", muted), ("active", fg), ("pressed", fg)],
        )

        style.configure(
            "TEntry",
            fieldbackground=panel2,
            background=panel2,
            foreground=fg,
            bordercolor=border,
            lightcolor=border,
            darkcolor=border,
            padding=6,
        )

        style.configure(
            "Treeview",
            background=panel,
            fieldbackground=panel,
            foreground=fg,
            bordercolor=border,
            rowheight=26,
        )
        style.configure(
            "Treeview.Heading",
            background=panel2,
            foreground=fg,
            bordercolor=border,
            relief="flat",
            font=("Segoe UI", 10, "bold"),
        )
        style.map(
            "Treeview",
            background=[("selected", accent)],
            foreground=[("selected", "#ffffff")],
        )

    def _build_ui(self) -> None:
        container = ttk.Frame(self.root, padding=12)
        container.pack(fill=tk.BOTH, expand=True)

        self.notebook = ttk.Notebook(container)
        self.notebook.pack(fill=tk.BOTH, expand=True)

        pdf_tab = ttk.Frame(self.notebook)
        word_tab = ttk.Frame(self.notebook)
        self.notebook.add(pdf_tab, text=STRINGS["pdf_tab"])
        self.notebook.add(word_tab, text=STRINGS["word_tab"])

        self._build_pdf_tab(pdf_tab)
        self._build_word_tab(word_tab)

        self.status_var = tk.StringVar(value="")
        status = ttk.Label(
            container,
            textvariable=self.status_var,
            relief=tk.SUNKEN,
            anchor=tk.W,
        )
        status.pack(fill=tk.X)

        self.progress = ttk.Progressbar(container, mode="indeterminate")
        self.progress.pack(fill=tk.X, pady=(4, 0))

    def _build_pdf_tab(self, tab: ttk.Frame) -> None:
        main = ttk.Frame(tab, padding=0)
        main.pack(fill=tk.BOTH, expand=True)

        drop_frame = ttk.LabelFrame(main, text="Files", padding=8)
        # Do not expand vertically — keeps action buttons on screen without scrolling.
        drop_frame.pack(fill=tk.X, expand=False, pady=(0, 8))
        self.pdf_drop_frame = drop_frame

        self.drop_label = ttk.Label(
            drop_frame,
            text=STRINGS["drop_hint"],
            wraplength=800,
            justify=tk.CENTER,
        )
        self.drop_label.pack(fill=tk.X, pady=(0, 6))

        tree_frame = ttk.Frame(drop_frame)
        tree_frame.pack(fill=tk.X, expand=False)
        scroll = ttk.Scrollbar(tree_frame)
        scroll.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree = ttk.Treeview(
            tree_frame,
            columns=("name", "size"),
            show="headings",
            height=5,
            yscrollcommand=scroll.set,
            selectmode=tk.BROWSE,
        )
        scroll.config(command=self.tree.yview)
        self.tree.heading("name", text=STRINGS["files_header"])
        self.tree.heading("size", text=STRINGS["size_header"])
        self.tree.column("name", width=520, minwidth=200)
        self.tree.column("size", width=120, anchor=tk.E)
        self.tree.pack(side=tk.LEFT, fill=tk.X, expand=True)

        btn_row = ttk.Frame(drop_frame)
        btn_row.pack(fill=tk.X, pady=(8, 0))
        ttk.Button(btn_row, text=STRINGS["add_files"], command=self._add_files).pack(
            side=tk.LEFT, padx=(0, 8)
        )
        ttk.Button(btn_row, text=STRINGS["clear"], command=self._clear_files).pack(
            side=tk.LEFT
        )

        # Quality + estimates
        quality_frame = ttk.LabelFrame(main, text=STRINGS["select_quality"], padding=8)
        quality_frame.pack(fill=tk.X, pady=(0, 8))

        self.preset_var = tk.StringVar(value=QUALITY_PRESETS[2][0])
        for label, _q in QUALITY_PRESETS:
            ttk.Radiobutton(
                quality_frame,
                text=label,
                variable=self.preset_var,
                value=label,
            ).pack(anchor=tk.W)

        out_row = ttk.Frame(main)
        out_row.pack(fill=tk.X, pady=(0, 6))
        ttk.Label(out_row, text=STRINGS["output_folder"]).pack(side=tk.LEFT)
        self.out_var = tk.StringVar(value=os.path.expanduser("~/Desktop"))
        out_entry = ttk.Entry(out_row, textvariable=self.out_var)
        out_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=8)
        ttk.Button(out_row, text=STRINGS["browse"], command=self._browse_out).pack(
            side=tk.LEFT
        )

        suf_row = ttk.Frame(main)
        suf_row.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(suf_row, text=STRINGS["prefix"]).pack(side=tk.LEFT)
        self.suffix_var = tk.StringVar(value=STRINGS["prefix_hint"])
        ttk.Entry(suf_row, textvariable=self.suffix_var, width=24).pack(
            side=tk.LEFT, padx=8
        )

        actions = ttk.LabelFrame(main, text="Actions", padding=8)
        actions.pack(fill=tk.X, pady=(0, 8))
        action_btns = ttk.Frame(actions)
        action_btns.pack(fill=tk.X)
        ttk.Button(
            action_btns,
            text=STRINGS["compress"],
            command=self._on_compress_clicked,
        ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 6), ipady=4)
        ttk.Button(
            action_btns,
            text=STRINGS["estimate"],
            command=self._on_estimate_clicked,
        ).pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=4)

        est_frame = ttk.LabelFrame(main, text=STRINGS["estimates_header"], padding=8)
        est_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 8))

        self.estimate_text = tk.Text(
            est_frame,
            height=6,
            wrap=tk.WORD,
            state=tk.DISABLED,
            font=("Segoe UI", 10),
        )
        # tk.Text isn't affected by ttk styling, so set colors explicitly.
        self.estimate_text.configure(
            bg="#2d2d2d",
            fg="#f0f0f0",
            insertbackground="#f0f0f0",
            relief="flat",
            borderwidth=0,
        )
        self.estimate_text.pack(fill=tk.BOTH, expand=True)

        self.preset_var.trace_add("write", lambda *_: self._on_preset_changed())

    def _build_word_tab(self, tab: ttk.Frame) -> None:
        main = ttk.Frame(tab, padding=0)
        main.pack(fill=tk.BOTH, expand=True)

        drop_frame = ttk.LabelFrame(main, text="DOCX Files", padding=8)
        drop_frame.pack(fill=tk.X, expand=False, pady=(0, 8))
        self.word_drop_frame = drop_frame

        word_drop_label = ttk.Label(
            drop_frame,
            text=STRINGS["word_drop_hint"],
            wraplength=800,
            justify=tk.CENTER,
        )
        word_drop_label.pack(fill=tk.X, pady=(0, 6))

        tree_frame = ttk.Frame(drop_frame)
        tree_frame.pack(fill=tk.X, expand=False)
        scroll = ttk.Scrollbar(tree_frame)
        scroll.pack(side=tk.RIGHT, fill=tk.Y)

        self.word_tree = ttk.Treeview(
            tree_frame,
            columns=("name", "size"),
            show="headings",
            height=5,
            yscrollcommand=scroll.set,
            selectmode=tk.BROWSE,
        )
        scroll.config(command=self.word_tree.yview)
        self.word_tree.heading("name", text=STRINGS["files_header"])
        self.word_tree.heading("size", text=STRINGS["size_header"])
        self.word_tree.column("name", width=520, minwidth=200)
        self.word_tree.column("size", width=120, anchor=tk.E)
        self.word_tree.pack(side=tk.LEFT, fill=tk.X, expand=True)

        btn_row = ttk.Frame(drop_frame)
        btn_row.pack(fill=tk.X, pady=(8, 0))
        ttk.Button(
            btn_row, text=STRINGS["add_word_files"], command=self._add_word_files
        ).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(btn_row, text=STRINGS["clear"], command=self._clear_word_files).pack(
            side=tk.LEFT
        )

        note = ttk.Label(main, text=STRINGS["word_est_note"])
        note.pack(fill=tk.X, pady=(0, 8))

        out_row = ttk.Frame(main)
        out_row.pack(fill=tk.X, pady=(0, 6))
        ttk.Label(out_row, text=STRINGS["output_folder"]).pack(side=tk.LEFT)
        self.word_out_var = tk.StringVar(value=os.path.expanduser("~/Desktop"))
        out_entry = ttk.Entry(out_row, textvariable=self.word_out_var)
        out_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=8)
        ttk.Button(out_row, text=STRINGS["browse"], command=self._browse_word_out).pack(
            side=tk.LEFT
        )

        suf_row = ttk.Frame(main)
        suf_row.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(suf_row, text=STRINGS["prefix"]).pack(side=tk.LEFT)
        self.word_suffix_var = tk.StringVar(value="_converted")
        ttk.Entry(suf_row, textvariable=self.word_suffix_var, width=24).pack(
            side=tk.LEFT, padx=8
        )

        actions = ttk.LabelFrame(main, text="Actions", padding=8)
        actions.pack(fill=tk.X, pady=(0, 8))
        ttk.Button(
            actions,
            text=STRINGS["convert_word"],
            command=self._on_convert_word_clicked,
        ).pack(fill=tk.X, ipady=6)

    def _word_refresh_tree(self) -> None:
        for i in self.word_tree.get_children():
            self.word_tree.delete(i)
        for p in self.word_file_paths:
            name = os.path.basename(p)
            sz = os.path.getsize(p) if os.path.isfile(p) else 0
            self.word_tree.insert("", tk.END, values=(name, format_bytes(sz)))

    def _word_add_docx_paths(self, paths: list[str]) -> None:
        added = 0
        for raw in paths:
            path = os.path.normpath(raw.strip())
            if not path.lower().endswith(".docx"):
                continue
            if not os.path.isfile(path):
                continue
            if path not in self.word_file_paths:
                self.word_file_paths.append(path)
                added += 1
        if added:
            self._word_refresh_tree()
        else:
            self._word_refresh_tree()

    def _add_word_files(self) -> None:
        files = filedialog.askopenfilenames(
            title="Select Word documents",
            filetypes=[("Word files", "*.docx"), ("All files", "*.*")],
        )
        if files:
            self._word_add_docx_paths(list(files))

    def _clear_word_files(self) -> None:
        self.word_file_paths.clear()
        self._word_refresh_tree()

    def _browse_word_out(self) -> None:
        d = filedialog.askdirectory(title="Output folder")
        if d:
            self.word_out_var.set(d)

    def _on_word_drop(self, event) -> None:
        paths = parse_dnd_file_list(event.data)
        self._word_add_docx_paths(paths)

    def _on_convert_word_clicked(self) -> None:
        if not self.word_file_paths:
            messagebox.showinfo(STRINGS["title"], "Add at least one .docx file first.")
            return

        if win32com is None:
            messagebox.showerror(
                STRINGS["title"],
                "Microsoft Word COM support is missing.\n\n"
                "Install pywin32:\n"
                "  pip install pywin32\n\n"
                "And make sure Microsoft Word is installed.",
            )
            return

        out_dir = self.word_out_var.get().strip()
        if not out_dir or not os.path.isdir(out_dir):
            messagebox.showerror(STRINGS["title"], "Choose a valid output folder.")
            return

        suffix = self.word_suffix_var.get().strip() or "_converted"
        paths = list(self.word_file_paths)
        errors: list[str] = []

        def task() -> None:
            nonlocal errors
            local_errors: list[str] = []
            word_app = None

            if pythoncom is not None:
                pythoncom.CoInitialize()
            try:
                word_app = win32com.client.DispatchEx("Word.Application")
                word_app.Visible = False
                try:
                    word_app.DisplayAlerts = 0
                except Exception:
                    pass

                for p in paths:
                    try:
                        base = os.path.splitext(os.path.basename(p))[0]
                        out_name = f"{base}{suffix}.pdf"
                        out_path = os.path.join(out_dir, out_name)

                        doc = word_app.Documents.Open(p, ReadOnly=True)
                        try:
                            # ExportFormat 17 == wdExportFormatPDF
                            doc.ExportAsFixedFormat(out_path, 17, False)
                        finally:
                            doc.Close(False)
                    except Exception as ex:
                        local_errors.append(f"{p}\n  {ex}")
            finally:
                if word_app is not None:
                    try:
                        word_app.Quit()
                    except Exception:
                        pass
                if pythoncom is not None:
                    pythoncom.CoUninitialize()

            errors = local_errors

        def done_msg() -> None:
            if errors:
                messagebox.showerror(
                    STRINGS["title"],
                    "Some files failed:\n\n" + "\n\n".join(errors[:5])
                    + ("\n…" if len(errors) > 5 else ""),
                )
            else:
                messagebox.showinfo(
                    STRINGS["title"],
                    f"Saved {len(paths)} PDF file(s) to:\n{out_dir}",
                )

        self._run_worker(task, done_msg)

    def _set_status(self, msg: str) -> None:
        self.status_var.set(msg)

    def _selected_quality(self) -> int:
        label = self.preset_var.get()
        for lbl, q in QUALITY_PRESETS:
            if lbl == label:
                return q
        return QUALITY_PRESETS[2][1]

    def _refresh_tree(self) -> None:
        for i in self.tree.get_children():
            self.tree.delete(i)
        for p in self.file_paths:
            name = os.path.basename(p)
            sz = os.path.getsize(p) if os.path.isfile(p) else 0
            self.tree.insert("", tk.END, values=(name, format_bytes(sz)))

    def _add_pdf_paths(self, paths: list[str]) -> None:
        added = 0
        for raw in paths:
            path = os.path.normpath(raw.strip())
            if not path.lower().endswith(".pdf"):
                continue
            if not os.path.isfile(path):
                continue
            if path not in self.file_paths:
                self.file_paths.append(path)
                added += 1
        if added:
            self._estimate_results.clear()
            self._update_estimate_display()
        self._refresh_tree()

    def _on_drop(self, event) -> None:
        paths = parse_dnd_file_list(event.data)
        self._add_pdf_paths(paths)

    def _add_files(self) -> None:
        files = filedialog.askopenfilenames(
            title="Select PDF files",
            filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")],
        )
        if files:
            self._add_pdf_paths(list(files))

    def _clear_files(self) -> None:
        self.file_paths.clear()
        self._estimate_results.clear()
        self._refresh_tree()
        self._update_estimate_display()

    def _browse_out(self) -> None:
        d = filedialog.askdirectory(title="Output folder")
        if d:
            self.out_var.set(d)

    def _on_preset_changed(self) -> None:
        """Stale numbers would mislead if quality changes; require a new estimate."""
        self._estimate_results.clear()
        self._update_estimate_display()

    def _update_estimate_display(self) -> None:
        self.estimate_text.config(state=tk.NORMAL)
        self.estimate_text.delete("1.0", tk.END)
        if not self.file_paths:
            self.estimate_text.insert(
                tk.END,
                "Add PDF files, choose a quality preset above, then click “Estimate size”.",
            )
        elif not self._estimate_results:
            self.estimate_text.insert(
                tk.END,
                "Select the quality you plan to use, then click “Estimate size (selected quality)”.\n"
                "Only that preset is analyzed so it stays quick. "
                "Estimates use in-memory compression (final files may differ slightly).",
            )
        else:
            orig = total_original_size(self.file_paths)
            lines = [
                f"Original total size: {format_bytes(orig)} ({len(self.file_paths)} file(s))\n\n",
            ]
            for label, q in QUALITY_PRESETS:
                if q not in self._estimate_results:
                    continue
                new_b = self._estimate_results[q]
                saved = orig - new_b
                pct = (100.0 * saved / orig) if orig else 0.0
                if saved > 0:
                    detail = (
                        f"{format_bytes(saved)} smaller than original "
                        f"({pct:.1f}% reduction)"
                    )
                elif saved < 0:
                    detail = (
                        f"{format_bytes(-saved)} larger than original "
                        f"({-pct:.1f}% increase — try a higher quality preset)"
                    )
                else:
                    detail = "same size as original (within rounding)"
                lines.append(f"Selected: {label}\n")
                lines.append(f"Estimated total after compression: {format_bytes(new_b)}\n")
                lines.append(f"{detail}\n")
            self.estimate_text.insert(tk.END, "".join(lines))
        self.estimate_text.config(state=tk.DISABLED)

    def _run_worker(self, fn: Callable[[], None], done: Callable[[], None]) -> None:
        if self._busy:
            return
        self._busy = True
        self.progress.start(10)
        self._set_status(STRINGS["working"])

        def work() -> None:
            try:
                fn()
            finally:
                self.root.after(0, lambda: self._finish_worker(done))

        threading.Thread(target=work, daemon=True).start()

    def _finish_worker(self, done: Callable[[], None]) -> None:
        self.progress.stop()
        self._busy = False
        self._set_status(STRINGS["ready"])
        done()

    def _on_estimate_clicked(self) -> None:
        if not self.file_paths:
            messagebox.showinfo(STRINGS["title"], "Add at least one PDF file first.")
            return

        paths = list(self.file_paths)
        q = self._selected_quality()
        outcome: list[object] = []

        def task() -> None:
            try:
                outcome.append(compute_estimate_totals_for_qualities(paths, [q]))
            except Exception as ex:  # noqa: BLE001 — show any PDF/IO error in UI
                outcome.append(ex)

        def finish() -> None:
            self.progress.stop()
            self._busy = False
            self._set_status(STRINGS["ready"])
            if not outcome:
                return
            r = outcome[0]
            if isinstance(r, Exception):
                messagebox.showerror(
                    STRINGS["title"],
                    f"Could not complete estimates:\n{r}",
                )
            else:
                self._estimate_results = cast(dict[int, int], r)
                self._update_estimate_display()

        if self._busy:
            return
        self._busy = True
        self.progress.start(10)
        self._set_status(STRINGS["working"])

        def work() -> None:
            task()
            self.root.after(0, finish)

        threading.Thread(target=work, daemon=True).start()

    def _on_compress_clicked(self) -> None:
        if not self.file_paths:
            messagebox.showinfo(STRINGS["title"], "Add at least one PDF file first.")
            return
        out_dir = self.out_var.get().strip()
        if not out_dir or not os.path.isdir(out_dir):
            messagebox.showerror(STRINGS["title"], "Choose a valid output folder.")
            return

        q = self._selected_quality()
        suffix = self.suffix_var.get().strip() or "_compressed"
        paths = list(self.file_paths)
        errors: list[str] = []

        def task() -> None:
            nonlocal errors
            err_local: list[str] = []
            for p in paths:
                base = os.path.splitext(os.path.basename(p))[0]
                out_name = f"{base}{suffix}.pdf"
                out_path = os.path.join(out_dir, out_name)
                try:
                    data = compress_pdf_to_bytes(p, q)
                    with open(out_path, "wb") as f:
                        f.write(data)
                except Exception as ex:
                    err_local.append(f"{p}\n  {ex}")
            errors = err_local

        def done_msg() -> None:
            if errors:
                messagebox.showerror(
                    STRINGS["title"],
                    "Some files failed:\n\n" + "\n\n".join(errors[:5])
                    + ("\n…" if len(errors) > 5 else ""),
                )
            else:
                messagebox.showinfo(
                    STRINGS["title"],
                    f"Saved {len(paths)} file(s) to:\n{out_dir}",
                )

        self._run_worker(task, done_msg)

    def run(self) -> None:
        self.root.mainloop()


def main() -> None:
    app = PdfCompressorApp()
    app.run()


if __name__ == "__main__":
    main()
