"""
desktop_app.py

Windows desktop UI (PySide6) for the existing PDF/Word backend logic in main.py.

IMPORTANT:
- PDF compression + size estimation reuse functions from `main.py`.
- Word -> PDF conversion uses Microsoft Word COM (pywin32).
"""

from __future__ import annotations

import os
import sys
import traceback
from dataclasses import dataclass
from typing import Any

import fitz  # imported indirectly by main.py; keeping import explicit is harmless

from PySide6.QtCore import QObject, Qt, QThread, Signal
from PySide6.QtGui import QDropEvent, QFont, QPalette
from PySide6.QtWidgets import (
    QApplication,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QTabWidget,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from main import (
    QUALITY_PRESETS,
    compress_pdf_to_bytes,
    compute_estimate_totals_for_qualities,
)

try:
    import pythoncom  # type: ignore
    import win32com.client  # type: ignore
except ImportError:
    pythoncom = None  # type: ignore
    win32com = None  # type: ignore


def fmt_bytes(n: int) -> str:
    if n < 0:
        n = 0
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024.0 or unit == "GB":
            return f"{n:.1f} {unit}" if unit != "B" else f"{int(n)} {unit}"
        n /= 1024.0
    return f"{int(n)} B"


def normalize_paths(paths: list[str]) -> list[str]:
    out: list[str] = []
    for p in paths:
        p2 = os.path.normpath(str(p).strip())
        if os.path.isfile(p2):
            out.append(p2)
    # de-dupe while keeping order
    seen: set[str] = set()
    deduped: list[str] = []
    for p in out:
        pl = p.lower()
        if pl in seen:
            continue
        seen.add(pl)
        deduped.append(p)
    return deduped


def parse_drop_paths(raw: str) -> list[str]:
    """
    Parse tkinter-style DND payloads is not relevant in Qt.
    Qt already provides URLs. This exists only as a fallback.
    """
    raw = raw.strip()
    if not raw:
        return []
    # Best-effort: split by whitespace
    return [s for s in raw.split() if s]


class DropListWidget(QWidget):
    """
    A simple modern drag-and-drop list:
    - Accepts drops of file URLs
    - Filters by allowed extensions
    - Displays file paths + sizes
    """

    files_changed = Signal()

    def __init__(self, parent: QWidget | None = None, *, title: str = "", allowed_ext: list[str] | None = None):
        super().__init__(parent)
        self.allowed_ext = [e.lower() for e in (allowed_ext or [])]
        self._paths: list[str] = []

        v = QVBoxLayout(self)
        v.setContentsMargins(0, 0, 0, 0)

        self.title_label = QLabel(title)
        self.title_label.setWordWrap(True)
        v.addWidget(self.title_label)

        self.list = QListWidget()
        self.list.setSelectionMode(QListWidget.SelectionMode.ExtendedSelection)
        v.addWidget(self.list)

    @property
    def paths(self) -> list[str]:
        return list(self._paths)

    def clear(self) -> None:
        self._paths.clear()
        self.list.clear()
        self.files_changed.emit()

    def add_paths(self, paths: list[str]) -> None:
        paths_norm = normalize_paths(paths)
        added_any = False
        existing_lower = {p.lower() for p in self._paths}
        for p in paths_norm:
            ext = os.path.splitext(p)[1].lower()
            if self.allowed_ext and ext not in self.allowed_ext:
                continue
            if p.lower() in existing_lower:
                continue
            self._paths.append(p)
            existing_lower.add(p.lower())
            item = QListWidgetItem(f"{os.path.basename(p)}  ({fmt_bytes(os.path.getsize(p))})")
            item.setData(Qt.ItemDataRole.UserRole, p)
            self.list.addItem(item)
            added_any = True
        if added_any:
            self.files_changed.emit()

    def dragEnterEvent(self, event: QDropEvent) -> None:  # noqa: N802
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event: QDropEvent) -> None:  # noqa: N802
        urls = event.mimeData().urls()
        paths: list[str] = []
        for u in urls:
            # localFile avoids odd schemes
            p = u.toLocalFile()
            if p:
                paths.append(p)
        self.add_paths(paths)
        event.acceptProposedAction()


class Worker(QObject):
    progress = Signal(int, int)  # current, total
    error = Signal(str)
    finished = Signal()
    result = Signal(object)

    def __init__(self, fn, args: tuple[Any, ...]):
        super().__init__()
        self._fn = fn
        self._args = args

    def run(self) -> None:
        try:
            res = self._fn(*self._args, self.progress)
            self.result.emit(res)
        except Exception:
            tb = traceback.format_exc()
            self.error.emit(tb)
        finally:
            self.finished.emit()


class PdfTab(QWidget):
    def __init__(self, parent: QWidget | None = None):
        super().__init__(parent)

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)

        self.drop = DropListWidget(
            title="Drag & drop PDF files here (or add with the button below).",
            allowed_ext=[".pdf"],
        )
        root.addWidget(self.drop)

        controls = QHBoxLayout()
        self.btn_add = QPushButton("Add PDFs…")
        self.btn_clear = QPushButton("Clear list")
        controls.addWidget(self.btn_add)
        controls.addWidget(self.btn_clear)
        controls.addStretch(1)
        root.addLayout(controls)

        # Quality selection
        q_row = QHBoxLayout()
        q_row.addWidget(QLabel("Quality preset:"))
        self.quality_combo = QLineEdit()
        self.quality_combo.setReadOnly(True)
        q_row.addWidget(self.quality_combo, 1)
        self.quality_combo.setPlaceholderText("Select preset below")

        # Use a simple dropdown via buttons to keep code short and reliable
        q_btn_row = QHBoxLayout()
        self.quality_buttons: list[QPushButton] = []
        for label, _q in QUALITY_PRESETS:
            b = QPushButton(label.split("—")[0].strip())
            b.setCheckable(True)
            q_btn_row.addWidget(b)
            self.quality_buttons.append(b)
        self.quality_buttons[2].setChecked(True)  # default Balanced (75%)

        root.addLayout(q_row)
        root.addLayout(q_btn_row)
        self._quality_value = QUALITY_PRESETS[2][1]

        for (label, q), btn in zip(QUALITY_PRESETS, self.quality_buttons, strict=False):
            def _handler(_checked: bool = False, qv: int = q, lbl: str = label, btnref: QPushButton = btn):
                self._quality_value = qv
                self.quality_combo.setText(lbl)
                for bb in self.quality_buttons:
                    bb.setChecked(bb is btnref)

            btn.clicked.connect(_handler)

        # Output folder + suffix
        out_row = QHBoxLayout()
        out_row.addWidget(QLabel("Output folder:"))
        self.out_dir = QLineEdit(os.path.join(os.path.expanduser("~"), "Desktop"))
        out_row.addWidget(self.out_dir, 1)
        self.btn_browse_out = QPushButton("Browse…")
        out_row.addWidget(self.btn_browse_out)
        root.addLayout(out_row)

        suf_row = QHBoxLayout()
        suf_row.addWidget(QLabel("Output suffix:"))
        self.suffix = QLineEdit("_compressed")
        suf_row.addWidget(self.suffix, 1)
        root.addLayout(suf_row)

        # Buttons
        actions = QHBoxLayout()
        self.btn_estimate = QPushButton("Estimate size (selected quality)")
        self.btn_compress = QPushButton("Compress PDFs now")
        actions.addWidget(self.btn_estimate, 1)
        actions.addWidget(self.btn_compress, 1)
        root.addLayout(actions)

        self.progress = QProgressBar()
        self.progress.setRange(0, 100)
        root.addWidget(self.progress)

        self.log = QTextEdit()
        self.log.setReadOnly(True)
        root.addWidget(self.log, 1)

        # Wire signals
        self.btn_add.clicked.connect(self._add_pdfs)
        self.btn_clear.clicked.connect(self.drop.clear)
        self.btn_browse_out.clicked.connect(self._browse_out)
        self.btn_estimate.clicked.connect(self._estimate)
        self.btn_compress.clicked.connect(self._compress)

        # initial quality label
        self.quality_combo.setText(QUALITY_PRESETS[2][0])

    def _add_pdfs(self) -> None:
        files, _ = QFileDialog.getOpenFileNames(self, "Select PDF files", "", "PDF files (*.pdf)")
        if files:
            self.drop.add_paths(list(files))

    def _browse_out(self) -> None:
        d = QFileDialog.getExistingDirectory(self, "Output folder", self.out_dir.text().strip() or os.path.expanduser("~"))
        if d:
            self.out_dir.setText(d)

    def _set_log(self, s: str) -> None:
        self.log.setPlainText(s)

    def _ensure_ready(self) -> list[str] | None:
        paths = self.drop.paths
        if not paths:
            QMessageBox.information(self, "PDF Compressor", "Add at least one PDF first.")
            return None
        out_dir = self.out_dir.text().strip()
        if not out_dir or not os.path.isdir(out_dir):
            QMessageBox.critical(self, "PDF Compressor", "Choose a valid output folder.")
            return None
        return paths

    def _estimate(self) -> None:
        paths = self._ensure_ready()
        if not paths:
            return

        out_dir = self.out_dir.text().strip()
        suffix = self.suffix.text().strip()
        self._set_log(f"Estimating for quality={self._quality_value}...\n")

        def job(paths_: list[str], q_: int, _out_dir: str, _suffix: str, progress) -> dict[str, str]:
            orig_total = sum(os.path.getsize(p) for p in paths_ if os.path.isfile(p))
            est = compute_estimate_totals_for_qualities(paths_, [q_]).get(q_, 0)
            # no need to update progress; estimate function is already parallel internally
            progress.emit(1, 1)
            return {
                "orig_total": str(orig_total),
                "est_total": str(est),
            }

        self._run_worker(job, (paths, self._quality_value, out_dir, suffix), self._on_estimate_done)

    def _compress(self) -> None:
        paths = self._ensure_ready()
        if not paths:
            return

        out_dir = self.out_dir.text().strip()
        suffix = self.suffix.text().strip() or "_compressed"

        self._set_log(f"Compressing {len(paths)} file(s)...\n")

        def job(paths_: list[str], q_: int, _out_dir: str, _suffix: str, progress) -> list[str]:
            errors: list[str] = []
            total = len(paths_)
            for i, p in enumerate(paths_, start=1):
                try:
                    data = compress_pdf_to_bytes(p, q_)
                    base = os.path.splitext(os.path.basename(p))[0]
                    out_name = f"{base}{_suffix}.pdf"
                    out_path = os.path.join(_out_dir, out_name)
                    with open(out_path, "wb") as f:
                        f.write(data)
                except Exception as ex:
                    errors.append(f"{p}\n  {ex}")
                progress.emit(i, total)
            return errors

        self._run_worker(job, (paths, self._quality_value, out_dir, suffix), self._on_compress_done)

    def _run_worker(self, fn, args: tuple[Any, ...], on_done) -> None:
        self.progress.setValue(0)
        self.progress.setRange(0, 100)
        self.btn_estimate.setEnabled(False)
        self.btn_compress.setEnabled(False)

        thread = QThread(self)
        worker = Worker(fn, args)
        worker.moveToThread(thread)

        def _update_progress(cur: int, total: int) -> None:
            if total <= 0:
                return
            pct = int((cur * 100) / total)
            self.progress.setValue(pct)

        worker.progress.connect(_update_progress)

        def _on_error(tb: str) -> None:
            self.btn_estimate.setEnabled(True)
            self.btn_compress.setEnabled(True)
            QMessageBox.critical(self, "Error", tb.splitlines()[-1] if tb else "Unknown error")

        worker.error.connect(_on_error)

        def _on_finished() -> None:
            thread.quit()
            worker.deleteLater()
            thread.deleteLater()

        worker.finished.connect(_on_finished)
        worker.result.connect(on_done)

        thread.started.connect(worker.run)
        thread.start()

    def _on_estimate_done(self, res: object) -> None:
        try:
            d = res  # type: ignore[assignment]
            orig_total = int(d.get("orig_total", "0"))
            est_total = int(d.get("est_total", "0"))
            saved = orig_total - est_total
            pct = (100.0 * saved / orig_total) if orig_total else 0.0

            if saved >= 0:
                s = f"Estimated total after compression: {fmt_bytes(est_total)}\n"
                s += f"You would save: {fmt_bytes(saved)} ({pct:+.1f}%)\n"
            else:
                s = f"Estimated total after compression: {fmt_bytes(est_total)}\n"
                s += f"It would be larger by: {fmt_bytes(-saved)} ({pct:+.1f}%)\n"
            self._set_log(s)
        finally:
            self.btn_estimate.setEnabled(True)
            self.btn_compress.setEnabled(True)

    def _on_compress_done(self, errors: object) -> None:
        try:
            errs = errors  # type: ignore[assignment]
            if errs:
                self._set_log("Some files failed:\n\n" + "\n\n".join(errs[:5]))
                QMessageBox.critical(self, "PDF Compressor", f"Some files failed ({len(errs)}). See log.")
            else:
                self._set_log("Done. Output saved.\n")
                QMessageBox.information(self, "PDF Compressor", "Compression finished successfully.")
        finally:
            self.btn_estimate.setEnabled(True)
            self.btn_compress.setEnabled(True)


class WordTab(QWidget):
    def __init__(self, parent: QWidget | None = None):
        super().__init__(parent)
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)

        self.drop = DropListWidget(
            title="Drag & drop Word documents here (.doc or .docx).",
            allowed_ext=[".doc", ".docx"],
        )
        root.addWidget(self.drop)

        controls = QHBoxLayout()
        self.btn_add = QPushButton("Add Word files…")
        self.btn_clear = QPushButton("Clear list")
        controls.addWidget(self.btn_add)
        controls.addWidget(self.btn_clear)
        controls.addStretch(1)
        root.addLayout(controls)

        out_row = QHBoxLayout()
        out_row.addWidget(QLabel("Output folder:"))
        self.out_dir = QLineEdit(os.path.join(os.path.expanduser("~"), "Desktop"))
        out_row.addWidget(self.out_dir, 1)
        self.btn_browse_out = QPushButton("Browse…")
        out_row.addWidget(self.btn_browse_out)
        root.addLayout(out_row)

        suf_row = QHBoxLayout()
        suf_row.addWidget(QLabel("Output suffix:"))
        self.suffix = QLineEdit("_converted")
        suf_row.addWidget(self.suffix, 1)
        root.addLayout(suf_row)

        self.btn_convert = QPushButton("Convert DOC/DOCX to PDF (Microsoft Word COM)")
        root.addWidget(self.btn_convert)

        self.progress = QProgressBar()
        self.progress.setRange(0, 100)
        root.addWidget(self.progress)

        self.log = QTextEdit()
        self.log.setReadOnly(True)
        root.addWidget(self.log, 1)

        self.btn_add.clicked.connect(self._add_word_files)
        self.btn_clear.clicked.connect(self.drop.clear)
        self.btn_browse_out.clicked.connect(self._browse_out)
        self.btn_convert.clicked.connect(self._convert)

    def _add_word_files(self) -> None:
        files, _ = QFileDialog.getOpenFileNames(
            self,
            "Select Word files",
            "",
            "Word files (*.doc *.docx)",
        )
        if files:
            self.drop.add_paths(list(files))

    def _browse_out(self) -> None:
        d = QFileDialog.getExistingDirectory(self, "Output folder", self.out_dir.text().strip() or os.path.expanduser("~"))
        if d:
            self.out_dir.setText(d)

    def _set_log(self, s: str) -> None:
        self.log.setPlainText(s)

    def _ensure_ready(self) -> list[str] | None:
        paths = self.drop.paths
        if not paths:
            QMessageBox.information(self, "Word → PDF", "Add at least one .doc/.docx file first.")
            return None
        out_dir = self.out_dir.text().strip()
        if not out_dir or not os.path.isdir(out_dir):
            QMessageBox.critical(self, "Word → PDF", "Choose a valid output folder.")
            return None
        return paths

    def _convert(self) -> None:
        paths = self._ensure_ready()
        if not paths:
            return

        if win32com is None:
            QMessageBox.critical(
                self,
                "Word COM missing",
                "Microsoft Word COM support is missing.\n\nInstall:\n  pip install pywin32\n\n"
                "Also make sure Microsoft Word is installed.",
            )
            return

        out_dir = self.out_dir.text().strip()
        suffix = self.suffix.text().strip() or "_converted"

        self._set_log(f"Converting {len(paths)} file(s)...\n")
        self.progress.setValue(0)

        def job(paths_: list[str], _out_dir: str, _suffix: str, progress) -> list[str]:
            errors: list[str] = []
            total = len(paths_)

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

                for i, p in enumerate(paths_, start=1):
                    try:
                        base = os.path.splitext(os.path.basename(p))[0]
                        out_name = f"{base}{_suffix}.pdf"
                        out_path = os.path.join(_out_dir, out_name)
                        doc = word_app.Documents.Open(p, ReadOnly=True)
                        try:
                            doc.ExportAsFixedFormat(out_path, 17, False)
                        finally:
                            doc.Close(False)
                    except Exception as ex:
                        errors.append(f"{p}\n  {ex}")
                    progress.emit(i, total)
            finally:
                if word_app is not None:
                    try:
                        word_app.Quit()
                    except Exception:
                        pass
                if pythoncom is not None:
                    pythoncom.CoUninitialize()

            return errors

        self.btn_convert.setEnabled(False)

        thread = QThread(self)
        worker = Worker(job, (paths, out_dir, suffix))
        worker.moveToThread(thread)

        def _update_progress(cur: int, total: int) -> None:
            if total <= 0:
                return
            pct = int((cur * 100) / total)
            self.progress.setValue(pct)

        worker.progress.connect(_update_progress)

        def _on_error(tb: str) -> None:
            self.btn_convert.setEnabled(True)
            QMessageBox.critical(self, "Error", tb.splitlines()[-1] if tb else "Unknown error")

        worker.error.connect(_on_error)

        def _on_finished() -> None:
            thread.quit()
            worker.deleteLater()
            thread.deleteLater()

        worker.finished.connect(_on_finished)

        def _on_done(errors: object) -> None:
            try:
                errs = errors  # type: ignore[assignment]
                if errs:
                    self._set_log("Some files failed:\n\n" + "\n\n".join(errs[:5]))
                    QMessageBox.critical(self, "Word → PDF", f"Some files failed ({len(errs)}). See log.")
                else:
                    self._set_log("Done. Output saved.\n")
                    QMessageBox.information(self, "Word → PDF", "Conversion finished successfully.")
            finally:
                self.btn_convert.setEnabled(True)

        worker.result.connect(_on_done)
        thread.started.connect(worker.run)
        thread.start()


class MainWindow(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("PDF Compressor + Word → PDF")
        self.resize(1100, 720)

        self._apply_dark_palette()

        tabs = QTabWidget()
        tabs.setMovable(False)
        tabs.setDocumentMode(True)
        tabs.setUsesScrollButtons(False)

        self.pdf_tab = PdfTab()
        self.word_tab = WordTab()

        tabs.addTab(self.pdf_tab, "PDF Compressor")
        tabs.addTab(self.word_tab, "Word → PDF")

        self.setCentralWidget(tabs)

    def _apply_dark_palette(self) -> None:
        # Use a simple dark palette + stylesheet tweaks for a modern look.
        app_pal = QPalette()
        app_pal.setColor(QPalette.ColorRole.Window, Qt.GlobalColor.black)
        app_pal.setColor(QPalette.ColorRole.WindowText, Qt.GlobalColor.white)
        app_pal.setColor(QPalette.ColorRole.Base, Qt.GlobalColor.black)
        app_pal.setColor(QPalette.ColorRole.AlternateBase, Qt.GlobalColor.darkGray)
        app_pal.setColor(QPalette.ColorRole.ToolTipBase, Qt.GlobalColor.white)
        app_pal.setColor(QPalette.ColorRole.ToolTipText, Qt.GlobalColor.white)
        app_pal.setColor(QPalette.ColorRole.Text, Qt.GlobalColor.white)
        app_pal.setColor(QPalette.ColorRole.Button, Qt.GlobalColor.darkGray)
        app_pal.setColor(QPalette.ColorRole.ButtonText, Qt.GlobalColor.white)
        app_pal.setColor(QPalette.ColorRole.BrightText, Qt.GlobalColor.red)
        app_pal.setColor(QPalette.ColorRole.Highlight, Qt.GlobalColor.blue)
        app_pal.setColor(QPalette.ColorRole.HighlightedText, Qt.GlobalColor.black)
        QApplication.instance().setPalette(app_pal)  # type: ignore[union-attr]

        # Minimal stylesheet for widgets.
        self.setStyleSheet(
            """
            QMainWindow { background: #0f1115; }
            QTabWidget::pane { border: 1px solid #2a2d36; top: -1px; background: #0f1115; }
            QTabBar::tab { background: #151821; color: #d7dbe3; padding: 10px; border: 1px solid #2a2d36; border-bottom: none; }
            QTabBar::tab:selected { background: #1b2030; color: #ffffff; }
            QPushButton { background: #1b2030; color: #ffffff; border: 1px solid #2a2d36; border-radius: 6px; padding: 8px 12px; }
            QPushButton:hover { background: #232a3e; }
            QPushButton:pressed { background: #151821; }
            QListWidget { background: #151821; color: #ffffff; border: 1px solid #2a2d36; border-radius: 6px; }
            QLineEdit, QTextEdit { background: #151821; color: #ffffff; border: 1px solid #2a2d36; border-radius: 6px; }
            QLabel { color: #d7dbe3; }
            QProgressBar { background: #151821; border: 1px solid #2a2d36; border-radius: 6px; color: #ffffff; }
            QProgressBar::chunk { background: #4f9dff; }
            """
        )


def main() -> None:
    app = QApplication(sys.argv)
    w = MainWindow()
    w.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()

