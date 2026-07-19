"""
Conversion engine — runs Word↔PDF conversions in a background thread.
Supports Microsoft Word, WPS Office, and LibreOffice as backends.
"""

import os
import subprocess
from pathlib import Path
from dataclasses import dataclass
from typing import Optional

from PyQt6.QtCore import QObject, QThread, pyqtSignal


@dataclass
class ConversionTask:
    source_path: str
    mode: str  # "word2pdf" | "pdf2word"
    output_dir: Optional[str] = None
    overwrite: bool = True

    def get_output_path(self) -> str:
        src = Path(self.source_path)
        out_dir = Path(self.output_dir) if self.output_dir else src.parent
        out_dir.mkdir(parents=True, exist_ok=True)

        if self.mode == "word2pdf":
            return str(out_dir / src.stem) + ".pdf"
        else:
            return str(out_dir / src.stem) + ".docx"


def detect_word_engine() -> str:
    """Auto-detect available engine for Word→PDF conversion."""
    # 1) Try Microsoft Word
    try:
        from win32com.client import Dispatch
        word = Dispatch("Word.Application")
        word.Quit()
        return "word"
    except Exception:
        pass

    # 2) Try WPS Office Writer
    try:
        from win32com.client import Dispatch
        wps = Dispatch("Kwps.Application")
        wps.Quit()
        return "wps"
    except Exception:
        pass

    # 3) Try LibreOffice
    for candidate in ["soffice", "soffice.exe"]:
        if _find_exe(candidate):
            return "libreoffice"

    return "none"


def _find_exe(name: str) -> Optional[str]:
    """Find an executable in PATH or common install locations."""
    # Check PATH
    import shutil
    exe = shutil.which(name)
    if exe:
        return exe
    # Common LibreOffice paths
    common = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for p in common:
        if os.path.exists(p):
            return p
    return None


def detect_pdf_engine() -> str:
    """PDF→Word is always available (pure Python)."""
    return "pdf2docx"


class ConversionWorker(QThread):
    """Does the actual conversion work off the UI thread."""

    progressUpdated = pyqtSignal(int)
    statusMessage = pyqtSignal(str)
    fileStarted = pyqtSignal(int, int, str)
    finished = pyqtSignal(int, int, str)

    def __init__(self, tasks: list[ConversionTask], word_engine: str):
        super().__init__()
        self.tasks = tasks
        self.word_engine = word_engine
        self._stop_requested = False

    def request_stop(self):
        self._stop_requested = True

    def run(self):
        success_count = 0
        fail_count = 0
        last_output_dir = ""
        total = len(self.tasks)

        for idx, task in enumerate(self.tasks):
            if self._stop_requested:
                self.statusMessage.emit("⏹ 用户已停止转换。")
                break

            filename = Path(task.source_path).name
            self.fileStarted.emit(idx + 1, total, filename)

            try:
                output_path = task.get_output_path()
                last_output_dir = str(Path(output_path).parent)

                if not task.overwrite and os.path.exists(output_path):
                    self.statusMessage.emit(f"  ⏭ 跳过（已存在）: {filename}")
                    success_count += 1
                    self.progressUpdated.emit(int((idx + 1) / total * 100))
                    continue

                if task.mode == "word2pdf":
                    self._convert_word_to_pdf(task.source_path, output_path)
                else:
                    self._convert_pdf_to_word(task.source_path, output_path)

                success_count += 1
                self.statusMessage.emit(f"  ✅ 成功: {filename}")
            except Exception as e:
                fail_count += 1
                self.statusMessage.emit(f"  ❌ 失败: {filename} — {e}")

            self.progressUpdated.emit(int((idx + 1) / total * 100))

        self.finished.emit(success_count, fail_count, last_output_dir)

    # ── Word → PDF ─────────────────────────────────────────────

    def _convert_word_to_pdf(self, src: str, dst: str):
        if self.word_engine == "word":
            self._convert_via_word_com(src, dst)
        elif self.word_engine == "wps":
            self._convert_via_wps_com(src, dst)
        elif self.word_engine == "libreoffice":
            self._convert_via_libreoffice(src, dst)
        else:
            raise RuntimeError(
                "未找到可用的转换引擎。请安装 Microsoft Word、WPS Office 或 LibreOffice。"
            )

    def _convert_via_word_com(self, src: str, dst: str):
        from win32com.client import Dispatch
        word = Dispatch("Word.Application")
        word.Visible = False
        try:
            doc = word.Documents.Open(os.path.abspath(src))
            doc.SaveAs(os.path.abspath(dst), FileFormat=17)  # 17 = wdFormatPDF
            doc.Close()
        finally:
            word.Quit()

    def _convert_via_wps_com(self, src: str, dst: str):
        from win32com.client import Dispatch
        wps = Dispatch("Kwps.Application")
        wps.Visible = False
        try:
            doc = wps.Documents.Open(os.path.abspath(src))
            doc.SaveAs(os.path.abspath(dst), FileFormat=17)
            doc.Close()
        finally:
            wps.Quit()

    def _convert_via_libreoffice(self, src: str, dst: str):
        exe = _find_exe("soffice")
        if not exe:
            raise RuntimeError("未找到 LibreOffice。")
        out_dir = os.path.dirname(dst)
        result = subprocess.run(
            [exe, "--headless", "--convert-to", "pdf", "--outdir", out_dir, src],
            capture_output=True, text=True, timeout=120,
        )
        if result.returncode != 0:
            raise RuntimeError(f"LibreOffice 转换失败: {result.stderr.strip()}")

    # ── PDF → Word ─────────────────────────────────────────────

    def _convert_pdf_to_word(self, src: str, dst: str):
        from pdf2docx import Converter
        cv = Converter(src)
        try:
            cv.convert(dst, start=0, end=None)
        finally:
            cv.close()


class ConversionEngine(QObject):
    """High-level conversion orchestrator."""

    progressUpdated = pyqtSignal(int)
    statusMessage = pyqtSignal(str)
    finished = pyqtSignal(int, int, str)
    fileStarted = pyqtSignal(int, int, str)

    def __init__(self):
        super().__init__()
        self._worker: Optional[ConversionWorker] = None

    def start_conversion(self, tasks: list[ConversionTask], word_engine: str = ""):
        if self._worker and self._worker.isRunning():
            self._worker.request_stop()
            self._worker.wait()

        if not word_engine:
            word_engine = detect_word_engine()

        self._worker = ConversionWorker(tasks, word_engine)
        self._worker.progressUpdated.connect(self.progressUpdated)
        self._worker.statusMessage.connect(self.statusMessage)
        self._worker.finished.connect(self.finished)
        self._worker.fileStarted.connect(self.fileStarted)
        self._worker.start()

    def request_stop(self):
        if self._worker:
            self._worker.request_stop()
