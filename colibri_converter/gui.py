"""Графический интерфейс: перетаскивание файлов, выбор формата (PDF/Word/Excel), результат."""

from __future__ import annotations

import html
import logging
import os
import signal
import sys
from pathlib import Path

from PySide6.QtCore import (
    QByteArray,
    QObject,
    QSize,
    Qt,
    QThread,
    QTimer,
    Signal,
)
from PySide6.QtGui import QFont, QIcon, QPainter, QPixmap
from PySide6.QtSvg import QSvgRenderer
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from . import __version__
from . import branding as B
from .engine import SUPPORTED_INPUT, ConversionError, convert

log = logging.getLogger("colibri_converter.gui")


def svg_pixmap(svg: str, size: int, ratio: float = 1.0) -> QPixmap:
    """Рендерит SVG с учётом плотности пикселей экрана (HiDPI)."""
    physical = max(1, int(size * ratio))
    pixmap = QPixmap(physical, physical)
    pixmap.fill(Qt.GlobalColor.transparent)
    painter = QPainter(pixmap)
    try:
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        QSvgRenderer(QByteArray(svg.encode())).render(painter)
    finally:
        painter.end()
    pixmap.setDevicePixelRatio(ratio)
    return pixmap


_ICON_CACHE: QIcon | None = None


def app_icon() -> QIcon:
    """Мультиразмерная иконка приложения (кэшируется на сессию)."""
    global _ICON_CACHE
    if _ICON_CACHE is None:
        icon = QIcon()
        svg = B.colibri_icon_svg()
        for size in (16, 24, 32, 48, 64, 128, 256):
            icon.addPixmap(svg_pixmap(svg, size))
        _ICON_CACHE = icon
    return _ICON_CACHE


STYLESHEET = f"""
QWidget#root {{ background: {B.CANVAS}; }}
QLabel#title {{ color: {B.INK}; font-size: 21px; font-weight: 600; }}
QLabel#tagline {{ color: {B.INK_SOFT}; font-size: 12px; }}
QLabel#status {{ color: {B.INK_SOFT}; font-size: 12px; }}
QLabel#footer {{ color: {B.MUTED}; font-size: 11px; }}
QLabel#modeLabel {{ color: {B.INK_SOFT}; font-size: 12px; }}
QCheckBox {{ color: {B.INK}; font-size: 12px; spacing: 6px; }}
QComboBox {{
    background: {B.SURFACE}; color: {B.INK};
    border: 1px solid {B.LINE}; border-radius: 9px;
    padding: 7px 12px; font-size: 12px; min-width: 195px;
}}
QComboBox:hover {{ border-color: {B.MINT}; }}
QComboBox::drop-down {{ border: none; width: 22px; }}
QComboBox QAbstractItemView {{
    background: {B.SURFACE}; color: {B.INK};
    border: 1px solid {B.LINE}; selection-background-color: {B.ACCENT_BG};
    selection-color: {B.INK};
}}
QPushButton {{
    background: {B.SURFACE}; color: {B.INK};
    border: 1px solid {B.LINE}; border-radius: 9px;
    padding: 9px 16px; font-size: 12px;
}}
QPushButton:hover {{ background: {B.ACCENT_BG}; border-color: {B.MINT}; }}
QPushButton:pressed {{ background: {B.MINT_LIGHT}; }}
QPushButton:disabled {{ color: {B.MUTED}; background: {B.CANVAS}; }}
QPushButton#primary {{
    background: {B.MINT}; border: 1px solid {B.TEAL_SOFT}; color: #05343A;
    font-weight: 600;
}}
QPushButton#primary:hover {{ background: {B.MINT_LIGHT}; }}
QProgressBar {{
    background: {B.LINE}; border: none; border-radius: 5px;
    height: 8px; text-align: center; color: transparent;
}}
QProgressBar::chunk {{ background: {B.MINT}; border-radius: 5px; }}
QTextEdit {{
    background: {B.SURFACE}; border: 1px solid {B.LINE};
    border-radius: 12px; padding: 10px; color: {B.INK};
    selection-background-color: {B.MINT_LIGHT};
}}
"""


class Worker(QObject):
    """Выполняет конвертацию в отдельном потоке, не блокируя интерфейс."""

    progress = Signal(int, int, str)
    file_done = Signal(str)
    file_failed = Signal(str)
    finished = Signal(int, int)

    def __init__(
        self,
        files: list[Path],
        *,
        output_format: str = "auto",
        sheet_per_table: bool = False,
        xlsx_engine: str = "builtin",
    ) -> None:
        super().__init__()
        self._files = files
        self._output_format = output_format
        self._sheet_per_table = sheet_per_table
        self._xlsx_engine = xlsx_engine
        self._cancelled = False

    def cancel(self) -> None:
        self._cancelled = True

    def run(self) -> None:
        ok = failed = 0
        total = len(self._files)
        try:
            for index, src in enumerate(self._files, start=1):
                if self._cancelled:
                    break
                self.progress.emit(index, total, src.name)
                try:
                    kwargs: dict = {}
                    if self._output_format == "xlsx":
                        kwargs["output_format"] = "xlsx"
                        kwargs["sheet_per_table"] = self._sheet_per_table
                        kwargs["xlsx_engine"] = self._xlsx_engine
                    result = convert(src, **kwargs)
                    body = (
                        f'<div style="margin-bottom:6px">'
                        f'<span style="color:{B.OK_INK}">&#10003;</span> '
                        f"<b>{html.escape(src.name)}</b> &rarr; "
                        f"{html.escape(result.output.name)} "
                        f'<span style="color:{B.MUTED}">'
                        f"({result.duration_s:.1f}&nbsp;с)</span>"
                    )
                    for warning in result.warnings:
                        body += (
                            f'<br><span style="color:{B.WARN_INK}">'
                            f"&#9888; {html.escape(warning)}</span>"
                        )
                    self.file_done.emit(body + "</div>")
                    ok += 1
                except ConversionError as exc:
                    self.file_failed.emit(
                        f'<div style="margin-bottom:6px">'
                        f'<span style="color:{B.ERR_INK}">&#10007;</span> '
                        f"<b>{html.escape(src.name)}</b><br>"
                        f'<span style="color:{B.MUTED}">'
                        f"{html.escape(str(exc))}</span></div>"
                    )
                    failed += 1
                except Exception as exc:
                    log.exception("Неожиданная ошибка при обработке %s", src)
                    self.file_failed.emit(
                        f'<div><span style="color:{B.ERR_INK}">&#10007;</span> '
                        f"<b>{html.escape(src.name)}</b> — "
                        f"внутренняя ошибка: {html.escape(str(exc))}</div>"
                    )
                    failed += 1
        finally:
            self.finished.emit(ok, failed)


class DropZone(QFrame):
    """Зона перетаскивания файлов с водяным знаком колибри."""

    dropped = Signal(list)

    def __init__(self, ratio: float) -> None:
        super().__init__()
        self.setAcceptDrops(True)
        self.setMinimumHeight(185)
        self.setObjectName("dropzone")

        layout = QVBoxLayout(self)
        layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.setSpacing(10)

        self.mark = QLabel()
        self.mark.setPixmap(svg_pixmap(B.COLIBRI_WATERMARK, 88, ratio))
        self.mark.setAlignment(Qt.AlignmentFlag.AlignCenter)

        self.title = QLabel("Перетащите файлы сюда")
        self.title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.title.setStyleSheet(
            f"color:{B.INK}; font-size:15px; font-weight:600; background:transparent;"
        )

        subtitle = QLabel("Word → PDF   ·   PDF → Word   ·   Word / PDF → Excel (.xlsx)")
        subtitle.setAlignment(Qt.AlignmentFlag.AlignCenter)
        subtitle.setStyleSheet(
            f"color:{B.INK_SOFT}; font-size:12px; background:transparent;"
        )

        layout.addWidget(self.mark)
        layout.addWidget(self.title)
        layout.addWidget(subtitle)
        self._set_active(False)

    def _set_active(self, active: bool) -> None:
        border = B.MINT if active else B.LINE
        fill = B.ACCENT_BG if active else B.SURFACE
        self.setStyleSheet(
            f"#dropzone {{ border: 2px dashed {border}; border-radius: 16px; "
            f"background: {fill}; }}"
        )
        self.title.setText(
            "Отпустите для конвертации" if active else "Перетащите файлы сюда"
        )

    @staticmethod
    def _extract(event) -> list[Path]:
        files = []
        for url in event.mimeData().urls():
            if not url.isLocalFile():
                continue
            path = Path(url.toLocalFile())
            if path.is_file() and path.suffix.lower() in SUPPORTED_INPUT:
                files.append(path)
        return files

    def dragEnterEvent(self, event) -> None:
        if event.mimeData().hasUrls() and self._extract(event):
            event.acceptProposedAction()
            self._set_active(True)

    def dragLeaveEvent(self, event) -> None:
        self._set_active(False)

    def dropEvent(self, event) -> None:
        self._set_active(False)
        files = list(dict.fromkeys(self._extract(event)))
        if files:
            event.acceptProposedAction()
            self.dropped.emit(files)


class MainWindow(QWidget):
    def __init__(self, initial: list[Path] | None = None) -> None:
        super().__init__()
        self.setObjectName("root")
        self.setWindowTitle(B.APP_NAME)
        self.setWindowIcon(app_icon())
        self.setMinimumSize(680, 640)
        self.setStyleSheet(STYLESHEET)

        ratio = self.devicePixelRatioF() or 1.0
        self._thread: QThread | None = None
        self._worker: Worker | None = None
        self._closing = False

        root = QVBoxLayout(self)
        root.setSpacing(14)
        root.setContentsMargins(24, 22, 24, 20)

        root.addLayout(self._build_header(ratio))

        self.dropzone = DropZone(ratio)
        self.dropzone.dropped.connect(self.start)
        root.addWidget(self.dropzone)

        actions = QHBoxLayout()
        actions.setSpacing(12)

        browse = QPushButton("Выбрать файлы…")
        browse.setObjectName("primary")
        browse.clicked.connect(self.browse)
        actions.addWidget(browse)

        mode_label = QLabel("Режим:")
        mode_label.setObjectName("modeLabel")
        actions.addWidget(mode_label)

        self.mode_combo = QComboBox()
        self.mode_combo.addItem("Авто (Word ↔ PDF)", "auto")
        self.mode_combo.addItem("В Excel (.xlsx)", "xlsx")
        self.mode_combo.currentIndexChanged.connect(self._on_mode_changed)
        actions.addWidget(self.mode_combo)

        actions.addStretch()
        root.addLayout(actions)

        self.sheet_per_table_cb = QCheckBox(
            "Разделять таблицы по отдельным листам Excel"
        )
        self.sheet_per_table_cb.setVisible(False)
        root.addWidget(self.sheet_per_table_cb)

        self.xlsx_engine_row = QWidget()
        engine_layout = QHBoxLayout(self.xlsx_engine_row)
        engine_layout.setContentsMargins(0, 0, 0, 0)
        engine_layout.setSpacing(10)

        engine_label = QLabel("Движок Excel:")
        engine_label.setObjectName("modeLabel")
        engine_layout.addWidget(engine_label)

        self.xlsx_engine_combo = QComboBox()
        self.xlsx_engine_combo.addItem(
            "Встроенный (DOCX → XLSX, openpyxl)", "builtin"
        )
        self.xlsx_engine_combo.addItem(
            "Встроенный через HTML (DOCX → HTML → openpyxl)", "builtin_html"
        )
        self.xlsx_engine_combo.addItem(
            "Microsoft Office (Word → HTML → Excel)", "office_html"
        )
        self.xlsx_engine_combo.addItem(
            "Авто (Office если есть, иначе встроенный)", "auto"
        )
        self.xlsx_engine_combo.setMinimumWidth(340)
        self.xlsx_engine_combo.currentIndexChanged.connect(
            self._on_xlsx_engine_changed
        )
        engine_layout.addWidget(self.xlsx_engine_combo)
        engine_layout.addStretch()

        self.xlsx_engine_row.setVisible(False)
        root.addWidget(self.xlsx_engine_row)

        self.progress = QProgressBar()
        self.progress.setVisible(False)
        root.addWidget(self.progress)

        self.status = QLabel("Готово.")
        self.status.setObjectName("status")
        root.addWidget(self.status)

        self.output = QTextEdit()
        self.output.setReadOnly(True)
        self.output.document().setMaximumBlockCount(5000)
        root.addWidget(self.output, stretch=1)

        footer = QLabel(
            "Готовый файл сохраняется рядом с исходным. "
            "Все операции выполняются локально — данные не покидают ваш компьютер."
        )
        footer.setObjectName("footer")
        footer.setWordWrap(True)
        root.addWidget(footer)

        if initial:
            self.start(initial)

    # -- Построение интерфейса -----------------------------------------------

    def _build_header(self, ratio: float) -> QHBoxLayout:
        header = QHBoxLayout()
        header.setSpacing(14)

        logo = QLabel()
        logo.setPixmap(svg_pixmap(B.COLIBRI_SVG, 58, ratio))
        logo.setFixedSize(QSize(58, 58))
        header.addWidget(logo)

        text = QVBoxLayout()
        text.setSpacing(2)
        title = QLabel(B.APP_NAME)
        title.setObjectName("title")
        tagline = QLabel(B.TAGLINE)
        tagline.setObjectName("tagline")
        text.addWidget(title)
        text.addWidget(tagline)
        header.addLayout(text)

        header.addStretch()
        version = QLabel(f"v{__version__}")
        version.setObjectName("footer")
        header.addWidget(version, alignment=Qt.AlignmentFlag.AlignBottom)
        return header

    def _on_mode_changed(self) -> None:
        is_xlsx = self.mode_combo.currentData() == "xlsx"
        self.xlsx_engine_row.setVisible(is_xlsx)
        self._on_xlsx_engine_changed()

    def _on_xlsx_engine_changed(self) -> None:
        is_xlsx = self.mode_combo.currentData() == "xlsx"
        is_direct_builtin = self.xlsx_engine_combo.currentData() == "builtin"
        self.sheet_per_table_cb.setVisible(is_xlsx and is_direct_builtin)

    # -- Конвертация ---------------------------------------------------------

    def browse(self) -> None:
        patterns = " ".join(f"*{e}" for e in sorted(SUPPORTED_INPUT))
        paths, _ = QFileDialog.getOpenFileNames(
            self, "Выберите файлы для конвертации", "", f"Документы ({patterns})"
        )
        if paths:
            self.start([Path(p) for p in paths])

    def start(self, files: list[Path]) -> None:
        if not files:
            return
        if self._thread is not None:
            QMessageBox.information(
                self,
                "Идёт конвертация",
                "Дождитесь завершения текущей конвертации.",
            )
            return

        output_format = self.mode_combo.currentData() or "auto"
        sheet_per_table = self.sheet_per_table_cb.isChecked()
        xlsx_engine = self.xlsx_engine_combo.currentData() or "builtin"

        self.output.clear()
        self.progress.setVisible(True)
        self.progress.setRange(0, len(files))
        self.progress.setValue(0)

        self._thread = QThread(self)
        self._worker = Worker(
            files,
            output_format=output_format,
            sheet_per_table=sheet_per_table,
            xlsx_engine=xlsx_engine,
        )
        self._worker.moveToThread(self._thread)
        self._thread.started.connect(self._worker.run)
        self._thread.finished.connect(self._worker.deleteLater)
        self._worker.progress.connect(self._on_progress)
        self._worker.file_done.connect(self.output.append)
        self._worker.file_failed.connect(self.output.append)
        self._worker.finished.connect(self._on_finished)
        self._thread.start()

    def _on_progress(self, index: int, total: int, name: str) -> None:
        self.progress.setValue(index - 1)
        self.status.setText(f"Конвертация {index}/{total} — {name}")

    def _on_finished(self, ok: int, failed: int) -> None:
        self.progress.setValue(self.progress.maximum())
        err_part = f", ошибок: {failed}" if failed else ""
        self.status.setText(f"Готово — успешно: {ok}{err_part}")
        self._teardown()
        if self._closing:
            self.close()

    def _teardown(self) -> None:
        if self._thread is not None:
            self._thread.quit()
            if not self._thread.wait(10_000):
                log.error("Поток конвертации не завершился в срок.")
            self._thread.deleteLater()
        self._thread = None
        self._worker = None

    def closeEvent(self, event) -> None:
        if self._worker is None:
            event.accept()
            return
        self._closing = True
        self._worker.cancel()
        self.status.setText("Закрытие после завершения текущего файла…")
        event.ignore()


def run(argv: list[str] | None = None) -> int:
    argv = list(sys.argv if argv is None else argv)
    initial = [
        Path(a)
        for a in argv[1:]
        if not a.startswith("-")
        and Path(a).is_file()
        and Path(a).suffix.lower() in SUPPORTED_INPUT
    ]
    app = QApplication.instance() or QApplication(argv)
    app.setApplicationName(B.APP_NAME)
    app.setWindowIcon(app_icon())
    font = QFont()
    font.setPointSize(10)
    app.setFont(font)
    window = MainWindow(initial)
    window.show()
    _install_sigint(app, window)
    return app.exec()


def _install_sigint(app: QApplication, window: MainWindow) -> None:
    """Корректная обработка Ctrl+C из терминала."""
    state = {"asked": False}

    def handler(signum, frame):
        if state["asked"]:
            log.warning("Принудительное завершение.")
            os._exit(130)
        state["asked"] = True
        print(
            "\nЗавершение работы… (нажмите Ctrl+C ещё раз для принудительного выхода)",
            file=sys.stderr,
        )
        window.close()
        if window.isHidden() or not window.isVisible():
            app.quit()

    for sig in (signal.SIGINT, signal.SIGTERM):
        try:
            signal.signal(sig, handler)
        except (ValueError, OSError, AttributeError) as exc:
            log.debug("Обработчик для %s не установлен: %s", sig, exc)

    heartbeat = QTimer(app)
    heartbeat.start(200)
    heartbeat.timeout.connect(lambda: None)
    app._sigint_timer = heartbeat  # сохраняем ссылку от сборки мусора
