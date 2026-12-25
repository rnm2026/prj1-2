"""Point d'entrée du worker isolé : parse le .docx puis rend le PDF ou le XLSX,
dans un processus séparé (voir isolation.py). Le parsing OOXML est fait en
Python dans le processus de rendu (python-docx/lxml) : c'est une surface
d'attaque sur fichier hostile qui a besoin de la même isolation mémoire/timeout
que le worker pdf2docx existant."""

from __future__ import annotations

import json
import logging
from pathlib import Path

from ..paths import fonts_dir
from . import ooxml_parser, pdf_writer
from .isolation import WorkerFailed, apply_worker_limits, run_isolated

log = logging.getLogger("colibri_converter.render.worker")


def _worker(src: str, dst: str, warnings_path: str, pdfa: bool) -> None:
    apply_worker_limits()
    model = ooxml_parser.parse(Path(src))
    pdf_writer.render(model, Path(dst), fonts_dir(), pdfa=pdfa)
    Path(warnings_path).write_text(json.dumps(model.warnings), encoding="utf-8")


def _worker_xlsx(src: str, dst: str, warnings_path: str, sheet_per_table: bool) -> None:
    apply_worker_limits()
    from . import xlsx_writer

    model = ooxml_parser.parse(Path(src))
    xlsx_writer.render(model, Path(dst), sheet_per_table=sheet_per_table)
    Path(warnings_path).write_text(json.dumps(model.warnings), encoding="utf-8")


def _read_warnings(warnings_path: Path) -> list[str]:
    warnings: list[str] = []
    if warnings_path.is_file():
        try:
            warnings = json.loads(warnings_path.read_text(encoding="utf-8"))
        except (OSError, ValueError) as exc:
            log.debug("Avertissements du worker illisibles : %s", exc)
        finally:
            warnings_path.unlink(missing_ok=True)
    return warnings


def render_docx_isolated(src: Path, dst: Path, *, pdfa: bool, timeout: int) -> list[str]:
    """
    Rend `src` (.docx) en PDF vers `dst`, dans un processus isolé.
    Retourne les avertissements accumulés pendant le parsing/rendu (formats
    non pris en charge, listes non résolues, images manquantes...). Lève
    TimeoutError ou RuntimeError en cas d'échec — à l'appelant (engine.py)
    de traduire en ConversionError avec un message adapté.
    """
    warnings_path = dst.with_suffix(dst.suffix + ".warnings.json")
    try:
        run_isolated(
            _worker,
            (str(src), str(dst), str(warnings_path), pdfa),
            timeout=timeout,
            output_path=dst,
        )
    except WorkerFailed as exc:
        if exc.kind == "timeout":
            raise TimeoutError(f"Rendu interrompu après {timeout}s.") from None
        if exc.kind == "crash":
            raise RuntimeError(f"Échec du rendu (code {exc.detail}).") from None
        raise RuntimeError("Le rendu n'a produit aucun contenu exploitable.") from None
    return _read_warnings(warnings_path)


def render_docx_to_xlsx_isolated(
    src: Path,
    dst: Path,
    *,
    sheet_per_table: bool = False,
    timeout: int = 120,
) -> list[str]:
    """
    Rend `src` (.docx) en Excel (.xlsx) vers `dst`, dans un processus isolé.
    """
    warnings_path = dst.with_suffix(dst.suffix + ".warnings.json")
    try:
        run_isolated(
            _worker_xlsx,
            (str(src), str(dst), str(warnings_path), sheet_per_table),
            timeout=timeout,
            output_path=dst,
        )
    except WorkerFailed as exc:
        if exc.kind == "timeout":
            raise TimeoutError(f"Экспорт в Excel прерван после {timeout} с.") from None
        if exc.kind == "crash":
            raise RuntimeError(f"Сбой экспорта в Excel (код {exc.detail}).") from None
        raise RuntimeError("Экспорт в Excel не создал корректный файл.") from None
    return _read_warnings(warnings_path)


def _worker_html(src: str, dst: str, warnings_path: str) -> None:
    apply_worker_limits()
    from . import html_writer

    model = ooxml_parser.parse(Path(src))
    html_writer.render(model, Path(dst))
    Path(warnings_path).write_text(json.dumps(model.warnings), encoding="utf-8")


def _worker_via_html(src: str, dst: str, warnings_path: str) -> None:
    apply_worker_limits()
    from . import html_writer

    model = ooxml_parser.parse(Path(src))
    html_path = Path(dst).with_suffix(".html")
    try:
        html_writer.render(model, html_path)
        html_writer.html_to_xlsx(html_path, Path(dst), sheet_title=model.title or "Документ")
    finally:
        html_path.unlink(missing_ok=True)
    Path(warnings_path).write_text(json.dumps(model.warnings), encoding="utf-8")


def render_docx_to_html_isolated(src: Path, dst: Path, *, timeout: int = 120) -> list[str]:
    """Экспортирует .docx в Office-совместимый HTML в изолированном процессе."""
    warnings_path = dst.with_suffix(dst.suffix + ".warnings.json")
    try:
        run_isolated(
            _worker_html,
            (str(src), str(dst), str(warnings_path)),
            timeout=timeout,
            output_path=dst,
        )
    except WorkerFailed as exc:
        if exc.kind == "timeout":
            raise TimeoutError(f"Экспорт в HTML прерван после {timeout} с.") from None
        if exc.kind == "crash":
            raise RuntimeError(f"Сбой экспорта в HTML (код {exc.detail}).") from None
        raise RuntimeError("Экспорт в HTML не создал корректный файл.") from None
    return _read_warnings(warnings_path)


def render_docx_to_xlsx_via_html_isolated(
    src: Path, dst: Path, *, timeout: int = 120
) -> list[str]:
    """Конвертирует .docx -> HTML -> .xlsx в изолированном процессе (без MS Office)."""
    warnings_path = dst.with_suffix(dst.suffix + ".warnings.json")
    try:
        run_isolated(
            _worker_via_html,
            (str(src), str(dst), str(warnings_path)),
            timeout=timeout,
            output_path=dst,
        )
    except WorkerFailed as exc:
        if exc.kind == "timeout":
            raise TimeoutError(f"Конвертация HTML → Excel прервана после {timeout} с.") from None
        if exc.kind == "crash":
            raise RuntimeError(f"Сбой конвертации HTML → Excel (код {exc.detail}).") from None
        raise RuntimeError("Конвертация HTML → Excel не создала корректный файл.") from None
    return _read_warnings(warnings_path)
