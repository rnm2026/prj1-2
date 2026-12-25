"""Интерфейс командной строки для пакетной конвертации."""

from __future__ import annotations

import argparse
import logging
import sys
from pathlib import Path

from . import __version__
from .engine import SUPPORTED_INPUT, ConversionError, convert, safe_output_path
from .validate import audit


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="colibri-converter",
        description="Локальная конвертация DOCX ↔ PDF и экспорт в Excel (.xlsx).",
    )
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    p.add_argument("inputs", nargs="+", type=Path, help="Файлы или папки для конвертации")
    p.add_argument(
        "-o",
        "--outdir",
        type=Path,
        default=Path.cwd(),
        help="Папка для сохранения результатов",
    )
    p.add_argument(
        "-t",
        "--to",
        dest="output_format",
        choices=("auto", "pdf", "docx", "xlsx"),
        default="auto",
        help="Целевой формат (по умолчанию auto: PDF↔DOCX; xlsx — экспорт в Excel)",
    )
    p.add_argument(
        "--sheet-per-table",
        action="store_true",
        help="При экспорте в Excel создавать отдельный лист для каждой таблицы",
    )
    p.add_argument(
        "--xlsx-engine",
        choices=("builtin", "builtin_html", "office_html", "auto"),
        default=None,
        help=(
            "Движок экспорта в Excel: builtin (напрямую openpyxl), "
            "builtin_html (HTML → openpyxl), office_html (MS Word → HTML → Excel), "
            "auto (Office при наличии, иначе встроенный)"
        ),
    )
    p.add_argument(
        "--via-html",
        action="store_true",
        help="Синоним --xlsx-engine auto (DOCX → HTML → Excel)",
    )
    p.add_argument(
        "--pdfa",
        action="store_true",
        help="Режим архивирования best-effort (встроенные шрифты, без проверки ISO 19005)",
    )
    p.add_argument(
        "--ocr",
        choices=("auto", "always", "never"),
        default="auto",
        help="Режим OCR для отсканированных PDF",
    )
    p.add_argument(
        "--ocr-lang",
        default="rus+eng",
        help="Языки OCR (по умолчанию rus+eng)",
    )
    p.add_argument(
        "--no-sanitize",
        action="store_true",
        help="Не удалять макросы/OLE из исходного DOCX (не рекомендуется)",
    )
    p.add_argument(
        "--audit",
        action="store_true",
        help="Проверка точности после конвертации",
    )
    p.add_argument(
        "--fail-under",
        type=float,
        default=None,
        metavar="RATIO",
        help="Ненулевой код возврата, если точность ниже порога (например: 0.95)",
    )
    p.add_argument(
        "--overwrite",
        action="store_true",
        help="Перезаписывать существующие выходные файлы",
    )
    p.add_argument(
        "-j",
        "--jobs",
        type=int,
        default=1,
        help="Количество параллельных задач",
    )
    p.add_argument("-v", "--verbose", action="store_true", help="Подробный вывод")
    return p


MAX_BATCH = 5000


def _collect(inputs: list[Path]) -> list[Path]:
    exts = SUPPORTED_INPUT
    files: list[Path] = []
    for item in inputs:
        if item.is_dir():
            for found in item.rglob("*"):
                if found.is_file() and found.suffix.lower() in exts:
                    files.append(found)
                    if len(files) >= MAX_BATCH:
                        print(f"[!] Достигнут лимит в {MAX_BATCH} файлов.", file=sys.stderr)
                        return sorted(files)
        elif item.is_file():
            files.append(item)
        else:
            print(f"[!] Не найдено: {item}", file=sys.stderr)
    return sorted(set(files))


def _target(src: Path, outdir: Path, overwrite: bool, output_format: str) -> Path:
    if output_format == "xlsx":
        ext = ".xlsx"
    elif output_format == "pdf":
        ext = ".pdf"
    elif output_format == "docx":
        ext = ".docx"
    else:
        ext = ".docx" if src.suffix.lower() == ".pdf" else ".pdf"
    if overwrite:
        return outdir / (src.stem + ext)
    return safe_output_path(src, ext, outdir)


def _one(src: Path, args) -> tuple[Path, bool, str]:
    dst = _target(src, args.outdir, args.overwrite, args.output_format)
    try:
        kwargs: dict = {}
        if args.output_format == "xlsx":
            kwargs["output_format"] = "xlsx"
            kwargs["sheet_per_table"] = args.sheet_per_table
            if args.xlsx_engine is not None:
                kwargs["xlsx_engine"] = args.xlsx_engine
            elif args.via_html:
                kwargs["xlsx_engine"] = "auto"
        if src.suffix.lower() == ".pdf":
            kwargs.update(ocr=args.ocr, ocr_lang=args.ocr_lang)
        else:
            kwargs.update(pdfa=args.pdfa, sanitize=not args.no_sanitize)

        result = convert(src, dst, **kwargs)
        lines = [f"OK  {src.name} -> {dst.name}  ({result.duration_s:.1f} с, {result.backend})"]
        lines += [f"    [!] {w}" for w in result.warnings]
        if args.audit and dst.suffix.lower() != ".xlsx":
            report = audit(src, dst)
            lines.append("    " + report.summary().replace("\n", "\n    "))
            if args.fail_under is not None:
                score = report.text_similarity or 0.0
                if score < args.fail_under:
                    return dst, False, "\n".join(lines)
        return dst, True, "\n".join(lines)
    except ConversionError as exc:
        return dst, False, f"ОШИБКА  {src.name}: {exc}"


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.WARNING,
        format="%(levelname)s %(name)s: %(message)s",
    )
    args.jobs = max(1, min(args.jobs, 16))
    files = _collect(args.inputs)
    if not files:
        print("Нет файлов для конвертации.", file=sys.stderr)
        return 2
    args.outdir.mkdir(parents=True, exist_ok=True)

    failures = 0
    if args.jobs > 1:
        from concurrent.futures import ProcessPoolExecutor

        with ProcessPoolExecutor(max_workers=args.jobs) as pool:
            for _, ok, msg in pool.map(_one, files, [args] * len(files)):
                print(msg)
                failures += not ok
    else:
        for src in files:
            _, ok, msg = _one(src, args)
            print(msg)
            failures += not ok

    print(f"\nУспешно: {len(files) - failures}/{len(files)}.")
    return 1 if failures else 0


if __name__ == "__main__":
    import multiprocessing.spawn

    multiprocessing.spawn.freeze_support()
    sys.exit(main())
