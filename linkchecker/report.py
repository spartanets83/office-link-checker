"""Сохранение результатов проверки в файл Excel."""

import datetime as _dt
import ntpath
import os

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .model import (HOW_AS_IS, HOW_HELP, HOW_NONE, HOW_REBASED, HOW_RELATIVE,
                    ST_ERROR, ST_LOCAL_DRIVE, ST_NOT_FOUND, ST_OK,
                    ST_OTHER_PROJECT, ST_OUTSIDE, ST_SKIPPED, ST_UNAVAILABLE,
                    STATUS_HELP)

HEADERS = [
    ("Документ", 34),
    ("Папка документа", 46),
    ("Где в документе", 18),
    ("Текст ссылки", 30),
    ("Ссылка в документе", 46),
    ("Проверенный путь", 46),
    ("Как проверено", 24),
    ("Статус", 18),
    ("Причина", 56),
    ("Возможное совпадение", 46),
]

# Колонки, в которых длинный текст переносится по словам.
WRAPPED = {5, 6, 7, 9, 10}

FILLS = {
    ST_NOT_FOUND: "FFC7CE",
    ST_LOCAL_DRIVE: "FFC7CE",
    ST_ERROR: "FFC7CE",
    ST_UNAVAILABLE: "FFE0B2",
    ST_OTHER_PROJECT: "FFE0B2",
    ST_OUTSIDE: "FFF2CC",
    ST_OK: "E2EFDA",
    ST_SKIPPED: "F2F2F2",
}

STATUS_ORDER = [ST_NOT_FOUND, ST_LOCAL_DRIVE, ST_OTHER_PROJECT, ST_OUTSIDE,
                ST_UNAVAILABLE, ST_OK, ST_SKIPPED, ST_ERROR]

HOW_ORDER = [HOW_RELATIVE, HOW_AS_IS, HOW_REBASED, HOW_NONE]

HEADER_FILL = PatternFill("solid", fgColor="44546A")
HEADER_FONT = Font(color="FFFFFF", bold=True)


def default_name(folder: str) -> str:
    """Имя файла отчёта: «Проверка ссылок — Папка — 2026-09-17 14-05.xlsx»."""
    stamp = _dt.datetime.now().strftime("%Y-%m-%d %H-%M")
    base = ntpath.basename(folder.rstrip("\\/")) or "папка"
    safe = "".join(ch for ch in base if ch not in '\\/:*?"<>|')
    return f"Проверка ссылок - {safe} - {stamp}.xlsx"


def save(path: str, links, stats, folder: str, warnings=()) -> str:
    """Записывает отчёт и возвращает путь к нему."""
    book = Workbook()
    _sheet_links(book.active, links)
    _sheet_summary(book.create_sheet("Сводка"), stats, folder, warnings)
    book.save(path)
    return path


def _sheet_links(sheet, links) -> None:
    sheet.title = "Ссылки"
    for column, (title, width) in enumerate(HEADERS, start=1):
        cell = sheet.cell(row=1, column=column, value=title)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(vertical="center")
        sheet.column_dimensions[get_column_letter(column)].width = width

    for row, link in enumerate(links, start=2):
        values = [
            ntpath.basename(link.document),
            ntpath.dirname(link.document),
            link.location,
            link.text,
            link.target,
            link.resolved,
            link.how,
            link.status,
            link.detail,
            link.suggestion,
        ]
        fill = PatternFill("solid", fgColor=FILLS[link.status]) if link.status in FILLS else None
        for column, value in enumerate(values, start=1):
            cell = sheet.cell(row=row, column=column, value=value)
            cell.alignment = Alignment(vertical="top", wrap_text=column in WRAPPED)
            if fill is not None:
                cell.fill = fill

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(HEADERS))}{max(len(links) + 1, 1)}"


def _sheet_summary(sheet, stats, folder, warnings) -> None:
    sheet.column_dimensions["A"].width = 26
    sheet.column_dimensions["B"].width = 12
    sheet.column_dimensions["C"].width = 90
    bold = Font(bold=True)

    rows = [
        ("Проверенная папка", folder),
        ("Папка проекта", getattr(stats, "project_root", "") or folder),
        ("Дата проверки", _dt.datetime.now().strftime("%d.%m.%Y %H:%M")),
        ("Документов найдено", stats.files_total),
        ("Документов прочитано", stats.files_scanned),
        ("Документов с ошибкой", stats.files_failed),
        ("Ссылок найдено", stats.links_total),
    ]
    row = 1
    for title, value in rows:
        sheet.cell(row=row, column=1, value=title).font = bold
        sheet.cell(row=row, column=2, value=value)
        row += 1

    row += 1
    sheet.cell(row=row, column=1, value="Статус").font = bold
    sheet.cell(row=row, column=2, value="Ссылок").font = bold
    sheet.cell(row=row, column=3, value="Что это значит").font = bold
    row += 1
    for status in STATUS_ORDER:
        count = stats.by_status.get(status, 0)
        cell = sheet.cell(row=row, column=1, value=status)
        if status in FILLS:
            cell.fill = PatternFill("solid", fgColor=FILLS[status])
        sheet.cell(row=row, column=2, value=count)
        sheet.cell(row=row, column=3, value=STATUS_HELP[status]).alignment = Alignment(wrap_text=True)
        row += 1

    row += 1
    sheet.cell(row=row, column=1, value="Как проверено").font = bold
    sheet.cell(row=row, column=2, value="Ссылок").font = bold
    sheet.cell(row=row, column=3, value="Что это значит").font = bold
    row += 1
    for how in HOW_ORDER:
        sheet.cell(row=row, column=1, value=how)
        sheet.cell(row=row, column=2, value=stats.by_how.get(how, 0))
        sheet.cell(row=row, column=3, value=HOW_HELP[how]).alignment = Alignment(wrap_text=True)
        row += 1

    if warnings:
        row += 1
        sheet.cell(row=row, column=1, value="Предупреждения").font = bold
        row += 1
        for message in warnings:
            sheet.cell(row=row, column=1, value=message)
            row += 1
