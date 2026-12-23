"""Обход папки, чтение документов и определение состояния каждой ссылки.

Проверяют обычно папку РД, но ссылки из неё законно ведут в соседние ИД, ПО и
Переписку, поэтому точкой отсчёта служит папка проекта — та, внутри которой
лежат все стандартные подпапки. Абсолютные пути не сравниваются буквально:
у каждого сотрудника проект лежит по своему адресу, совпадает только хвост
пути, и ссылка сперва переносится на папку проекта этого компьютера.
"""

import ntpath
import os

from . import ooxml, winpath
from .model import (HOW_AS_IS, HOW_NONE, HOW_REBASED, HOW_RELATIVE, K_FILE,
                    ST_ERROR, ST_LOCAL_DRIVE, ST_NOT_FOUND, ST_OK,
                    ST_OTHER_PROJECT, ST_OUTSIDE, ST_SKIPPED, ST_UNAVAILABLE,
                    Link, ScanStats)

EXT_MODERN = {".docx", ".docm", ".xlsx", ".xlsm"}
EXT_LEGACY = {".doc", ".xls"}

# Сколько имён файлов держим в указателе для подсказок. Защита от папки,
# в которой лежат сотни тысяч файлов.
INDEX_LIMIT = 200_000

HINT_WORKBOOK_LINK = ("Excel хранит такую связь внутри книги и после замены формулы "
                      "на значение. Обычно её нужно разорвать: "
                      "Данные → Изменить связи → Разорвать связь.")


def _short(path: str, keep: int = 80) -> str:
    """Укорачивает длинный путь для колонки «Причина».

    Начало важнее середины: именно по нему видно, чей это путь —
    «V:\\Личные папки департаментов\\…\\20\\акт.pdf».
    """
    if len(path) <= keep:
        return path
    parts = winpath.segments(path)
    if len(parts) <= 3:
        return path
    root = winpath.root_of(path).rstrip("\\")
    return "\\".join([root, parts[0], "…"] + parts[-2:])


def find_documents(root: str, recursive: bool = True, legacy: bool = True) -> list:
    """Список документов Word и Excel в выбранной папке."""
    wanted = set(EXT_MODERN) | (set(EXT_LEGACY) if legacy else set())
    documents = []
    for folder, subfolders, files in os.walk(root):
        if not recursive:
            subfolders[:] = []
        for name in files:
            if name.startswith("~$"):
                continue          # временный файл открытого документа
            if os.path.splitext(name)[1].lower() in wanted:
                documents.append(os.path.join(folder, name))
    documents.sort()
    return documents


def build_index(root: str) -> dict:
    """Указатель «имя файла -> где он лежит» по всей папке проекта.

    Нужен, чтобы для потерянной ссылки подсказать файл с таким же именем:
    обычно это и есть переехавший оригинал. Строится по всему проекту, а не
    только по проверяемой папке, — ссылки из РД ведут в ИД, ПО и Переписку.
    """
    index = {}
    total = 0
    for folder, _subfolders, files in os.walk(root):
        for name in files:
            if name.startswith("~$"):
                continue
            index.setdefault(name.lower(), []).append(os.path.join(folder, name))
            total += 1
        if total >= INDEX_LIMIT:
            break
    return index


def _suggest(target: str, index: dict) -> str:
    """Ищет файл с таким же именем внутри папки проекта."""
    name = ntpath.basename(target).lower()
    matches = index.get(name) or []
    if not matches:
        return ""
    if len(matches) == 1:
        return matches[0]
    return f"{matches[0]}  (и ещё {len(matches) - 1})"


def _outside(link: Link, path: str, project_root: str, index: dict) -> Link:
    """Ссылка ведёт мимо папки проекта. Существование файла не проверяем:
    где бы он ни лежал, у коллеги такая ссылка не откроется."""
    link.resolved = path
    link.how = HOW_NONE
    link.suggestion = _suggest(path, index)
    root = winpath.root_of(path)
    name = ntpath.basename(path) or path

    if winpath.is_local_drive(root, project_root):
        link.status = ST_LOCAL_DRIVE
        link.detail = (f"ссылка ведёт на локальный диск {root} этого компьютера "
                       f"— у другого сотрудника такого пути нет")
    elif winpath.project_markers(path):
        link.status = ST_OTHER_PROJECT
        link.detail = f"ссылка ведёт в папку другого проекта: {_short(path)}"
    else:
        link.status = ST_OUTSIDE
        where = root or "неизвестное место"
        link.detail = (f"ссылка ведёт за пределы проекта, на {where} "
                       f"(файл «{name}»); в проекте таких ссылок быть не должно")

    if link.location == ooxml.LOC_WORKBOOK_LINK:
        link.detail += ". " + HINT_WORKBOOK_LINK
    if link.suggestion:
        link.detail += ". Файл с таким именем есть в проекте — см. «Возможное совпадение»"
    return link


def check_link(link: Link, index: dict, project_root: str) -> Link:
    """Определяет статус одной ссылки. Меняет и возвращает её же."""
    if link.kind != K_FILE:
        link.status, link.how = ST_SKIPPED, HOW_NONE
        link.detail = "не файловая ссылка"
        return link

    raw = winpath.strip_anchor(winpath.from_document_target(link.target))
    if not raw:
        link.status, link.how = ST_SKIPPED, HOW_NONE
        link.detail = "пустая ссылка"
        return link

    if winpath.is_absolute(raw):
        as_written = ntpath.normpath(raw)
        if winpath.is_inside(as_written, project_root):
            link.resolved, link.how = as_written, HOW_AS_IS
        else:
            # Путь чужой, но хвост внутри проекта может совпасть: у коллеги
            # та же папка проекта называется иначе или лежит глубже.
            rebased = winpath.rebase(as_written, project_root)
            if not rebased:
                return _outside(link, as_written, project_root, index)
            link.resolved, link.how = rebased, HOW_REBASED
    else:
        link.resolved, link.how = winpath.resolve(raw, link.document), HOW_RELATIVE
        if not winpath.is_inside(link.resolved, project_root):
            return _outside(link, link.resolved, project_root, index)

    target_root = winpath.root_of(link.resolved)
    if target_root and not winpath.root_available(target_root):
        link.status = ST_UNAVAILABLE
        link.detail = (f"{target_root} не отвечает или нет доступа — "
                       f"есть файл «{ntpath.basename(link.resolved)}» или нет, "
                       f"проверить не удалось")
        if link.location == ooxml.LOC_WORKBOOK_LINK:
            link.detail += ". " + HINT_WORKBOOK_LINK
        return link

    exists = winpath.path_exists(link.resolved)
    if exists is None:
        link.status = ST_UNAVAILABLE
        link.detail = "путь не ответил за отведённое время"
        link.suggestion = _suggest(link.resolved, index)
        return link
    if not exists:
        link.status = ST_NOT_FOUND
        link.detail = f"внутри проекта файла по пути {_short(link.resolved)} нет"
        if link.how == HOW_RELATIVE:
            link.detail = "относительный путь не ведёт ни к какому файлу проекта"
        link.suggestion = _suggest(link.resolved, index)
        if link.suggestion:
            link.detail += ". Файл с таким именем есть в проекте — см. «Возможное совпадение»"
        return link

    link.status = ST_OK
    if link.how == HOW_REBASED:
        link.detail = (f"файл найден по структуре проекта; сама ссылка записана "
                       f"чужим путём {_short(ntpath.normpath(raw))} и у коллеги "
                       f"с другим сетевым диском может не открыться")
    else:
        link.detail = ""
    return link


def read_document(path: str, legacy_reader=None) -> list:
    """Читает один документ и возвращает найденные в нём ссылки."""
    extension = os.path.splitext(path)[1].lower()
    if extension in EXT_MODERN:
        return ooxml.read(path)
    if extension in EXT_LEGACY:
        if legacy_reader is None:
            raise RuntimeError("старые форматы .doc и .xls не читаются на этом компьютере")
        if extension == ".doc":
            return legacy_reader.read_doc(path)
        return legacy_reader.read_xls(path)
    return []


def scan(root, recursive=True, legacy=True, progress=None, stop=None,
         project_root=None, stage=None):
    """Сканирует выбранную папку.

    project_root — папка проекта; если не задана, определяется сама по
    стандартным подпапкам, а при неудаче ею становится сама выбранная папка.
    progress(готово, всего, имя_файла) вызывается перед каждым документом,
    stage(текст) — на длинных подготовительных шагах,
    stop() должен вернуть True, если пользователь прервал сканирование.
    Возвращает (список ссылок, статистику, список предупреждений).
    """
    winpath.reset_cache()
    warnings = []
    stats = ScanStats()
    stats.scan_folder = root

    if not project_root:
        project_root = winpath.find_project_root(root)
        if not project_root:
            project_root = ntpath.normpath(root)
            warnings.append(
                "Папку проекта определить не удалось: рядом с выбранной папкой нет "
                f"стандартных подпапок ({', '.join(winpath.PROJECT_FOLDERS)}). "
                "Точкой отсчёта стала сама выбранная папка, поэтому ссылки в соседние "
                "папки проекта попадут в отчёт как «ВНЕ ПРОЕКТА». "
                "Укажите папку проекта вручную, если это не то, что нужно.")
    stats.project_root = project_root

    if stage is not None:
        stage("Составляю список файлов проекта…")
    index = build_index(project_root)

    if stage is not None:
        stage("Ищу документы Word и Excel…")
    documents = find_documents(root, recursive=recursive, legacy=legacy)
    stats.files_total = len(documents)

    legacy_reader = None
    if legacy and any(os.path.splitext(p)[1].lower() in EXT_LEGACY for p in documents):
        from .legacy import LegacyReader, OfficeUnavailable
        candidate = LegacyReader()
        try:                      # проверяем Office один раз, а не на каждом файле
            candidate.ensure_ready()
            legacy_reader = candidate
        except OfficeUnavailable as exc:
            warnings.append(f"Старые файлы .doc и .xls пропущены: {exc}")
            candidate.close()

    links = []
    try:
        for number, document in enumerate(documents, start=1):
            if stop is not None and stop():
                warnings.append("Сканирование остановлено пользователем.")
                break
            if progress is not None:
                progress(number, len(documents), document)
            try:
                found = read_document(document, legacy_reader)
            except Exception as exc:
                stats.files_failed += 1
                broken = Link(document=document, location="—", text="—", target="—",
                              status=ST_ERROR, how=HOW_NONE, detail=str(exc))
                stats.count(ST_ERROR)
                links.append(broken)
                continue
            stats.files_scanned += 1
            for link in found:
                check_link(link, index, project_root)
                stats.count(link.status, link.how)
                links.append(link)
    finally:
        if legacy_reader is not None:
            legacy_reader.close()

    stats.links_total = len(links)
    links.sort(key=lambda item: (-item.severity, item.document.lower(), item.location))
    return links, stats, warnings
