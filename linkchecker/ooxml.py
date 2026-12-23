"""Извлечение ссылок из современных форматов Office: .docx, .docm, .xlsx, .xlsm.

Такой файл — это zip-архив с XML внутри, поэтому читаем его напрямую.
Установленный Microsoft Office не нужен, документ не изменяется.
"""

import posixpath
import re
import zipfile
from urllib.parse import unquote
from xml.etree import ElementTree as ET

from .model import K_FILE, K_MAIL, K_OTHER, K_WEB, Link

NS_REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
NS_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
NS_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
NS_S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"

# Место в книге для связи, объявленной на уровне всей книги, а не в ячейке.
LOC_WORKBOOK_LINK = "связь книги"


def book_name(target: str) -> str:
    """Имя книги-источника из пути связи — для колонки «Текст ссылки»."""
    tail = unquote(target or "").replace("/", "\\").rstrip("\\")
    return tail.rsplit("\\", 1)[-1] or "без имени"


# Типы связей, которые тоже ломаются при переносе, хотя гиперссылками не выглядят.
REL_LABELS = {
    "image": "связанное изображение",
    "oleObject": "связанный объект",
    "package": "вложенный файл",
    "externalLinkPath": "внешняя книга",
    "attachedTemplate": "шаблон документа",
    "frame": "вложенный документ",
}

_FIELD_RE = re.compile(
    r'\b(HYPERLINK|INCLUDETEXT|INCLUDEPICTURE|LINK)\s+"?([^"\r\n]+?)"?(?:\s+\\|\s*$)',
    re.IGNORECASE,
)
_XL_HYPERLINK_RE = re.compile(r'HYPERLINK\s*\(\s*"([^"]+)"', re.IGNORECASE)
_EXT_INDEX_RE = re.compile(r"\[(\d+)\]")


def classify(target: str) -> str:
    """Определяет тип ссылки по её началу."""
    value = (target or "").strip().lower()
    if value.startswith(("http://", "https://", "ftp://", "ftps://", "www.")):
        return K_WEB
    if value.startswith("mailto:"):
        return K_MAIL
    if not value or value.startswith("#"):
        return K_OTHER
    return K_FILE


def _text_of(element, tag) -> str:
    return "".join(node.text or "" for node in element.iter(tag)).strip()


def _read_xml(zf: zipfile.ZipFile, part: str):
    try:
        with zf.open(part) as handle:
            return ET.parse(handle).getroot()
    except (KeyError, ET.ParseError):
        return None


def _rels_of(zf: zipfile.ZipFile, part: str) -> dict:
    """Связи указанной части документа: rId -> (target, тип, внешняя ли)."""
    folder, name = posixpath.split(part)
    rels_part = posixpath.join(folder, "_rels", name + ".rels")
    root = _read_xml(zf, rels_part)
    if root is None:
        return {}
    result = {}
    for rel in root.findall(NS_REL + "Relationship"):
        rel_type = (rel.get("Type") or "").rsplit("/", 1)[-1]
        external = (rel.get("TargetMode") or "").lower() == "external"
        result[rel.get("Id")] = (rel.get("Target") or "", rel_type, external)
    return result


def _resolve_part(part: str, target: str) -> str:
    """Внутренний путь внутри архива относительно текущей части."""
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), target))


def _extra_links(document: str, rels: dict, used: set, where: str) -> list:
    """Внешние связи части, которые не были гиперссылками: картинки, объекты."""
    links = []
    for rel_id, (target, rel_type, external) in rels.items():
        if not external or rel_id in used or rel_type == "hyperlink":
            continue
        label = REL_LABELS.get(rel_type, rel_type)
        links.append(Link(document=document, location=where, text=label,
                          target=target, kind=classify(target)))
    return links


# --- Word --------------------------------------------------------------------

def _word_part(zf: zipfile.ZipFile, document: str, part: str, where: str) -> list:
    root = _read_xml(zf, part)
    if root is None:
        return []
    rels = _rels_of(zf, part)
    links = []
    used = set()
    for number, paragraph in enumerate(root.iter(NS_W + "p"), start=1):
        place = f"{where}, абзац {number}" if where else f"абзац {number}"
        for node in paragraph.iter(NS_W + "hyperlink"):
            rel_id = node.get(NS_R + "id")
            if not rel_id or rel_id not in rels:
                continue
            used.add(rel_id)
            target, _rel_type, external = rels[rel_id]
            if not external:
                continue
            anchor = node.get(NS_W + "anchor") or ""
            full = target + ("#" + anchor if anchor else "")
            links.append(Link(document=document, location=place,
                              text=_text_of(node, NS_W + "t") or "(без текста)",
                              target=full, kind=classify(target)))
        # Поля вида { HYPERLINK "..." } — код поля разрезан на несколько фрагментов.
        code = _text_of(paragraph, NS_W + "instrText")
        for keyword, value in _FIELD_RE.findall(code):
            links.append(Link(document=document, location=place,
                              text=f"поле {keyword.upper()}",
                              target=value.strip(), kind=classify(value)))
    links.extend(_extra_links(document, rels, used, where or "документ"))
    return links


def read_word(path: str, zf: zipfile.ZipFile) -> list:
    """Ссылки из основного текста, колонтитулов, сносок и примечаний."""
    links = _word_part(zf, path, "word/document.xml", "")
    names = {
        "header": "колонтитул",
        "footer": "колонтитул",
        "footnotes": "сноски",
        "endnotes": "сноски",
        "comments": "примечания",
    }
    for entry in zf.namelist():
        if not entry.startswith("word/") or not entry.endswith(".xml"):
            continue
        base = posixpath.basename(entry)
        stem = base[:-4].rstrip("0123456789")
        if stem in names:
            links.extend(_word_part(zf, path, entry, names[stem]))
    return links


# --- Excel -------------------------------------------------------------------

def _shared_strings(zf: zipfile.ZipFile) -> list:
    root = _read_xml(zf, "xl/sharedStrings.xml")
    if root is None:
        return []
    return [_text_of(item, NS_S + "t") for item in root.findall(NS_S + "si")]


def _external_targets(zf: zipfile.ZipFile) -> dict:
    """Номер внешней книги в формулах ([1], [2], ...) -> путь к этой книге."""
    book = _read_xml(zf, "xl/workbook.xml")
    rels = _rels_of(zf, "xl/workbook.xml")
    if book is None:
        return {}
    result = {}
    container = book.find(NS_S + "externalReferences")
    if container is None:
        return {}
    for index, reference in enumerate(container.findall(NS_S + "externalReference"), start=1):
        rel_id = reference.get(NS_R + "id")
        if rel_id not in rels:
            continue
        part = _resolve_part("xl/workbook.xml", rels[rel_id][0])
        for target, _rel_type, external in _rels_of(zf, part).values():
            if external:
                result[index] = target
                break
    return result


def read_excel(path: str, zf: zipfile.ZipFile) -> list:
    book = _read_xml(zf, "xl/workbook.xml")
    if book is None:
        return []
    book_rels = _rels_of(zf, "xl/workbook.xml")
    strings = _shared_strings(zf)
    externals = _external_targets(zf)
    links = []
    seen_external = set()

    sheets = book.find(NS_S + "sheets")
    for sheet in (sheets.findall(NS_S + "sheet") if sheets is not None else []):
        name = sheet.get("name") or "Лист"
        rel_id = sheet.get(NS_R + "id")
        if rel_id not in book_rels:
            continue
        part = _resolve_part("xl/workbook.xml", book_rels[rel_id][0])
        root = _read_xml(zf, part)
        if root is None:
            continue
        rels = _rels_of(zf, part)
        used = set()

        # Текст ячеек нужен, чтобы в отчёте было видно, что за ссылка.
        values = {}
        for cell in root.iter(NS_S + "c"):
            ref = cell.get("r")
            if ref is None:
                continue
            kind = cell.get("t")
            if kind == "inlineStr":
                inline = cell.find(NS_S + "is")
                if inline is not None:
                    values[ref] = _text_of(inline, NS_S + "t")
                continue
            value = cell.find(NS_S + "v")
            if value is None or value.text is None:
                continue
            if kind == "s":
                try:
                    values[ref] = strings[int(value.text)]
                except (ValueError, IndexError):
                    values[ref] = ""
            else:
                values[ref] = value.text

        for node in root.iter(NS_S + "hyperlink"):
            ref = node.get("ref") or "?"
            rel_id = node.get(NS_R + "id")
            location = node.get("location") or ""
            if rel_id and rel_id in rels:
                used.add(rel_id)
                target, _rel_type, external = rels[rel_id]
                if not external:
                    continue
                full = target + ("#" + location if location else "")
            elif location:
                continue  # ссылка внутри этой же книги, ломаться нечему
            else:
                continue
            text = node.get("display") or values.get(ref, "") or "(без текста)"
            links.append(Link(document=path, location=f"{name}!{ref}", text=text,
                              target=full, kind=classify(target)))

        for cell in root.iter(NS_S + "c"):
            formula = cell.find(NS_S + "f")
            if formula is None or not formula.text:
                continue
            ref = cell.get("r") or "?"
            for target in _XL_HYPERLINK_RE.findall(formula.text):
                links.append(Link(document=path, location=f"{name}!{ref}",
                                  text="формула ГИПЕРССЫЛКА", target=target,
                                  kind=classify(target)))
            for index in _EXT_INDEX_RE.findall(formula.text):
                target = externals.get(int(index))
                if not target:
                    continue
                seen_external.add(int(index))
                links.append(Link(document=path, location=f"{name}!{ref}",
                                  text=f"формула на книгу «{book_name(target)}»",
                                  target=target, kind=classify(target)))

        links.extend(_extra_links(path, rels, used, name))

    # Связи, объявленные в книге, но не встреченные ни в одной формуле.
    for index, target in externals.items():
        if index not in seen_external:
            links.append(Link(document=path, location=LOC_WORKBOOK_LINK,
                              text=f"внешняя книга «{book_name(target)}»",
                              target=target, kind=classify(target)))
    links.extend(_extra_links(path, book_rels, set(), "книга"))
    return links


def read(path: str) -> list:
    """Читает документ и возвращает список ссылок. Бросает исключение при сбое."""
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        if "word/document.xml" in names:
            return read_word(path, zf)
        if "xl/workbook.xml" in names:
            return read_excel(path, zf)
    raise ValueError("не похоже на документ Word или Excel")
