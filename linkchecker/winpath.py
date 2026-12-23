"""Разбор Windows-путей, папка проекта и проверка доступности файлов.

Разбор путей всегда делается через ntpath, чтобы логика вела себя одинаково
независимо от того, где запущен код. Само обращение к диску идёт через os.path.

Главная особенность: один и тот же проект у разных сотрудников лежит по разным
абсолютным путям — у кого-то V:\\Личные папки департаментов\\...\\2025\\Проект\\2,
у кого-то просто V:\\2025\\Проект\\2. Совпадает только хвост пути, поэтому
ссылки не сравниваются буквально, а «перебазируются» на папку проекта
этого компьютера — см. find_project_root и rebase.
"""

import ntpath
import os
import re
import sys
import threading
from urllib.parse import unquote, urlsplit

IS_WINDOWS = sys.platform.startswith("win")

# Сколько ждём ответа от диска или сетевой папки, прежде чем считать её недоступной.
ACCESS_TIMEOUT = 5.0

_UNC_RE = re.compile(r"^\\\\[^\\/]+\\[^\\/]+")
_DRIVE_RE = re.compile(r"^[A-Za-z]:[\\/]")


def from_document_target(target: str) -> str:
    """Приводит ссылку из документа к обычному Windows-пути.

    В документах путь может быть записан как file:///C:/Папка/файл.xlsx,
    с процентными кодами (%20 вместо пробела) и с прямыми слэшами.
    """
    value = (target or "").strip()
    if not value:
        return ""
    if value.lower().startswith("file:"):
        parts = urlsplit(value)
        path = unquote(parts.path)
        if parts.netloc:
            # file://server/share/file.xlsx — это UNC-путь
            path = "//" + parts.netloc + path
        path = path.lstrip("/") if _DRIVE_RE.match(path.lstrip("/")) else path
    else:
        path = unquote(value) if "%" in value else value
    path = path.replace("/", "\\")
    if path.startswith("\\\\"):
        # Изредка путь сохраняется с лишними слэшами в начале.
        path = "\\\\" + path.lstrip("\\")
    return path


def strip_anchor(path: str) -> str:
    """Убирает якорь: ссылка вида «книга.xlsx#Лист1!A1» указывает на книгу."""
    head, sep, _tail = path.partition("#")
    return head if sep and head else path


def is_absolute(path: str) -> bool:
    return bool(_UNC_RE.match(path) or _DRIVE_RE.match(path))


def resolve(target_path: str, document_path: str) -> str:
    """Делает из ссылки абсолютный путь: относительные считаются от документа."""
    if not target_path:
        return ""
    if is_absolute(target_path):
        return ntpath.normpath(target_path)
    base = ntpath.dirname(document_path)
    return ntpath.normpath(ntpath.join(base, target_path))


def root_of(path: str) -> str:
    """Корень пути: «\\\\server\\share» для сетевого, «C:\\» для локального."""
    unc = _UNC_RE.match(path)
    if unc:
        return unc.group(0)
    if _DRIVE_RE.match(path):
        return path[:2].upper() + "\\"
    return ""


def is_unc(path: str) -> bool:
    return bool(_UNC_RE.match(path))


_mapped_cache: dict = {}


def mapped_target(drive_root: str):
    """Для буквы подключённого сетевого диска возвращает её UNC-адрес.

    Z:\\ , подключённый к \\\\server\\share, должен считаться сетевым, а не локальным.
    Вне Windows всегда None.
    """
    if not IS_WINDOWS or not _DRIVE_RE.match(drive_root):
        return None
    letter = drive_root[:2].upper()
    if letter in _mapped_cache:
        return _mapped_cache[letter]
    result = None
    try:
        import ctypes
        from ctypes import wintypes

        buf_len = wintypes.DWORD(1024)
        buf = ctypes.create_unicode_buffer(1024)
        rc = ctypes.windll.mpr.WNetGetConnectionW(letter, buf, ctypes.byref(buf_len))
        if rc == 0:
            result = buf.value
    except Exception:
        result = None
    _mapped_cache[letter] = result
    return result


def is_network_root(root: str) -> bool:
    """Сетевой ли корень: UNC-путь или буква подключённого сетевого диска."""
    if not root:
        return False
    if is_unc(root):
        return True
    return mapped_target(root) is not None


def canonical_root(root: str) -> str:
    """Общий вид корня: подключённый диск сводится к своему UNC-адресу.

    Нужно, чтобы Z:\\Отчёты и \\\\server\\share\\Отчёты не считались разными местами.
    """
    if not root:
        return ""
    target = mapped_target(root)
    if target:
        return target.rstrip("\\").lower()
    return root.rstrip("\\").lower()


# --- Папка проекта -----------------------------------------------------------
#
# Проект всегда устроен одинаково: папка проекта, а внутри неё — !Регистры, ИД,
# Переписка, ПО и РД. Проверяют обычно папку РД, но ссылки из неё законно ведут
# в соседние ИД и ПО, поэтому точкой отсчёта служит папка проекта, а не то,
# что выбрал пользователь.

PROJECT_FOLDERS = ("!Регистры", "ИД", "Переписка", "ПО", "РД")

# Сколько стандартных подпапок должно найтись, чтобы признать папку проектом.
PROJECT_MATCH_MIN = 2

# Насколько высоко подниматься от выбранной папки в поисках папки проекта.
PROJECT_SEARCH_DEPTH = 6


def fold(name: str) -> str:
    """Имя папки в виде для сравнения: без регистра и без ведущего «!».

    «!Регистры», «Регистры» и «! регистры» — одна и та же папка.
    """
    return (name or "").strip().lstrip("!").strip().lower()


PROJECT_KEYS = frozenset(fold(name) for name in PROJECT_FOLDERS)


def segments(path: str) -> list:
    r"""Путь по частям без корня: \\srv\share\2025\Проект -> ['2025', 'Проект']."""
    if not path:
        return []
    rest = path[len(root_of(path)):]
    return [part for part in rest.replace("/", "\\").split("\\") if part]


def project_markers(path: str) -> set:
    """Какие стандартные подпапки проекта встречаются в самом пути."""
    return {part for part in (fold(item) for item in segments(path)) if part in PROJECT_KEYS}


def find_project_root(folder: str) -> str:
    """Поднимается от выбранной папки, пока не найдёт папку проекта.

    Папкой проекта считается та, внутри которой лежат хотя бы две стандартные
    подпапки. Если такой не нашлось, возвращается пустая строка — тогда точкой
    отсчёта останется сама выбранная папка.
    """
    current = ntpath.normpath(folder or "")
    for _ in range(PROJECT_SEARCH_DEPTH):
        if not current or not segments(current):
            break
        if len(project_subfolders(current)) >= PROJECT_MATCH_MIN:
            return current
        parent = ntpath.dirname(current.rstrip("\\"))
        if not parent or parent == current:
            break
        current = parent
    return ""


def project_subfolders(folder: str) -> list:
    """Стандартные подпапки проекта, реально существующие внутри папки."""
    try:
        names = os.listdir(folder)
    except OSError:
        return []
    found = []
    for name in names:
        if fold(name) in PROJECT_KEYS and os.path.isdir(os.path.join(folder, name)):
            found.append(name)
    found.sort(key=str.lower)
    return found


def rebase(target_path: str, project_root: str) -> str:
    """Переносит чужой абсолютный путь на папку проекта этого компьютера.

    Ищет в ссылке самый длинный хвост папки проекта и приклеивает всё, что
    идёт после него, к нашей папке проекта. Так
    V:\\Личные папки департаментов\\...\\2025\\Проект\\2\\ИД\\20\\акт.pdf
    и  V:\\2025\\Проект\\2\\ИД\\20\\акт.pdf  оказываются одним и тем же файлом.

    Возвращает путь или пустую строку, если ссылка ведёт мимо проекта.
    """
    if not target_path or not project_root:
        return ""
    anchor = segments(project_root)
    link = segments(target_path)
    if not anchor or not link:
        return ""
    anchor_folded = [fold(item) for item in anchor]
    link_folded = [fold(item) for item in link]

    for length in range(len(anchor_folded), 0, -1):
        needle = anchor_folded[-length:]
        # Хвост из одних цифр («2», «2025\2») совпадёт с чем угодно — не годится.
        if all(part.isdigit() for part in needle):
            continue
        for start in range(len(link_folded) - length + 1):
            if link_folded[start:start + length] == needle:
                tail = link[start + length:]
                return ntpath.normpath(ntpath.join(project_root, *tail)) if tail \
                    else ntpath.normpath(project_root)
    return ""


def is_inside(path: str, folder: str) -> bool:
    """Лежит ли путь внутри папки (или совпадает с ней)."""
    if not path or not folder:
        return False
    base = ntpath.normpath(folder).rstrip("\\").lower()
    value = ntpath.normpath(path).rstrip("\\").lower()
    return value == base or value.startswith(base + "\\")


def is_local_drive(root: str, project_root: str = "") -> bool:
    """Локальный ли диск: буква, не подключённая к сети и не диск самого проекта.

    Диск проекта исключается на случай, когда проект целиком скопировали
    на локальный диск — тогда ссылка на этот же диск не ошибка.
    """
    if not root or is_unc(root):
        return False
    if is_network_root(root):
        return False
    if project_root and canonical_root(root_of(project_root)) == canonical_root(root):
        return False
    return bool(_DRIVE_RE.match(root))


# --- Обращение к диску -------------------------------------------------------
#
# Мёртвая сетевая папка отвечает не отказом, а долгой паузой. Поэтому каждая
# проверка идёт в отдельном потоке с таймаутом, а результат кэшируется: если
# сервер не ответил один раз, остальные пятьсот ссылок на него не ждут снова.

_exists_cache: dict = {}
_root_cache: dict = {}
_lock = threading.Lock()


def _call_with_timeout(func, timeout: float):
    """Выполняет func в отдельном потоке. Вернёт (успех, результат)."""
    box = {}

    def runner():
        try:
            box["value"] = func()
        except Exception as exc:  # нет прав, отказ сети и т.п.
            box["error"] = exc

    thread = threading.Thread(target=runner, daemon=True)
    thread.start()
    thread.join(timeout)
    if thread.is_alive():
        return False, None          # поток завис на недоступном пути
    if "error" in box:
        return False, box["error"]
    return True, box.get("value")


def root_available(root: str, timeout: float = ACCESS_TIMEOUT) -> bool:
    """Отвечает ли диск или сетевая папка. Результат кэшируется на весь сеанс."""
    if not root:
        return True
    key = root.lower()
    with _lock:
        if key in _root_cache:
            return _root_cache[key]
    ok, value = _call_with_timeout(lambda: os.path.isdir(root), timeout)
    available = bool(ok and value)
    with _lock:
        _root_cache[key] = available
    return available


def path_exists(path: str, timeout: float = ACCESS_TIMEOUT):
    """Проверяет наличие файла или папки.

    Возвращает True, False или None, если путь не ответил за отведённое время.
    """
    if not path:
        return False
    key = path.lower()
    with _lock:
        if key in _exists_cache:
            return _exists_cache[key]
    ok, value = _call_with_timeout(lambda: os.path.exists(path), timeout)
    result = bool(value) if ok else None
    with _lock:
        _exists_cache[key] = result
    return result


def reset_cache() -> None:
    """Сбрасывает кэш перед новым сканированием — сеть могла появиться."""
    with _lock:
        _exists_cache.clear()
        _root_cache.clear()
        _mapped_cache.clear()
