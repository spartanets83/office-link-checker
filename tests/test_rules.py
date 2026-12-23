"""Самопроверка логики статусов: подменяем обращения к диску на выдуманную сеть.

Проверяется главное: один и тот же файл, записанный чужим абсолютным путём
(другая буква диска, более длинный путь к папке проекта), должен опознаваться
как свой, а всё, что ведёт мимо проекта, — как ошибка.

Запуск:  python tests/test_rules.py
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from linkchecker import scan, winpath
from linkchecker.model import (HOW_AS_IS, HOW_REBASED, HOW_RELATIVE, K_FILE,
                               ST_LOCAL_DRIVE, ST_NOT_FOUND, ST_OK,
                               ST_OTHER_PROJECT, ST_OUTSIDE, ST_SKIPPED,
                               ST_UNAVAILABLE, Link)
from linkchecker.ooxml import classify

# Выдуманный компьютер. Проект лежит коротким путём: V:\2025\Ромашка-Мед\2
PROJECT = r"V:\2025\Ромашка-Мед\2"
DOCUMENT = PROJECT + r"\РД\1\свод.xlsx"

# Тот же проект у коллеги смонтирован длинным путём — ссылки из его файлов
# приходят вот в таком виде.
FOREIGN = (r"V:\Личные папки департаментов\Отдел документов"
           r"\! ОБЩАЯ ПАПКА ДЕПАРТАМЕНТА\2025\Ромашка-Мед\2")

EXISTING = {
    (PROJECT + r"\РД\1\свод.xlsx").lower(),
    (PROJECT + r"\РД\1\расчёт.xlsx").lower(),
    (PROJECT + r"\ИД\20\акт.pdf").lower(),
    (PROJECT + r"\ПО\политика.docx").lower(),
    (PROJECT + r"\Переписка\письмо.docx").lower(),
    r"c:\работа\акт.pdf",
    r"v:\2025\Василёк-Мед\1\ИД\акт.pdf".lower(),
}
ALIVE_ROOTS = {"V:\\", "C:\\", r"\\srv01\share"}


def install_fake_windows():
    winpath.reset_cache()
    winpath.path_exists = lambda path, timeout=0: path.lower() in EXISTING
    winpath.root_available = lambda root, timeout=0: root.lower() in {
        item.lower() for item in ALIVE_ROOTS}
    winpath.mapped_target = lambda root: None
    # Папка проекта на V:, поэтому V: сетевым считать не нужно: is_local_drive
    # и без того исключает диск самого проекта.


CASES = [
    # (описание, ссылка, ожидаемый статус, ожидаемый способ проверки)
    ("относительная ссылка в соседнюю папку проекта",
     r"..\..\ИД\20\акт.pdf", ST_OK, HOW_RELATIVE),
    ("абсолютная ссылка с нашим же путём",
     PROJECT + r"\ПО\политика.docx", ST_OK, HOW_AS_IS),
    ("длинный путь коллеги — тот же файл проекта",
     FOREIGN + r"\ИД\20\акт.pdf", ST_OK, HOW_REBASED),
    ("другая буква диска у коллеги — тот же файл проекта",
     r"W:\2025\Ромашка-Мед\2\Переписка\письмо.docx", ST_OK, HOW_REBASED),
    ("сетевой адрес вместо буквы диска — тот же файл проекта",
     r"\\srv01\share\2025\Ромашка-Мед\2\РД\1\расчёт.xlsx", ST_OK, HOW_REBASED),
    ("внутри проекта файла нет",
     PROJECT + r"\ИД\20\пропал.pdf", ST_NOT_FOUND, HOW_AS_IS),
    ("длинный путь коллеги, а файла в проекте нет",
     FOREIGN + r"\ИД\20\пропал.pdf", ST_NOT_FOUND, HOW_REBASED),
    ("ссылка на локальный диск — ошибка, даже если файл там есть",
     r"C:\Работа\акт.pdf", ST_LOCAL_DRIVE, None),
    ("ссылка на локальный диск, которого тут нет",
     r"D:\Обмен\акт.pdf", ST_LOCAL_DRIVE, None),
    ("ссылка в другой проект",
     r"V:\2025\Василёк-Мед\1\ИД\акт.pdf", ST_OTHER_PROJECT, None),
    ("старая связь Excel на давно умерший сервер",
     r"\\Le-share.energo.ru\audit\Documents and Settings\All Users\Documents"
     r"\aws\Engagements\Jensen Group\A5_SRD_12m2006 WP v1.xls", ST_OUTSIDE, None),
    ("относительная ссылка, вылезшая за пределы проекта",
     r"..\..\..\..\Архив\старое.xlsx", ST_OUTSIDE, None),
    ("ссылка с file:/// и процентными кодами",
     "file:///V:/2025/%D0%A0%D0%BE%D0%BC%D0%B0%D1%88%D0%BA%D0%B0-%D0%9C%D0%B5%D0%B4/2/"
     "%D0%98%D0%94/20/%D0%B0%D0%BA%D1%82.pdf", ST_OK, HOW_AS_IS),
    ("якорь на лист не мешает найти книгу",
     PROJECT + r"\РД\1\расчёт.xlsx#Лист1!A1", ST_OK, HOW_AS_IS),
    ("веб-ссылка не проверяется", "https://example.com", ST_SKIPPED, None),
]


def main() -> int:
    install_fake_windows()
    index = {"акт.pdf": [PROJECT + r"\ИД\20\акт.pdf"]}
    failures = 0

    for description, target, expected, expected_how in CASES:
        link = Link(document=DOCUMENT, location="—", text="—", target=target,
                    kind=classify(target))
        scan.check_link(link, index, PROJECT)
        bad = link.status != expected or (expected_how and link.how != expected_how)
        failures += bool(bad)
        print(f"[{'СБОЙ' if bad else 'OK  '}] {description}\n"
              f"       ожидалось {expected}, получено {link.status} ({link.how})\n"
              f"       {link.detail or 'без замечаний'}")

    # Недоступный корень внутри проекта — отдельный случай.
    winpath.root_available = lambda root, timeout=0: False
    link = Link(document=DOCUMENT, location="—", text="—",
                target=PROJECT + r"\ИД\20\акт.pdf", kind=K_FILE)
    scan.check_link(link, index, PROJECT)
    if link.status != ST_UNAVAILABLE:
        failures += 1
        print(f"[СБОЙ] недоступный диск проекта дал {link.status}, а не {ST_UNAVAILABLE}")
    else:
        print("[OK  ] недоступный диск проекта даёт НЕДОСТУПЕН")
    winpath.root_available = lambda root, timeout=0: root.lower() in {
        item.lower() for item in ALIVE_ROOTS}

    # Подсказка по имени файла должна находить файл в проекте.
    lost = Link(document=DOCUMENT, location="—", text="—",
                target=r"C:\Старое\акт.pdf", kind=K_FILE)
    scan.check_link(lost, index, PROJECT)
    if lost.suggestion != PROJECT + r"\ИД\20\акт.pdf":
        failures += 1
        print("[СБОЙ] подсказка по имени файла не сработала")
    else:
        print("[OK  ] подсказка по имени файла нашла файл в проекте")

    print("\nВсе проверки пройдены." if not failures else f"\nПровалено проверок: {failures}")
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
