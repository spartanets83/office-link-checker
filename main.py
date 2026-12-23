"""Проверка ссылок в документах Word и Excel.

Без аргументов открывается окно программы. Если передать путь к папке,
проверка выполнится в консоли и отчёт сохранится рядом:

    LinkChecker.exe "\\\\server\\share\\Документы" --out "C:\\Отчёты\\проверка.xlsx"
"""

import argparse
import os
import sys
import traceback


def _log_crash(error: BaseException) -> str:
    """Собранная программа не показывает консоль, поэтому пишем сбой в файл."""
    folder = os.path.dirname(sys.executable if getattr(sys, "frozen", False) else __file__)
    path = os.path.join(folder, "ошибка.log")
    try:
        with open(path, "w", encoding="utf-8") as handle:
            traceback.print_exception(type(error), error, error.__traceback__, file=handle)
    except Exception:
        return ""
    return path


def run_console(folder: str, out: str, recursive: bool, legacy: bool,
                project: str = "") -> int:
    from linkchecker import report, scan

    # У собранной оконной программы потоков вывода нет вовсе: печатать некуда,
    # но отчёт всё равно должен сохраниться.
    if sys.stdout is None:
        sys.stdout = open(os.devnull, "w", encoding="utf-8")
    if sys.stderr is None:
        sys.stderr = sys.stdout

    # Консоль Windows не всегда умеет кириллицу: пусть лучше потеряется символ,
    # чем упадёт вся проверка.
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(errors="replace")
            except (ValueError, OSError):
                pass

    if not os.path.isdir(folder):
        print(f"Папка не найдена: {folder}")
        return 2

    if project and not os.path.isdir(project):
        print(f"Папка проекта не найдена: {project}")
        return 2

    def progress(done, total, path):
        print(f"[{done}/{total}] {os.path.basename(path)}")

    links, stats, warnings = scan.scan(folder, recursive=recursive, legacy=legacy,
                                       progress=progress, project_root=project or None,
                                       stage=print)
    for message in warnings:
        print(message)
    problems = [link for link in links if link.is_problem]
    print(f"\nПапка проекта: {stats.project_root}")
    print(f"Документов прочитано: {stats.files_scanned} из {stats.files_total}")
    print(f"Ссылок найдено: {stats.links_total}, проблемных: {len(problems)}")
    for status, count in sorted(stats.by_status.items()):
        print(f"  {status}: {count}")
    for link in problems:
        print(f"\n  {link.document}\n    {link.location} | {link.target}"
              f"\n    {link.status} ({link.how}): {link.detail}")
        if link.suggestion:
            print(f"    возможное совпадение: {link.suggestion}")

    destination = out or os.path.join(folder, report.default_name(folder))
    report.save(destination, links, stats, folder, warnings)
    print(f"\nОтчёт сохранён: {destination}")
    return 1 if problems else 0


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Поиск нерабочих ссылок в документах Word и Excel")
    parser.add_argument("folder", nargs="?", help="папка для проверки")
    parser.add_argument("--out", help="куда сохранить отчёт .xlsx")
    parser.add_argument("--project", default="",
                        help="папка проекта; по умолчанию определяется сама "
                             "по подпапкам !Регистры, ИД, Переписка, ПО, РД")
    parser.add_argument("--no-subfolders", action="store_true", help="не заходить в подпапки")
    parser.add_argument("--no-legacy", action="store_true",
                        help="не читать старые .doc и .xls")
    args = parser.parse_args()

    if args.folder:
        return run_console(args.folder, args.out,
                           recursive=not args.no_subfolders, legacy=not args.no_legacy,
                           project=args.project)

    from linkchecker.gui import run
    run()
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except SystemExit:
        raise
    except BaseException as error:           # noqa: BLE001 - показать сбой пользователю
        log = _log_crash(error)
        try:
            from tkinter import messagebox
            messagebox.showerror("Проверка ссылок",
                                 f"Программа завершилась с ошибкой:\n{error}\n\n"
                                 f"Подробности: {log or 'не удалось записать файл'}")
        except Exception:
            traceback.print_exc()
        sys.exit(1)
