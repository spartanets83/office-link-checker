"""Окно программы: выбор папки, ход проверки, таблица результатов."""

import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from . import report, scan, winpath
from .model import (HOW_HELP, HOW_NONE, ST_ERROR, ST_LOCAL_DRIVE, ST_NOT_FOUND, ST_OK,
                    ST_OTHER_PROJECT, ST_OUTSIDE, ST_SKIPPED, ST_UNAVAILABLE,
                    STATUS_HELP)

TITLE = "Проверка ссылок в документах Word и Excel"

ROW_COLORS = {
    ST_NOT_FOUND: "#F8CBCB",
    ST_LOCAL_DRIVE: "#F8CBCB",
    ST_ERROR: "#F8CBCB",
    ST_UNAVAILABLE: "#FBDDB0",
    ST_OTHER_PROJECT: "#FBDDB0",
    ST_OUTSIDE: "#FDF0C0",
    ST_OK: "#DFF0D8",
    ST_SKIPPED: "#EFEFEF",
}

COUNTER_ORDER = (ST_NOT_FOUND, ST_LOCAL_DRIVE, ST_OTHER_PROJECT, ST_OUTSIDE,
                 ST_UNAVAILABLE, ST_OK, ST_SKIPPED, ST_ERROR)

COLUMNS = [
    ("document", "Документ", 200),
    ("location", "Где", 110),
    ("text", "Текст ссылки", 170),
    ("target", "Ссылка", 260),
    ("how", "Как проверено", 150),
    ("status", "Статус", 130),
    ("detail", "Причина", 320),
]


def open_in_explorer(path: str) -> None:
    """Открывает файл или показывает его в проводнике средствами системы."""
    try:
        if sys.platform.startswith("win"):
            if os.path.isdir(path):
                os.startfile(path)
            else:
                subprocess.Popen(["explorer", "/select,", os.path.normpath(path)])
        elif sys.platform == "darwin":
            subprocess.Popen(["open", "-R", path])
        else:
            subprocess.Popen(["xdg-open", os.path.dirname(path) or path])
    except Exception as exc:
        messagebox.showerror(TITLE, f"Не удалось открыть:\n{exc}")


class Application(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(TITLE)
        self.geometry("1200x700")
        self.minsize(900, 500)

        self.folder = tk.StringVar()
        self.project_root = tk.StringVar()
        self.project_note = tk.StringVar(value="")
        self.recursive = tk.BooleanVar(value=True)
        self.legacy = tk.BooleanVar(value=True)
        self.only_problems = tk.BooleanVar(value=True)
        self.status_text = tk.StringVar(value="Выберите папку и нажмите «Проверить».")

        self.links = []
        self.stats = None
        self.warnings = []
        self.queue = queue.Queue()
        self.worker = None
        self.stop_flag = threading.Event()

        self._build()
        self.after(100, self._drain_queue)

    # -- построение окна -----------------------------------------------------
    def _build(self) -> None:
        top = ttk.Frame(self, padding=(10, 10, 10, 4))
        top.pack(fill="x")
        ttk.Label(top, text="Папка:").pack(side="left")
        entry = ttk.Entry(top, textvariable=self.folder)
        entry.pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(top, text="Выбрать папку…", command=self.choose_folder).pack(side="left")

        project = ttk.Frame(self, padding=(10, 0, 10, 0))
        project.pack(fill="x")
        ttk.Label(project, text="Папка проекта:").pack(side="left")
        ttk.Entry(project, textvariable=self.project_root).pack(
            side="left", fill="x", expand=True, padx=6)
        ttk.Button(project, text="Изменить…", command=self.choose_project).pack(side="left")
        ttk.Label(self, textvariable=self.project_note, foreground="#555555",
                  padding=(10, 2, 10, 6)).pack(anchor="w")

        options = ttk.Frame(self, padding=(10, 0, 10, 6))
        options.pack(fill="x")
        ttk.Checkbutton(options, text="включая подпапки",
                        variable=self.recursive).pack(side="left")
        ttk.Checkbutton(options, text="читать старые .doc и .xls (нужен Microsoft Office)",
                        variable=self.legacy).pack(side="left", padx=14)
        self.start_button = ttk.Button(options, text="Проверить", command=self.start)
        self.start_button.pack(side="right")
        self.stop_button = ttk.Button(options, text="Остановить", command=self.stop,
                                      state="disabled")
        self.stop_button.pack(side="right", padx=6)

        progress_row = ttk.Frame(self, padding=(10, 0, 10, 6))
        progress_row.pack(fill="x")
        self.progress = ttk.Progressbar(progress_row, mode="determinate")
        self.progress.pack(fill="x")
        ttk.Label(progress_row, textvariable=self.status_text).pack(anchor="w", pady=(4, 0))

        filters = ttk.Frame(self, padding=(10, 0, 10, 4))
        filters.pack(fill="x")
        ttk.Checkbutton(filters, text="показывать только проблемные",
                        variable=self.only_problems,
                        command=self.refresh_table).pack(side="left")
        self.counters = ttk.Label(filters, text="")
        self.counters.pack(side="left", padx=16)
        self.save_button = ttk.Button(filters, text="Сохранить отчёт в Excel…",
                                      command=self.save_report, state="disabled")
        self.save_button.pack(side="right")

        table = ttk.Frame(self, padding=(10, 0, 10, 4))
        table.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(table, columns=[c[0] for c in COLUMNS], show="headings")
        for key, title, width in COLUMNS:
            self.tree.heading(key, text=title)
            self.tree.column(key, width=width, anchor="w", stretch=True)
        vertical = ttk.Scrollbar(table, orient="vertical", command=self.tree.yview)
        horizontal = ttk.Scrollbar(table, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vertical.grid(row=0, column=1, sticky="ns")
        horizontal.grid(row=1, column=0, sticky="ew")
        table.rowconfigure(0, weight=1)
        table.columnconfigure(0, weight=1)
        for status, color in ROW_COLORS.items():
            self.tree.tag_configure(status, background=color)
        self.tree.bind("<<TreeviewSelect>>", self.show_details)
        self.tree.bind("<Double-1>", self.open_document)

        details = ttk.LabelFrame(self, text="Подробности выбранной строки", padding=6)
        details.pack(fill="x", padx=10, pady=(0, 10))
        self.details = tk.Text(details, height=8, wrap="word")
        self.details.configure(state="disabled")
        self.details.pack(fill="x")

    # -- действия ------------------------------------------------------------
    def choose_folder(self) -> None:
        chosen = filedialog.askdirectory(
            title="Выберите папку с документами (обычно РД)")
        if chosen:
            self.folder.set(os.path.normpath(chosen))
            self.detect_project()

    def choose_project(self) -> None:
        start = self.project_root.get().strip() or self.folder.get().strip()
        chosen = filedialog.askdirectory(
            title="Укажите папку проекта", initialdir=start or None)
        if chosen:
            self.project_root.set(os.path.normpath(chosen))
            self.describe_project()

    def detect_project(self) -> None:
        """Ищет папку проекта вверх от выбранной папки и показывает результат."""
        folder = self.folder.get().strip()
        if not folder or not os.path.isdir(folder):
            return
        found = winpath.find_project_root(folder)
        self.project_root.set(found or os.path.normpath(folder))
        self.describe_project(auto=not found)

    def describe_project(self, auto: bool = False) -> None:
        """Подписывает под полем, по каким подпапкам папка проекта опознана."""
        root = self.project_root.get().strip()
        if not root or not os.path.isdir(root):
            self.project_note.set("")
            return
        found = winpath.project_subfolders(root)
        if found:
            self.project_note.set(
                "Ссылки считаются от этой папки. Найдены подпапки: " + ", ".join(found))
        elif auto:
            self.project_note.set(
                "Стандартных подпапок (" + ", ".join(winpath.PROJECT_FOLDERS) + ") рядом "
                "не нашлось — за папку проекта принята сама выбранная папка. "
                "Если это не так, укажите её кнопкой «Изменить…».")
        else:
            self.project_note.set(
                "Внимание: стандартных подпапок проекта в этой папке нет.")

    def start(self) -> None:
        folder = self.folder.get().strip()
        if not folder or not os.path.isdir(folder):
            messagebox.showwarning(TITLE, "Сначала выберите существующую папку.")
            return
        if self.worker is not None and self.worker.is_alive():
            return
        if not self.project_root.get().strip():
            self.detect_project()
        project = self.project_root.get().strip()
        if project and not os.path.isdir(project):
            messagebox.showwarning(TITLE, "Папка проекта не существует:\n" + project)
            return
        self.links, self.stats, self.warnings = [], None, []
        self.tree.delete(*self.tree.get_children())
        self.progress.configure(value=0, maximum=100)
        self.status_text.set("Ищу документы…")
        self.start_button.configure(state="disabled")
        self.stop_button.configure(state="normal")
        self.save_button.configure(state="disabled")
        self.stop_flag.clear()
        # Настройки читаем здесь: переменные Tk доступны только главному потоку.
        options = (folder, self.recursive.get(), self.legacy.get(), project)
        self.worker = threading.Thread(target=self._run, args=options, daemon=True)
        self.worker.start()

    def stop(self) -> None:
        self.stop_flag.set()
        self.status_text.set("Останавливаю…")

    def _run(self, folder: str, recursive: bool, legacy: bool, project: str) -> None:
        def progress(done, total, path):
            self.queue.put(("progress", (done, total, path)))

        def stage(text):
            self.queue.put(("stage", text))

        try:
            links, stats, warnings = scan.scan(
                folder,
                recursive=recursive,
                legacy=legacy,
                progress=progress,
                stop=self.stop_flag.is_set,
                project_root=project or None,
                stage=stage,
            )
            self.queue.put(("done", (links, stats, warnings)))
        except Exception as exc:
            self.queue.put(("failed", str(exc)))

    def _drain_queue(self) -> None:
        try:
            while True:
                kind, payload = self.queue.get_nowait()
                if kind == "stage":
                    self.status_text.set(payload)
                elif kind == "progress":
                    done, total, path = payload
                    self.progress.configure(maximum=max(total, 1), value=done)
                    self.status_text.set(f"Читаю {done} из {total}: {os.path.basename(path)}")
                elif kind == "done":
                    self._finish(*payload)
                elif kind == "failed":
                    self._fail(payload)
        except queue.Empty:
            pass
        self.after(100, self._drain_queue)

    def _finish(self, links, stats, warnings) -> None:
        self.links, self.stats, self.warnings = links, stats, warnings
        self.start_button.configure(state="normal")
        self.stop_button.configure(state="disabled")
        self.save_button.configure(state="normal" if links else "disabled")
        self.progress.configure(value=self.progress["maximum"])
        problems = sum(1 for link in links if link.is_problem)
        if stats.project_root:
            self.project_root.set(stats.project_root)
            self.describe_project()
        self.status_text.set(
            f"Готово. Документов: {stats.files_scanned} из {stats.files_total}, "
            f"ссылок: {stats.links_total}, проблемных: {problems}. "
            f"Ссылки считались от папки проекта {stats.project_root}")
        self.refresh_table()
        if warnings:
            messagebox.showwarning(TITLE, "\n".join(warnings))

    def _fail(self, message: str) -> None:
        self.start_button.configure(state="normal")
        self.stop_button.configure(state="disabled")
        self.status_text.set("Сканирование прервано ошибкой.")
        messagebox.showerror(TITLE, f"Не удалось выполнить проверку:\n{message}")

    def refresh_table(self) -> None:
        self.tree.delete(*self.tree.get_children())
        shown = 0
        for index, link in enumerate(self.links):
            if self.only_problems.get() and not link.is_problem:
                continue
            self.tree.insert(
                "", "end", iid=str(index), tags=(link.status,),
                values=(os.path.basename(link.document), link.location, link.text,
                        link.target, link.how, link.status, link.detail))
            shown += 1
        counts = self.stats.by_status if self.stats else {}
        parts = [f"{status}: {counts.get(status, 0)}"
                 for status in COUNTER_ORDER if counts.get(status)]
        self.counters.configure(text=f"Показано строк: {shown}   " + "   ".join(parts))

    def _selected_link(self):
        selection = self.tree.selection()
        if not selection:
            return None
        return self.links[int(selection[0])]

    def show_details(self, _event=None) -> None:
        link = self._selected_link()
        self.details.configure(state="normal")
        self.details.delete("1.0", "end")
        if link is not None:
            lines = [
                f"Документ: {link.document}",
                f"Где: {link.location}      Тип ссылки: {link.kind}",
                f"Ссылка в документе: {link.target}",
                f"Проверенный путь: {link.resolved or '—'}",
                f"Статус: {link.status} — {STATUS_HELP.get(link.status, '')}",
            ]
            if link.how != HOW_NONE:
                lines.insert(4, f"Как проверено: {link.how} — {HOW_HELP[link.how]}")
            if link.detail:
                lines.append(f"Причина: {link.detail}")
            if link.suggestion:
                lines.append(f"Возможное совпадение в папке проекта: {link.suggestion}")
            lines.append("Двойной щелчок по строке открывает документ в проводнике.")
            self.details.insert("1.0", "\n".join(lines))
        self.details.configure(state="disabled")

    def open_document(self, _event=None) -> None:
        link = self._selected_link()
        if link is not None:
            open_in_explorer(link.document)

    def save_report(self) -> None:
        if not self.links:
            return
        folder = self.folder.get().strip()
        path = filedialog.asksaveasfilename(
            title="Сохранить отчёт",
            defaultextension=".xlsx",
            initialfile=report.default_name(folder),
            filetypes=[("Книга Excel", "*.xlsx")])
        if not path:
            return
        try:
            report.save(path, self.links, self.stats, folder, self.warnings)
        except Exception as exc:
            messagebox.showerror(TITLE, f"Не удалось сохранить отчёт:\n{exc}")
            return
        if messagebox.askyesno(TITLE, f"Отчёт сохранён:\n{path}\n\nОткрыть его?"):
            try:
                if sys.platform.startswith("win"):
                    os.startfile(path)
                else:
                    subprocess.Popen(["xdg-open", path])
            except Exception as exc:
                messagebox.showerror(TITLE, f"Не удалось открыть отчёт:\n{exc}")


def run() -> None:
    Application().mainloop()
