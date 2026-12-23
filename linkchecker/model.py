"""Модель данных: одна найденная ссылка, её статус и способ проверки."""

from dataclasses import dataclass, field

# Статусы. Порядок важен: чем больше severity, тем выше строка в отчёте.
ST_OK = "OK"
ST_NOT_FOUND = "НЕ НАЙДЕН"
ST_LOCAL_DRIVE = "ЛОКАЛЬНЫЙ ДИСК"
ST_UNAVAILABLE = "НЕДОСТУПЕН"
ST_OTHER_PROJECT = "ДРУГОЙ ПРОЕКТ"
ST_OUTSIDE = "ВНЕ ПРОЕКТА"
ST_SKIPPED = "ПРОПУЩЕНО"
ST_ERROR = "ОШИБКА ЧТЕНИЯ"

SEVERITY = {
    ST_ERROR: 3,
    ST_NOT_FOUND: 3,
    ST_LOCAL_DRIVE: 3,
    ST_UNAVAILABLE: 2,
    ST_OTHER_PROJECT: 2,
    ST_OUTSIDE: 2,
    ST_SKIPPED: 0,
    ST_OK: 0,
}

# Пояснения статусов — используются и в интерфейсе, и на листе «Сводка».
STATUS_HELP = {
    ST_OK: "Ссылка ведёт внутрь этой же папки проекта, файл на месте.",
    ST_NOT_FOUND: "Путь ведёт внутрь папки проекта, но файла там нет.",
    ST_LOCAL_DRIVE: "Ссылка ведёт на локальный диск компьютера (C:, D:, F:). "
                    "У автора она откроется, у любого коллеги — нет.",
    ST_UNAVAILABLE: "Диск или сетевая папка не ответили: есть файл или нет — "
                    "проверить не удалось.",
    ST_OTHER_PROJECT: "Ссылка ведёт в папку другого проекта. Внутри своего проекта "
                      "таких ссылок быть не должно.",
    ST_OUTSIDE: "Ссылка ведёт вообще за пределы проектов: чужой сервер, старый архив "
                "или рабочий стол. Обычно это след давнего копирования файла.",
    ST_SKIPPED: "Ссылка не проверялась (веб-адрес, почта или закладка внутри документа).",
    ST_ERROR: "Документ не удалось прочитать: повреждён, защищён паролем или занят другой программой.",
}

# Как программа добралась до файла — колонка «Как проверено».
HOW_RELATIVE = "относительный путь"
HOW_AS_IS = "как записано"
HOW_REBASED = "перебазировано на вашу папку проекта"
HOW_NONE = "—"

HOW_HELP = {
    HOW_RELATIVE: "Ссылка записана относительно самого документа — она переносится "
                  "вместе с папкой и не зависит от буквы диска. Самый надёжный вид ссылки.",
    HOW_AS_IS: "Абсолютный путь ссылки совпал с вашим — искать ничего не пришлось.",
    HOW_REBASED: "Ссылка записана чужим абсолютным путём (другая буква диска или "
                 "более длинный путь к папке проекта). Файл найден по одинаковой "
                 "части пути внутри проекта.",
    HOW_NONE: "Файл не искали: ссылка либо не файловая, либо заведомо ведёт мимо проекта.",
}

# Типы ссылок
K_FILE = "файл"
K_WEB = "веб"
K_MAIL = "почта"
K_OTHER = "прочее"


@dataclass
class Link:
    """Одна ссылка, найденная в документе."""

    document: str            # полный путь к документу, в котором нашли ссылку
    location: str            # где именно: «Лист1!A5», «абзац 12», «связь книги»
    text: str                # видимый текст ссылки
    target: str              # как ссылка записана внутри документа
    kind: str = K_FILE       # тип ссылки
    resolved: str = ""       # абсолютный путь после разбора и перебазирования
    how: str = HOW_NONE      # каким способом до файла добрались
    status: str = ST_OK
    detail: str = ""         # причина, если что-то не так
    suggestion: str = ""     # найденный в проекте файл с таким же именем

    @property
    def severity(self) -> int:
        return SEVERITY.get(self.status, 0)

    @property
    def is_problem(self) -> bool:
        return self.severity >= 2


@dataclass
class ScanStats:
    """Итоги сканирования для строки состояния и листа «Сводка»."""

    files_total: int = 0
    files_scanned: int = 0
    files_failed: int = 0
    links_total: int = 0
    project_root: str = ""    # папка проекта, от которой считались ссылки
    scan_folder: str = ""     # что именно выбрал пользователь
    by_status: dict = field(default_factory=dict)
    by_how: dict = field(default_factory=dict)

    def count(self, status: str, how: str = "") -> None:
        self.by_status[status] = self.by_status.get(status, 0) + 1
        if how:
            self.by_how[how] = self.by_how.get(how, 0) + 1
