"""Чтение старых форматов .doc и .xls через установленный Microsoft Office.

Word и Excel запускаются один раз на всё сканирование в невидимом режиме,
файлы открываются только для чтения и без обновления связей — документы
не изменяются. Если Office не установлен, модуль сообщает об этом и
старые файлы просто пропускаются.
"""

from .model import Link
from .ooxml import _FIELD_RE, classify

# Константы Office, чтобы не тянуть генерацию типов.
WD_ACTIVE_END_PAGE = 3       # wdActiveEndPageNumber
XL_EXCEL_LINKS = 1           # xlExcelLinks


class OfficeUnavailable(Exception):
    """Microsoft Office не установлен или не запускается."""


class LegacyReader:
    """Общий сеанс Word и Excel на всё сканирование."""

    def __init__(self):
        self._word = None
        self._excel = None
        self._com_ready = False

    # -- служебное ----------------------------------------------------------
    def _prepare(self):
        if self._com_ready:
            return
        try:
            import pythoncom
            pythoncom.CoInitialize()
        except Exception:
            pass
        self._com_ready = True

    def _dispatch(self, prog_id: str):
        self._prepare()
        try:
            import win32com.client
        except ImportError as exc:
            raise OfficeUnavailable(
                "не установлен пакет pywin32, старые .doc и .xls пропущены") from exc
        try:
            app = win32com.client.DispatchEx(prog_id)
        except Exception as exc:
            raise OfficeUnavailable(
                f"не удалось запустить {prog_id.split('.')[0]}: {exc}") from exc
        app.Visible = False
        try:
            app.DisplayAlerts = False
        except Exception:
            pass
        return app

    def _word_app(self):
        if self._word is None:
            self._word = self._dispatch("Word.Application")
        return self._word

    def _excel_app(self):
        if self._excel is None:
            self._excel = self._dispatch("Excel.Application")
            try:
                self._excel.AskToUpdateLinks = False
                self._excel.EnableEvents = False
            except Exception:
                pass
        return self._excel

    def ensure_ready(self):
        """Проверяет доступность Office один раз, до начала сканирования."""
        self._word_app()

    def close(self):
        for app in (self._word, self._excel):
            try:
                if app is not None:
                    app.Quit()
            except Exception:
                pass
        self._word = self._excel = None
        if self._com_ready:
            try:
                import pythoncom
                pythoncom.CoUninitialize()
            except Exception:
                pass
            self._com_ready = False

    def __enter__(self):
        return self

    def __exit__(self, *exc_info):
        self.close()

    # -- чтение документов ---------------------------------------------------
    def read_doc(self, path: str) -> list:
        app = self._word_app()
        links = []
        document = None
        try:
            # Пустой пароль вместо запроса: защищённый файл честно даст ошибку.
            document = app.Documents.Open(
                path, ConfirmConversions=False, ReadOnly=True,
                AddToRecentFiles=False, PasswordDocument="",
                Revert=False, Visible=False)
            for hyperlink in document.Hyperlinks:
                address = _safe(lambda: hyperlink.Address) or ""
                sub = _safe(lambda: hyperlink.SubAddress) or ""
                if not address:
                    continue          # закладка внутри этого же документа
                page = _safe(lambda: hyperlink.Range.Information(WD_ACTIVE_END_PAGE))
                links.append(Link(
                    document=path,
                    location=f"стр. {page}" if page else "текст",
                    text=_safe(lambda: hyperlink.TextToDisplay) or "(без текста)",
                    target=address + ("#" + sub if sub else ""),
                    kind=classify(address)))
            for field in document.Fields:
                code = _safe(lambda: field.Code.Text) or ""
                for keyword, value in _FIELD_RE.findall(code):
                    links.append(Link(document=path, location="поле",
                                      text=f"поле {keyword.upper()}",
                                      target=value.strip(), kind=classify(value)))
            for collection in ("InlineShapes", "Shapes"):
                for shape in _safe(lambda: getattr(document, collection)) or []:
                    source = _safe(lambda: shape.LinkFormat.SourceFullName)
                    if source:
                        links.append(Link(document=path, location="объект",
                                          text="связанный объект", target=source,
                                          kind=classify(source)))
        finally:
            if document is not None:
                _safe(lambda: document.Close(False))
        return links

    def read_xls(self, path: str) -> list:
        app = self._excel_app()
        links = []
        book = None
        try:
            book = app.Workbooks.Open(
                path, UpdateLinks=0, ReadOnly=True,
                IgnoreReadOnlyRecommended=True, Password="", WriteResPassword="",
                AddToMru=False)
            for sheet in book.Worksheets:
                name = _safe(lambda: sheet.Name) or "Лист"
                for hyperlink in _safe(lambda: sheet.Hyperlinks) or []:
                    address = _safe(lambda: hyperlink.Address) or ""
                    sub = _safe(lambda: hyperlink.SubAddress) or ""
                    if not address:
                        continue
                    cell = _safe(lambda: hyperlink.Range.Address(False, False)) or "?"
                    links.append(Link(
                        document=path, location=f"{name}!{cell}",
                        text=_safe(lambda: hyperlink.TextToDisplay) or "(без текста)",
                        target=address + ("#" + sub if sub else ""),
                        kind=classify(address)))
            sources = _safe(lambda: book.LinkSources(XL_EXCEL_LINKS))
            for source in sources or []:
                links.append(Link(document=path, location="связи книги",
                                  text="внешняя книга", target=str(source),
                                  kind=classify(str(source))))
        finally:
            if book is not None:
                _safe(lambda: book.Close(False))
        return links


def _safe(func):
    """Office охотно бросает исключения на пустяках — не даём им ронять скан."""
    try:
        return func()
    except Exception:
        return None
