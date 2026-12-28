# -*- coding: utf-8 -*-
"""Экспорт почты в Excel — графическое приложение для IMAP."""
import email
import base64
import email.utils
import html
import imaplib
import os
import sys
import queue
import re
import threading
import time
import tempfile
import webbrowser
import calendar
from datetime import datetime, date, timedelta
from email.header import decode_header, make_header
from email.utils import parseaddr
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

def resource_path(filename):
    base_path = getattr(sys, "_MEIPASS", str(Path(__file__).resolve().parent))
    return str(Path(base_path) / filename)


def application_directory():
    """Папка рядом с EXE; при запуске исходника — папка скрипта."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


APP_TITLE = "Экспорт почты в Excel"
APP_VERSION = "1.4"
AUTHOR_NAME = "Сергеев Сергей (antiSAD)"
AUTHOR_EMAIL = "sy-sergeew@yandex.ru"
IMAP_SERVER = "imap.mail.ru"
IMAP_PORT = 993
HELP_URLS = {
    "Mail.ru": "https://help.mail.ru/mail/faq/password/external/",
    "Gmail / Google Workspace": "https://support.google.com/mail/answer/185833?hl=ru",
    "Яндекс Почта": "https://yandex.ru/support/id/ru/authorization/app-passwords",
    "Yahoo Mail": "https://help.yahoo.com/kb/SLN15241.html",
    "iCloud Mail": "https://support.apple.com/ru-ru/102654",
    "Другая почта (вручную)": "https://help.mail.ru/mail/faq/password/external/",
}
FOLDER_OPTIONS = [
    "Входящие",
    "Отправленные",
    "Черновики",
    "Спам",
    "Корзина",
    "Архив",
    "Весь ящик (все папки)",
]

PROVIDERS = {
    "Mail.ru": {"server": "imap.mail.ru", "port": "993", "auth": "password"},
    "Gmail / Google Workspace": {"server": "imap.gmail.com", "port": "993", "auth": "app_password"},
    "Яндекс Почта": {"server": "imap.ya.ru", "port": "993", "auth": "app_password"},
    "Yahoo Mail": {"server": "imap.mail.yahoo.com", "port": "993", "auth": "app_password"},
    "iCloud Mail": {"server": "imap.mail.me.com", "port": "993", "auth": "app_password"},
    "Другая почта (вручную)": {"server": "", "port": "993", "auth": "custom"},
}

TEXT_CHUNK_SIZE = 32000
PROGRESS_EVERY = 50


def decode_mime(value):
    if not value:
        return ""
    try:
        return str(make_header(decode_header(str(value))))
    except Exception:
        return str(value)


def html_to_text(value):
    value = re.sub(r"(?is)<(script|style).*?>.*?</\1>", " ", value)
    value = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</li>", "\n", value)
    value = re.sub(r"(?s)<[^>]+>", " ", value)
    value = html.unescape(value)
    value = re.sub(r"\n[ \t]+", "\n", value)
    value = re.sub(r"[ \t\xa0]+", " ", value)
    value = re.sub(r"\n\s*\n+", "\n\n", value)
    return value.strip()


def get_body(msg):
    plain_parts, html_parts = [], []
    parts = msg.walk() if msg.is_multipart() else [msg]
    for part in parts:
        if part.get_content_maintype() == "multipart":
            continue
        if part.get_content_disposition() == "attachment" or part.get_filename():
            continue
        ctype = part.get_content_type().lower()
        if ctype not in ("text/plain", "text/html"):
            continue
        payload = part.get_payload(decode=True)
        if payload is None:
            continue
        charset = part.get_content_charset() or "utf-8"
        try:
            content = payload.decode(charset, errors="replace")
        except (LookupError, UnicodeError):
            content = payload.decode("utf-8", errors="replace")
        if ctype == "text/plain":
            plain_parts.append(content.strip())
        else:
            html_parts.append(html_to_text(content))
    return ("\n\n".join(x for x in plain_parts if x)
            or "\n\n".join(x for x in html_parts if x)).strip()


def get_date(msg):
    """Parse the RFC 5322 Date header; return None if it is absent or invalid."""
    raw = msg.get("Date", "")
    if not raw:
        return None
    try:
        dt = email.utils.parsedate_to_datetime(raw)
        if dt is None:
            return None
        if dt.tzinfo is not None:
            dt = dt.astimezone()
        return dt.replace(tzinfo=None)
    except (TypeError, ValueError, OverflowError):
        return None


def imap_since_date(value):
    """Format IMAP SINCE date with English month names regardless of Windows locale."""
    months = ("Jan", "Feb", "Mar", "Apr", "May", "Jun",
              "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")
    return f"{value.day:02d}-{months[value.month - 1]}-{value.year:04d}"


def extract_fetch_bytes(fetch_data):
    if not fetch_data:
        return None
    for item in fetch_data:
        if isinstance(item, tuple) and len(item) >= 2 and isinstance(item[1], bytes):
            return item[1]
    return None


def decode_mailbox_name(raw_name):
    if isinstance(raw_name, bytes):
        raw_name = raw_name.decode("ascii", errors="replace")
    # IMAP modified UTF-7: non-ASCII runs are encoded between & and -.
    def replace_run(match):
        token = match.group(1)
        if token == "":
            return "&"
        try:
            token = token.replace(",", "/")
            token += "=" * ((4 - len(token) % 4) % 4)
            return base64.b64decode(token).decode("utf-16-be", errors="replace")
        except Exception:
            return match.group(0)
    return re.sub(r"&([^-]*)-", replace_run, str(raw_name))


def mailbox_display_name(name, flags):
    """Возвращает понятное пользователю имя стандартной папки почты."""
    upper_name = str(name).upper()
    flag_set = {str(flag).upper() for flag in flags}
    if upper_name == "INBOX":
        return "Входящие"
    standard_names = (
        (r"\SENT", "Отправленные"),
        (r"\DRAFTS", "Черновики"),
        (r"\JUNK", "Спам"),
        (r"\SPAM", "Спам"),
        (r"\TRASH", "Корзина"),
        (r"\ARCHIVE", "Архив"),
        (r"\ALL", "Вся почта"),
    )
    for flag, display in standard_names:
        if flag in flag_set:
            return display
    return decode_mailbox_name(name)


def list_mailboxes(client):
    status, rows = client.list()
    if status != "OK" or not rows:
        raise RuntimeError("Не удалось получить список папок почтового ящика.")
    result = []
    for row in rows:
        if not row:
            continue
        if isinstance(row, tuple):
            row = row[-1]
        if isinstance(row, str):
            row = row.encode("utf-8", errors="replace")
        match = re.match(rb'\((.*?)\)\s+(?:"([^"]*)"|(\S+))\s+(.+)$', row)
        if not match:
            continue
        flags = match.group(1).decode("ascii", errors="ignore").split()
        raw_name = match.group(4).strip()
        if raw_name.startswith(b'"') and raw_name.endswith(b'"'):
            raw_name = raw_name[1:-1].replace(b'\\"', b'"').replace(b"\\\\", b"\\")
        name = raw_name.decode("ascii", errors="replace")
        if name.upper() == "NIL":
            continue
        if any(flag.upper() == r"\NOSELECT" for flag in flags):
            continue
        result.append({"name": name, "display": mailbox_display_name(name, flags), "flags": flags})
    if not result:
        raise RuntimeError("Сервер не вернул доступных почтовых папок.")
    return result


def resolve_mailbox_targets(client, choice):
    folders = list_mailboxes(client)
    if choice == "Весь ящик (все папки)":
        return folders

    if choice == "Входящие":
        candidates = [f for f in folders if f["name"].upper() == "INBOX"]
    else:
        flag_by_choice = {
            "Отправленные": r"\SENT",
            "Черновики": r"\DRAFTS",
            "Спам": r"\JUNK",
            "Корзина": r"\TRASH",
            "Архив": r"\ARCHIVE",
        }
        flag = flag_by_choice.get(choice, "")
        candidates = [f for f in folders if any(x.upper() == flag for x in f["flags"])]
        if not candidates:
            name_terms = {
                "Отправленные": ("sent", "sent messages", "sent items", "отправ"),
                "Черновики": ("draft", "чернов"),
                "Спам": ("junk", "spam", "спам"),
                "Корзина": ("trash", "deleted", "корз"),
                "Архив": ("archive", "архив"),
            }.get(choice, ())
            candidates = [
                f for f in folders
                if any(term in f["display"].casefold() for term in name_terms)
            ]
    if not candidates:
        raise RuntimeError(
            f"Не удалось определить папку «{choice}» по списку папок IMAP. "
            "Выберите «Весь ящик (все папки)» либо убедитесь, что папка существует."
        )
    return candidates


def select_mailbox(client, mailbox_name, readonly=True):
    """Выбирает IMAP-папку как quoted-string, включая имена с пробелами и спецсимволами."""
    name = str(mailbox_name)
    quoted_name = '"' + name.replace("\\", "\\\\").replace('"', '\\"') + '"'
    return client.select(quoted_name, readonly=readonly)


def split_keywords(raw):
    return [x.strip().casefold() for x in re.split(r"[,;\n]+", raw) if x.strip()]


def contains_any(text, keywords):
    if not keywords:
        return True
    folded = (text or "").casefold()
    return any(str(word).casefold() in folded for word in keywords)


def safe_excel_text(value):
    if not isinstance(value, str):
        return value
    if value.lstrip().startswith(("=", "+", "-", "@")):
        return "'" + value
    return value


def split_text(value):
    if not value:
        return [""]
    return [value[i:i + TEXT_CHUNK_SIZE] for i in range(0, len(value), TEXT_CHUNK_SIZE)]


def save_safely(wb, output):
    tmp = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="wb", prefix=".mail_export_", suffix=".xlsx",
            dir=output.parent, delete=False
        ) as f:
            tmp = Path(f.name)
        wb.save(tmp)
        os.replace(tmp, output)
    finally:
        if tmp and tmp.exists():
            try:
                tmp.unlink()
            except OSError:
                pass


def checkpoint_due(found_count, checkpoint_interval):
    """Return True only when an enabled positive interval is reached."""
    return (
        checkpoint_interval is not None
        and checkpoint_interval > 0
        and found_count > 0
        and found_count % checkpoint_interval == 0
    )


def build_workbook():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Письма"
    ws.append(["Папка", "Дата", "Отправитель", "Email отправителя", "Кому", "Тема", "Текст письма"])
    return wb, ws


def finish_workbook(ws):
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="305496")
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    widths = {1: 22, 2: 20, 3: 28, 4: 32, 5: 38, 6: 48}
    for col in range(6, ws.max_column + 1):
        widths[col] = 90
    for col, width in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = width
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=(cell.column >= 4))
        if isinstance(row[1].value, datetime):
            row[1].number_format = "dd.mm.yyyy hh:mm"


class ExporterApp:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("850x780")
        self.root.minsize(780, 700)
        self.log_queue = queue.Queue()
        self.stop_event = threading.Event()
        self.worker = None
        self._build_ui()
        self.root.after(150, self._poll_queue)

    def _build_ui(self):
        main = ttk.Frame(self.root, padding=14)
        main.pack(fill="both", expand=True)
        main.columnconfigure(1, weight=1)
        main.columnconfigure(3, weight=0)

        ttk.Label(main, text="Параметры выгрузки", font=("Segoe UI", 14, "bold")).grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 10)
        )
        ttk.Button(main, text="Об авторе", command=self._show_about).grid(
            row=0, column=2, columnspan=2, sticky="e", pady=(0, 10)
        )

        self.email_var = tk.StringVar()
        self.provider_var = tk.StringVar(value="Mail.ru")
        self.imap_server_var = tk.StringVar(value="imap.mail.ru")
        self.imap_port_var = tk.StringVar(value="993")
        self.password_var = tk.StringVar()
        self.show_password_var = tk.BooleanVar(value=False)
        self.subject_var = tk.StringVar()
        self.body_var = tk.StringVar()
        self.start_var = tk.StringVar(value="01.01.2026")
        self.end_var = tk.StringVar(value="")
        self.checkpoint_var = tk.StringVar(value="100")
        self.output_var = tk.StringVar(
            value=str(application_directory() / "Saved.xlsx")
        )

        row = 1
        self._entry(main, row, "Адрес почтового ящика:", self.email_var); row += 1

        ttk.Label(main, text="Почтовый сервис:").grid(row=row, column=0, sticky="w", pady=4)
        self.provider_combo = ttk.Combobox(
            main, textvariable=self.provider_var, values=list(PROVIDERS.keys()),
            state="readonly", width=28
        )
        self.provider_combo.grid(row=row, column=1, sticky="w", padx=8, pady=4)
        self.provider_combo.bind("<<ComboboxSelected>>", self._provider_changed)
        row += 1

        ttk.Label(main, text="IMAP-сервер:").grid(row=row, column=0, sticky="w", pady=4)
        ttk.Entry(main, textvariable=self.imap_server_var).grid(row=row, column=1, sticky="ew", padx=8, pady=4)
        ttk.Label(main, text="Порт IMAP:").grid(row=row, column=2, sticky="e", pady=4)
        ttk.Entry(main, textvariable=self.imap_port_var, width=8).grid(row=row, column=3, sticky="w", padx=4, pady=4)
        row += 1

        ttk.Label(main, text="Пароль для внешнего подключения:").grid(row=row, column=0, sticky="w", pady=4)
        self.password_entry = ttk.Entry(main, textvariable=self.password_var, show="•")
        self.password_entry.grid(row=row, column=1, sticky="ew", padx=8, pady=4)
        ttk.Checkbutton(
            main, text="Показать", variable=self.show_password_var,
            command=self._toggle_password
        ).grid(row=row, column=2, sticky="w")
        ttk.Button(
            main, text="?", width=3, command=self._open_provider_help
        ).grid(row=row, column=3, sticky="w", padx=(4, 0))
        row += 1

        ttk.Label(main, text="Папка для поиска:").grid(row=row, column=0, sticky="w", pady=4)
        self.folder_var = tk.StringVar(value="Входящие")
        self.folder_combo = ttk.Combobox(
            main, textvariable=self.folder_var, values=FOLDER_OPTIONS,
            state="readonly", width=28
        )
        self.folder_combo.grid(row=row, column=1, sticky="w", padx=8, pady=4)
        ttk.Label(main, text="").grid(row=row, column=2, sticky="w")
        row += 1

        ttk.Separator(main).grid(row=row, column=0, columnspan=3, sticky="ew", pady=10); row += 1
        ttk.Label(main, text="Ключевые слова в теме:").grid(row=row, column=0, sticky="w", pady=4)
        ttk.Entry(main, textvariable=self.subject_var).grid(row=row, column=1, columnspan=2, sticky="ew", padx=8, pady=4)
        row += 1
        ttk.Label(main, text="Ключевые слова в тексте:").grid(row=row, column=0, sticky="w", pady=4)
        ttk.Entry(main, textvariable=self.body_var).grid(row=row, column=1, columnspan=2, sticky="ew", padx=8, pady=4)
        row += 1
        ttk.Label(
            main, text="Несколько слов можно разделять запятыми или точкой с запятой.\n"
                       "Внутри одного поля достаточно совпадения хотя бы одного слова."
        ).grid(row=row, column=1, columnspan=2, sticky="w", padx=8, pady=(0, 5))
        row += 1

        ttk.Label(main, text="Письма начиная с даты:").grid(row=row, column=0, sticky="w", pady=4)
        start_date_controls = ttk.Frame(main)
        start_date_controls.grid(row=row, column=1, sticky="w", padx=8, pady=4)
        ttk.Entry(start_date_controls, textvariable=self.start_var, width=18).pack(side="left")
        ttk.Button(
            start_date_controls, text="📅", width=3,
            command=lambda: self._open_date_picker(self.start_var)
        ).pack(side="left", padx=(4, 0))
        row += 1
        ttk.Label(main, text="Письма по дату включительно:").grid(row=row, column=0, sticky="w", pady=4)
        end_date_controls = ttk.Frame(main)
        end_date_controls.grid(row=row, column=1, sticky="w", padx=8, pady=4)
        ttk.Entry(end_date_controls, textvariable=self.end_var, width=18).pack(side="left")
        ttk.Button(
            end_date_controls, text="📅", width=3,
            command=lambda: self._open_date_picker(self.end_var)
        ).pack(side="left", padx=(4, 0))
        row += 1
        ttk.Label(
            main,
            text="Начальная дата обязательна. Если конечная дата не указана, "
                 "выгрузка выполняется без ограничения по дате окончания."
        ).grid(row=row, column=1, columnspan=3, sticky="w", padx=8, pady=(0, 5))
        row += 1
        ttk.Label(main, text="Контрольное сохранение каждые N писем:").grid(row=row, column=0, sticky="w", pady=4)
        ttk.Entry(main, textvariable=self.checkpoint_var, width=12).grid(row=row, column=1, sticky="w", padx=8, pady=4)
        row += 1

        ttk.Label(main, text="Файл Excel:").grid(row=row, column=0, sticky="w", pady=4)
        ttk.Entry(main, textvariable=self.output_var).grid(row=row, column=1, sticky="ew", padx=8, pady=4)
        ttk.Button(main, text="Обзор…", command=self._browse).grid(row=row, column=2, sticky="w")
        row += 1

        ttk.Label(
            main,
            text="Если заполнены оба фильтра, письмо должно совпасть и по теме, и по тексту.\n"
                 "Поиск ключевых слов выполняется без учёта регистра.",
            foreground="#555"
        ).grid(row=row, column=0, columnspan=3, sticky="w", pady=(8, 10))
        row += 1

        buttons = ttk.Frame(main)
        buttons.grid(row=row, column=0, columnspan=3, sticky="ew", pady=4)
        self.start_button = ttk.Button(buttons, text="Начать выгрузку", command=self._start)
        self.start_button.pack(side="left")
        self.test_button = ttk.Button(buttons, text="Проверить подключение", command=self._test_connection)
        self.test_button.pack(side="left", padx=8)
        self.stop_button = ttk.Button(buttons, text="Остановить", command=self._stop, state="disabled")
        self.stop_button.pack(side="left")
        row += 1

        self.progress = ttk.Progressbar(main, mode="determinate", maximum=100)
        self.progress.grid(row=row, column=0, columnspan=3, sticky="ew", pady=(8, 4)); row += 1
        self.status_var = tk.StringVar(value="Ожидание запуска")
        ttk.Label(main, textvariable=self.status_var).grid(row=row, column=0, columnspan=3, sticky="w")
        row += 1

        ttk.Label(main, text="Журнал:").grid(row=row, column=0, sticky="w", pady=(10, 4)); row += 1
        self.log = tk.Text(main, height=12, wrap="word", state="disabled", font=("Consolas", 9))
        self.log.grid(row=row, column=0, columnspan=3, sticky="nsew")
        main.rowconfigure(row, weight=1)
        self._enable_clipboard_controls(main)

    def _open_provider_help(self):
        provider = self.provider_var.get()
        url = HELP_URLS.get(provider, HELP_URLS["Другая почта (вручную)"])
        webbrowser.open(url)

    def _show_about(self):
        dialog = tk.Toplevel(self.root)
        dialog.title("Об авторе")
        dialog.transient(self.root)
        dialog.resizable(False, False)
        dialog.geometry("390x190")

        frame = ttk.Frame(dialog, padding=18)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text=APP_TITLE, font=("Segoe UI", 13, "bold")).pack(anchor="w")
        ttk.Label(frame, text=f"Версия {APP_VERSION}", foreground="#666").pack(anchor="w", pady=(2, 12))
        ttk.Label(frame, text="Автор:", font=("Segoe UI", 9, "bold")).pack(anchor="w")
        ttk.Label(frame, text=AUTHOR_NAME).pack(anchor="w", pady=(2, 8))
        ttk.Label(frame, text="Электронная почта:", font=("Segoe UI", 9, "bold")).pack(anchor="w")
        email_link = tk.Label(
            frame, text=AUTHOR_EMAIL, fg="#0563C1", cursor="hand2",
            font=("Segoe UI", 9, "underline")
        )
        email_link.pack(anchor="w", pady=(2, 12))
        email_link.bind("<Button-1>", lambda _event: webbrowser.open(f"mailto:{AUTHOR_EMAIL}"))

        ttk.Button(frame, text="Закрыть", command=dialog.destroy).pack(anchor="e")
        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        dialog.update_idletasks()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - dialog.winfo_width()) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - dialog.winfo_height()) // 2
        dialog.geometry(f"+{max(0, x)}+{max(0, y)}")
        dialog.focus_set()

    def _provider_changed(self, _event=None):
        provider = PROVIDERS[self.provider_var.get()]
        if provider["server"]:
            self.imap_server_var.set(provider["server"])
        self.imap_port_var.set(provider["port"])
        if provider["auth"] == "custom":
            self.status_var.set("Укажите IMAP-сервер и порт Вашего почтового провайдера.")
        else:
            self.status_var.set("Параметры IMAP подставлены. Убедитесь, что доступ IMAP включён и пароль подходит для внешнего подключения.")

    def _enable_clipboard_controls(self, parent):
        menu = tk.Menu(self.root, tearoff=0)
        menu.add_command(label="Вырезать", command=lambda: self._clipboard_action(self._context_widget, "cut"))
        menu.add_command(label="Копировать", command=lambda: self._clipboard_action(self._context_widget, "copy"))
        menu.add_command(label="Вставить", command=lambda: self._clipboard_action(self._context_widget, "paste"))
        menu.add_separator()
        menu.add_command(label="Выделить всё", command=lambda: self._clipboard_action(self._context_widget, "select_all"))
        self._context_menu = menu
        self._context_widget = None

        def attach(widget):
            is_editable_combo = isinstance(widget, ttk.Combobox) and str(widget.cget("state")) != "readonly"
            if isinstance(widget, (ttk.Entry, tk.Entry, tk.Text)) or is_editable_combo:
                # Physical key codes make Ctrl+C/V/X/A independent of the active layout.
                widget.bind("<Control-KeyPress>", lambda e, w=widget: self._clipboard_physical_key(e, w), add="+")
                widget.bind("<Shift-Insert>", lambda e, w=widget: self._clipboard_event(w, "paste"), add="+")
                widget.bind("<Control-Insert>", lambda e, w=widget: self._clipboard_event(w, "copy"), add="+")
                widget.bind("<Shift-Delete>", lambda e, w=widget: self._clipboard_event(w, "cut"), add="+")
                widget.bind("<Button-3>", lambda e, w=widget: self._show_context_menu(e, w), add="+")
            for child in widget.winfo_children():
                attach(child)
        attach(parent)

    def _show_context_menu(self, event, widget):
        self._context_widget = widget
        try:
            self._context_menu.tk_popup(event.x_root, event.y_root)
        finally:
            self._context_menu.grab_release()

    def _clipboard_physical_key(self, event, widget):
        # Windows virtual-key codes for the physical C, V, X and A keys.
        actions = {67: "copy", 86: "paste", 88: "cut", 65: "select_all"}
        action = actions.get(getattr(event, "keycode", None))
        if action:
            self._clipboard_action(widget, action)
            return "break"
        return None

    def _clipboard_event(self, widget, action):
        self._clipboard_action(widget, action)
        return "break"

    def _clipboard_action(self, widget, action):
        if widget is None:
            return
        try:
            if action == "select_all":
                if isinstance(widget, tk.Text):
                    widget.tag_add("sel", "1.0", "end-1c")
                else:
                    widget.selection_range(0, "end")
                    widget.icursor("end")
                return

            if action == "paste":
                value = self.root.clipboard_get()
                if isinstance(widget, tk.Text):
                    if widget.cget("state") == "disabled":
                        return
                    try:
                        start, end = widget.index("sel.first"), widget.index("sel.last")
                        widget.delete(start, end)
                    except tk.TclError:
                        pass
                    widget.insert("insert", value)
                else:
                    try:
                        if widget.selection_present():
                            widget.delete("sel.first", "sel.last")
                    except (AttributeError, tk.TclError):
                        pass
                    widget.insert("insert", value)
                return

            try:
                if isinstance(widget, tk.Text):
                    selected = widget.get("sel.first", "sel.last")
                else:
                    selected = widget.get()[widget.index("sel.first"):widget.index("sel.last")]
            except (AttributeError, tk.TclError):
                return
            self.root.clipboard_clear()
            self.root.clipboard_append(selected)
            if action == "cut":
                if isinstance(widget, tk.Text):
                    if widget.cget("state") != "disabled":
                        widget.delete("sel.first", "sel.last")
                else:
                    widget.delete("sel.first", "sel.last")
        except tk.TclError:
            pass

    def _entry(self, parent, row, label, variable):
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", pady=4)
        ttk.Entry(parent, textvariable=variable).grid(row=row, column=1, columnspan=2, sticky="ew", padx=8, pady=4)

    def _toggle_password(self):
        self.password_entry.configure(show="" if self.show_password_var.get() else "•")

    def _open_date_picker(self, target_var):
        """Открывает календарь без сторонних библиотек."""
        today = date.today()
        try:
            selected = datetime.strptime(target_var.get().strip(), "%d.%m.%Y").date()
        except ValueError:
            selected = today

        state = {"year": selected.year, "month": selected.month}
        dialog = tk.Toplevel(self.root)
        dialog.title("Выбор даты")
        dialog.transient(self.root)
        dialog.resizable(False, False)
        outer = ttk.Frame(dialog, padding=10)
        outer.pack(fill="both", expand=True)

        header = ttk.Frame(outer)
        header.pack(fill="x", pady=(0, 8))
        month_label = ttk.Label(header, width=18, anchor="center",
                                 font=("Segoe UI", 10, "bold"))
        month_label.pack(side="left", expand=True)

        days_frame = ttk.Frame(outer)
        days_frame.pack()

        month_names = (
            "январь", "февраль", "март", "апрель", "май", "июнь",
            "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь"
        )
        weekdays = ("Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс")

        def change_month(delta):
            month = state["month"] + delta
            year = state["year"]
            if month < 1:
                month, year = 12, year - 1
            elif month > 12:
                month, year = 1, year + 1
            state.update(year=year, month=month)
            draw_calendar()

        ttk.Button(header, text="‹", width=3, command=lambda: change_month(-1)).pack(side="left")
        ttk.Button(header, text="›", width=3, command=lambda: change_month(1)).pack(side="right")

        def choose_day(day):
            target_var.set(date(state["year"], state["month"], day).strftime("%d.%m.%Y"))
            dialog.destroy()

        def draw_calendar():
            for child in days_frame.winfo_children():
                child.destroy()
            month_label.configure(text=f"{month_names[state['month'] - 1].capitalize()} {state['year']}")
            for col, weekday in enumerate(weekdays):
                ttk.Label(days_frame, text=weekday, width=4, anchor="center").grid(
                    row=0, column=col, padx=1, pady=2
                )
            for row_idx, week in enumerate(calendar.monthcalendar(state["year"], state["month"]), start=1):
                for col, day in enumerate(week):
                    if day:
                        is_selected = (
                            state["year"] == selected.year and
                            state["month"] == selected.month and day == selected.day
                        )
                        style = "Accent.TButton" if is_selected else "TButton"
                        ttk.Button(
                            days_frame, text=str(day), width=4, style=style,
                            command=lambda d=day: choose_day(d)
                        ).grid(row=row_idx, column=col, padx=1, pady=1)

        footer = ttk.Frame(outer)
        footer.pack(fill="x", pady=(8, 0))
        ttk.Button(footer, text="Сегодня", command=lambda: (
            target_var.set(today.strftime("%d.%m.%Y")), dialog.destroy()
        )).pack(side="left")
        ttk.Button(footer, text="Очистить", command=lambda: (
            target_var.set(""), dialog.destroy()
        )).pack(side="left", padx=(6, 0))
        ttk.Button(footer, text="Закрыть", command=dialog.destroy).pack(side="right")

        draw_calendar()
        dialog.update_idletasks()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - dialog.winfo_width()) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - dialog.winfo_height()) // 2
        dialog.geometry(f"+{max(0, x)}+{max(0, y)}")
        dialog.grab_set()
        dialog.focus_set()

    def _browse(self):
        path = filedialog.asksaveasfilename(
            title="Куда сохранить Excel",
            defaultextension=".xlsx",
            initialdir=str(Path(self.output_var.get().strip()).expanduser().parent)
            if self.output_var.get().strip() else str(application_directory()),
            initialfile="Saved.xlsx",
            filetypes=[("Книга Excel", "*.xlsx")]
        )
        if path:
            self.output_var.set(path)

    def _log(self, message):
        self.log.configure(state="normal")
        self.log.insert("end", message + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _validate(self):
        address = self.email_var.get().strip()
        password = self.password_var.get().strip()
        provider = PROVIDERS[self.provider_var.get()]
        if not address or not password:
            raise ValueError("Укажите адрес почтового ящика и пароль для внешнего подключения.")
        imap_server = self.imap_server_var.get().strip()
        if not imap_server:
            raise ValueError("Укажите адрес IMAP-сервера.")
        try:
            imap_port = int(self.imap_port_var.get().strip())
        except ValueError:
            raise ValueError("Порт IMAP должен быть числом.")
        if not 1 <= imap_port <= 65535:
            raise ValueError("Порт IMAP должен быть в диапазоне от 1 до 65535.")
        start_raw = self.start_var.get().strip()
        if not start_raw:
            raise ValueError("Укажите начальную дату или выберите её в календаре.")
        try:
            if not re.fullmatch(r"\d{2}\.\d{2}\.\d{4}", start_raw):
                raise ValueError("Неверный формат")
            start = datetime.strptime(start_raw, "%d.%m.%Y").date()
        except ValueError:
            raise ValueError(
                "Начальная дата указана некорректно. Используйте формат ДД.ММ.ГГГГ "
                "и выберите существующую дату в календаре."
            )

        if start > date.today():
            raise ValueError(
                "Начальная дата не может быть позже сегодняшней. "
                "Выберите сегодняшнюю дату или более раннюю."
            )

        end_raw = self.end_var.get().strip()
        if end_raw:
            try:
                if not re.fullmatch(r"\d{2}\.\d{2}\.\d{4}", end_raw):
                    raise ValueError("Неверный формат")
                end = datetime.strptime(end_raw, "%d.%m.%Y").date()
            except ValueError:
                raise ValueError(
                    "Конечная дата указана некорректно. Используйте формат ДД.ММ.ГГГГ "
                    "и выберите существующую дату в календаре."
                )
            if end < start:
                raise ValueError(
                    "Диапазон дат указан некорректно: конечная дата не может быть раньше начальной. "
                    "Проверьте оба поля."
                )
        else:
            end = None
        checkpoint_raw = self.checkpoint_var.get().strip()
        if checkpoint_raw:
            try:
                checkpoint = int(checkpoint_raw)
            except ValueError:
                raise ValueError("Интервал контрольного сохранения должен быть целым числом или пустым.")
            if checkpoint < 1:
                raise ValueError("Интервал контрольного сохранения должен быть не меньше 1.")
        else:
            checkpoint = None
        output = Path(self.output_var.get().strip()).expanduser()
        if output.suffix.lower() != ".xlsx":
            raise ValueError("Укажите имя файла с расширением .xlsx.")
        output = output.resolve()
        if output.exists() and output.is_dir():
            raise ValueError("Вместо файла Excel указан путь к папке. Укажите имя файла с расширением .xlsx.")
        if not output.parent.exists() or not output.parent.is_dir():
            raise ValueError("Папка для сохранения не существует.")
        if output.exists():
            if not messagebox.askyesno("Файл существует", "Файл уже существует. Перезаписать его?"):
                return None
        # Проверяем права до обращения к почте.
        with tempfile.NamedTemporaryFile(dir=output.parent, prefix=".mail_test_", delete=True):
            pass
        return {
            "address": address,
            "provider": self.provider_var.get(),
            "imap_server": imap_server,
            "imap_port": imap_port,
            "password": re.sub(r"\s+", "", password),
            "folder_choice": self.folder_var.get(),
            "subject_keywords": split_keywords(self.subject_var.get()),
            "body_keywords": split_keywords(self.body_var.get()),
            "start": start,
            "end": end,
            "checkpoint": checkpoint,
            "output": output,
        }

    def _test_connection(self):
        address = self.email_var.get().strip()
        password = re.sub(r"\s+", "", self.password_var.get().strip())
        server = self.imap_server_var.get().strip()
        try:
            port = int(self.imap_port_var.get().strip())
        except ValueError:
            messagebox.showerror("Параметры подключения", "Порт IMAP должен быть числом.")
            return
        if not address or not password or not server or not 1 <= port <= 65535:
            messagebox.showerror(
                "Параметры подключения",
                "Заполните адрес почты, пароль для внешнего подключения, IMAP-сервер и корректный порт."
            )
            return
        self.test_button.configure(state="disabled")
        self.status_var.set("Проверка подключения к почте…")
        self._log(f"Проверяю IMAP-подключение к {server}:{port}…")
        thread = threading.Thread(
            target=self._connection_test_worker,
            args=(server, port, address, password),
            daemon=True
        )
        thread.start()

    def _connection_test_worker(self, server, port, address, password):
        client = None
        try:
            client = imaplib.IMAP4_SSL(server, port, timeout=25)
            self.log_queue.put(("log", "TLS-соединение установлено. Проверяю авторизацию…"))
            client.login(address, password)
            self.log_queue.put(("log", "Авторизация успешна. Запрашиваю список папок…"))
            folders = list_mailboxes(client)
            folder_names = [folder["display"] for folder in folders]
            self.log_queue.put(("log", f"Доступно папок: {len(folder_names)}."))
            preview = ", ".join(folder_names[:12])
            if len(folder_names) > 12:
                preview += f" и ещё {len(folder_names) - 12}"
            result = (
                f"Подключение успешно.\n\n"
                f"Сервер: {server}:{port}\n"
                f"Авторизация: успешно\n"
                f"Папок обнаружено: {len(folder_names)}\n"
                f"Папки: {preview}"
            )
            self.log_queue.put(("test_result", result, True))
        except Exception as exc:
            detail = str(exc).strip() or exc.__class__.__name__
            self.log_queue.put(("log", f"Проверка подключения не пройдена: {detail}"))
            self.log_queue.put((
                "test_result",
                f"Не удалось подключиться к почте.\n\n"
                f"Этап: подключение / авторизация / получение папок.\n"
                f"Сервер: {server}:{port}\n"
                f"Ошибка: {detail}\n\n"
                "Проверьте IMAP-сервер, порт, доступ IMAP и пароль для внешнего подключения.",
                False
            ))
        finally:
            if client is not None:
                try:
                    client.logout()
                except Exception:
                    pass

    def _start(self):
        try:
            config = self._validate()
            if config is None:
                return
        except Exception as exc:
            messagebox.showerror("Проверьте параметры", str(exc))
            return
        if config["checkpoint"] is None:
            proceed = messagebox.askokcancel(
                "Контрольное сохранение отключено",
                "Поле контрольного сохранения пустое. Промежуточное сохранение отключено.\n\n"
                "Результат будет записан в Excel только после завершения проверки всех писем. "
                "Если программа или соединение аварийно завершатся до этого момента, "
                "итоговый файл не будет создан.\n\n"
                "Продолжить выгрузку?"
            )
            if not proceed:
                return
        self.stop_event.clear()
        self.progress.configure(value=0, maximum=100)
        self.start_button.configure(state="disabled")
        self.test_button.configure(state="disabled")
        self.stop_button.configure(state="normal")
        self.status_var.set("Подключение к почте…")
        self._log("Запуск экспорта…")
        self.worker = threading.Thread(target=self._run_export, args=(config,), daemon=True)
        self.worker.start()

    def _stop(self):
        self.stop_event.set()
        self.status_var.set("Запрошена остановка. Сохраняю текущий результат…")
        self._log("Получен запрос на остановку.")

    def _poll_queue(self):
        try:
            while True:
                item = self.log_queue.get_nowait()
                kind = item[0]
                if kind == "log":
                    self._log(item[1])
                elif kind == "progress":
                    self.progress.configure(value=item[1], maximum=item[2])
                    self.status_var.set(item[3])
                elif kind == "done":
                    self.start_button.configure(state="normal")
                    self.test_button.configure(state="normal")
                    self.stop_button.configure(state="disabled")
                    self.status_var.set(item[1])
                    if item[2]:
                        messagebox.showinfo("Готово", item[1])
                elif kind == "test_result":
                    self.test_button.configure(state="normal")
                    self.status_var.set(item[1])
                    if item[2]:
                        messagebox.showinfo("Проверка подключения", item[1])
                    else:
                        messagebox.showerror("Проверка подключения", item[1])
                elif kind == "error":
                    self.start_button.configure(state="normal")
                    self.test_button.configure(state="normal")
                    self.stop_button.configure(state="disabled")
                    self.status_var.set("Завершено с ошибкой")
                    messagebox.showerror("Ошибка экспорта", item[1])
        except queue.Empty:
            pass
        self.root.after(150, self._poll_queue)

    def _run_export(self, cfg):
        mailbox = None
        wb, ws = build_workbook()
        found = skipped = processed = 0
        output = cfg["output"]
        active_folder = None
        max_fetch_retries = 3

        def connect_and_select(folder_name=None):
            nonlocal mailbox, active_folder
            if mailbox is not None:
                try:
                    mailbox.logout()
                except Exception:
                    pass
            mailbox = imaplib.IMAP4_SSL(
                cfg["imap_server"], cfg["imap_port"], timeout=90
            )
            mailbox.login(cfg["address"], cfg["password"])
            active_folder = None
            if folder_name is not None:
                status, _ = select_mailbox(mailbox, folder_name, readonly=True)
                if status != "OK":
                    raise RuntimeError(f"После переподключения не удалось открыть папку {folder_name}.")
                active_folder = folder_name

        def fetch_resilient(folder_name, msg_id, query, index, label):
            nonlocal mailbox, active_folder
            last_error = None
            for attempt in range(max_fetch_retries + 1):
                try:
                    if mailbox is None:
                        connect_and_select(folder_name)
                    elif active_folder != folder_name:
                        status, _ = select_mailbox(mailbox, folder_name, readonly=True)
                        if status != "OK":
                            raise imaplib.IMAP4.abort(
                                f"Не удалось выбрать папку {folder_name}"
                            )
                        active_folder = folder_name
                    status, data = mailbox.uid("fetch", msg_id, query)
                    if status == "OK":
                        raw = extract_fetch_bytes(data)
                        if raw is not None:
                            return raw
                        raise imaplib.IMAP4.abort(
                            f"Сервер вернул пустой ответ FETCH ({label})"
                        )
                    raise imaplib.IMAP4.abort(
                        f"Сервер вернул статус {status} на FETCH ({label})"
                    )
                except (imaplib.IMAP4.abort, OSError, TimeoutError, EOFError, ConnectionError) as exc:
                    last_error = exc
                    if attempt >= max_fetch_retries:
                        break
                    delay = 2 * (attempt + 1)
                    self.log_queue.put((
                        "log",
                        f"Потеряно соединение при чтении письма {index} ({label}). "
                        f"Переподключение {attempt + 1}/{max_fetch_retries} через {delay} сек."
                    ))
                    try:
                        if mailbox is not None:
                            mailbox.logout()
                    except Exception:
                        pass
                    mailbox = None
                    active_folder = None
                    time.sleep(delay)
            raise ConnectionError(
                f"Не удалось прочитать письмо {index} после {max_fetch_retries} повторных попыток: {last_error}"
            ) from last_error

        try:
            self.log_queue.put(("log", f"Подключаюсь к {cfg['imap_server']}:{cfg['imap_port']}…"))
            connect_and_select()
            self.log_queue.put(("log", "Авторизация успешна. Определяю папки для поиска…"))
            targets = resolve_mailbox_targets(mailbox, cfg["folder_choice"])
            self.log_queue.put((
                "log",
                "Папки для поиска: " + ", ".join(folder["display"] for folder in targets)
            ))

            since = imap_since_date(cfg["start"])
            work_items = []
            successful_searches = 0
            for folder in targets:
                status, _ = select_mailbox(mailbox, folder["name"], readonly=True)
                if status != "OK":
                    self.log_queue.put(("log", f"Предупреждение: не удалось открыть папку {folder['display']}; пропускаю."))
                    continue
                active_folder = folder["name"]
                status, data = mailbox.uid("search", None, "SINCE", since)
                if status != "OK":
                    self.log_queue.put(("log", f"Предупреждение: не удалось выполнить поиск в папке {folder['display']}; пропускаю."))
                    continue
                successful_searches += 1
                folder_ids = data[0].split() if data and data[0] else []
                work_items.extend((folder, msg_id) for msg_id in folder_ids)

            if successful_searches == 0:
                raise RuntimeError(
                    "Не удалось выполнить поиск ни в одной выбранной папке. "
                    "Проверьте права доступа и настройки IMAP."
                )

            total = len(work_items)
            self.log_queue.put(("log", f"Писем для проверки по дате: {total}."))
            seen_message_ids = set()
            for index, (folder, msg_id) in enumerate(work_items, start=1):
                if self.stop_event.is_set():
                    break
                processed = index
                try:
                    header_bytes = fetch_resilient(
                        folder["name"], msg_id,
                        "(BODY.PEEK[HEADER.FIELDS (SUBJECT FROM TO DATE MESSAGE-ID)])",
                        index, "заголовок"
                    )
                    header = email.message_from_bytes(header_bytes)
                    message_id = (header.get("Message-ID") or "").strip().casefold()
                    if message_id and message_id in seen_message_ids:
                        continue
                    subject = decode_mime(header.get("Subject", ""))
                    date_value = get_date(header)
                    if not isinstance(date_value, datetime):
                        skipped += 1
                        self.log_queue.put((
                            "log",
                            f"Предупреждение: письмо #{index} пропущено — отсутствует или некорректна дата в заголовке."
                        ))
                        continue
                    message_day = date_value.date()
                    if cfg["end"] and message_day > cfg["end"]:
                        continue
                    if message_day < cfg["start"]:
                        continue
                    if not contains_any(subject, cfg["subject_keywords"]):
                        continue

                    raw_message = fetch_resilient(
                        folder["name"], msg_id, "(BODY.PEEK[])",
                        index, "полное письмо"
                    )
                    msg = email.message_from_bytes(raw_message)
                    full_message_id = (msg.get("Message-ID") or "").strip().casefold()
                    if full_message_id and full_message_id in seen_message_ids:
                        continue
                    if full_message_id:
                        seen_message_ids.add(full_message_id)
                    elif message_id:
                        seen_message_ids.add(message_id)
                    body = get_body(msg)
                    if not contains_any(body, cfg["body_keywords"]):
                        continue

                    sender_name, sender_email = parseaddr(decode_mime(msg.get("From", "")))
                    to_value = decode_mime(msg.get("To", ""))
                    full_subject = decode_mime(msg.get("Subject", ""))
                    full_date = get_date(msg)
                    if not isinstance(full_date, datetime):
                        skipped += 1
                        self.log_queue.put((
                            "log",
                            f"Предупреждение: письмо #{index} пропущено — дата полного письма некорректна."
                        ))
                        continue
                    chunks = split_text(body)
                    row = [
                        safe_excel_text(folder["display"]),
                        full_date,
                        safe_excel_text(sender_name),
                        safe_excel_text(sender_email),
                        safe_excel_text(to_value),
                        safe_excel_text(full_subject),
                    ] + [safe_excel_text(part) for part in chunks]
                    ws.append(row)
                    found += 1
                    for part_number in range(2, len(chunks) + 1):
                        col = 6 + part_number
                        if ws.cell(row=1, column=col).value is None:
                            ws.cell(row=1, column=col).value = f"Текст письма (часть {part_number})"

                    checkpoint = cfg["checkpoint"]
                    if checkpoint_due(found, checkpoint):
                        try:
                            save_safely(wb, output)
                        except Exception as save_exc:
                            raise RuntimeError(
                                f"Не удалось выполнить контрольное сохранение файла: {save_exc}"
                            ) from save_exc
                        self.log_queue.put(("log", f"Контрольное сохранение: {found} писем → {output}"))

                except (imaplib.IMAP4.abort, OSError, TimeoutError, EOFError, ConnectionError) as exc:
                    raise RuntimeError(
                        f"Проблема соединения/чтения на письме {index} после повторных попыток: {exc}"
                    ) from exc
                except Exception as exc:
                    skipped += 1
                    self.log_queue.put(("log", f"Предупреждение: письмо #{index} пропущено: {exc}"))
                finally:
                    if index % PROGRESS_EVERY == 0 or index == total:
                        self.log_queue.put((
                            "progress", index, max(total, 1),
                            f"Проверено {index} из {total}; найдено {found}"
                        ))
                        if index % 500 == 0 or index == total:
                            self.log_queue.put(("log", f"Проверено {index}/{total}; найдено {found}"))

            finish_workbook(ws)
            save_safely(wb, output)
            if self.stop_event.is_set():
                message = f"Остановлено пользователем. Частичный результат сохранён: {output}"
            else:
                message = f"Выгрузка завершена. Найдено писем: {found}. Файл: {output}"
            if skipped:
                message += f" Пропущено писем при обработке: {skipped}."
            self.log_queue.put(("log", message))
            self.log_queue.put(("done", message, not self.stop_event.is_set()))
        except Exception as exc:
            if found:
                try:
                    finish_workbook(ws)
                    save_safely(wb, output)
                    partial = f"\nЧастичный результат сохранён: {output}"
                except Exception as save_exc:
                    partial = f"\nНе удалось сохранить частичный результат: {save_exc}"
            else:
                partial = "\nПисем ещё не выгружено; пустой Excel не создавался."
            self.log_queue.put(("error", f"{exc}{partial}"))
        finally:
            if mailbox is not None:
                try:
                    mailbox.logout()
                except Exception:
                    pass


def main():
    root = tk.Tk()
    try:
        root.iconbitmap(resource_path("app_icon.ico"))
    except Exception:
        pass
    try:
        root._app_icon_image = tk.PhotoImage(file=resource_path("app_icon.png"))
        root.iconphoto(True, root._app_icon_image)
    except Exception:
        pass
    try:
        ttk.Style().theme_use("vista")
    except tk.TclError:
        pass
    ExporterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
