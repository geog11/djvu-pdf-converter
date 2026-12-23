# -*- coding: utf-8 -*-
"""
Автономный конвертер DjVu <-> PDF для Windows 7 (Python 3.8+, Tkinter).
Использует внешние консольные утилиты из папки tools рядом с приложением:
  tools\\djvulibre\\ddjvu.exe
  tools\\pdf2djvu\\pdf2djvu.exe
"""

import ctypes
import locale
import os
import queue
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import uuid
from typing import Dict, List, Optional, Tuple

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk


APP_TITLE = "Конвертер DjVu ↔ PDF"
SUPPORTED_DJVU = (".djvu", ".djv")
SUPPORTED_PDF = (".pdf",)

DJVU_MODES: List[Tuple[str, str]] = [
    ("Цветной (color)", "color"),
    ("Чёрно-белый (black)", "black"),
    ("Передний план (foreground)", "foreground"),
    ("Фон (background)", "background"),
]

PDF_TEXT_MODES: List[Tuple[str, str]] = [
    ("По словам (по умолчанию)", "words"),
    ("По строкам (--lines)", "lines"),
    ("Без текста (--no-text)", "none"),
]

PDF_DPI_PRESETS = ("150", "200", "300", "400", "600")

PDF_JOBS_MODES: List[Tuple[str, str]] = [
    ("По умолчанию (1 поток)", "default"),
    ("Авто (-j 0, нужен OpenMP)", "auto"),
    ("2 потока (-j 2)", "2"),
    ("4 потока (-j 4)", "4"),
]


def get_app_dir() -> str:
    """Возвращает каталог запуска (.exe при сборке PyInstaller или .py)."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def enable_dpi_awareness_win7() -> None:
    """Включает базовое масштабирование DPI на Windows 7+ (без shcore.dll)."""
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


def get_subprocess_kwargs() -> dict:
    """Скрывает всплывающее консольное окно cmd на Windows."""
    kwargs: dict = {}
    if sys.platform == "win32":
        startupinfo = subprocess.STARTUPINFO()
        startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        startupinfo.wShowWindow = subprocess.SW_HIDE
        kwargs["startupinfo"] = startupinfo
        kwargs["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)
    return kwargs


def decode_output_bytes(data: bytes) -> str:
    """Безопасное декодирование вывода консольных утилит на Windows."""
    if not data:
        return ""
    try:
        return data.decode("utf-8")
    except UnicodeDecodeError:
        pass
    preferred = locale.getpreferredencoding(False) or "cp1251"
    return data.decode(preferred, errors="replace")


def format_size(num_bytes: int) -> str:
    size = float(num_bytes)
    for unit in ("Б", "КБ", "МБ", "ГБ"):
        if size < 1024.0 or unit == "ГБ":
            if unit == "Б":
                return f"{int(size)} {unit}"
            return f"{size:.2f} {unit}"
        size /= 1024.0
    return f"{num_bytes} Б"


def detect_direction(path: str) -> Optional[str]:
    ext = os.path.splitext(path)[1].lower()
    if ext in SUPPORTED_DJVU:
        return "djvu2pdf"
    if ext in SUPPORTED_PDF:
        return "pdf2djvu"
    return None


def direction_label(direction: str) -> str:
    return "DjVu → PDF" if direction == "djvu2pdf" else "PDF → DjVu"


def validate_page_range(raw: str) -> Optional[str]:
    cleaned = raw.replace(" ", "")
    if not cleaned:
        return ""
    if all(ch in "0123456789,-" for ch in cleaned):
        return cleaned
    return None


def find_ascii_temp_base(app_dir: str) -> Tuple[str, bool]:
    """
    Подбирает доступный для записи каталог только с ASCII-символами.
    Если все кандидаты содержат не-ASCII, возвращает системный TEMP и False.
    """
    candidates = [
        tempfile.gettempdir(),
        os.environ.get("PUBLIC", r"C:\Users\Public"),
        app_dir,
    ]
    for path in candidates:
        if path and path.isascii() and os.path.isdir(path):
            try:
                probe = tempfile.mkdtemp(prefix="djvuchk_", dir=path)
                os.rmdir(probe)
                return path, True
            except OSError:
                continue
    return tempfile.gettempdir(), False


def build_ddjvu_command(
    ddjvu_exe: str,
    in_path: str,
    out_path: str,
    quality: int,
    mode: str,
    page_range: str,
) -> List[str]:
    cmd = [ddjvu_exe, "-format=pdf", f"-mode={mode}"]
    if mode != "black":
        cmd.append(f"-quality={quality}")
    if page_range:
        cmd.append(f"-page={page_range}")
    cmd.append("-verbose")
    cmd.extend([in_path, out_path])
    return cmd


def build_pdf2djvu_command(
    pdf2djvu_exe: str,
    in_path: str,
    out_path: str,
    dpi: int,
    monochrome: bool,
    text_mode: str,
    keep_outline: bool,
    keep_hyperlinks: bool,
    keep_metadata: bool,
    jobs: str,
    page_range: str,
) -> List[str]:
    cmd = [pdf2djvu_exe, "-d", str(dpi)]
    if monochrome:
        cmd.append("--monochrome")
    if text_mode == "lines":
        cmd.append("--lines")
    elif text_mode == "none":
        cmd.append("--no-text")
    if not keep_outline:
        cmd.append("--no-outline")
    if not keep_hyperlinks:
        cmd.append("--no-hyperlinks")
    if not keep_metadata:
        cmd.append("--no-metadata")
    if jobs == "auto":
        cmd.extend(["-j", "0"])
    elif jobs != "default":
        cmd.extend(["-j", jobs])
    if page_range:
        cmd.extend(["-p", page_range])
    cmd.append("-v")
    cmd.extend(["-o", out_path, in_path])
    return cmd


def copy_replace_atomic(src: str, dst: str) -> None:
    """Копирует файл во временное имя в целевом каталоге и атомарно заменяет dst."""
    dst_dir = os.path.dirname(dst)
    os.makedirs(dst_dir, exist_ok=True)
    dst_tmp = f"{dst}.part_{uuid.uuid4().hex[:8]}"
    try:
        shutil.copy2(src, dst_tmp)
        os.replace(dst_tmp, dst)
    except Exception:
        if os.path.exists(dst_tmp):
            try:
                os.remove(dst_tmp)
            except OSError:
                pass
        raise


class ConverterApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("940x700")
        self.root.minsize(820, 600)

        self.app_dir = get_app_dir()
        self.ddjvu_path = os.path.join(self.app_dir, "tools", "djvulibre", "ddjvu.exe")
        self.pdf2djvu_path = os.path.join(self.app_dir, "tools", "pdf2djvu", "pdf2djvu.exe")

        # Очередь задач для фонового потока
        self.msg_queue: "queue.Queue[tuple]" = queue.Queue()
        self.cancel_event = threading.Event()
        self.worker_thread: Optional[threading.Thread] = None
        self.is_busy = False

        self._proc_lock = threading.Lock()
        self._current_proc: Optional[subprocess.Popen] = None

        # Элементы очереди файлов
        self.item_counter = 0
        self.items: Dict[str, dict] = {}
        self.path_set: set = set()
        self.last_output_dir: Optional[str] = None

        # Словари отображаемых подписей -> значений CLI
        self.djvu_mode_map = dict(DJVU_MODES)
        self.pdf_text_map = dict(PDF_TEXT_MODES)
        self.pdf_jobs_map = dict(PDF_JOBS_MODES)

        # Переменные интерфейса (доступны только из главного потока)
        self.var_include_subfolders = tk.BooleanVar(value=True)
        self.var_djvu_quality = tk.StringVar(value="85")
        self.var_djvu_mode = tk.StringVar(value=DJVU_MODES[0][0])

        self.var_pdf_dpi = tk.StringVar(value="300")
        self.var_pdf_mono = tk.BooleanVar(value=False)
        self.var_pdf_text = tk.StringVar(value=PDF_TEXT_MODES[0][0])
        self.var_pdf_outline = tk.BooleanVar(value=True)
        self.var_pdf_links = tk.BooleanVar(value=True)
        self.var_pdf_meta = tk.BooleanVar(value=True)
        self.var_pdf_jobs = tk.StringVar(value=PDF_JOBS_MODES[0][0])

        self.var_output_mode = tk.StringVar(value="same")
        self.var_output_dir = tk.StringVar(value="")
        self.var_overwrite = tk.BooleanVar(value=False)
        self.var_safe_paths = tk.BooleanVar(value=True)
        self.var_page_range = tk.StringVar(value="")

        self.var_status_ddjvu = tk.StringVar(value="")
        self.var_status_pdf2djvu = tk.StringVar(value="")
        self.var_progress_text = tk.StringVar(value="Готово к работе (0 / 0)")

        self._build_ui()
        self._refresh_engine_status()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.after(80, self._poll_queue)

    # ------------------------------------------------------------------ UI --
    def _build_ui(self) -> None:
        outer = ttk.Frame(self.root, padding=10)
        outer.pack(fill=tk.BOTH, expand=True)

        # 1. Панель состояния движков
        engines_frame = ttk.LabelFrame(outer, text="Движки в папке tools", padding=(8, 6))
        engines_frame.pack(fill=tk.X, pady=(0, 8))

        self.lbl_ddjvu = ttk.Label(engines_frame, textvariable=self.var_status_ddjvu)
        self.lbl_ddjvu.pack(side=tk.LEFT, padx=(0, 18))

        self.lbl_pdf2djvu = ttk.Label(engines_frame, textvariable=self.var_status_pdf2djvu)
        self.lbl_pdf2djvu.pack(side=tk.LEFT, padx=(0, 18))

        self.btn_check_engines = ttk.Button(
            engines_frame, text="Проверить движки", command=self._check_engines_cli
        )
        self.btn_check_engines.pack(side=tk.RIGHT)

        # 2. Список файлов для пакетной обработки
        files_frame = ttk.LabelFrame(outer, text="Очередь файлов", padding=8)
        files_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 8))

        toolbar = ttk.Frame(files_frame)
        toolbar.pack(fill=tk.X, pady=(0, 6))

        self.btn_add_files = ttk.Button(
            toolbar, text="Добавить файлы...", command=self._add_files
        )
        self.btn_add_files.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_add_folder = ttk.Button(
            toolbar, text="Добавить папку...", command=self._add_folder
        )
        self.btn_add_folder.pack(side=tk.LEFT, padx=(0, 6))

        self.chk_subfolders = ttk.Checkbutton(
            toolbar, text="Включая подпапки", variable=self.var_include_subfolders
        )
        self.chk_subfolders.pack(side=tk.LEFT, padx=(0, 14))

        self.btn_remove_sel = ttk.Button(
            toolbar, text="Удалить выбранные", command=self._remove_selected
        )
        self.btn_remove_sel.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_clear_list = ttk.Button(
            toolbar, text="Очистить список", command=self._clear_list
        )
        self.btn_clear_list.pack(side=tk.LEFT)

        tree_container = ttk.Frame(files_frame)
        tree_container.pack(fill=tk.BOTH, expand=True)

        columns = ("name", "direction", "status", "info")
        self.tree = ttk.Treeview(
            tree_container, columns=columns, show="headings", selectmode="extended"
        )
        self.tree.heading("name", text="Файл")
        self.tree.heading("direction", text="Направление")
        self.tree.heading("status", text="Статус")
        self.tree.heading("info", text="Информация")

        self.tree.column("name", width=310, minwidth=180, anchor=tk.W)
        self.tree.column("direction", width=110, minwidth=95, anchor=tk.CENTER)
        self.tree.column("status", width=110, minwidth=90, anchor=tk.CENTER)
        self.tree.column("info", width=330, minwidth=160, anchor=tk.W)

        y_scroll = ttk.Scrollbar(tree_container, orient=tk.VERTICAL, command=self.tree.yview)
        x_scroll = ttk.Scrollbar(tree_container, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")
        tree_container.rowconfigure(0, weight=1)
        tree_container.columnconfigure(0, weight=1)

        self.tree.bind("<Double-1>", self._on_tree_double_click)
        self.tree.bind("<Delete>", lambda _e: self._remove_selected())

        # 3. Настройки конвертации и вывода
        settings_container = ttk.Frame(outer)
        settings_container.pack(fill=tk.X, pady=(0, 8))
        settings_container.columnconfigure(0, weight=1)
        settings_container.columnconfigure(1, weight=1)

        # 3a. DjVu -> PDF
        djvu_box = ttk.LabelFrame(settings_container, text="DjVu → PDF (ddjvu)", padding=8)
        djvu_box.grid(row=0, column=0, sticky="nsew", padx=(0, 4))

        ttk.Label(djvu_box, text="Качество JPEG (25–100):").grid(
            row=0, column=0, sticky=tk.W, pady=2
        )
        self.spin_quality = ttk.Spinbox(
            djvu_box, from_=25, to=100, increment=5, textvariable=self.var_djvu_quality, width=8
        )
        self.spin_quality.grid(row=0, column=1, sticky=tk.W, padx=(8, 0), pady=2)

        ttk.Label(djvu_box, text="Цветовой режим:").grid(row=1, column=0, sticky=tk.W, pady=2)
        self.cmb_djvu_mode = ttk.Combobox(
            djvu_box,
            textvariable=self.var_djvu_mode,
            values=[lbl for lbl, _ in DJVU_MODES],
            state="readonly",
            width=26,
        )
        self.cmb_djvu_mode.grid(row=1, column=1, sticky=tk.W, padx=(8, 0), pady=2)

        ttk.Label(
            djvu_box,
            text="Совет: значения выше 100 в ddjvu отключают JPEG,\nпоэтому диапазон ограничен 25–100.",
            foreground="#555555",
        ).grid(row=2, column=0, columnspan=2, sticky=tk.W, pady=(8, 0))

        # 3b. PDF -> DjVu
        pdf_box = ttk.LabelFrame(settings_container, text="PDF → DjVu (pdf2djvu)", padding=8)
        pdf_box.grid(row=0, column=1, sticky="nsew", padx=(4, 0))

        ttk.Label(pdf_box, text="Разрешение (DPI):").grid(row=0, column=0, sticky=tk.W, pady=2)
        self.cmb_dpi = ttk.Combobox(
            pdf_box, textvariable=self.var_pdf_dpi, values=PDF_DPI_PRESETS, width=8
        )
        self.cmb_dpi.grid(row=0, column=1, sticky=tk.W, padx=(8, 0), pady=2)

        self.chk_mono = ttk.Checkbutton(
            pdf_box, text="Чёрно-белый режим (--monochrome)", variable=self.var_pdf_mono
        )
        self.chk_mono.grid(row=0, column=2, sticky=tk.W, padx=(12, 0), pady=2)

        ttk.Label(pdf_box, text="Текстовый слой:").grid(row=1, column=0, sticky=tk.W, pady=2)
        self.cmb_pdf_text = ttk.Combobox(
            pdf_box,
            textvariable=self.var_pdf_text,
            values=[lbl for lbl, _ in PDF_TEXT_MODES],
            state="readonly",
            width=24,
        )
        self.cmb_pdf_text.grid(row=1, column=1, columnspan=2, sticky=tk.W, padx=(8, 0), pady=2)

        ttk.Label(pdf_box, text="Потоки:").grid(row=2, column=0, sticky=tk.W, pady=2)
        self.cmb_pdf_jobs = ttk.Combobox(
            pdf_box,
            textvariable=self.var_pdf_jobs,
            values=[lbl for lbl, _ in PDF_JOBS_MODES],
            state="readonly",
            width=24,
        )
        self.cmb_pdf_jobs.grid(row=2, column=1, columnspan=2, sticky=tk.W, padx=(8, 0), pady=2)

        flags_row = ttk.Frame(pdf_box)
        flags_row.grid(row=3, column=0, columnspan=3, sticky=tk.W, pady=(4, 0))
        ttk.Checkbutton(flags_row, text="Закладки", variable=self.var_pdf_outline).pack(
            side=tk.LEFT, padx=(0, 10)
        )
        ttk.Checkbutton(flags_row, text="Ссылки", variable=self.var_pdf_links).pack(
            side=tk.LEFT, padx=(0, 10)
        )
        ttk.Checkbutton(flags_row, text="Метаданные", variable=self.var_pdf_meta).pack(
            side=tk.LEFT
        )

        # 3c. Общие параметры сохранения
        out_box = ttk.LabelFrame(outer, text="Сохранение и общие параметры", padding=8)
        out_box.pack(fill=tk.X, pady=(0, 8))

        row1 = ttk.Frame(out_box)
        row1.pack(fill=tk.X, pady=(0, 4))

        ttk.Radiobutton(
            row1,
            text="Рядом с исходным файлом",
            variable=self.var_output_mode,
            value="same",
            command=self._toggle_output_dir_state,
        ).pack(side=tk.LEFT, padx=(0, 14))

        ttk.Radiobutton(
            row1,
            text="В выбранную папку:",
            variable=self.var_output_mode,
            value="custom",
            command=self._toggle_output_dir_state,
        ).pack(side=tk.LEFT, padx=(0, 6))

        self.ent_output_dir = ttk.Entry(row1, textvariable=self.var_output_dir, state="disabled")
        self.ent_output_dir.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 6))

        self.btn_browse_out = ttk.Button(
            row1, text="Обзор...", command=self._browse_output_dir, state="disabled"
        )
        self.btn_browse_out.pack(side=tk.LEFT)

        row2 = ttk.Frame(out_box)
        row2.pack(fill=tk.X)

        ttk.Checkbutton(
            row2, text="Перезаписывать существующие файлы", variable=self.var_overwrite
        ).pack(side=tk.LEFT, padx=(0, 14))

        ttk.Checkbutton(
            row2,
            text="Безопасные ASCII-пути (обход кириллицы/пробелов через temp)",
            variable=self.var_safe_paths,
        ).pack(side=tk.LEFT, padx=(0, 14))

        ttk.Label(row2, text="Страницы (необяз.):").pack(side=tk.LEFT, padx=(0, 4))
        self.ent_pages = ttk.Entry(row2, textvariable=self.var_page_range, width=14)
        self.ent_pages.pack(side=tk.LEFT)
        ttk.Label(row2, text="(напр. 1-5,8)", foreground="#555555").pack(side=tk.LEFT, padx=(4, 0))

        # 4. Управление и прогресс
        ctrl_frame = ttk.Frame(outer)
        ctrl_frame.pack(fill=tk.X, pady=(0, 6))

        self.btn_start = ttk.Button(
            ctrl_frame, text="Начать конвертацию", command=self._start_conversion
        )
        self.btn_start.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_cancel = ttk.Button(
            ctrl_frame, text="Отмена", command=self._cancel_operation, state="disabled"
        )
        self.btn_cancel.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_open_out = ttk.Button(
            ctrl_frame, text="Открыть папку результата", command=self._open_last_output
        )
        self.btn_open_out.pack(side=tk.LEFT, padx=(0, 14))

        self.progress = ttk.Progressbar(ctrl_frame, orient=tk.HORIZONTAL, mode="determinate")
        self.progress.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))

        ttk.Label(ctrl_frame, textvariable=self.var_progress_text, width=22, anchor=tk.E).pack(
            side=tk.RIGHT
        )

        # 5. Журнал работы
        log_frame = ttk.LabelFrame(outer, text="Журнал", padding=6)
        log_frame.pack(fill=tk.BOTH, expand=False)

        log_top = ttk.Frame(log_frame)
        log_top.pack(fill=tk.X, pady=(0, 4))
        ttk.Label(
            log_top,
            text="Двойной клик по строке в очереди открывает папку файла.",
            foreground="#555555",
        ).pack(side=tk.LEFT)
        ttk.Button(log_top, text="Очистить журнал", command=self._clear_log).pack(side=tk.RIGHT)

        mono_font = ("Consolas", 9) if sys.platform == "win32" else ("Courier", 9)
        self.txt_log = scrolledtext.ScrolledText(
            log_frame, height=8, wrap=tk.WORD, state=tk.DISABLED, font=mono_font
        )
        self.txt_log.pack(fill=tk.BOTH, expand=True)

    # ------------------------------------------------------------ Helpers --
    def _log(self, text: str) -> None:
        timestamp = time.strftime("%H:%M:%S")
        self.txt_log.configure(state=tk.NORMAL)
        self.txt_log.insert(tk.END, f"[{timestamp}] {text}\n")
        self.txt_log.see(tk.END)
        self.txt_log.configure(state=tk.DISABLED)

    def _clear_log(self) -> None:
        self.txt_log.configure(state=tk.NORMAL)
        self.txt_log.delete("1.0", tk.END)
        self.txt_log.configure(state=tk.DISABLED)

    def _refresh_engine_status(self) -> None:
        if os.path.isfile(self.ddjvu_path):
            self.var_status_ddjvu.set("ddjvu.exe: найден")
            self.lbl_ddjvu.configure(foreground="#0a6b2b")
        else:
            self.var_status_ddjvu.set("ddjvu.exe: не найден")
            self.lbl_ddjvu.configure(foreground="#a81b1b")

        if os.path.isfile(self.pdf2djvu_path):
            self.var_status_pdf2djvu.set("pdf2djvu.exe: найден")
            self.lbl_pdf2djvu.configure(foreground="#0a6b2b")
        else:
            self.var_status_pdf2djvu.set("pdf2djvu.exe: не найден")
            self.lbl_pdf2djvu.configure(foreground="#a81b1b")

    def _toggle_output_dir_state(self) -> None:
        if self.is_busy:
            return
        state = "normal" if self.var_output_mode.get() == "custom" else "disabled"
        self.ent_output_dir.configure(state=state)
        self.btn_browse_out.configure(state=state)

    def _set_busy(self, busy: bool) -> None:
        self.is_busy = busy
        state = "disabled" if busy else "normal"
        for widget in (
            self.btn_add_files,
            self.btn_add_folder,
            self.chk_subfolders,
            self.btn_remove_sel,
            self.btn_clear_list,
            self.btn_check_engines,
            self.btn_start,
        ):
            widget.configure(state=state)
        self.btn_cancel.configure(state="normal" if busy else "disabled")
        if busy:
            self.ent_output_dir.configure(state="disabled")
            self.btn_browse_out.configure(state="disabled")
        else:
            self._toggle_output_dir_state()

    def _update_progress_idle(self) -> None:
        total = len(self.items)
        self.progress.configure(maximum=max(total, 1), value=0)
        self.var_progress_text.set(f"В очереди: {total}")

    # ------------------------------------------------------- Queue actions --
    def _add_path(self, raw_path: str) -> bool:
        path = os.path.abspath(raw_path)
        norm = os.path.normcase(path)
        if norm in self.path_set:
            return False
        direction = detect_direction(path)
        if direction is None or not os.path.isfile(path):
            return False

        self.item_counter += 1
        iid = f"item_{self.item_counter}"
        size_str = format_size(os.path.getsize(path))
        self.items[iid] = {
            "src": path,
            "norm": norm,
            "direction": direction,
            "dst": None,
        }
        self.path_set.add(norm)
        self.tree.insert(
            "",
            tk.END,
            iid=iid,
            values=(os.path.basename(path), direction_label(direction), "Ожидание", size_str),
        )
        return True

    def _add_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="Выберите файлы DjVu или PDF",
            filetypes=[
                ("Поддерживаемые (*.djvu;*.djv;*.pdf)", "*.djvu *.djv *.pdf"),
                ("Документы DjVu (*.djvu;*.djv)", "*.djvu *.djv"),
                ("Документы PDF (*.pdf)", "*.pdf"),
                ("Все файлы (*.*)", "*.*"),
            ],
        )
        if not paths:
            return
        added = sum(1 for p in paths if self._add_path(p))
        self._log(f"Добавлено файлов: {added} (пропущено дубликатов/неподдерживаемых: {len(paths) - added}).")
        self._update_progress_idle()

    def _add_folder(self) -> None:
        folder = filedialog.askdirectory(title="Выберите папку с файлами DjVu/PDF")
        if not folder:
            return
        recursive = self.var_include_subfolders.get()
        added = 0
        if recursive:
            for root_dir, _dirs, files in os.walk(folder):
                for fname in sorted(files):
                    full = os.path.join(root_dir, fname)
                    if detect_direction(full) is not None and self._add_path(full):
                        added += 1
        else:
            for fname in sorted(os.listdir(folder)):
                full = os.path.join(folder, fname)
                if os.path.isfile(full) and detect_direction(full) is not None:
                    if self._add_path(full):
                        added += 1
        self._log(f"Из папки «{folder}» добавлено файлов: {added}.")
        self._update_progress_idle()

    def _remove_selected(self) -> None:
        if self.is_busy:
            return
        selected = list(self.tree.selection())
        for iid in selected:
            entry = self.items.pop(iid, None)
            if entry is not None:
                self.path_set.discard(entry["norm"])
            self.tree.delete(iid)
        self._update_progress_idle()

    def _clear_list(self) -> None:
        if self.is_busy:
            return
        self.tree.delete(*self.tree.get_children())
        self.items.clear()
        self.path_set.clear()
        self._update_progress_idle()

    def _browse_output_dir(self) -> None:
        folder = filedialog.askdirectory(title="Выберите папку для сохранения результатов")
        if folder:
            self.var_output_dir.set(os.path.normpath(folder))

    def _open_folder(self, folder: str) -> None:
        if not folder or not os.path.isdir(folder):
            messagebox.showinfo(APP_TITLE, "Папка пока не создана или недоступна.")
            return
        try:
            if sys.platform == "win32":
                os.startfile(folder)  # type: ignore[attr-defined]
            else:
                subprocess.Popen(["xdg-open", folder])
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Не удалось открыть папку:\n{exc}")

    def _open_last_output(self) -> None:
        folder = self.last_output_dir
        if not folder and self.var_output_mode.get() == "custom":
            folder = self.var_output_dir.get().strip()
        if not folder and self.items:
            first = next(iter(self.items.values()))
            folder = os.path.dirname(first["src"])
        self._open_folder(folder or "")

    def _on_tree_double_click(self, _event: tk.Event) -> None:
        sel = self.tree.selection()
        if not sel:
            return
        entry = self.items.get(sel[0])
        if not entry:
            return
        target = entry.get("dst") or entry["src"]
        self._open_folder(os.path.dirname(target))

    # ------------------------------------------------------ Engine checks --
    def _check_engines_cli(self) -> None:
        if self.is_busy:
            return
        self._refresh_engine_status()
        self._set_busy(True)
        self.cancel_event.clear()
        self._log("Проверка запуска движков из папки tools...")
        t = threading.Thread(target=self._worker_check_engines, daemon=True)
        t.start()

    def _worker_check_engines(self) -> None:
        checks = [
            ("pdf2djvu.exe", self.pdf2djvu_path, [self.pdf2djvu_path, "--version"]),
            ("ddjvu.exe", self.ddjvu_path, [self.ddjvu_path, "--help"]),
        ]
        for label, exe_path, cmd in checks:
            if not os.path.isfile(exe_path):
                self.msg_queue.put(("log", f"[ПРОПУСК] Не найден файл: {exe_path}"))
                continue
            try:
                proc = subprocess.run(
                    cmd,
                    cwd=os.path.dirname(exe_path),
                    stdin=subprocess.DEVNULL,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.STDOUT,
                    timeout=15,
                    **get_subprocess_kwargs(),
                )
                text = decode_output_bytes(proc.stdout).strip()
                first_lines = [ln.strip() for ln in text.splitlines() if ln.strip()][:3]
                summary = " | ".join(first_lines) if first_lines else "(пустой вывод)"
                self.msg_queue.put(
                    ("log", f"[{label}] Код возврата={proc.returncode} -> {summary}")
                )
            except Exception as exc:
                self.msg_queue.put(("log", f"[{label}] Ошибка запуска: {exc}"))
        self.msg_queue.put(("check_done",))

    # --------------------------------------------------------- Conversion --
    def _collect_and_validate_settings(self) -> Optional[dict]:
        try:
            quality = int(self.var_djvu_quality.get().strip())
        except ValueError:
            messagebox.showwarning(APP_TITLE, "Качество JPEG должно быть целым числом от 25 до 100.")
            return None
        if not (25 <= quality <= 100):
            messagebox.showwarning(APP_TITLE, "Укажите качество JPEG в диапазоне от 25 до 100.")
            return None

        try:
            dpi = int(self.var_pdf_dpi.get().strip())
        except ValueError:
            messagebox.showwarning(APP_TITLE, "DPI должен быть целым числом от 72 до 6000.")
            return None
        if not (72 <= dpi <= 6000):
            messagebox.showwarning(APP_TITLE, "Укажите DPI в диапазоне от 72 до 6000.")
            return None

        pages = validate_page_range(self.var_page_range.get())
        if pages is None:
            messagebox.showwarning(
                APP_TITLE, "Неверный диапазон страниц. Допустимы цифры, запятые и дефисы (например: 1-5,8)."
            )
            return None

        out_mode = self.var_output_mode.get()
        out_dir = self.var_output_dir.get().strip()
        if out_mode == "custom":
            if not out_dir:
                messagebox.showwarning(APP_TITLE, "Укажите папку для сохранения результатов.")
                return None
            try:
                os.makedirs(out_dir, exist_ok=True)
            except OSError as exc:
                messagebox.showerror(APP_TITLE, f"Не удалось создать папку сохранения:\n{exc}")
                return None

        return {
            "djvu_quality": quality,
            "djvu_mode": self.djvu_mode_map[self.var_djvu_mode.get()],
            "pdf_dpi": dpi,
            "pdf_mono": self.var_pdf_mono.get(),
            "pdf_text": self.pdf_text_map[self.var_pdf_text.get()],
            "pdf_outline": self.var_pdf_outline.get(),
            "pdf_links": self.var_pdf_links.get(),
            "pdf_meta": self.var_pdf_meta.get(),
            "pdf_jobs": self.pdf_jobs_map[self.var_pdf_jobs.get()],
            "out_mode": out_mode,
            "out_dir": out_dir,
            "overwrite": self.var_overwrite.get(),
            "safe_paths": self.var_safe_paths.get(),
            "page_range": pages,
        }

    def _start_conversion(self) -> None:
        if self.is_busy:
            return
        self._refresh_engine_status()
        if not self.items:
            messagebox.showinfo(APP_TITLE, "Сначала добавьте хотя бы один файл DjVu или PDF.")
            return

        cfg = self._collect_and_validate_settings()
        if cfg is None:
            return

        # Формируем снимок задач для фонового потока
        tasks = []
        need_djvu2pdf = False
        need_pdf2djvu = False
        for iid in self.tree.get_children():
            entry = self.items[iid]
            tasks.append({"iid": iid, "src": entry["src"], "direction": entry["direction"]})
            if entry["direction"] == "djvu2pdf":
                need_djvu2pdf = True
            else:
                need_pdf2djvu = True

        if need_djvu2pdf and not os.path.isfile(self.ddjvu_path):
            messagebox.showwarning(
                APP_TITLE,
                f"Не найден движок для DjVu → PDF:\n{self.ddjvu_path}\n"
                "Файлы DjVu будут помечены как ошибка.",
            )
        if need_pdf2djvu and not os.path.isfile(self.pdf2djvu_path):
            messagebox.showwarning(
                APP_TITLE,
                f"Не найден движок для PDF → DjVu:\n{self.pdf2djvu_path}\n"
                "Файлы PDF будут помечены как ошибка.",
            )

        for task in tasks:
            self.tree.set(task["iid"], "status", "В очереди")

        self.progress.configure(maximum=len(tasks), value=0)
        self.var_progress_text.set(f"0 / {len(tasks)}")
        self.cancel_event.clear()
        self._set_busy(True)

        self._log(f"Старт пакетной конвертации: файлов = {len(tasks)}.")
        self.worker_thread = threading.Thread(
            target=self._worker_convert, args=(tasks, cfg), daemon=True
        )
        self.worker_thread.start()

    def _cancel_operation(self) -> None:
        if not self.is_busy:
            return
        self.cancel_event.set()
        self._log("Запрошена отмена...")
        with self._proc_lock:
            proc = self._current_proc
            if proc is not None and proc.poll() is None:
                try:
                    proc.terminate()
                except OSError:
                    pass

    def _worker_convert(self, tasks: List[dict], cfg: dict) -> None:
        total = len(tasks)
        done_ok = 0
        skipped = 0
        errors = 0
        cancelled = False

        staging_base, is_ascii_base = find_ascii_temp_base(self.app_dir)
        if cfg["safe_paths"] and not is_ascii_base:
            self.msg_queue.put(
                (
                    "log",
                    f"Внимание: не найдена ASCII-папка для temp, используется {staging_base}.",
                )
            )

        for index, task in enumerate(tasks, start=1):
            if self.cancel_event.is_set():
                self.msg_queue.put(("item", task["iid"], "Отменён", "Остановлено пользователем", None))
                cancelled = True
                continue

            iid = task["iid"]
            src = task["src"]
            direction = task["direction"]
            out_ext = ".pdf" if direction == "djvu2pdf" else ".djvu"
            exe_path = self.ddjvu_path if direction == "djvu2pdf" else self.pdf2djvu_path

            if not os.path.isfile(src):
                errors += 1
                self.msg_queue.put(("item", iid, "Ошибка", "Исходный файл не найден", None))
                self.msg_queue.put(("progress", index, total))
                continue

            if not os.path.isfile(exe_path):
                errors += 1
                self.msg_queue.put(
                    ("item", iid, "Ошибка", f"Не найден {os.path.basename(exe_path)}", None)
                )
                self.msg_queue.put(("progress", index, total))
                continue

            out_dir = os.path.dirname(src) if cfg["out_mode"] == "same" else cfg["out_dir"]
            stem = os.path.splitext(os.path.basename(src))[0]
            dst = os.path.join(out_dir, stem + out_ext)

            if os.path.normcase(os.path.abspath(src)) == os.path.normcase(os.path.abspath(dst)):
                errors += 1
                self.msg_queue.put(("item", iid, "Ошибка", "Входной и выходной пути совпадают", None))
                self.msg_queue.put(("progress", index, total))
                continue

            if os.path.exists(dst) and not cfg["overwrite"]:
                skipped += 1
                self.msg_queue.put(("item", iid, "Пропущен", "Файл уже существует", dst))
                self.msg_queue.put(("log", f"Пропущен (уже существует): {dst}"))
                self.msg_queue.put(("progress", index, total))
                continue

            self.msg_queue.put(("item", iid, "В работе...", "Конвертация...", dst))
            self.msg_queue.put(("log", f"[{index}/{total}] {direction_label(direction)}: {src}"))

            dst_exists = os.path.exists(dst)
            use_staging = (
                cfg["safe_paths"] and (not src.isascii() or not dst.isascii())
            ) or dst_exists

            work_dir: Optional[str] = None
            in_arg = src
            out_arg = dst
            started = time.time()

            try:
                os.makedirs(out_dir, exist_ok=True)
                if use_staging:
                    work_dir = tempfile.mkdtemp(prefix="djvupdf_", dir=staging_base)
                    in_ext = os.path.splitext(src)[1].lower() or (".djvu" if direction == "djvu2pdf" else ".pdf")
                    in_arg = os.path.join(work_dir, f"input{in_ext}")
                    out_arg = os.path.join(work_dir, f"output{out_ext}")
                    shutil.copy2(src, in_arg)

                if direction == "djvu2pdf":
                    cmd = build_ddjvu_command(
                        exe_path, in_arg, out_arg, cfg["djvu_quality"], cfg["djvu_mode"], cfg["page_range"]
                    )
                else:
                    cmd = build_pdf2djvu_command(
                        exe_path,
                        in_arg,
                        out_arg,
                        cfg["pdf_dpi"],
                        cfg["pdf_mono"],
                        cfg["pdf_text"],
                        cfg["pdf_outline"],
                        cfg["pdf_links"],
                        cfg["pdf_meta"],
                        cfg["pdf_jobs"],
                        cfg["page_range"],
                    )

                returncode, last_lines = self._run_engine(cmd, os.path.dirname(exe_path))

                if self.cancel_event.is_set():
                    cancelled = True
                    if not use_staging and not dst_exists and os.path.exists(dst):
                        try:
                            os.remove(dst)
                        except OSError:
                            pass
                    self.msg_queue.put(("item", iid, "Отменён", "Прервано", None))
                    self.msg_queue.put(("log", f"Отменено: {os.path.basename(src)}"))
                    self.msg_queue.put(("progress", index, total))
                    continue

                if returncode != 0:
                    errors += 1
                    if not use_staging and not dst_exists and os.path.exists(dst):
                        try:
                            os.remove(dst)
                        except OSError:
                            pass
                    reason = last_lines[-1] if last_lines else f"Код возврата {returncode}"
                    self.msg_queue.put(("item", iid, "Ошибка", reason[:120], None))
                    self.msg_queue.put(("log", f"Ошибка (код {returncode}): {reason}"))
                elif not os.path.isfile(out_arg) or os.path.getsize(out_arg) == 0:
                    errors += 1
                    if not use_staging and not dst_exists and os.path.exists(dst):
                        try:
                            os.remove(dst)
                        except OSError:
                            pass
                    self.msg_queue.put(("item", iid, "Ошибка", "Создан пустой файл", None))
                    self.msg_queue.put(("log", "Ошибка: выходной файл отсутствует или пуст."))
                else:
                    if use_staging:
                        copy_replace_atomic(out_arg, dst)
                    elapsed = time.time() - started
                    src_sz = format_size(os.path.getsize(src))
                    dst_sz = format_size(os.path.getsize(dst))
                    done_ok += 1
                    info = f"{src_sz} → {dst_sz} ({elapsed:.1f} с)"
                    self.msg_queue.put(("item", iid, "Готово", info, dst))
                    self.msg_queue.put(("last_out", out_dir))
                    self.msg_queue.put(("log", f"Готово: {dst} [{info}]"))

            except Exception as exc:
                errors += 1
                self.msg_queue.put(("item", iid, "Ошибка", str(exc)[:120], None))
                self.msg_queue.put(("log", f"Исключение: {exc}"))
            finally:
                if work_dir and os.path.isdir(work_dir):
                    shutil.rmtree(work_dir, ignore_errors=True)

            self.msg_queue.put(("progress", index, total))

        self.msg_queue.put(("batch_done", done_ok, skipped, errors, cancelled))

    def _run_engine(self, cmd: List[str], cwd: str) -> Tuple[int, List[str]]:
        last_lines: List[str] = []
        proc = subprocess.Popen(
            cmd,
            cwd=cwd,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            **get_subprocess_kwargs(),
        )
        with self._proc_lock:
            self._current_proc = proc

        try:
            assert proc.stdout is not None
            for raw_line in iter(proc.stdout.readline, b""):
                line = decode_output_bytes(raw_line).strip()
                if line:
                    last_lines.append(line)
                    if len(last_lines) > 10:
                        last_lines.pop(0)
                    # Выводим только информативные строки, не перегружая лог
                    if len(line) <= 240:
                        self.msg_queue.put(("log", f"  {line}"))
                if self.cancel_event.is_set():
                    break

            if self.cancel_event.is_set() and proc.poll() is None:
                try:
                    proc.terminate()
                    proc.wait(timeout=3)
                except subprocess.TimeoutExpired:
                    proc.kill()
                    proc.wait(timeout=3)
            else:
                proc.wait()
            return proc.returncode if proc.returncode is not None else -1, last_lines
        finally:
            if proc.stdout is not None:
                try:
                    proc.stdout.close()
                except OSError:
                    pass
            with self._proc_lock:
                self._current_proc = None

    # ------------------------------------------------------------ Polling --
    def _poll_queue(self) -> None:
        try:
            while True:
                msg = self.msg_queue.get_nowait()
                kind = msg[0]
                if kind == "log":
                    self._log(msg[1])
                elif kind == "item":
                    _, iid, status, info, dst = msg
                    if iid in self.items:
                        self.tree.set(iid, "status", status)
                        self.tree.set(iid, "info", info)
                        if dst is not None:
                            self.items[iid]["dst"] = dst
                elif kind == "progress":
                    _, current, total = msg
                    self.progress.configure(maximum=max(total, 1), value=current)
                    self.var_progress_text.set(f"{current} / {total}")
                elif kind == "last_out":
                    self.last_output_dir = msg[1]
                elif kind == "check_done":
                    self._set_busy(False)
                    self._log("Проверка завершена.")
                elif kind == "batch_done":
                    _, done_ok, skipped, errors, cancelled = msg
                    self._set_busy(False)
                    summary = (
                        f"Завершено. Успешно: {done_ok}, пропущено: {skipped}, ошибок: {errors}"
                        + (" (была отмена)." if cancelled else ".")
                    )
                    self._log(summary)
                    self.var_progress_text.set(f"Готово: {done_ok} | Ошибок: {errors}")
        except queue.Empty:
            pass
        self.root.after(80, self._poll_queue)

    def _on_close(self) -> None:
        if self.is_busy:
            if not messagebox.askyesno(
                APP_TITLE, "Сейчас идёт конвертация. Остановить её и закрыть программу?"
            ):
                return
            self._cancel_operation()
        self.root.destroy()


def main() -> None:
    enable_dpi_awareness_win7()
    root = tk.Tk()
    ConverterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
