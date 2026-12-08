# =============================================================================
#  СБОРЩИК ТЕКСТОВЫХ ФАЙЛОВ  (file_assembler.py)  —  версия 3.1
# =============================================================================
#
#  НАЗНАЧЕНИЕ
#  ----------
#  Программа предназначена для объединения множества отдельных текстовых
#  файлов (.txt) в один длинный итоговый файл. Удобна для сборки конспектов,
#  лекций, вопросов/ответов, тестов и других материалов, разбитых по
#  отдельным файлам (001.txt … 150.txt), с возможностью вручную указать,
#  куда вставить нечисловые фрагменты — в начало или в конец.
#
#  АВТОР
#  -----
#  Болтаев Бобирхон Сайфуллаевич
#  E-mail: dr.bbs03@gmail.com
#  © Все права защищены.
#
#  НОВОЕ В ВЕРСИИ 3.1
#  ------------------
#  • Журнал автоматически очищается при запуске программы.
#  • В журнал пишется приветственная строка с датой, версией,
#    статусом drag & drop и звука.
#
#  НОВОЕ В ВЕРСИИ 3.0
#  ------------------
#  • Два режима источника: «Вся папка» / «Выбранные файлы».
#  • Кнопка «Выбрать файлы…» — избирательный выбор любых .txt
#    из любой папки (askopenfilenames).
#  • Список выбранных файлов с прокруткой, удалением и очисткой.
#  • Drag & drop отдельных файлов И папок (через tkinterdnd2).
#  • Если tkinterdnd2 не установлен — программа работает без DnD,
#    в интерфейсе это явно указано, при попытке перетаскивания
#    показывается подсказка.
#  • В режиме «Выбранные файлы» папка указывать НЕ обязательно —
#    файлы могут быть из разных папок.
#
#  НОВОЕ В ВЕРСИИ 2.1
#  ------------------
#  • Звуковой сигнал по завершении сборки (кроссплатформенно).
#  • Галочка «Звуковой сигнал по завершении».
#
#  НОВОЕ В ВЕРСИИ 2.0
#  ------------------
#  • Сохранение настроек между запусками (settings.json).
#  • Прогресс-бар при сборке.
#  • Настраиваемый разделитель между фрагментами.
#  • Выбор кодировки чтения (UTF-8 / cp1251 / авто).
#  • Кнопка «Открыть папку с результатом».
#  • Экспорт журнала в файл.
#
#  ТРЕБОВАНИЯ
#  ----------
#  Python 3.7+ и стандартная библиотека (tkinter).
#  На Linux:  sudo apt install python3-tk
#  Для drag & drop (опционально):  pip install tkinterdnd2
#
#  ЗАПУСК
#  ------
#      python file_assembler.py
#
#  ГОРЯЧИЕ КЛАВИШИ
#  ---------------
#  Esc — закрыть окно справки.
#
# =============================================================================


import os
import sys
import json
import time
import shutil
import subprocess
import webbrowser
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import re
from datetime import datetime


# ---------- Опциональный drag & drop ----------
try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
    DND_AVAILABLE = True
except Exception:
    DND_AVAILABLE = False

# ---------- Платформенный звук ----------
if sys.platform.startswith("win"):
    try:
        import winsound
        WINSOUND_AVAILABLE = True
    except Exception:
        WINSOUND_AVAILABLE = False
else:
    WINSOUND_AVAILABLE = False


APP_VERSION = "3.1"
AUTHOR_EMAIL = "dr.bbs03@gmail.com"
SETTINGS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "settings.json")


HELP_CONTENT = [
    (f"СБОРЩИК ТЕКСТОВЫХ ФАЙЛОВ — справка (v{APP_VERSION})\n", "title"),
    ("\nНАЗНАЧЕНИЕ\n", "h2"),
    ("Программа объединяет множество отдельных текстовых файлов (.txt)\n"
     "в один длинный итоговый файл. Подходит для сборки конспектов,\n"
     "лекций, вопросов/ответов, тестов и других материалов, разбитых\n"
     "по отдельным файлам (001.txt … 150.txt), с возможностью вручную\n"
     "указать, куда вставить нечисловые фрагменты — в начало или в конец.\n", "body"),
    
    ("\nИСТОЧНИК ФАЙЛОВ — ДВА РЕЖИМА\n", "h2"),
    ("• «Вся папка» — берутся все .txt из выбранной папки (старый режим).\n\n"
     "• «Выбранные файлы» — можно выбрать ЛЮБЫЕ .txt-файлы\n"
     "  из ЛЮБЫХ папок (кнопка «Выбрать файлы…»).\n"
     "  Список выбранных файлов отображается в окне; можно удалять\n"
     "  отдельные файлы и очищать весь список.\n"
     "  В этом режиме папку указывать НЕ нужно.\n", "body"),
    
    ("\nDRAG & DROP\n", "h2"),
    ("• Поддерживается перетаскивание как папок, так и отдельных файлов.\n"
     "• Работает только если установлен пакет tkinterdnd2:\n"
     "      pip install tkinterdnd2\n"
     "• Если пакет не установлен — программа работает как обычно,\n"
     "  но drag & drop недоступен (об этом есть надпись в интерфейсе).\n"
     "• Перетащенные .txt-файлы автоматически попадают в список\n"
     "  «Выбранные файлы» и включают соответствующий режим.\n"
     "• Перетащенная папка автоматически устанавливается как исходная.\n", "body"),
    
    ("\nЖУРНАЛ\n", "h2"),
    ("• Журнал автоматически очищается при каждом запуске программы.\n"
     "• В начале сессии пишется приветственная строка с датой,\n"
     "  версией, статусом drag & drop и звука.\n"
     "• Журнал можно сохранить в файл кнопкой «💾 Сохранить журнал».\n", "body"),
    
    ("\nКАК ПОЛЬЗОВАТЬСЯ\n", "h2"),
    ("1. Выберите источник:\n"
     "   • «Вся папка» → укажите папку через Browse...\n"
     "   • «Выбранные файлы» → нажмите «Выбрать файлы…» или\n"
     "     перетащите файлы/папку в окно (если доступно DnD).\n\n"
     "2. Укажите папку сохранения и имя итогового файла.\n"
     "3. Настройте параметры (разделитель, кодировка, звук).\n"
     "4. Нажмите «▶ Собрать файл».\n", "body"),
    
    ("\nПОРЯДОК СБОРКИ\n", "h2"),
    ("• Файлы 001.txt … 150.txt сортируются по номеру и идут в середину.\n"
     "• Для каждого файла с НЕчисловым именем откроется диалог:\n"
     "     В начало / В конец / Пропустить.\n"
     "• Итог: [файлы «в начало»] + [001…150] + [файлы «в конец»].\n", "body"),
    
    ("\nЧТО НЕ ТРОГАЕТСЯ\n", "h2"),
    ("• .pdf, .doc, .docx, .xlsx, картинки и прочие форматы.\n"
     "• Подпапки (при режиме «Вся папка»).\n"
     "• Сам итоговый файл (исключается из исходных).\n", "body"),
    
    ("\nДОПОЛНИТЕЛЬНО\n", "h2"),
    ("• После сборки доступна кнопка «Открыть папку с результатом».\n"
     "• Все настройки запоминаются между запусками.\n"
     "• Звуковой сигнал по завершении (галочка в параметрах).\n", "body"),
    
    ("\n────────────────────────────────────────────\n", "sep"),
    ("АВТОР: Болтаев Бобирхон Сайфуллаевич\n", "author"),
    ("E-mail: ", "author"),
]


class FileAssemblerApp:
    def __init__(self, root):
        self.root = root
        self.root.title(f"Сборщик текстовых файлов v{APP_VERSION} — © Болтаев Б.С.")
        
        self.folder_path = tk.StringVar()
        self.output_folder = tk.StringVar()
        self.output_filename = tk.StringVar(value="сборка.txt")
        self.separator_mode = tk.StringVar(value="blank")
        self.custom_separator = tk.StringVar(value="")
        self.encoding_mode = tk.StringVar(value="utf-8")
        self.sound_enabled = tk.BooleanVar(value=True)
        self.source_mode = tk.StringVar(value="folder")
        
        self.selected_files = []
        self.last_output_path = None
        
        self.create_widgets()
        self.load_settings()
        self.setup_dnd()
        self.on_sep_change()
        self.on_source_mode_change()
        
        # 🔄 Очищаем журнал при запуске и пишем приветствие
        self.log_text.delete("1.0", "end")
        self.print_welcome()
        
        try:
            self.root.state("zoomed")
        except tk.TclError:
            try:
                self.root.attributes("-zoomed", True)
            except tk.TclError:
                pass
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        self.root.geometry(f"{sw}x{sh}+0+0")
        
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
    
    # ---------------- Приветствие ----------------
    def print_welcome(self):
        """Пишет в журнал приветственную строку в начале каждой сессии."""
        now = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
        dnd_status = "доступен" if DND_AVAILABLE else "недоступен (pip install tkinterdnd2)"
        sound_status = "вкл" if self.sound_enabled.get() else "выкл"
        
        self.log("═" * 60)
        self.log(f"  Сборщик текстовых файлов  v{APP_VERSION}")
        self.log(f"  © Болтаев Бобирхон Сайфуллаевич  —  {AUTHOR_EMAIL}")
        self.log("═" * 60)
        self.log(f"Сессия начата   : {now}")
        self.log(f"Drag & drop     : {dnd_status}")
        self.log(f"Звук по заверш. : {sound_status}")
        self.log(f"Режим источника : {'Вся папка' if self.source_mode.get() == 'folder' else 'Выбранные файлы'}")
        if self.folder_path.get():
            self.log(f"Папка (из настроек): {self.folder_path.get()}")
        if self.selected_files:
            self.log(f"Файлов в списке (из настроек): {len(self.selected_files)}")
        self.log("─" * 60)
        self.log("Готово к работе. Выберите источник и нажмите «▶ Собрать файл».")
        self.log("")
    
    # ---------------- Настройки ----------------
    def load_settings(self):
        try:
            if os.path.isfile(SETTINGS_FILE):
                with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
                    data = json.load(f)
                self.folder_path.set(data.get("folder", ""))
                self.output_folder.set(data.get("output_folder", ""))
                self.output_filename.set(data.get("output_filename", "сборка.txt"))
                self.separator_mode.set(data.get("separator_mode", "blank"))
                self.custom_separator.set(data.get("custom_separator", ""))
                self.encoding_mode.set(data.get("encoding_mode", "utf-8"))
                self.sound_enabled.set(bool(data.get("sound_enabled", True)))
                self.source_mode.set(data.get("source_mode", "folder"))
                for p in data.get("selected_files", []):
                    if os.path.isfile(p) and p not in self.selected_files:
                        self.selected_files.append(p)
                self.refresh_selected_list()
        except Exception:
            pass
    
    def save_settings(self):
        try:
            data = {
                "folder": self.folder_path.get(),
                "output_folder": self.output_folder.get(),
                "output_filename": self.output_filename.get(),
                "separator_mode": self.separator_mode.get(),
                "custom_separator": self.custom_separator.get(),
                "encoding_mode": self.encoding_mode.get(),
                "sound_enabled": bool(self.sound_enabled.get()),
                "source_mode": self.source_mode.get(),
                "selected_files": list(self.selected_files),
            }
            with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except Exception:
            pass
    
    def on_close(self):
        self.save_settings()
        self.root.destroy()
    
    # ---------------- Звук ----------------
    def play_finish_sound(self):
        if not self.sound_enabled.get():
            return
        if WINSOUND_AVAILABLE:
            try:
                winsound.Beep(880, 180)
                time.sleep(0.05)
                winsound.Beep(1320, 250)
                return
            except Exception:
                pass
        if sys.platform == "darwin":
            for path in ["/System/Library/Sounds/Glass.aiff",
                         "/System/Library/Sounds/Ping.aiff",
                         "/System/Library/Sounds/Submarine.aiff"]:
                if os.path.isfile(path) and shutil.which("afplay"):
                    try:
                        subprocess.Popen(["afplay", path],
                                         stdout=subprocess.DEVNULL,
                                         stderr=subprocess.DEVNULL)
                        return
                    except Exception:
                        pass
            try:
                subprocess.Popen(["osascript", "-e", "beep 2"],
                                 stdout=subprocess.DEVNULL,
                                 stderr=subprocess.DEVNULL)
                return
            except Exception:
                pass
        if sys.platform.startswith("linux"):
            if shutil.which("canberra-gtk-play"):
                for snd in ["complete", "bell", "message"]:
                    try:
                        subprocess.Popen(["canberra-gtk-play", "-i", snd],
                                         stdout=subprocess.DEVNULL,
                                         stderr=subprocess.DEVNULL)
                        return
                    except Exception:
                        pass
            candidates = [
                "/usr/share/sounds/freedesktop/stereo/complete.oga",
                "/usr/share/sounds/freedesktop/stereo/bell.oga",
                "/usr/share/sounds/freedesktop/stereo/message.oga",
            ]
            for path in candidates:
                if os.path.isfile(path):
                    for player in ("paplay", "aplay", "ffplay"):
                        if shutil.which(player):
                            try:
                                if player == "ffplay":
                                    cmd = [player, "-nodisp", "-autoexit",
                                           "-loglevel", "quiet", path]
                                else:
                                    cmd = [player, path]
                                subprocess.Popen(cmd,
                                                 stdout=subprocess.DEVNULL,
                                                 stderr=subprocess.DEVNULL)
                                return
                            except Exception:
                                pass
            try:
                sys.stdout.write("\a"); sys.stdout.flush()
                return
            except Exception:
                pass
        try:
            self.root.bell()
        except Exception:
            pass
    
    # ---------------- Drag & drop ----------------
    def setup_dnd(self):
        if not DND_AVAILABLE:
            return
        try:
            self.root.drop_target_register(DND_FILES)
            self.root.dnd_bind('<<Drop>>', self.on_drop)
        except Exception:
            pass
    
    def on_drop(self, event):
        if not DND_AVAILABLE:
            messagebox.showinfo(
                "Drag & drop недоступен",
                "Для перетаскивания установите пакет:\n\n"
                "    pip install tkinterdnd2\n\n"
                "После установки перезапустите программу."
            )
            return
        
        paths = self.root.tk.splitlist(event.data)
        folders = [p for p in paths if os.path.isdir(p)]
        files = [p for p in paths if os.path.isfile(p) and p.lower().endswith(".txt")]
        
        if folders:
            self.folder_path.set(folders[0])
            if not self.output_folder.get():
                self.output_folder.set(folders[0])
            self.log(f"📁 Папка получена drag & drop: {folders[0]}")
        
        if files:
            added = 0
            for p in files:
                if p not in self.selected_files:
                    self.selected_files.append(p)
                    added += 1
            if added:
                self.refresh_selected_list()
                self.source_mode.set("files")
                self.on_source_mode_change()
                self.log(f"📄 Добавлено drag & drop файлов: {added}")
        
        if folders and not files:
            self.source_mode.set("folder")
            self.on_source_mode_change()
        
        if not folders and not files:
            messagebox.showinfo(
                "Ничего не добавлено",
                "Перетащите папку или .txt-файлы."
            )
    
    # ---------------- GUI ----------------
    def create_widgets(self):
        top_bar = tk.Frame(self.root)
        top_bar.pack(fill="x", padx=10, pady=(10, 0))
        tk.Label(top_bar, text=f"Объединение .txt-файлов в один итоговый файл  (v{APP_VERSION})",
                 font=("Arial", 12, "bold")).pack(side="left")
        tk.Button(top_bar, text="? Справка", command=self.show_help, width=12).pack(side="right")
        tk.Button(top_bar, text="💾 Сохранить журнал", command=self.save_log,
                  width=18).pack(side="right", padx=5)
        tk.Button(top_bar, text="🧹 Очистить журнал", command=self.clear_log,
                  width=18).pack(side="right")
        
        # ---- Источник ----
        frame_source = tk.LabelFrame(self.root, text="1. Источник файлов", pady=5, padx=5)
        frame_source.pack(fill="x", padx=10, pady=5)
        
        row_mode = tk.Frame(frame_source); row_mode.pack(fill="x", pady=3)
        tk.Radiobutton(row_mode, text="Вся папка", variable=self.source_mode,
                       value="folder", command=self.on_source_mode_change).pack(side="left", padx=5)
        tk.Radiobutton(row_mode, text="Выбранные файлы", variable=self.source_mode,
                       value="files", command=self.on_source_mode_change).pack(side="left", padx=5)
        
        if DND_AVAILABLE:
            tk.Label(row_mode, text="🖱️ Drag & drop: доступен",
                     fg="green", font=("Arial", 9, "bold")).pack(side="left", padx=20)
        else:
            tk.Label(row_mode, text="🖱️ Drag & drop: недоступен (pip install tkinterdnd2)",
                     fg="gray", font=("Arial", 9)).pack(side="left", padx=20)
        
        row_folder = tk.Frame(frame_source); row_folder.pack(fill="x", pady=2)
        tk.Label(row_folder, text="Папка:", width=8, anchor="w").pack(side="left")
        self.folder_entry = tk.Entry(row_folder, textvariable=self.folder_path)
        self.folder_entry.pack(side="left", fill="x", expand=True)
        self.browse_folder_btn = tk.Button(row_folder, text="Browse...",
                                           command=self.browse_source_folder, width=12)
        self.browse_folder_btn.pack(side="left", padx=5)
        
        row_files = tk.Frame(frame_source); row_files.pack(fill="x", pady=2)
        tk.Label(row_files, text="Файлы:", width=8, anchor="w").pack(side="left", anchor="n")
        
        list_container = tk.Frame(row_files)
        list_container.pack(side="left", fill="both", expand=True)
        
        self.files_listbox = tk.Listbox(list_container, height=5, selectmode="extended",
                                        font=("Consolas", 9))
        self.files_listbox.pack(side="left", fill="both", expand=True)
        lb_sb = tk.Scrollbar(list_container, command=self.files_listbox.yview)
        lb_sb.pack(side="left", fill="y")
        self.files_listbox.config(yscrollcommand=lb_sb.set)
        
        btn_col = tk.Frame(row_files)
        btn_col.pack(side="left", padx=5, fill="y")
        self.choose_files_btn = tk.Button(btn_col, text="Выбрать файлы…",
                                          command=self.choose_files, width=16)
        self.choose_files_btn.pack(pady=2)
        self.remove_file_btn = tk.Button(btn_col, text="Удалить",
                                         command=self.remove_selected_file, width=16)
        self.remove_file_btn.pack(pady=2)
        self.clear_files_btn = tk.Button(btn_col, text="Очистить",
                                         command=self.clear_files, width=16)
        self.clear_files_btn.pack(pady=2)
        
        # ---- Куда сохранить ----
        frame_output = tk.LabelFrame(self.root, text="2. Куда сохранить итоговый файл", pady=5, padx=5)
        frame_output.pack(fill="x", padx=10, pady=5)
        row2 = tk.Frame(frame_output); row2.pack(fill="x", pady=2)
        tk.Entry(row2, textvariable=self.output_folder).pack(side="left", fill="x", expand=True)
        tk.Button(row2, text="Browse...", command=self.browse_output_folder, width=12).pack(side="left", padx=5)
        row3 = tk.Frame(frame_output); row3.pack(fill="x", pady=5)
        tk.Label(row3, text="Имя файла:").pack(side="left")
        tk.Entry(row3, textvariable=self.output_filename, width=40).pack(side="left", padx=5)
        tk.Label(row3, text="(например: сборка.txt)", fg="gray").pack(side="left")
        
        # ---- Параметры ----
        frame_opts = tk.LabelFrame(self.root, text="3. Параметры сборки", pady=5, padx=5)
        frame_opts.pack(fill="x", padx=10, pady=5)
        
        row_sep = tk.Frame(frame_opts); row_sep.pack(fill="x", pady=3)
        tk.Label(row_sep, text="Разделитель:").pack(side="left")
        tk.Radiobutton(row_sep, text="Пустая строка", variable=self.separator_mode,
                       value="blank", command=self.on_sep_change).pack(side="left", padx=5)
        tk.Radiobutton(row_sep, text="Заголовок === имя ===", variable=self.separator_mode,
                       value="header", command=self.on_sep_change).pack(side="left", padx=5)
        tk.Radiobutton(row_sep, text="Свой:", variable=self.separator_mode,
                       value="custom", command=self.on_sep_change).pack(side="left", padx=5)
        self.custom_sep_entry = tk.Entry(row_sep, textvariable=self.custom_separator, width=25)
        self.custom_sep_entry.pack(side="left", padx=5)
        tk.Label(row_sep, text="(\\n = перенос)", fg="gray").pack(side="left")
        
        row_enc = tk.Frame(frame_opts); row_enc.pack(fill="x", pady=3)
        tk.Label(row_enc, text="Кодировка чтения:").pack(side="left")
        tk.Radiobutton(row_enc, text="UTF-8", variable=self.encoding_mode,
                       value="utf-8").pack(side="left", padx=5)
        tk.Radiobutton(row_enc, text="cp1251", variable=self.encoding_mode,
                       value="cp1251").pack(side="left", padx=5)
        tk.Radiobutton(row_enc, text="Авто", variable=self.encoding_mode,
                       value="auto").pack(side="left", padx=5)
        tk.Checkbutton(row_enc, text="🔔 Звуковой сигнал по завершении",
                       variable=self.sound_enabled).pack(side="left", padx=20)
        
        # ---- Кнопка запуска ----
        frame_buttons = tk.Frame(self.root, pady=8)
        frame_buttons.pack(fill="x", padx=10)
        tk.Button(frame_buttons, text="▶  Собрать файл", command=self.assemble_files,
                  bg="#4CAF50", fg="white", font=("Arial", 13, "bold"),
                  height=2).pack(fill="x")
        
        # ---- Прогресс ----
        self.progress = ttk.Progressbar(self.root, orient="horizontal",
                                        mode="determinate")
        self.progress.pack(fill="x", padx=10)
        self.progress_label = tk.Label(self.root, text="", fg="gray",
                                       font=("Arial", 9))
        self.progress_label.pack(anchor="w", padx=10)
        
        # ---- Журнал ----
        frame_log = tk.Frame(self.root, pady=5)
        frame_log.pack(fill="both", expand=True, padx=10, pady=5)
        tk.Label(frame_log, text="Журнал:").pack(anchor="w")
        log_container = tk.Frame(frame_log); log_container.pack(fill="both", expand=True, pady=5)
        self.log_text = tk.Text(log_container, wrap="word", font=("Consolas", 10))
        self.log_text.pack(side="left", fill="both", expand=True)
        sb = tk.Scrollbar(log_container, command=self.log_text.yview)
        sb.pack(side="right", fill="y")
        self.log_text.config(yscrollcommand=sb.set)
        
        # ---- Нижняя панель ----
        footer = tk.Frame(self.root); footer.pack(fill="x", padx=10, pady=(0, 8))
        self.open_folder_btn = tk.Button(footer, text="📂 Открыть папку с результатом",
                                         command=self.open_result_folder, state="disabled")
        self.open_folder_btn.pack(side="left")
        tk.Label(footer,
                 text="© Болтаев Бобирхон Сайфуллаевич — dr.bbs03@gmail.com — Все права защищены",
                 fg="gray", font=("Arial", 8)).pack(side="right")
    
    # ---------------- Журнал: очистка ----------------
    def clear_log(self):
        """Полностью очищает журнал и пишет приветствие заново."""
        self.log_text.delete("1.0", "end")
        self.print_welcome()
    
    # ---------------- Переключение режима ----------------
    def on_source_mode_change(self):
        mode = self.source_mode.get()
        if mode == "folder":
            self.folder_entry.config(state="normal")
            self.browse_folder_btn.config(state="normal")
            self.choose_files_btn.config(state="disabled")
            self.remove_file_btn.config(state="disabled")
            self.clear_files_btn.config(state="disabled")
            self.files_listbox.config(state="disabled")
        else:
            self.folder_entry.config(state="disabled")
            self.browse_folder_btn.config(state="disabled")
            self.choose_files_btn.config(state="normal")
            self.remove_file_btn.config(state="normal")
            self.clear_files_btn.config(state="normal")
            self.files_listbox.config(state="normal")
    
    def on_sep_change(self):
        if self.separator_mode.get() == "custom":
            self.custom_sep_entry.config(state="normal")
        else:
            self.custom_sep_entry.config(state="disabled")
    
    # ---------------- Выбранные файлы ----------------
    def choose_files(self):
        initial = self.folder_path.get() or self.output_folder.get() or os.path.expanduser("~")
        paths = filedialog.askopenfilenames(
            title="Выберите .txt-файлы для сборки",
            initialdir=initial if os.path.isdir(initial) else os.path.expanduser("~"),
            filetypes=[("Текстовые файлы", "*.txt"), ("Все файлы", "*.*")]
        )
        if not paths:
            return
        added = 0
        for p in paths:
            p = os.path.abspath(p)
            if p.lower().endswith(".txt") and p not in self.selected_files:
                self.selected_files.append(p)
                added += 1
        if added:
            self.refresh_selected_list()
            self.source_mode.set("files")
            self.on_source_mode_change()
            self.log(f"📄 Добавлено файлов: {added} (всего: {len(self.selected_files)})")
            if not self.output_folder.get() and self.selected_files:
                self.output_folder.set(os.path.dirname(self.selected_files[0]))
    
    def remove_selected_file(self):
        sel = list(self.files_listbox.curselection())
        if not sel:
            return
        for idx in reversed(sel):
            if 0 <= idx < len(self.selected_files):
                removed = self.selected_files.pop(idx)
                self.log(f"🗑️ Удалён из списка: {removed}")
        self.refresh_selected_list()
    
    def clear_files(self):
        if not self.selected_files:
            return
        if messagebox.askyesno("Очистить список", "Удалить все выбранные файлы из списка?"):
            self.selected_files.clear()
            self.refresh_selected_list()
            self.log("🗑️ Список выбранных файлов очищен")
    
    def refresh_selected_list(self):
        if not hasattr(self, "files_listbox"):
            return
        self.files_listbox.delete(0, "end")
        for p in self.selected_files:
            self.files_listbox.insert("end", p)
    
    # ---------------- E-mail ----------------
    def open_email(self, event=None):
        try:
            webbrowser.open(f"mailto:{AUTHOR_EMAIL}")
        except Exception:
            try:
                if sys.platform.startswith("win"):
                    os.startfile(f"mailto:{AUTHOR_EMAIL}")
                elif sys.platform == "darwin":
                    subprocess.Popen(["open", f"mailto:{AUTHOR_EMAIL}"])
                else:
                    subprocess.Popen(["xdg-open", f"mailto:{AUTHOR_EMAIL}"])
            except Exception as e:
                messagebox.showinfo("Контакт",
                                    f"Напишите автору:\n{AUTHOR_EMAIL}\n\n"
                                    f"(не удалось открыть почтовый клиент: {e})")
    
    def open_result_folder(self):
        if not self.last_output_path:
            return
        folder = os.path.dirname(self.last_output_path)
        try:
            if sys.platform.startswith("win"):
                os.startfile(folder)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", folder])
            else:
                subprocess.Popen(["xdg-open", folder])
        except Exception as e:
            messagebox.showinfo("Не удалось открыть папку", str(e))
    
    def save_log(self):
        content = self.log_text.get("1.0", "end").strip()
        if not content:
            messagebox.showinfo("Журнал пуст", "Пока нечего сохранять.")
            return
        path = filedialog.asksaveasfilename(
            title="Сохранить журнал",
            defaultextension=".log",
            filetypes=[("Журнал", "*.log"), ("Текст", "*.txt"), ("Все файлы", "*.*")],
            initialfile="сборка.log"
        )
        if not path:
            return
        try:
            with open(path, "w", encoding="utf-8") as f:
                f.write(content + "\n")
            messagebox.showinfo("Готово", f"Журнал сохранён:\n{path}")
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось сохранить журнал:\n{e}")
    
    # ---------------- Справка ----------------
    def show_help(self):
        win = tk.Toplevel(self.root)
        win.title("Справка")
        win.transient(self.root)
        try:
            win.state("zoomed")
        except tk.TclError:
            try:
                win.attributes("-zoomed", True)
            except tk.TclError:
                pass
        sw = win.winfo_screenwidth(); sh = win.winfo_screenheight()
        win.geometry(f"{sw}x{sh}+0+0")
        win.lift(); win.focus_force(); win.attributes("-topmost", True)
        
        outer = tk.Frame(win); outer.pack(fill="both", expand=True)
        center_wrap = tk.Frame(outer)
        center_wrap.place(relx=0.5, rely=0.0, anchor="n",
                          relwidth=0.7, relheight=1.0)
        
        tk.Label(center_wrap, text=f"Справка по программе «Сборщик текстовых файлов» v{APP_VERSION}",
                 font=("Arial", 16, "bold")).pack(anchor="w", pady=(15, 0))
        
        text_frame = tk.Frame(center_wrap, bd=1, relief="solid", bg="white")
        text_frame.pack(fill="both", expand=True, pady=10)
        text = tk.Text(text_frame, wrap="word", padx=20, pady=20,
                       font=("Arial", 12), bg="white",
                       relief="flat", borderwidth=0)
        text.pack(side="left", fill="both", expand=True)
        sb = tk.Scrollbar(text_frame, command=text.yview)
        sb.pack(side="right", fill="y")
        text.config(yscrollcommand=sb.set)
        
        text.tag_configure("title", font=("Arial", 16, "bold"),
                           foreground="#1a1a1a", justify="center")
        text.tag_configure("h2", font=("Arial", 13, "bold"), foreground="#0b5394")
        text.tag_configure("body", font=("Arial", 12), justify="center")
        text.tag_configure("sep", foreground="gray", justify="center")
        text.tag_configure("author", font=("Arial", 13, "bold"),
                           foreground="blue", justify="center")
        text.tag_configure("copyright", font=("Arial", 10, "italic"),
                           foreground="gray", justify="center")
        text.tag_configure("email_link",
                           font=("Arial", 13, "bold", "underline"),
                           foreground="blue", justify="center")
        text.tag_bind("email_link", "<Button-1>", self.open_email)
        text.tag_bind("email_link", "<Enter>", lambda e, t=text: t.config(cursor="hand2"))
        text.tag_bind("email_link", "<Leave>", lambda e, t=text: t.config(cursor=""))
        
        for chunk, tag in HELP_CONTENT:
            text.insert("end", chunk, tag)
        text.insert("end", AUTHOR_EMAIL, "email_link")
        text.insert("end", "\n")
        text.insert("end", "\n© Все права защищены.\n", "copyright")
        text.config(state="disabled")
        
        bottom_bar = tk.Frame(center_wrap)
        bottom_bar.pack(fill="x", pady=(5, 15))
        tk.Button(bottom_bar, text="✉  Написать автору", command=self.open_email,
                  width=22, height=2, font=("Arial", 10, "bold"),
                  bg="#0b5394", fg="white").pack(side="left")
        tk.Button(bottom_bar, text="Закрыть (Esc)", command=win.destroy,
                  width=18, height=2, font=("Arial", 10, "bold")).pack(side="right")
        win.bind("<Escape>", lambda e: win.destroy())
        win.focus_force()
        win.wait_window()
    
    # ---------------- Browse ----------------
    def browse_source_folder(self):
        folder = filedialog.askdirectory(title="Выберите папку с текстовыми файлами")
        if folder:
            self.folder_path.set(folder)
            if not self.output_folder.get():
                self.output_folder.set(folder)
    
    def browse_output_folder(self):
        initial = self.output_folder.get() or self.folder_path.get() or os.path.expanduser("~")
        folder = filedialog.askdirectory(title="Выберите папку для сохранения итогового файла",
                                         initialdir=initial)
        if folder:
            self.output_folder.set(folder)
    
    # ---------------- Утилиты ----------------
    def log(self, message):
        self.log_text.insert("end", message + "\n")
        self.log_text.see("end")
        self.root.update()
    
    def is_numbered_file(self, filename):
        name_without_ext = os.path.splitext(filename)[0]
        return re.fullmatch(r'\d+', name_without_ext) is not None
    
    def read_file(self, path):
        mode = self.encoding_mode.get()
        if mode == "utf-8":
            with open(path, "r", encoding="utf-8", errors="replace") as f:
                return f.read()
        elif mode == "cp1251":
            with open(path, "r", encoding="cp1251", errors="replace") as f:
                return f.read()
        else:
            try:
                with open(path, "r", encoding="utf-8") as f:
                    return f.read()
            except UnicodeDecodeError:
                with open(path, "r", encoding="cp1251", errors="replace") as f:
                    return f.read()
    
    def get_separator(self, filename=None):
        mode = self.separator_mode.get()
        if mode == "blank":
            return "\n\n"
        elif mode == "header":
            name = filename or ""
            return f"\n\n=== {name} ===\n"
        else:
            sep = self.custom_separator.get()
            sep = sep.replace("\\n", "\n").replace("\\t", "\t")
            return sep if sep else "\n\n"
    
    def ask_insert_position(self, filename):
        dialog = tk.Toplevel(self.root)
        dialog.title("Куда вставить файл?")
        dialog.transient(self.root); dialog.grab_set(); dialog.resizable(False, False)
        dialog.update_idletasks()
        sw = dialog.winfo_screenwidth(); sh = dialog.winfo_screenheight()
        dialog.geometry(f"480x200+{(sw-480)//2}+{(sh-200)//2}")
        result = {"position": None}
        tk.Label(dialog, text=f"Файл: {filename}", font=("Arial", 10, "bold")).pack(pady=10)
        tk.Label(dialog, text="Куда вписать этот файл как фрагмент итогового файла?").pack(pady=5)
        fb = tk.Frame(dialog); fb.pack(pady=15)
        def choose(pos):
            result["position"] = pos
            dialog.destroy()
        tk.Button(fb, text="В начало", width=13, height=2,
                  command=lambda: choose("beginning")).pack(side="left", padx=5)
        tk.Button(fb, text="В конец", width=13, height=2,
                  command=lambda: choose("end")).pack(side="left", padx=5)
        tk.Button(fb, text="Пропустить", width=13, height=2,
                  command=lambda: choose("skip")).pack(side="left", padx=5)
        dialog.protocol("WM_DELETE_WINDOW", lambda: choose("skip"))
        dialog.wait_window()
        return result["position"]
    
    # ---------------- Сбор исходных файлов ----------------
    def collect_source_files(self, out_folder, output_abs):
        mode = self.source_mode.get()
        
        if mode == "folder":
            src = self.folder_path.get().strip()
            if not src or not os.path.isdir(src):
                raise ValueError("Укажите корректную папку с исходными файлами")
            entries = os.listdir(src)
            all_paths, ignored = [], []
            for name in entries:
                full = os.path.join(src, name)
                if os.path.isdir(full):
                    ignored.append((name, "папка")); continue
                _, ext = os.path.splitext(name)
                if ext.lower() != ".txt":
                    ignored.append((name, ext.lower() or "без расширения")); continue
                if os.path.abspath(full) == output_abs:
                    continue
                all_paths.append(full)
        else:
            if not self.selected_files:
                raise ValueError("Список выбранных файлов пуст.\n"
                                 "Нажмите «Выбрать файлы…» или перетащите .txt-файлы.")
            all_paths, ignored = [], []
            for p in self.selected_files:
                if not os.path.isfile(p):
                    ignored.append((os.path.basename(p), "файл не найден")); continue
                if not p.lower().endswith(".txt"):
                    ignored.append((os.path.basename(p), "не .txt")); continue
                if os.path.abspath(p) == output_abs:
                    continue
                all_paths.append(p)
        
        numbered, others = [], []
        for p in all_paths:
            (numbered if self.is_numbered_file(os.path.basename(p)) else others).append(p)
        numbered.sort(key=lambda p: int(os.path.splitext(os.path.basename(p))[0]))
        return numbered, others, ignored
    
    # ---------------- Основная логика ----------------
    def assemble_files(self):
        out_folder = self.output_folder.get().strip()
        output_name = self.output_filename.get().strip()
        
        if not output_name:
            messagebox.showerror("Ошибка", "Укажите имя итогового файла")
            return
        if not output_name.lower().endswith(".txt"):
            output_name += ".txt"
            self.output_filename.set(output_name)
        
        if not out_folder:
            if self.source_mode.get() == "files" and self.selected_files:
                out_folder = os.path.dirname(self.selected_files[0])
            elif self.source_mode.get() == "folder":
                out_folder = self.folder_path.get().strip()
            if not out_folder:
                messagebox.showerror("Ошибка",
                                     "Укажите папку сохранения итогового файла")
                return
            self.output_folder.set(out_folder)
        
        if not os.path.isdir(out_folder):
            try:
                os.makedirs(out_folder, exist_ok=True)
            except Exception as e:
                messagebox.showerror("Ошибка", f"Не удалось создать папку сохранения:\n{e}")
                return
        
        output_path = os.path.join(out_folder, output_name)
        output_abs = os.path.abspath(output_path)
        
        try:
            numbered_files, other_files, ignored_files = self.collect_source_files(
                out_folder, output_abs)
        except ValueError as e:
            messagebox.showerror("Ошибка", str(e))
            return
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось получить список файлов:\n{e}")
            return
        
        if not numbered_files and not other_files:
            messagebox.showwarning("Внимание", "Нет подходящих .txt файлов для сборки")
            return
        
        self.log("-" * 60)
        self.log(f"Режим источника: {'Вся папка' if self.source_mode.get() == 'folder' else 'Выбранные файлы'}")
        if self.source_mode.get() == "folder":
            self.log(f"Исходная папка  : {self.folder_path.get()}")
        self.log(f"Папка сохранения: {out_folder}")
        self.log(f"Итоговый файл   : {output_name}")
        self.log(f"Разделитель     : {self.separator_mode.get()}")
        self.log(f"Кодировка       : {self.encoding_mode.get()}")
        self.log(f"Звук по заверш. : {'вкл' if self.sound_enabled.get() else 'выкл'}")
        self.log(f"Найдено .txt файлов: {len(numbered_files) + len(other_files)}")
        self.log(f"  • номерных: {len(numbered_files)}")
        self.log(f"  • прочих  : {len(other_files)}")
        if numbered_files:
            self.log(f"  номерные: {os.path.basename(numbered_files[0])} … {os.path.basename(numbered_files[-1])}")
        for p in other_files:
            self.log(f"  прочий  : {os.path.basename(p)}")
        if ignored_files:
            self.log("-" * 60)
            self.log(f"Проигнорировано: {len(ignored_files)}")
            for name, why in ignored_files[:20]:
                self.log(f"  – {name}  [{why}]")
            if len(ignored_files) > 20:
                self.log(f"  … и ещё {len(ignored_files) - 20}")
        self.log("-" * 60)
        
        beginning_parts, end_parts = [], []
        for p in other_files:
            position = self.ask_insert_position(os.path.basename(p))
            if position in (None, "skip"):
                self.log(f"⏭  Пропущен: {os.path.basename(p)}"); continue
            try:
                content = self.read_file(p)
            except Exception as e:
                self.log(f"⚠  Ошибка чтения {os.path.basename(p)}: {e}"); continue
            if position == "beginning":
                beginning_parts.append((p, content))
                self.log(f"⬆  '{os.path.basename(p)}' → в НАЧАЛО")
            else:
                end_parts.append((p, content))
                self.log(f"⬇  '{os.path.basename(p)}' → в КОНЕЦ")
        
        total = len(beginning_parts) + len(numbered_files) + len(end_parts)
        done = 0
        self.progress["maximum"] = max(total, 1)
        self.progress["value"] = 0
        
        try:
            with open(output_path, "w", encoding="utf-8") as out:
                for path, content in beginning_parts:
                    out.write(content)
                    out.write(self.get_separator(os.path.basename(path)))
                    done += 1
                    self.update_progress(done, total, os.path.basename(path))
                for p in numbered_files:
                    try:
                        content = self.read_file(p)
                        out.write(content)
                        out.write(self.get_separator(os.path.basename(p)))
                    except Exception as e:
                        self.log(f"⚠  Ошибка чтения {os.path.basename(p)}: {e}")
                    done += 1
                    self.update_progress(done, total, os.path.basename(p))
                for path, content in end_parts:
                    out.write(content)
                    out.write(self.get_separator(os.path.basename(path)))
                    done += 1
                    self.update_progress(done, total, os.path.basename(path))
            
            size = os.path.getsize(output_path)
            self.last_output_path = output_path
            self.open_folder_btn.config(state="normal")
            self.log("-" * 60)
            self.log(f"✅ Готово! Файл сохранён: {output_path}")
            self.log(f"   Размер: {size:,} байт")
            self.progress_label.config(text=f"Готово: {total} из {total} файлов")
            self.play_finish_sound()
            messagebox.showinfo("Успех", f"Файл успешно собран:\n{output_path}")
        except Exception as e:
            self.log(f"❌ Ошибка записи: {e}")
            messagebox.showerror("Ошибка", f"Не удалось сохранить файл:\n{e}")
    
    def update_progress(self, done, total, current_name):
        self.progress["value"] = done
        self.progress_label.config(text=f"Обработано {done} из {total}: {current_name}")
        self.root.update_idletasks()


if __name__ == "__main__":
    if DND_AVAILABLE:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()
    app = FileAssemblerApp(root)
    root.mainloop()