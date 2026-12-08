# =============================================================================
#  СБОРЩИК ТЕКСТОВЫХ ФАЙЛОВ  (file_assembler.py)  —  версия 2.1
# =============================================================================
#
#  НАЗНАЧЕНИЕ
#  ----------
#  Программа предназначена для объединения множества отдельных текстовых
#  файлов (.txt), находящихся в одной папке, в один длинный итоговый файл.
#  Удобна для сборки конспектов, лекций, вопросов/ответов, тестов и других
#  материалов, разбитых по отдельным файлам (например, 001.txt … 150.txt),
#  с возможностью вручную указать, куда вставить нечисловые фрагменты
#  (например, «неврология 1 тоифа саволлари.txt») — в начало или в конец.
#
#  АВТОР
#  -----
#  Болтаев Бобирхон Сайфуллаевич
#  E-mail: dr.bbs03@gmail.com
#
#  © Все права защищены.
#
#  НОВОЕ В ВЕРСИИ 2.1
#  ------------------
#  • Звуковой сигнал по завершении сборки (кроссплатформенно).
#  • Галочка «Звуковой сигнал по завершении» (сохраняется в настройках).
#
#  НОВОЕ В ВЕРСИИ 2.0
#  ------------------
#  • Сохранение настроек между запусками (settings.json рядом со скриптом).
#  • Прогресс-бар при сборке.
#  • Настраиваемый разделитель между фрагментами.
#  • Выбор кодировки чтения (UTF-8 / cp1251 / авто).
#  • Кнопка «Открыть папку с результатом».
#  • Экспорт журнала в файл.
#  • Drag & drop папки в окно (если установлен tkinterdnd2).
#
#  ТРЕБОВАНИЯ
#  ----------
#  Python 3.7+ и стандартная библиотека (tkinter).
#  На Linux:  sudo apt install python3-tk
#  Опционально (для drag & drop):  pip install tkinterdnd2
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


AUTHOR_EMAIL = "dr.bbs03@gmail.com"
SETTINGS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "settings.json")


HELP_CONTENT = [
    ("СБОРЩИК ТЕКСТОВЫХ ФАЙЛОВ — справка (v2.1)\n", "title"),
    ("\nНАЗНАЧЕНИЕ\n", "h2"),
    ("Программа объединяет множество отдельных текстовых файлов (.txt)\n"
     "из одной папки в один длинный итоговый файл. Подходит для сборки\n"
     "конспектов, лекций, вопросов/ответов, тестов и других материалов,\n"
     "разбитых по отдельным файлам (001.txt … 150.txt), с возможностью\n"
     "вручную указать, куда вставить нечисловые фрагменты (например,\n"
     "«неврология 1 тоифа саволлари.txt») — в начало или в конец.\n", "body"),
    
    ("\nКАК ПОЛЬЗОВАТЬСЯ\n", "h2"),
    ("1. Выберите папку с исходными .txt-файлами (кнопка Browse...).\n"
     "   Можно также перетащить папку в окно программы (drag & drop),\n"
     "   если установлен пакет tkinterdnd2.\n\n"
     "2. Укажите папку сохранения и имя итогового файла.\n"
     "   • По умолчанию папка сохранения совпадает с исходной.\n"
     "   • Расширение .txt добавляется автоматически.\n\n"
     "3. Настройте параметры сборки:\n"
     "   • Разделитель между фрагментами;\n"
     "   • Кодировку чтения исходных файлов;\n"
     "   • Звуковой сигнал по завершении.\n\n"
     "4. Нажмите «▶ Собрать файл».\n", "body"),
    
    ("\nПАРАМЕТРЫ\n", "h2"),
    ("• Разделитель:\n"
     "    – «Пустая строка» — фрагменты разделены \\n\\n;\n"
     "    – «Заголовок === имя ===» — перед каждым файлом пишется его имя;\n"
     "    – «Свой» — введите любой текст (поддерживаются \\n).\n\n"
     "• Кодировка:\n"
     "    – UTF-8 — по умолчанию;\n"
     "    – cp1251 — для старых русских файлов;\n"
     "    – Авто — сначала UTF-8, при ошибке cp1251.\n\n"
     "• Звук по завершении:\n"
     "    – если галочка стоит — после успешной сборки прозвучит сигнал;\n"
     "    – работает на Windows (winsound), macOS (afplay/osascript),\n"
     "      Linux (paplay/aplay/canberra), а также через встроенный bell().\n", "body"),
    
    ("\nПОРЯДОК СБОРКИ\n", "h2"),
    ("• Файлы 001.txt … 150.txt сортируются по номеру и идут в середину.\n"
     "• Для каждого файла с НЕчисловым именем откроется диалог:\n"
     "     В начало / В конец / Пропустить.\n"
     "• Итог: [файлы «в начало»] + [001…150] + [файлы «в конец»].\n", "body"),
    
    ("\nЧТО НЕ ТРОГАЕТСЯ\n", "h2"),
    ("• .pdf, .doc, .docx, .xlsx, картинки и прочие форматы.\n"
     "• Подпапки внутри исходной папки.\n"
     "• Сам итоговый файл (исключается из исходных).\n", "body"),
    
    ("\nДОПОЛНИТЕЛЬНО\n", "h2"),
    ("• После сборки доступна кнопка «Открыть папку с результатом».\n"
     "• Журнал можно сохранить в файл кнопкой «Сохранить журнал».\n"
     "• Все настройки запоминаются между запусками.\n", "body"),
    
    ("\n────────────────────────────────────────────\n", "sep"),
    ("АВТОР: Болтаев Бобирхон Сайфуллаевич\n", "author"),
    ("E-mail: ", "author"),
]


class FileAssemblerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Сборщик текстовых файлов v2.1 — © Болтаев Б.С.")
        
        self.folder_path = tk.StringVar()
        self.output_folder = tk.StringVar()
        self.output_filename = tk.StringVar(value="сборка.txt")
        self.separator_mode = tk.StringVar(value="blank")
        self.custom_separator = tk.StringVar(value="")
        self.encoding_mode = tk.StringVar(value="utf-8")
        self.sound_enabled = tk.BooleanVar(value=True)
        self.last_output_path = None
        
        self.create_widgets()
        self.load_settings()
        self.setup_dnd()
        self.on_sep_change()
        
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
        """Проигрывает звук по завершении (кроссплатформенно)."""
        if not self.sound_enabled.get():
            return
        
        # Windows — winsound (самый надёжный)
        if WINSOUND_AVAILABLE:
            try:
                # Приятный двойной «динь» — два коротких бипа
                winsound.Beep(880, 180)
                time.sleep(0.05)
                winsound.Beep(1320, 250)
                return
            except Exception:
                pass
        
        # macOS — системный звук через afplay или osascript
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
        
        # Linux — пробуем несколько плееров и системных звуков
        if sys.platform.startswith("linux"):
            # 1) canberra (звук из темы)
            if shutil.which("canberra-gtk-play"):
                for snd in ["complete", "bell", "message"]:
                    try:
                        subprocess.Popen(["canberra-gtk-play", "-i", snd],
                                         stdout=subprocess.DEVNULL,
                                         stderr=subprocess.DEVNULL)
                        return
                    except Exception:
                        pass
            # 2) системные .oga/.wav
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
            # 3) печать \a — терминальный бип
            try:
                sys.stdout.write("\a"); sys.stdout.flush()
                return
            except Exception:
                pass
        
        # Универсальный фолбэк — встроенный в Tk bell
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
        paths = self.root.tk.splitlist(event.data)
        for p in paths:
            if os.path.isdir(p):
                self.folder_path.set(p)
                if not self.output_folder.get():
                    self.output_folder.set(p)
                self.log(f"📁 Папка получена drag & drop: {p}")
                break
    
    # ---------------- GUI ----------------
    def create_widgets(self):
        top_bar = tk.Frame(self.root)
        top_bar.pack(fill="x", padx=10, pady=(10, 0))
        tk.Label(top_bar, text="Объединение .txt-файлов в один итоговый файл  (v2.1)",
                 font=("Arial", 12, "bold")).pack(side="left")
        tk.Button(top_bar, text="? Справка", command=self.show_help, width=12).pack(side="right")
        tk.Button(top_bar, text="💾 Сохранить журнал", command=self.save_log,
                  width=18).pack(side="right", padx=5)
        
        # ---- Папка с исходными ----
        frame_folder = tk.LabelFrame(self.root, text="1. Папка с исходными .txt файлами", pady=5, padx=5)
        frame_folder.pack(fill="x", padx=10, pady=5)
        row1 = tk.Frame(frame_folder); row1.pack(fill="x", pady=2)
        tk.Entry(row1, textvariable=self.folder_path).pack(side="left", fill="x", expand=True)
        tk.Button(row1, text="Browse...", command=self.browse_source_folder, width=12).pack(side="left", padx=5)
        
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
        
        # ---- Параметры сборки ----
        frame_opts = tk.LabelFrame(self.root, text="3. Параметры сборки", pady=5, padx=5)
        frame_opts.pack(fill="x", padx=10, pady=5)
        
        # Разделитель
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
        
        # Кодировка + звук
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
        
        # ---- Прогресс-бар ----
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
    
    def on_sep_change(self):
        if self.separator_mode.get() == "custom":
            self.custom_sep_entry.config(state="normal")
        else:
            self.custom_sep_entry.config(state="disabled")
    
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
    
    # ---------------- Открыть папку результата ----------------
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
    
    # ---------------- Сохранить журнал ----------------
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
        
        tk.Label(center_wrap, text="Справка по программе «Сборщик текстовых файлов» v2.1",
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
    
    # ---------------- Основная логика ----------------
    def assemble_files(self):
        source_folder = self.folder_path.get().strip()
        out_folder = self.output_folder.get().strip()
        output_name = self.output_filename.get().strip()
        
        if not source_folder or not os.path.isdir(source_folder):
            messagebox.showerror("Ошибка", "Укажите корректную папку с исходными файлами")
            return
        if not out_folder:
            out_folder = source_folder
            self.output_folder.set(out_folder)
        if not os.path.isdir(out_folder):
            try:
                os.makedirs(out_folder, exist_ok=True)
            except Exception as e:
                messagebox.showerror("Ошибка", f"Не удалось создать папку сохранения:\n{e}")
                return
        if not output_name:
            messagebox.showerror("Ошибка", "Укажите имя итогового файла")
            return
        if not output_name.lower().endswith(".txt"):
            output_name += ".txt"
            self.output_filename.set(output_name)
        
        output_path = os.path.join(out_folder, output_name)
        output_abs = os.path.abspath(output_path)
        
        try:
            entries = os.listdir(source_folder)
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось прочитать папку:\n{e}")
            return
        
        all_files, ignored_files = [], []
        for name in entries:
            full = os.path.join(source_folder, name)
            if os.path.isdir(full):
                ignored_files.append((name, "папка")); continue
            _, ext = os.path.splitext(name)
            if ext.lower() != ".txt":
                ignored_files.append((name, ext.lower() or "без расширения")); continue
            if os.path.abspath(full) == output_abs:
                continue
            all_files.append(name)
        
        if not all_files:
            messagebox.showwarning("Внимание", "В папке нет .txt файлов")
            return
        
        numbered_files, other_files = [], []
        for f in all_files:
            (numbered_files if self.is_numbered_file(f) else other_files).append(f)
        numbered_files.sort(key=lambda x: int(os.path.splitext(x)[0]))
        
        # ---- Журнал ----
        self.log_text.delete("1.0", "end")
        self.log(f"Исходная папка  : {source_folder}")
        self.log(f"Папка сохранения: {out_folder}")
        self.log(f"Итоговый файл   : {output_name}")
        self.log(f"Разделитель     : {self.separator_mode.get()}")
        self.log(f"Кодировка       : {self.encoding_mode.get()}")
        self.log(f"Звук по заверш. : {'вкл' if self.sound_enabled.get() else 'выкл'}")
        self.log(f"Найдено .txt файлов: {len(all_files)}")
        self.log(f"  • номерных: {len(numbered_files)}")
        self.log(f"  • прочих  : {len(other_files)}")
        if numbered_files:
            self.log(f"  номерные: {numbered_files[0]} … {numbered_files[-1]}")
        for f in other_files:
            self.log(f"  прочий  : {f}")
        if ignored_files:
            self.log("-" * 60)
            self.log(f"Проигнорировано файлов других форматов: {len(ignored_files)}")
            for name, ext in ignored_files[:20]:
                self.log(f"  – {name}  [{ext}]")
            if len(ignored_files) > 20:
                self.log(f"  … и ещё {len(ignored_files) - 20}")
        self.log("-" * 60)
        
        # ---- Спрашиваем про "прочие" ----
        beginning_parts, end_parts = [], []
        for f in other_files:
            position = self.ask_insert_position(f)
            if position in (None, "skip"):
                self.log(f"⏭  Пропущен: {f}"); continue
            try:
                content = self.read_file(os.path.join(source_folder, f))
            except Exception as e:
                self.log(f"⚠  Ошибка чтения {f}: {e}"); continue
            if position == "beginning":
                beginning_parts.append((f, content))
                self.log(f"⬆  '{f}' → в НАЧАЛО")
            else:
                end_parts.append((f, content))
                self.log(f"⬇  '{f}' → в КОНЕЦ")
        
        # ---- Сборка ----
        total = len(beginning_parts) + len(numbered_files) + len(end_parts)
        done = 0
        self.progress["maximum"] = max(total, 1)
        self.progress["value"] = 0
        
        try:
            with open(output_path, "w", encoding="utf-8") as out:
                for fname, content in beginning_parts:
                    out.write(content)
                    out.write(self.get_separator(fname))
                    done += 1
                    self.update_progress(done, total, fname)
                for f in numbered_files:
                    try:
                        content = self.read_file(os.path.join(source_folder, f))
                        out.write(content)
                        out.write(self.get_separator(f))
                    except Exception as e:
                        self.log(f"⚠  Ошибка чтения {f}: {e}")
                    done += 1
                    self.update_progress(done, total, f)
                for fname, content in end_parts:
                    out.write(content)
                    out.write(self.get_separator(fname))
                    done += 1
                    self.update_progress(done, total, fname)
            
            size = os.path.getsize(output_path)
            self.last_output_path = output_path
            self.open_folder_btn.config(state="normal")
            self.log("-" * 60)
            self.log(f"✅ Готово! Файл сохранён: {output_path}")
            self.log(f"   Размер: {size:,} байт")
            self.progress_label.config(text=f"Готово: {total} из {total} файлов")
            
            # 🔔 Звуковой сигнал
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