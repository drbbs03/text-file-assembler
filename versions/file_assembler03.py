# =============================================================================
#  СБОРЩИК ТЕКСТОВЫХ ФАЙЛОВ  (file_assembler.py)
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
#  КАК ПОЛЬЗОВАТЬСЯ
#  ----------------
#  1. Нажмите "Browse..." в блоке "1. Папка с исходными .txt файлами"
#     и выберите папку, где лежат файлы для сборки.
#
#  2. В блоке "2. Куда сохранить итоговый файл":
#        • "Browse..." — выберите папку для сохранения результата
#          (по умолчанию подставляется та же папка, что и исходная);
#        • "Имя файла" — задайте имя итогового файла (например, сборка.txt).
#          Если расширение .txt не указано — оно добавится автоматически.
#
#  3. Нажмите кнопку "▶ Собрать файл".
#
#  ЛОГИКА СБОРКИ
#  -------------
#  • Файлы с ЧИСЛОВЫМИ именами (001.txt, 002.txt, … 150.txt) сортируются
#    по возрастанию номера и идут в СЕРЕДИНУ итогового файла строго
#    по порядку: 001 → 002 → … → 150.
#
#  • Файлы с НЕчисловыми именами (например "неврология 1 тоифа саволлари.txt")
#    программа НЕ добавляет автоматически — для каждого такого файла
#    открывается диалоговое окно с вопросом:
#        [ В начало ]  [ В конец ]  [ Пропустить ]
#    Вы выбираете, куда вписать этот фрагмент относительно номерных файлов.
#    Закрытие окна крестиком = «Пропустить».
#
#  • Итоговая структура файла:
#        ┌──────────────────────────────┐
#        │ файлы, добавленные «в начало»│
#        ├──────────────────────────────┤
#        │ 001.txt, 002.txt, … 150.txt  │
#        ├──────────────────────────────┤
#        │ файлы, добавленные «в конец» │
#        └──────────────────────────────┘
#
#  ЧТО ПРОГРАММА НЕ ТРОГАЕТ
#  ------------------------
#  • Файлы других форматов (.pdf, .doc, .docx, .xlsx, картинки и т.д.)
#    НЕ читаются, НЕ изменяются и НЕ попадают в сборку — они лишь
#    отображаются в журнале как «проигнорированные».
#  • Подпапки внутри исходной папки тоже игнорируются.
#  • Сам итоговый файл (если он лежит в исходной папке) исключается
#    из списка исходных.
#
#  ЖУРНАЛ
#  ------
#  В нижней части окна показывается:
#    • сколько найдено .txt-файлов (номерных / прочих);
#    • какие файлы других форматов проигнорированы;
#    • действие по каждому «прочему» файлу;
#    • итоговый путь и размер готового файла.
#
#  ТРЕБОВАНИЯ
#  ----------
#  Python 3.7+ и стандартная библиотека (tkinter входит в комплект).
#  На Linux при отсутствии tkinter:  sudo apt install python3-tk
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
import subprocess
import webbrowser
import tkinter as tk
from tkinter import filedialog, messagebox
import re


AUTHOR_EMAIL = "dr.bbs03@gmail.com"

# ---- Содержимое справки: список кортежей (текст, тег) ----
HELP_CONTENT = [
    ("СБОРЩИК ТЕКСТОВЫХ ФАЙЛОВ — справка\n", "title"),
    ("\nНАЗНАЧЕНИЕ\n", "h2"),
    ("Программа объединяет множество отдельных текстовых файлов (.txt)\n"
     "из одной папки в один длинный итоговый файл. Подходит для сборки\n"
     "конспектов, лекций, вопросов/ответов, тестов и других материалов,\n"
     "разбитых по отдельным файлам (001.txt … 150.txt), с возможностью\n"
     "вручную указать, куда вставить нечисловые фрагменты (например,\n"
     "«неврология 1 тоифа саволлари.txt») — в начало или в конец.\n", "body"),
    
    ("\nКАК ПОЛЬЗОВАТЬСЯ\n", "h2"),
    ("1. Выберите папку с исходными .txt-файлами (кнопка Browse...).\n\n"
     "2. Укажите папку сохранения и имя итогового файла.\n"
     "   • По умолчанию папка сохранения совпадает с исходной.\n"
     "   • Расширение .txt добавляется автоматически.\n\n"
     "3. Нажмите «▶ Собрать файл».\n", "body"),
    
    ("\nПОРЯДОК СБОРКИ\n", "h2"),
    ("• Файлы 001.txt … 150.txt сортируются по номеру и идут в середину.\n"
     "• Для каждого файла с НЕчисловым именем откроется диалог:\n"
     "     В начало / В конец / Пропустить.\n"
     "• Итог: [файлы «в начало»] + [001…150] + [файлы «в конец»].\n", "body"),
    
    ("\nЧТО НЕ ТРОГАЕТСЯ\n", "h2"),
    ("• .pdf, .doc, .docx, .xlsx, картинки и прочие форматы.\n"
     "• Подпапки внутри исходной папки.\n"
     "• Сам итоговый файл (исключается из исходных).\n\n"
     "Журнал внизу окна показывает все действия и результат.\n", "body"),
    
    ("\n────────────────────────────────────────────\n", "sep"),
    ("АВТОР: Болтаев Бобирхон Сайфуллаевич\n", "author"),
    ("E-mail: ", "author"),
]


class FileAssemblerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Сборщик текстовых файлов — © Болтаев Б.С.")
        
        self.folder_path = tk.StringVar()
        self.output_folder = tk.StringVar()
        self.output_filename = tk.StringVar(value="сборка.txt")
        
        self.create_widgets()
        
        # ---- Полноэкранный режим по умолчанию ----
        try:
            self.root.state("zoomed")              # Windows
        except tk.TclError:
            try:
                self.root.attributes("-zoomed", True)  # Linux
            except tk.TclError:
                pass
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        self.root.geometry(f"{sw}x{sh}+0+0")
    
    def create_widgets(self):
        # ---------- Верхняя панель с кнопкой справки ----------
        top_bar = tk.Frame(self.root)
        top_bar.pack(fill="x", padx=10, pady=(10, 0))
        
        tk.Label(top_bar, text="Объединение .txt-файлов в один итоговый файл",
                 font=("Arial", 12, "bold")).pack(side="left")
        tk.Button(top_bar, text="? Справка", command=self.show_help,
                  width=12).pack(side="right")
        
        # ---------- Папка с исходными файлами ----------
        frame_folder = tk.LabelFrame(self.root, text="1. Папка с исходными .txt файлами", pady=5, padx=5)
        frame_folder.pack(fill="x", padx=10, pady=5)
        
        row1 = tk.Frame(frame_folder)
        row1.pack(fill="x", pady=2)
        tk.Entry(row1, textvariable=self.folder_path).pack(side="left", fill="x", expand=True)
        tk.Button(row1, text="Browse...", command=self.browse_source_folder, width=12).pack(side="left", padx=5)
        
        # ---------- Куда сохранить итоговый файл ----------
        frame_output = tk.LabelFrame(self.root, text="2. Куда сохранить итоговый файл", pady=5, padx=5)
        frame_output.pack(fill="x", padx=10, pady=5)
        
        row2 = tk.Frame(frame_output)
        row2.pack(fill="x", pady=2)
        tk.Entry(row2, textvariable=self.output_folder).pack(side="left", fill="x", expand=True)
        tk.Button(row2, text="Browse...", command=self.browse_output_folder, width=12).pack(side="left", padx=5)
        
        row3 = tk.Frame(frame_output)
        row3.pack(fill="x", pady=5)
        tk.Label(row3, text="Имя файла:").pack(side="left")
        tk.Entry(row3, textvariable=self.output_filename, width=40).pack(side="left", padx=5)
        tk.Label(row3, text="(например: сборка.txt)", fg="gray").pack(side="left")
        
        # ---------- Кнопка запуска ----------
        frame_buttons = tk.Frame(self.root, pady=10)
        frame_buttons.pack(fill="x", padx=10)
        
        tk.Button(frame_buttons, text="▶  Собрать файл", command=self.assemble_files,
                  bg="#4CAF50", fg="white", font=("Arial", 13, "bold"), height=2).pack(fill="x")
        
        # ---------- Журнал ----------
        frame_log = tk.Frame(self.root, pady=5)
        frame_log.pack(fill="both", expand=True, padx=10, pady=5)
        
        tk.Label(frame_log, text="Журнал:").pack(anchor="w")
        
        log_container = tk.Frame(frame_log)
        log_container.pack(fill="both", expand=True, pady=5)
        
        self.log_text = tk.Text(log_container, wrap="word", font=("Consolas", 10))
        self.log_text.pack(side="left", fill="both", expand=True)
        
        scrollbar = tk.Scrollbar(log_container, command=self.log_text.yview)
        scrollbar.pack(side="right", fill="y")
        self.log_text.config(yscrollcommand=scrollbar.set)
        
        # ---------- Нижняя строка с автором ----------
        footer = tk.Frame(self.root)
        footer.pack(fill="x", padx=10, pady=(0, 8))
        tk.Label(footer,
                 text="© Болтаев Бобирхон Сайфуллаевич — dr.bbs03@gmail.com — Все права защищены",
                 fg="gray", font=("Arial", 8)).pack(side="right")
    
    # ---------------- Кликабельный e-mail ----------------
    def open_email(self, event=None):
        """Открывает почтовый клиент, чтобы написать автору."""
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
                messagebox.showinfo(
                    "Контакт",
                    f"Напишите автору:\n{AUTHOR_EMAIL}\n\n"
                    f"(не удалось открыть почтовый клиент: {e})"
                )
    
    # ---------------- Справка ----------------
    def show_help(self):
        win = tk.Toplevel(self.root)
        win.title("Справка")
        win.transient(self.root)
        
        # ---- Раскрываем справку на весь экран ----
        try:
            win.state("zoomed")
        except tk.TclError:
            try:
                win.attributes("-zoomed", True)
            except tk.TclError:
                pass
        sw = win.winfo_screenwidth()
        sh = win.winfo_screenheight()
        win.geometry(f"{sw}x{sh}+0+0")
        
        win.lift()
        win.focus_force()
        win.attributes("-topmost", True)
        
        # ---- Внешний контейнер на весь экран ----
        outer = tk.Frame(win)
        outer.pack(fill="both", expand=True)
        
        # ---- Центрирующая рамка: отступ от краёв, текст по центру ----
        # Используем place с relx=0.5 и anchor="n" — блок фиксированной
        # ширины по центру по горизонтали, растягивается по вертикали.
        center_wrap = tk.Frame(outer)
        center_wrap.place(relx=0.5, rely=0.0, anchor="n",
                          relwidth=0.7, relheight=1.0)
        
        # Заголовок
        tk.Label(center_wrap, text="Справка по программе «Сборщик текстовых файлов»",
                 font=("Arial", 16, "bold")).pack(anchor="w", pady=(15, 0))
        
        # Текстовое поле — растягивается по ширине и высоте центральной рамки
        text_frame = tk.Frame(center_wrap, bd=1, relief="solid", bg="white")
        text_frame.pack(fill="both", expand=True, pady=10)
        
        text = tk.Text(text_frame, wrap="word", padx=20, pady=20,
                       font=("Arial", 12), bg="white",
                       relief="flat", borderwidth=0)
        text.pack(side="left", fill="both", expand=True)
        
        sb = tk.Scrollbar(text_frame, command=text.yview)
        sb.pack(side="right", fill="y")
        text.config(yscrollcommand=sb.set)
        
        # ---- Теги форматирования ----
        text.tag_configure("title", font=("Arial", 16, "bold"), foreground="#1a1a1a",
                           justify="center")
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
        text.tag_bind("email_link", "<Enter>",
                      lambda e, t=text: t.config(cursor="hand2"))
        text.tag_bind("email_link", "<Leave>",
                      lambda e, t=text: t.config(cursor=""))
        
        # ---- Вставляем содержимое ----
        for chunk, tag in HELP_CONTENT:
            text.insert("end", chunk, tag)
        
        text.insert("end", AUTHOR_EMAIL, "email_link")
        text.insert("end", "\n")
        text.insert("end", "\n© Все права защищены.\n", "copyright")
        
        text.config(state="disabled")
        
        # ---- Нижняя панель с кнопками (по центру) ----
        bottom_bar = tk.Frame(center_wrap)
        bottom_bar.pack(fill="x", pady=(5, 15))
        
        tk.Button(bottom_bar, text="✉  Написать автору", command=self.open_email,
                  width=22, height=2, font=("Arial", 10, "bold"),
                  bg="#0b5394", fg="white").pack(side="left")
        
        tk.Button(bottom_bar, text="Закрыть (Esc)", command=win.destroy,
                  width=18, height=2, font=("Arial", 10, "bold")).pack(side="right")
        
        # ---- Esc закрывает окно ----
        win.bind("<Escape>", lambda e: win.destroy())
        win.focus_force()
        
        win.wait_window()
    
    # ---------------- Выбор папок ----------------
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
    
    def ask_insert_position(self, filename):
        dialog = tk.Toplevel(self.root)
        dialog.title("Куда вставить файл?")
        dialog.transient(self.root)
        dialog.grab_set()
        dialog.resizable(False, False)
        
        dialog.update_idletasks()
        sw = dialog.winfo_screenwidth()
        sh = dialog.winfo_screenheight()
        dialog.geometry(f"480x200+{(sw-480)//2}+{(sh-200)//2}")
        
        result = {"position": None}
        
        tk.Label(dialog, text=f"Файл: {filename}", font=("Arial", 10, "bold")).pack(pady=10)
        tk.Label(dialog, text="Куда вписать этот файл как фрагмент итогового файла?").pack(pady=5)
        
        frame_buttons = tk.Frame(dialog)
        frame_buttons.pack(pady=15)
        
        def choose(pos):
            result["position"] = pos
            dialog.destroy()
        
        tk.Button(frame_buttons, text="В начало", width=13, height=2,
                  command=lambda: choose("beginning")).pack(side="left", padx=5)
        tk.Button(frame_buttons, text="В конец", width=13, height=2,
                  command=lambda: choose("end")).pack(side="left", padx=5)
        tk.Button(frame_buttons, text="Пропустить", width=13, height=2,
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
        
        all_files = []
        ignored_files = []
        
        for name in entries:
            full = os.path.join(source_folder, name)
            
            if os.path.isdir(full):
                ignored_files.append((name, "папка"))
                continue
            
            _, ext = os.path.splitext(name)
            if ext.lower() != ".txt":
                ignored_files.append((name, ext.lower() or "без расширения"))
                continue
            
            if os.path.abspath(full) == output_abs:
                continue
            
            all_files.append(name)
        
        if not all_files:
            messagebox.showwarning("Внимание", "В папке нет .txt файлов")
            return
        
        numbered_files = []
        other_files = []
        for f in all_files:
            if self.is_numbered_file(f):
                numbered_files.append(f)
            else:
                other_files.append(f)
        
        numbered_files.sort(key=lambda x: int(os.path.splitext(x)[0]))
        
        self.log_text.delete("1.0", "end")
        self.log(f"Исходная папка  : {source_folder}")
        self.log(f"Папка сохранения: {out_folder}")
        self.log(f"Итоговый файл   : {output_name}")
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
        
        beginning_parts = []
        end_parts = []
        
        for f in other_files:
            position = self.ask_insert_position(f)
            if position in (None, "skip"):
                self.log(f"⏭  Пропущен: {f}")
                continue
            
            file_path = os.path.join(source_folder, f)
            try:
                with open(file_path, 'r', encoding='utf-8', errors='replace') as file:
                    content = file.read()
            except Exception as e:
                self.log(f"⚠  Ошибка чтения {f}: {e}")
                continue
            
            if position == "beginning":
                beginning_parts.append((f, content))
                self.log(f"⬆  '{f}' → в НАЧАЛО")
            else:
                end_parts.append((f, content))
                self.log(f"⬇  '{f}' → в КОНЕЦ")
        
        try:
            with open(output_path, 'w', encoding='utf-8') as out:
                for fname, content in beginning_parts:
                    out.write(f"=== {fname} ===\n")
                    out.write(content)
                    out.write("\n\n")
                
                for f in numbered_files:
                    file_path = os.path.join(source_folder, f)
                    try:
                        with open(file_path, 'r', encoding='utf-8', errors='replace') as file:
                            content = file.read()
                        out.write(content)
                        out.write("\n\n")
                    except Exception as e:
                        self.log(f"⚠  Ошибка чтения {f}: {e}")
                
                for fname, content in end_parts:
                    out.write(f"=== {fname} ===\n")
                    out.write(content)
                    out.write("\n\n")
            
            size = os.path.getsize(output_path)
            self.log("-" * 60)
            self.log(f"✅ Готово! Файл сохранён: {output_path}")
            self.log(f"   Размер: {size:,} байт")
            messagebox.showinfo("Успех", f"Файл успешно собран:\n{output_path}")
        
        except Exception as e:
            self.log(f"❌ Ошибка записи: {e}")
            messagebox.showerror("Ошибка", f"Не удалось сохранить файл:\n{e}")


if __name__ == "__main__":
    root = tk.Tk()
    app = FileAssemblerApp(root)
    root.mainloop()