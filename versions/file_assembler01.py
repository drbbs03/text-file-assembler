import os
import tkinter as tk
from tkinter import filedialog, messagebox
import re

class FileAssemblerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Сборщик текстовых файлов")
        self.root.geometry("720x650")
        
        self.folder_path = tk.StringVar()          # папка с исходными файлами
        self.output_folder = tk.StringVar()         # папка для сохранения результата
        self.output_filename = tk.StringVar(value="сборка.txt")
        
        self.create_widgets()
    
    def create_widgets(self):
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
                  bg="#4CAF50", fg="white", font=("Arial", 12, "bold"), height=2).pack(fill="x")
        
        # ---------- Журнал ----------
        frame_log = tk.Frame(self.root, pady=5)
        frame_log.pack(fill="both", expand=True, padx=10, pady=5)
        
        tk.Label(frame_log, text="Журнал:").pack(anchor="w")
        
        log_container = tk.Frame(frame_log)
        log_container.pack(fill="both", expand=True, pady=5)
        
        self.log_text = tk.Text(log_container, height=15, wrap="word")
        self.log_text.pack(side="left", fill="both", expand=True)
        
        scrollbar = tk.Scrollbar(log_container, command=self.log_text.yview)
        scrollbar.pack(side="right", fill="y")
        self.log_text.config(yscrollcommand=scrollbar.set)
    
    # ---------------- Выбор папок ----------------
    def browse_source_folder(self):
        folder = filedialog.askdirectory(title="Выберите папку с текстовыми файлами")
        if folder:
            self.folder_path.set(folder)
            # если папка для сохранения ещё не выбрана — предлагаем ту же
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
        """Проверяет, является ли файл номерным (001.txt, 150.txt и т.д.)"""
        name_without_ext = os.path.splitext(filename)[0]
        return re.fullmatch(r'\d+', name_without_ext) is not None
    
    def ask_insert_position(self, filename):
        """Спрашивает пользователя, куда вставить файл"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Куда вставить файл?")
        dialog.geometry("480x200")
        dialog.transient(self.root)
        dialog.grab_set()
        dialog.resizable(False, False)
        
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
        
        # Если закрыли окно крестиком — считаем как пропустить
        dialog.protocol("WM_DELETE_WINDOW", lambda: choose("skip"))
        
        dialog.wait_window()
        return result["position"]
    
    # ---------------- Основная логика ----------------
    def assemble_files(self):
        source_folder = self.folder_path.get().strip()
        out_folder = self.output_folder.get().strip()
        output_name = self.output_filename.get().strip()
        
        # ---------- Проверки ----------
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
        
        # ---------- Читаем содержимое папки ----------
        try:
            entries = os.listdir(source_folder)
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось прочитать папку:\n{e}")
            return
        
        all_files = []       # только .txt файлы
        ignored_files = []   # всё, что НЕ .txt (pdf, doc, подпапки и т.д.)
        
        for name in entries:
            full = os.path.join(source_folder, name)
            
            # подпапки пропускаем
            if os.path.isdir(full):
                ignored_files.append((name, "папка"))
                continue
            
            # строгая проверка расширения: берём именно последнее расширение
            _, ext = os.path.splitext(name)
            if ext.lower() != ".txt":
                ignored_files.append((name, ext.lower() or "без расширения"))
                continue
            
            # не включаем сам итоговый файл
            if os.path.abspath(full) == output_abs:
                continue
            
            all_files.append(name)
        
        if not all_files:
            messagebox.showwarning("Внимание", "В папке нет .txt файлов")
            return
        
        # ---------- Классификация ----------
        numbered_files = []
        other_files = []
        for f in all_files:
            if self.is_numbered_file(f):
                numbered_files.append(f)
            else:
                other_files.append(f)
        
        numbered_files.sort(key=lambda x: int(os.path.splitext(x)[0]))
        
        # ---------- Журнал ----------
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
        
        # ---------- Спрашиваем про "прочие" ----------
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
        
        # ---------- Запись ----------
        try:
            with open(output_path, 'w', encoding='utf-8') as out:
                # 1) файлы "в начало"
                for fname, content in beginning_parts:
                    out.write(f"=== {fname} ===\n")
                    out.write(content)
                    out.write("\n\n")
                
                # 2) номерные по порядку
                for f in numbered_files:
                    file_path = os.path.join(source_folder, f)
                    try:
                        with open(file_path, 'r', encoding='utf-8', errors='replace') as file:
                            content = file.read()
                        out.write(content)
                        out.write("\n\n")
                    except Exception as e:
                        self.log(f"⚠  Ошибка чтения {f}: {e}")
                
                # 3) файлы "в конец"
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