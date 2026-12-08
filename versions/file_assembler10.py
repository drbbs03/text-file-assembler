# =============================================================================
#  СБОРЩИК ТЕКСТОВЫХ ФАЙЛОВ  (file_assembler.py)  —  версия 4.2
# =============================================================================
#
#  НАЗНАЧЕНИЕ
#  ----------
#  Программа объединяет множество отдельных текстовых файлов (.txt) в один
#  длинный итоговый файл с возможностью избирательного выбора, фильтрации
#  по маске, экспорта в .docx и .pdf, а также с поддержкой трёх языков
#  интерфейса (RU / UZ / EN).
#
#  АВТОР
#  -----
#  Болтаев Бобирхон Сайфуллаевич
#  E-mail: dr.bbs03@gmail.com
#  © Все права защищены.
#
#  НОВОЕ В ВЕРСИИ 4.2
#  ------------------
#  • При первом запуске программа автоматически создаёт рядом с собой
#    три файла справки: Справка_RU.txt, Справка_UZ.txt, Help_EN.txt.
#  • Существующие файлы не перезаписываются.
#
#  НОВОЕ В ВЕРСИИ 4.1
#  ------------------
#  • Расширенная справка: установка зависимостей, сборка .exe, Linux/macOS.
#
#  НОВОЕ В ВЕРСИИ 4.0
#  ------------------
#  • Экспорт в .docx, .pdf.
#  • Фильтр по маске.
#  • Локализация RU / UZ / EN.
#
#  ТРЕБОВАНИЯ
#  ----------
#  Python 3.7+ и стандартная библиотека (tkinter).
#  Опционально:
#      pip install tkinterdnd2      (drag & drop)
#      pip install python-docx      (экспорт в .docx)
#      pip install reportlab        (экспорт в .pdf)
#
#  ЗАПУСК
#  ------
#      python file_assembler.py
#
# =============================================================================


import os
import sys
import json
import time
import shutil
import fnmatch
import subprocess
import webbrowser
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import re
from datetime import datetime


# ---------- Опциональные зависимости ----------
try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
    DND_AVAILABLE = True
except Exception:
    DND_AVAILABLE = False

try:
    from docx import Document
    from docx.shared import Pt
    DOCX_AVAILABLE = True
except Exception:
    DOCX_AVAILABLE = False

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
    REPORTLAB_AVAILABLE = True
except Exception:
    REPORTLAB_AVAILABLE = False

if sys.platform.startswith("win"):
    try:
        import winsound
        WINSOUND_AVAILABLE = True
    except Exception:
        WINSOUND_AVAILABLE = False
else:
    WINSOUND_AVAILABLE = False


APP_VERSION = "4.2"
AUTHOR_EMAIL = "dr.bbs03@gmail.com"
SETTINGS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "settings.json")


# =============================================================================
#  ЛОКАЛИЗАЦИЯ
# =============================================================================

TRANSLATIONS = {
    "ru": {
        "app_title": "Сборщик текстовых файлов",
        "top_title": "Объединение .txt-файлов в один итоговый файл",
        "help_btn": "? Справка",
        "save_log_btn": "💾 Сохранить журнал",
        "clear_log_btn": "🧹 Очистить журнал",
        "lang_label": "Язык:",
        
        "src_frame": "1. Источник файлов",
        "mode_folder": "Вся папка",
        "mode_files": "Выбранные файлы",
        "dnd_on": "🖱️ Drag & drop: доступен",
        "dnd_off": "🖱️ Drag & drop: недоступен (pip install tkinterdnd2)",
        "folder_label": "Папка:",
        "files_label": "Файлы:",
        "browse": "Browse...",
        "choose_files": "Выбрать файлы…",
        "remove_file": "Удалить",
        "clear_files": "Очистить",
        "mask_label": "Маска:",
        "mask_hint": "(например: неврология*.txt; 0*.txt)",
        
        "out_frame": "2. Куда сохранить итоговый файл",
        "name_label": "Имя файла:",
        "name_hint": "(например: сборка.txt)",
        
        "opts_frame": "3. Параметры сборки",
        "sep_label": "Разделитель:",
        "sep_blank": "Пустая строка",
        "sep_header": "Заголовок === имя ===",
        "sep_custom": "Свой:",
        "sep_hint": "(\\n = перенос)",
        "enc_label": "Кодировка чтения:",
        "sound_check": "🔔 Звуковой сигнал по завершении",
        
        "export_frame": "4. Экспорт",
        "export_docx": "📄 Экспорт в .docx",
        "export_pdf": "📕 Экспорт в .pdf",
        
        "assemble_btn": "▶  Собрать файл",
        "open_folder_btn": "📂 Открыть папку с результатом",
        "log_label": "Журнал:",
        
        "copyright": "© Болтаев Бобирхон Сайфуллаевич — dr.bbs03@gmail.com — Все права защищены",
    },
    "uz": {
        "app_title": "Matnli fayllar yig'uvchisi",
        "top_title": ".txt fayllarni bitta yakuniy faylga birlashtirish",
        "help_btn": "? Yordam",
        "save_log_btn": "💾 Jurnalni saqlash",
        "clear_log_btn": "🧹 Jurnalni tozalash",
        "lang_label": "Til:",
        
        "src_frame": "1. Fayllar manbasi",
        "mode_folder": "Butun papka",
        "mode_files": "Tanlangan fayllar",
        "dnd_on": "🖱️ Drag & drop: mavjud",
        "dnd_off": "🖱️ Drag & drop: mavjud emas (pip install tkinterdnd2)",
        "folder_label": "Papka:",
        "files_label": "Fayllar:",
        "browse": "Ko'rish...",
        "choose_files": "Fayllarni tanlash…",
        "remove_file": "O'chirish",
        "clear_files": "Tozalash",
        "mask_label": "Niqob:",
        "mask_hint": "(masalan: nevrologiya*.txt; 0*.txt)",
        
        "out_frame": "2. Yakuniy faylni qayerga saqlash",
        "name_label": "Fayl nomi:",
        "name_hint": "(masalan: yig'ma.txt)",
        
        "opts_frame": "3. Yig'ish parametrlari",
        "sep_label": "Ajratgich:",
        "sep_blank": "Bo'sh qator",
        "sep_header": "Sarlavha === nom ===",
        "sep_custom": "O'ziniki:",
        "sep_hint": "(\\n = yangi qator)",
        "enc_label": "O'qish kodirovkasi:",
        "sound_check": "🔔 Tugaganda tovush signali",
        
        "export_frame": "4. Eksport",
        "export_docx": "📄 .docx ga eksport",
        "export_pdf": "📕 .pdf ga eksport",
        
        "assemble_btn": "▶  Faylni yig'ish",
        "open_folder_btn": "📂 Natijalar papkasini ochish",
        "log_label": "Jurnal:",
        
        "copyright": "© Boltayev Bobirxon Sayfullayevich — dr.bbs03@gmail.com — Barcha huquqlar himoyalangan",
    },
    "en": {
        "app_title": "Text File Assembler",
        "top_title": "Merge .txt files into one output file",
        "help_btn": "? Help",
        "save_log_btn": "💾 Save log",
        "clear_log_btn": "🧹 Clear log",
        "lang_label": "Language:",
        
        "src_frame": "1. Source files",
        "mode_folder": "Whole folder",
        "mode_files": "Selected files",
        "dnd_on": "🖱️ Drag & drop: available",
        "dnd_off": "🖱️ Drag & drop: unavailable (pip install tkinterdnd2)",
        "folder_label": "Folder:",
        "files_label": "Files:",
        "browse": "Browse...",
        "choose_files": "Choose files…",
        "remove_file": "Remove",
        "clear_files": "Clear",
        "mask_label": "Mask:",
        "mask_hint": "(e.g. neuro*.txt; 0*.txt)",
        
        "out_frame": "2. Where to save the output file",
        "name_label": "File name:",
        "name_hint": "(e.g. assembly.txt)",
        
        "opts_frame": "3. Assembly options",
        "sep_label": "Separator:",
        "sep_blank": "Blank line",
        "sep_header": "Header === name ===",
        "sep_custom": "Custom:",
        "sep_hint": "(\\n = newline)",
        "enc_label": "Read encoding:",
        "sound_check": "🔔 Sound on completion",
        
        "export_frame": "4. Export",
        "export_docx": "📄 Export to .docx",
        "export_pdf": "📕 Export to .pdf",
        
        "assemble_btn": "▶  Assemble file",
        "open_folder_btn": "📂 Open result folder",
        "log_label": "Log:",
        
        "copyright": "© Boltayev Bobirkhon Sayfullayevich — dr.bbs03@gmail.com — All rights reserved",
    },
}


# =============================================================================
#  СПРАВКА (ЛОКАЛИЗОВАННАЯ)
# =============================================================================

def build_help(lang):
    if lang == "uz":
        return [
            (f"MATNLI FAYLLAR YIG'UVCHISI — yordam (v{APP_VERSION})\n", "title"),
            ("\nVAZIFA\n", "h2"),
            ("Dastur bir papkadagi yoki tanlangan ko'plab .txt fayllarni\n"
             "bitta uzun yakuniy faylga birlashtiradi. Konspektlar, ma'ruzalar,\n"
             "savol-javoblar va testlarni yig'ish uchun qulay.\n", "body"),
            ("\nMANBALAR\n", "h2"),
            ("• «Butun papka» — papkadagi barcha .txt fayllar (niqob bo'yicha).\n"
             "• «Tanlangan fayllar» — istalgan papkadan istalgan .txt fayllar.\n", "body"),
            ("\nNIQOB (MASK)\n", "h2"),
            ("Faqat «Butun papka» rejimida. Bir nechta niqobni «;» orqali\n"
             "ajratish mumkin. Masalan: nevrologiya*.txt; 0*.txt\n", "body"),
            ("\nEKSPORT\n", "h2"),
            (".docx — python-docx orqali.\n"
             ".pdf — reportlab orqali (kirill alifbosi qo'llab-quvvatlanadi).\n"
             "Paketlar o'rnatilmagan bo'lsa, tugmalar maslahat ko'rsatadi.\n", "body"),
            ("\nTIL\n", "h2"),
            ("Yuqori panelda RU / UZ / EN ni tanlash mumkin.\n"
             "Tanlov keyingi ishga tushirishda saqlanadi.\n", "body"),
            
            ("\nKERAKLI PAKETLARNI O'RNATISH (QADAMMA-QADAM)\n", "h2"),
            ("1. Buyruq satrini / terminalni oching:\n"
             "   • Windows: Win+R → cmd → Enter.\n"
             "   • macOS: Finder → Programs → Utilities → Terminal.\n"
             "   • Linux: Ctrl+Alt+T.\n\n"
             "2. Python o'rnatilganini tekshiring:\n"
             "     python --version      (Windows)\n"
             "     python3 --version     (macOS / Linux)\n"
             "   Agar versiya ko'rinmasa — https://python.org dan o'rnating.\n"
             "   MUHIM (Windows): «Add Python to PATH» ni belgilang.\n\n"
             "3. pip ni tekshiring:\n"
             "     python -m pip --version\n"
             "   Agar pip topilmasa:\n"
             "     python -m ensurepip --upgrade\n"
             "   (Linux: sudo apt install python3-pip)\n\n"
             "4. Ixtiyoriy paketlarni o'rnating:\n"
             "     python -m pip install tkinterdnd2\n"
             "     python -m pip install python-docx\n"
             "     python -m pip install reportlab\n\n"
             "   Hammasini birdaniga:\n"
             "     python -m pip install tkinterdnd2 python-docx reportlab\n\n"
             "5. Tekshirish:\n"
             "     python -c \"import docx, reportlab; print('OK')\"\n\n"
             "Agar pip buyruq sifatida tanilmasa — har doim\n"
             "«python -m pip install ...» dan foydalaning.\n", "body"),
            
            ("\n.EXE YIG'ISH (WINDOWS)\n", "h2"),
            ("1. PyInstaller o'rnating:\n"
             "     python -m pip install pyinstaller\n\n"
             "2. Yuqoridagi paketlarni o'rnating.\n\n"
             "3. loyiha papkasida hook-tkinterdnd2.py faylini yarating:\n"
             "     from PyInstaller.utils.hooks import collect_data_files\n"
             "     datas = collect_data_files('tkinterdnd2')\n\n"
             "4. Bitta buyruq bilan yig'ing:\n"
             "     pyinstaller -F -w --additional-hooks-dir=. file_assembler.py\n\n"
             "   Tayyor fayl: dist\\file_assembler.exe\n"
             "   • -F — bitta fayl;\n"
             "   • -w — konsolsiz;\n"
             "   • --additional-hooks-dir=. — DnD uchun hook.\n", "body"),
            
            ("\nLINUX / MACOS DA ISHGA TUSHIRISH\n", "h2"),
            ("LINUX:\n"
             "1. python3 va tkinter o'rnating:\n"
             "     sudo apt update\n"
             "     sudo apt install python3 python3-pip python3-tk\n\n"
             "2. Paketlarni o'rnating (yuqoriga qarang).\n\n"
             "3. Ishga tushiring:\n"
             "     python3 file_assembler.py\n\n"
             "4. Tovush uchun:\n"
             "     sudo apt install libcanberra-gtk3-module\n\n"
             "MACOS:\n"
             "1. Python 3 ni Homebrew orqali o'rnating:\n"
             "     brew install python python-tk\n\n"
             "2. Paketlarni o'rnating:\n"
             "     python3 -m pip install tkinterdnd2 python-docx reportlab\n\n"
             "3. Ishga tushiring:\n"
             "     python3 file_assembler.py\n", "body"),
            
            ("\n────────────────────────────────────────────\n", "sep"),
            ("MUALLIF: Boltayev Bobirxon Sayfullayevich\n", "author"),
            ("E-mail: ", "author"),
        ]
    if lang == "en":
        return [
            (f"TEXT FILE ASSEMBLER — Help (v{APP_VERSION})\n", "title"),
            ("\nPURPOSE\n", "h2"),
            ("Merges many .txt files from a folder or a selection\n"
             "into one long output file. Useful for notes, lectures,\n"
             "Q&A, tests broken into separate files.\n", "body"),
            ("\nSOURCES\n", "h2"),
            ("• «Whole folder» — all .txt files (optionally by mask).\n"
             "• «Selected files» — any .txt from any folders.\n", "body"),
            ("\nMASK\n", "h2"),
            ("Available only in «Whole folder» mode. Separate multiple\n"
             "masks by «;». Example: neuro*.txt; 0*.txt\n", "body"),
            ("\nEXPORT\n", "h2"),
            (".docx — via python-docx.\n"
             ".pdf — via reportlab (Cyrillic supported).\n"
             "If packages aren't installed, buttons show a hint.\n", "body"),
            ("\nLANGUAGE\n", "h2"),
            ("Use RU / UZ / EN in the top bar.\n"
             "Selection is saved for the next launch.\n", "body"),
            
            ("\nINSTALLING DEPENDENCIES (STEP BY STEP)\n", "h2"),
            ("1. Open Command Prompt / Terminal:\n"
             "   • Windows: Win+R → cmd → Enter.\n"
             "   • macOS: Finder → Applications → Utilities → Terminal.\n"
             "   • Linux: Ctrl+Alt+T.\n\n"
             "2. Check Python:\n"
             "     python --version      (Windows)\n"
             "     python3 --version     (macOS / Linux)\n"
             "   If not shown — install from https://python.org\n"
             "   IMPORTANT (Windows): tick «Add Python to PATH».\n\n"
             "3. Check pip:\n"
             "     python -m pip --version\n"
             "   If missing:\n"
             "     python -m ensurepip --upgrade\n"
             "   (Linux: sudo apt install python3-pip)\n\n"
             "4. Install optional packages:\n"
             "     python -m pip install tkinterdnd2\n"
             "     python -m pip install python-docx\n"
             "     python -m pip install reportlab\n\n"
             "   All at once:\n"
             "     python -m pip install tkinterdnd2 python-docx reportlab\n\n"
             "5. Verify:\n"
             "     python -c \"import docx, reportlab; print('OK')\"\n\n"
             "If pip is not recognized — always use\n"
             "«python -m pip install ...» instead of «pip install ...».\n", "body"),
            
            ("\nBUILDING .EXE (WINDOWS, WITH DEPENDENCIES)\n", "h2"),
            ("1. Install PyInstaller:\n"
             "     python -m pip install pyinstaller\n\n"
             "2. Install the packages (see above).\n\n"
             "3. In the project folder, create hook-tkinterdnd2.py:\n"
             "     from PyInstaller.utils.hooks import collect_data_files\n"
             "     datas = collect_data_files('tkinterdnd2')\n\n"
             "4. Build with a single command:\n"
             "     pyinstaller -F -w --additional-hooks-dir=. file_assembler.py\n\n"
             "   Result: dist\\file_assembler.exe\n"
             "   • -F — one file;\n"
             "   • -w — no console window;\n"
             "   • --additional-hooks-dir=. — picks up DnD hook.\n\n"
             "5. If you don't need tkinterdnd2:\n"
             "     pyinstaller -F -w file_assembler.py\n", "body"),
            
            ("\nRUNNING ON LINUX / MACOS\n", "h2"),
            ("LINUX:\n"
             "1. Install python3 and tkinter:\n"
             "     sudo apt update\n"
             "     sudo apt install python3 python3-pip python3-tk\n\n"
             "2. Install packages (see above).\n\n"
             "3. Run:\n"
             "     python3 file_assembler.py\n\n"
             "4. For sound:\n"
             "     sudo apt install libcanberra-gtk3-module\n\n"
             "MACOS:\n"
             "1. Install Python 3 via Homebrew:\n"
             "     brew install python python-tk\n\n"
             "2. Install packages:\n"
             "     python3 -m pip install tkinterdnd2 python-docx reportlab\n\n"
             "3. Run:\n"
             "     python3 file_assembler.py\n\n"
             "4. If tkinter is missing: brew install python-tk\n", "body"),
            
            ("\n────────────────────────────────────────────\n", "sep"),
            ("AUTHOR: Boltayev Bobirkhon Sayfullayevich\n", "author"),
            ("E-mail: ", "author"),
        ]
    # ru
    return [
        (f"СБОРЩИК ТЕКСТОВЫХ ФАЙЛОВ — справка (v{APP_VERSION})\n", "title"),
        ("\nНАЗНАЧЕНИЕ\n", "h2"),
        ("Программа объединяет множество отдельных текстовых файлов (.txt)\n"
         "из одной папки или из избирательно выбранных в один длинный\n"
         "итоговый файл. Подходит для конспектов, лекций, вопросов/ответов,\n"
         "тестов и других материалов, разбитых по файлам (001.txt … 150.txt).\n", "body"),
        ("\nИСТОЧНИК\n", "h2"),
        ("• «Вся папка» — берутся все .txt (с учётом маски).\n"
         "• «Выбранные файлы» — любые .txt из любых папок.\n", "body"),
        ("\nМАСКА\n", "h2"),
        ("Работает только в режиме «Вся папка». Несколько масок через «;».\n"
         "Пример: неврология*.txt; 0*.txt\n", "body"),
        ("\nЭКСПОРТ\n", "h2"),
        (".docx — через python-docx.\n"
         ".pdf — через reportlab (поддержка кириллицы).\n"
         "Если пакеты не установлены, кнопки показывают подсказку.\n", "body"),
        ("\nЯЗЫК\n", "h2"),
        ("Переключатель RU / UZ / EN в верхней панели.\n"
         "Выбор сохраняется между запусками.\n", "body"),
        
        ("\nУСТАНОВКА ЗАВИСИМОСТЕЙ (ПОШАГОВО)\n", "h2"),
        ("1. Откройте командную строку / терминал:\n"
         "   • Windows: нажмите Win+R → введите cmd → Enter.\n"
         "   • macOS: Finder → Программы → Утилиты → Терминал.\n"
         "   • Linux: Ctrl+Alt+T (Ubuntu/Debian) или откройте Konsole.\n\n"
         "2. Проверьте, установлен ли Python:\n"
         "     python --version      (Windows)\n"
         "     python3 --version     (macOS / Linux)\n"
         "   Если версия не отображается — установите Python с https://python.org\n"
         "   ВАЖНО (Windows): при установке поставьте галочку «Add Python to PATH».\n\n"
         "3. Проверьте pip:\n"
         "     python -m pip --version\n"
         "   Если pip не найден:\n"
         "     python -m ensurepip --upgrade\n"
         "   (Linux также: sudo apt install python3-pip)\n\n"
         "4. Установите необязательные пакеты (по одному):\n"
         "     python -m pip install tkinterdnd2\n"
         "     python -m pip install python-docx\n"
         "     python -m pip install reportlab\n\n"
         "   Все три сразу:\n"
         "     python -m pip install tkinterdnd2 python-docx reportlab\n\n"
         "5. Проверка:\n"
         "     python -c \"import docx, reportlab; print('OK')\"\n\n"
         "Если pip не распознаётся как команда — используйте форму\n"
         "«python -m pip install ...» вместо «pip install ...».\n", "body"),
        
        ("\nСБОРКА .EXE (WINDOWS, С БИБЛИОТЕКАМИ)\n", "h2"),
        ("1. Установите PyInstaller:\n"
         "     python -m pip install pyinstaller\n\n"
         "2. Установите пакеты (см. раздел «Установка зависимостей»).\n\n"
         "3. Скачайте hook-файл для tkinterdnd2:\n"
         "   В папке с проектом создайте файл hook-tkinterdnd2.py\n"
         "   с содержимым:\n"
         "     from PyInstaller.utils.hooks import collect_data_files\n"
         "     datas = collect_data_files('tkinterdnd2')\n\n"
         "4. Соберите .exe одной командой (в папке с file_assembler.py):\n"
         "     pyinstaller -F -w --additional-hooks-dir=. file_assembler.py\n\n"
         "   Готовый файл: dist\\file_assembler.exe\n"
         "   • -F — один файл;\n"
         "   • -w — без консольного окна;\n"
         "   • --additional-hooks-dir=. — подхватывает hook для DnD.\n\n"
         "5. Если tkinterdnd2 не нужен — можно без hook:\n"
         "     pyinstaller -F -w file_assembler.py\n", "body"),
        
        ("\nЗАПУСК В LINUX / MACOS\n", "h2"),
        ("LINUX:\n"
         "1. Установите python3 и tkinter (если ещё нет):\n"
         "     sudo apt update\n"
         "     sudo apt install python3 python3-pip python3-tk\n\n"
         "2. Установите пакеты (см. «Установка зависимостей»).\n\n"
         "3. Запустите:\n"
         "     python3 file_assembler.py\n\n"
         "4. Для звука может потребоваться canberra-gtk-play:\n"
         "     sudo apt install libcanberra-gtk3-module\n\n"
         "MACOS:\n"
         "1. Установите Python 3 (если нет) через Homebrew:\n"
         "     brew install python python-tk\n\n"
         "2. Установите пакеты:\n"
         "     python3 -m pip install tkinterdnd2 python-docx reportlab\n\n"
         "3. Запустите:\n"
         "     python3 file_assembler.py\n\n"
         "4. Если tkinter не установлен: brew install python-tk\n", "body"),
        
        ("\n────────────────────────────────────────────\n", "sep"),
        ("АВТОР: Болтаев Бобирхон Сайфуллаевич\n", "author"),
        ("E-mail: ", "author"),
    ]


# =============================================================================
#  ЭКСПОРТ СПРАВКИ В ТЕКСТОВЫЕ ФАЙЛЫ
# =============================================================================

def export_help_files():
    """Создаёт рядом со скриптом файлы справки на трёх языках (если их нет)."""
    base = os.path.dirname(os.path.abspath(__file__))
    mapping = {
        "Справка_RU.txt": "ru",
        "Справка_UZ.txt": "uz",
        "Help_EN.txt": "en",
    }
    for fname, lang in mapping.items():
        path = os.path.join(base, fname)
        if os.path.isfile(path):
            continue  # не перезаписываем существующий
        try:
            with open(path, "w", encoding="utf-8") as f:
                f.write("=" * 80 + "\n")
                for chunk, _tag in build_help(lang):
                    f.write(chunk)
                f.write(f"\n\nE-mail: {AUTHOR_EMAIL}\n")
                f.write("© All rights reserved.\n")
                f.write("=" * 80 + "\n")
        except Exception:
            pass


# =============================================================================
#  КЛАСС
# =============================================================================

class FileAssemblerApp:
    def __init__(self, root):
        self.root = root
        self.lang = "ru"
        self.lang_var = tk.StringVar(value="ru")
        
        self.folder_path = tk.StringVar()
        self.output_folder = tk.StringVar()
        self.output_filename = tk.StringVar(value="сборка.txt")
        self.separator_mode = tk.StringVar(value="blank")
        self.custom_separator = tk.StringVar(value="")
        self.encoding_mode = tk.StringVar(value="utf-8")
        self.sound_enabled = tk.BooleanVar(value=True)
        self.source_mode = tk.StringVar(value="folder")
        self.mask_pattern = tk.StringVar(value="")
        
        self.selected_files = []
        self.last_output_path = None
        
        # Создаём файлы справки при первом запуске
        export_help_files()
        
        self.load_settings()
        self.create_widgets()
        self.setup_dnd()
        self.retranslate()
        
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
    
    def t(self, key):
        return TRANSLATIONS.get(self.lang, TRANSLATIONS["ru"]).get(key, key)
    
    # ---------------- Настройки ----------------
    def load_settings(self):
        try:
            if os.path.isfile(SETTINGS_FILE):
                with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
                    data = json.load(f)
                self.lang = data.get("lang", "ru")
                if self.lang not in TRANSLATIONS:
                    self.lang = "ru"
                self.lang_var.set(self.lang)
                self.folder_path.set(data.get("folder", ""))
                self.output_folder.set(data.get("output_folder", ""))
                self.output_filename.set(data.get("output_filename", "сборка.txt"))
                self.separator_mode.set(data.get("separator_mode", "blank"))
                self.custom_separator.set(data.get("custom_separator", ""))
                self.encoding_mode.set(data.get("encoding_mode", "utf-8"))
                self.sound_enabled.set(bool(data.get("sound_enabled", True)))
                self.source_mode.set(data.get("source_mode", "folder"))
                self.mask_pattern.set(data.get("mask_pattern", ""))
                for p in data.get("selected_files", []):
                    if os.path.isfile(p) and p not in self.selected_files:
                        self.selected_files.append(p)
        except Exception:
            pass
    
    def save_settings(self):
        try:
            data = {
                "lang": self.lang,
                "folder": self.folder_path.get(),
                "output_folder": self.output_folder.get(),
                "output_filename": self.output_filename.get(),
                "separator_mode": self.separator_mode.get(),
                "custom_separator": self.custom_separator.get(),
                "encoding_mode": self.encoding_mode.get(),
                "sound_enabled": bool(self.sound_enabled.get()),
                "source_mode": self.source_mode.get(),
                "mask_pattern": self.mask_pattern.get(),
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
                winsound.Beep(880, 180); time.sleep(0.05); winsound.Beep(1320, 250); return
            except Exception:
                pass
        if sys.platform == "darwin":
            for path in ["/System/Library/Sounds/Glass.aiff",
                         "/System/Library/Sounds/Ping.aiff"]:
                if os.path.isfile(path) and shutil.which("afplay"):
                    try:
                        subprocess.Popen(["afplay", path],
                                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL); return
                    except Exception:
                        pass
        if sys.platform.startswith("linux"):
            if shutil.which("canberra-gtk-play"):
                try:
                    subprocess.Popen(["canberra-gtk-play", "-i", "complete"],
                                     stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL); return
                except Exception:
                    pass
            for path in ["/usr/share/sounds/freedesktop/stereo/complete.oga"]:
                if os.path.isfile(path) and shutil.which("paplay"):
                    try:
                        subprocess.Popen(["paplay", path],
                                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL); return
                    except Exception:
                        pass
        try:
            self.root.bell()
        except Exception:
            pass
    
    # ---------------- DnD ----------------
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
            messagebox.showinfo(self.t("app_title"), "pip install tkinterdnd2")
            return
        paths = self.root.tk.splitlist(event.data)
        folders = [p for p in paths if os.path.isdir(p)]
        files = [p for p in paths if os.path.isfile(p) and p.lower().endswith(".txt")]
        if folders:
            self.folder_path.set(folders[0])
            if not self.output_folder.get():
                self.output_folder.set(folders[0])
            self.log(f"📁 DnD: {folders[0]}")
        if files:
            added = 0
            for p in files:
                if p not in self.selected_files:
                    self.selected_files.append(p); added += 1
            if added:
                self.refresh_selected_list()
                self.source_mode.set("files")
                self.on_source_mode_change()
                self.log(f"📄 DnD: +{added}")
        if folders and not files:
            self.source_mode.set("folder")
            self.on_source_mode_change()
    
    # ---------------- Смена языка ----------------
    def on_lang_change(self):
        self.lang = self.lang_var.get()
        self.retranslate()
        self.print_welcome()
    
    def retranslate(self):
        self.root.title(f"{self.t('app_title')} v{APP_VERSION} — © Болтаев Б.С.")
        self.top_label.config(text=f"{self.t('top_title')}  (v{APP_VERSION})")
        self.help_btn.config(text=self.t("help_btn"))
        self.save_log_btn.config(text=self.t("save_log_btn"))
        self.clear_log_btn.config(text=self.t("clear_log_btn"))
        self.lang_label.config(text=self.t("lang_label"))
        
        self.src_frame.config(text=self.t("src_frame"))
        self.rb_folder.config(text=self.t("mode_folder"))
        self.rb_files.config(text=self.t("mode_files"))
        self.dnd_label.config(text=self.t("dnd_on") if DND_AVAILABLE else self.t("dnd_off"))
        self.folder_lbl.config(text=self.t("folder_label"))
        self.files_lbl.config(text=self.t("files_label"))
        self.browse_folder_btn.config(text=self.t("browse"))
        self.choose_files_btn.config(text=self.t("choose_files"))
        self.remove_file_btn.config(text=self.t("remove_file"))
        self.clear_files_btn.config(text=self.t("clear_files"))
        self.mask_lbl.config(text=self.t("mask_label"))
        self.mask_hint_lbl.config(text=self.t("mask_hint"))
        
        self.out_frame.config(text=self.t("out_frame"))
        self.name_lbl.config(text=self.t("name_label"))
        self.name_hint_lbl.config(text=self.t("name_hint"))
        
        self.opts_frame.config(text=self.t("opts_frame"))
        self.sep_lbl.config(text=self.t("sep_label"))
        self.rb_sep_blank.config(text=self.t("sep_blank"))
        self.rb_sep_header.config(text=self.t("sep_header"))
        self.rb_sep_custom.config(text=self.t("sep_custom"))
        self.sep_hint_lbl.config(text=self.t("sep_hint"))
        self.enc_lbl.config(text=self.t("enc_label"))
        self.sound_check.config(text=self.t("sound_check"))
        
        self.export_frame.config(text=self.t("export_frame"))
        self.export_docx_btn.config(text=self.t("export_docx"))
        self.export_pdf_btn.config(text=self.t("export_pdf"))
        
        self.assemble_btn.config(text=self.t("assemble_btn"))
        self.open_folder_btn.config(text=self.t("open_folder_btn"))
        self.log_lbl.config(text=self.t("log_label"))
        self.copyright_lbl.config(text=self.t("copyright"))
    
    # ---------------- Приветствие ----------------
    def print_welcome(self):
        now = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
        dnd_status = "on" if DND_AVAILABLE else "off"
        sound_status = "on" if self.sound_enabled.get() else "off"
        self.log("═" * 60)
        self.log(f"  {self.t('app_title')}  v{APP_VERSION}")
        self.log(f"  © Болтаев Б.С. — {AUTHOR_EMAIL}")
        self.log("═" * 60)
        self.log(f"Session : {now}")
        self.log(f"DnD     : {dnd_status}")
        self.log(f"Sound   : {sound_status}")
        self.log(f"Lang    : {self.lang}")
        self.log("─" * 60)
        self.log("")
    
    # ---------------- GUI ----------------
    def create_widgets(self):
        top_bar = tk.Frame(self.root)
        top_bar.pack(fill="x", padx=10, pady=(10, 0))
        
        self.top_label = tk.Label(top_bar, font=("Arial", 12, "bold"))
        self.top_label.pack(side="left")
        
        self.help_btn = tk.Button(top_bar, command=self.show_help, width=12)
        self.help_btn.pack(side="right")
        self.save_log_btn = tk.Button(top_bar, command=self.save_log, width=18)
        self.save_log_btn.pack(side="right", padx=5)
        self.clear_log_btn = tk.Button(top_bar, command=self.clear_log, width=18)
        self.clear_log_btn.pack(side="right")
        
        self.lang_label = tk.Label(top_bar)
        self.lang_label.pack(side="right", padx=(15, 2))
        for code in ("ru", "uz", "en"):
            tk.Radiobutton(top_bar, text=code.upper(), variable=self.lang_var,
                           value=code, command=self.on_lang_change,
                           indicatoron=False, width=4).pack(side="right", padx=1)
        
        # Источник
        self.src_frame = tk.LabelFrame(self.root, pady=5, padx=5)
        self.src_frame.pack(fill="x", padx=10, pady=5)
        
        row_mode = tk.Frame(self.src_frame); row_mode.pack(fill="x", pady=3)
        self.rb_folder = tk.Radiobutton(row_mode, variable=self.source_mode,
                                        value="folder", command=self.on_source_mode_change)
        self.rb_folder.pack(side="left", padx=5)
        self.rb_files = tk.Radiobutton(row_mode, variable=self.source_mode,
                                       value="files", command=self.on_source_mode_change)
        self.rb_files.pack(side="left", padx=5)
        self.dnd_label = tk.Label(row_mode,
                                  fg="green" if DND_AVAILABLE else "gray",
                                  font=("Arial", 9, "bold" if DND_AVAILABLE else "normal"))
        self.dnd_label.pack(side="left", padx=20)
        
        row_folder = tk.Frame(self.src_frame); row_folder.pack(fill="x", pady=2)
        self.folder_lbl = tk.Label(row_folder, width=10, anchor="w")
        self.folder_lbl.pack(side="left")
        self.folder_entry = tk.Entry(row_folder, textvariable=self.folder_path)
        self.folder_entry.pack(side="left", fill="x", expand=True)
        self.browse_folder_btn = tk.Button(row_folder, command=self.browse_source_folder, width=12)
        self.browse_folder_btn.pack(side="left", padx=5)
        
        row_mask = tk.Frame(self.src_frame); row_mask.pack(fill="x", pady=2)
        self.mask_lbl = tk.Label(row_mask, width=10, anchor="w")
        self.mask_lbl.pack(side="left")
        self.mask_entry = tk.Entry(row_mask, textvariable=self.mask_pattern)
        self.mask_entry.pack(side="left", fill="x", expand=True)
        self.mask_hint_lbl = tk.Label(row_mask, fg="gray")
        self.mask_hint_lbl.pack(side="left", padx=5)
        
        row_files = tk.Frame(self.src_frame); row_files.pack(fill="x", pady=2)
        self.files_lbl = tk.Label(row_files, width=10, anchor="w")
        self.files_lbl.pack(side="left", anchor="n")
        list_container = tk.Frame(row_files)
        list_container.pack(side="left", fill="both", expand=True)
        self.files_listbox = tk.Listbox(list_container, height=5, selectmode="extended",
                                        font=("Consolas", 9))
        self.files_listbox.pack(side="left", fill="both", expand=True)
        lb_sb = tk.Scrollbar(list_container, command=self.files_listbox.yview)
        lb_sb.pack(side="left", fill="y")
        self.files_listbox.config(yscrollcommand=lb_sb.set)
        
        btn_col = tk.Frame(row_files); btn_col.pack(side="left", padx=5, fill="y")
        self.choose_files_btn = tk.Button(btn_col, command=self.choose_files, width=16)
        self.choose_files_btn.pack(pady=2)
        self.remove_file_btn = tk.Button(btn_col, command=self.remove_selected_file, width=16)
        self.remove_file_btn.pack(pady=2)
        self.clear_files_btn = tk.Button(btn_col, command=self.clear_files, width=16)
        self.clear_files_btn.pack(pady=2)
        
        # Куда сохранить
        self.out_frame = tk.LabelFrame(self.root, pady=5, padx=5)
        self.out_frame.pack(fill="x", padx=10, pady=5)
        row2 = tk.Frame(self.out_frame); row2.pack(fill="x", pady=2)
        tk.Entry(row2, textvariable=self.output_folder).pack(side="left", fill="x", expand=True)
        tk.Button(row2, text="Browse...", command=self.browse_output_folder, width=12).pack(side="left", padx=5)
        row3 = tk.Frame(self.out_frame); row3.pack(fill="x", pady=5)
        self.name_lbl = tk.Label(row3); self.name_lbl.pack(side="left")
        tk.Entry(row3, textvariable=self.output_filename, width=40).pack(side="left", padx=5)
        self.name_hint_lbl = tk.Label(row3, fg="gray"); self.name_hint_lbl.pack(side="left")
        
        # Параметры
        self.opts_frame = tk.LabelFrame(self.root, pady=5, padx=5)
        self.opts_frame.pack(fill="x", padx=10, pady=5)
        
        row_sep = tk.Frame(self.opts_frame); row_sep.pack(fill="x", pady=3)
        self.sep_lbl = tk.Label(row_sep); self.sep_lbl.pack(side="left")
        self.rb_sep_blank = tk.Radiobutton(row_sep, variable=self.separator_mode,
                                           value="blank", command=self.on_sep_change)
        self.rb_sep_blank.pack(side="left", padx=5)
        self.rb_sep_header = tk.Radiobutton(row_sep, variable=self.separator_mode,
                                            value="header", command=self.on_sep_change)
        self.rb_sep_header.pack(side="left", padx=5)
        self.rb_sep_custom = tk.Radiobutton(row_sep, variable=self.separator_mode,
                                            value="custom", command=self.on_sep_change)
        self.rb_sep_custom.pack(side="left", padx=5)
        self.custom_sep_entry = tk.Entry(row_sep, textvariable=self.custom_separator, width=22)
        self.custom_sep_entry.pack(side="left", padx=5)
        self.sep_hint_lbl = tk.Label(row_sep, fg="gray"); self.sep_hint_lbl.pack(side="left")
        
        row_enc = tk.Frame(self.opts_frame); row_enc.pack(fill="x", pady=3)
        self.enc_lbl = tk.Label(row_enc); self.enc_lbl.pack(side="left")
        tk.Radiobutton(row_enc, text="UTF-8", variable=self.encoding_mode,
                       value="utf-8").pack(side="left", padx=5)
        tk.Radiobutton(row_enc, text="cp1251", variable=self.encoding_mode,
                       value="cp1251").pack(side="left", padx=5)
        tk.Radiobutton(row_enc, text="auto", variable=self.encoding_mode,
                       value="auto").pack(side="left", padx=5)
        self.sound_check = tk.Checkbutton(row_enc, variable=self.sound_enabled)
        self.sound_check.pack(side="left", padx=20)
        
        # Экспорт
        self.export_frame = tk.LabelFrame(self.root, pady=5, padx=5)
        self.export_frame.pack(fill="x", padx=10, pady=5)
        self.export_docx_btn = tk.Button(self.export_frame, command=self.export_docx,
                                         font=("Arial", 10), height=1)
        self.export_docx_btn.pack(side="left", padx=5, pady=3)
        self.export_pdf_btn = tk.Button(self.export_frame, command=self.export_pdf,
                                        font=("Arial", 10), height=1)
        self.export_pdf_btn.pack(side="left", padx=5, pady=3)
        
        # Кнопка запуска
        frame_buttons = tk.Frame(self.root, pady=8)
        frame_buttons.pack(fill="x", padx=10)
        self.assemble_btn = tk.Button(frame_buttons, command=self.assemble_files,
                                      bg="#4CAF50", fg="white",
                                      font=("Arial", 13, "bold"), height=2)
        self.assemble_btn.pack(fill="x")
        
        # Прогресс
        self.progress = ttk.Progressbar(self.root, orient="horizontal", mode="determinate")
        self.progress.pack(fill="x", padx=10)
        self.progress_label = tk.Label(self.root, text="", fg="gray", font=("Arial", 9))
        self.progress_label.pack(anchor="w", padx=10)
        
        # Журнал
        frame_log = tk.Frame(self.root, pady=5)
        frame_log.pack(fill="both", expand=True, padx=10, pady=5)
        self.log_lbl = tk.Label(frame_log); self.log_lbl.pack(anchor="w")
        log_container = tk.Frame(frame_log); log_container.pack(fill="both", expand=True, pady=5)
        self.log_text = tk.Text(log_container, wrap="word", font=("Consolas", 10))
        self.log_text.pack(side="left", fill="both", expand=True)
        sb = tk.Scrollbar(log_container, command=self.log_text.yview)
        sb.pack(side="right", fill="y")
        self.log_text.config(yscrollcommand=sb.set)
        
        # Нижняя панель
        footer = tk.Frame(self.root); footer.pack(fill="x", padx=10, pady=(0, 8))
        self.open_folder_btn = tk.Button(footer, command=self.open_result_folder, state="disabled")
        self.open_folder_btn.pack(side="left")
        self.copyright_lbl = tk.Label(footer, fg="gray", font=("Arial", 8))
        self.copyright_lbl.pack(side="right")
        
        self.on_sep_change()
        self.on_source_mode_change()
    
    def clear_log(self):
        self.log_text.delete("1.0", "end")
        self.print_welcome()
    
    def on_source_mode_change(self):
        mode = self.source_mode.get()
        if mode == "folder":
            self.folder_entry.config(state="normal")
            self.browse_folder_btn.config(state="normal")
            self.mask_entry.config(state="normal")
            self.choose_files_btn.config(state="disabled")
            self.remove_file_btn.config(state="disabled")
            self.clear_files_btn.config(state="disabled")
            self.files_listbox.config(state="disabled")
        else:
            self.folder_entry.config(state="disabled")
            self.browse_folder_btn.config(state="disabled")
            self.mask_entry.config(state="disabled")
            self.choose_files_btn.config(state="normal")
            self.remove_file_btn.config(state="normal")
            self.clear_files_btn.config(state="normal")
            self.files_listbox.config(state="normal")
    
    def on_sep_change(self):
        self.custom_sep_entry.config(
            state="normal" if self.separator_mode.get() == "custom" else "disabled")
    
    # ---------------- Выбранные файлы ----------------
    def choose_files(self):
        initial = self.folder_path.get() or self.output_folder.get() or os.path.expanduser("~")
        paths = filedialog.askopenfilenames(
            title=".txt",
            initialdir=initial if os.path.isdir(initial) else os.path.expanduser("~"),
            filetypes=[("Text", "*.txt"), ("All", "*.*")])
        if not paths:
            return
        added = 0
        for p in paths:
            p = os.path.abspath(p)
            if p.lower().endswith(".txt") and p not in self.selected_files:
                self.selected_files.append(p); added += 1
        if added:
            self.refresh_selected_list()
            self.source_mode.set("files")
            self.on_source_mode_change()
            self.log(f"📄 +{added} (total: {len(self.selected_files)})")
    
    def remove_selected_file(self):
        for idx in reversed(list(self.files_listbox.curselection())):
            if 0 <= idx < len(self.selected_files):
                self.selected_files.pop(idx)
        self.refresh_selected_list()
    
    def clear_files(self):
        if not self.selected_files:
            return
        if messagebox.askyesno(self.t("app_title"), "?"):
            self.selected_files.clear()
            self.refresh_selected_list()
    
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
                messagebox.showinfo("Contact", f"{AUTHOR_EMAIL}\n\n{e}")
    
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
            messagebox.showinfo("!", str(e))
    
    def save_log(self):
        content = self.log_text.get("1.0", "end").strip()
        if not content:
            return
        path = filedialog.asksaveasfilename(defaultextension=".log",
                                            filetypes=[("Log", "*.log"), ("Text", "*.txt")],
                                            initialfile="сборка.log")
        if not path:
            return
        try:
            with open(path, "w", encoding="utf-8") as f:
                f.write(content + "\n")
            messagebox.showinfo(self.t("app_title"), path)
        except Exception as e:
            messagebox.showerror(self.t("app_title"), str(e))
    
    # ---------------- Справка ----------------
    def show_help(self):
        win = tk.Toplevel(self.root)
        win.title(self.t("help_btn"))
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
        center_wrap.place(relx=0.5, rely=0.0, anchor="n", relwidth=0.7, relheight=1.0)
        
        tk.Label(center_wrap, text=f"{self.t('help_btn')} v{APP_VERSION}",
                 font=("Arial", 16, "bold")).pack(anchor="w", pady=(15, 0))
        
        text_frame = tk.Frame(center_wrap, bd=1, relief="solid", bg="white")
        text_frame.pack(fill="both", expand=True, pady=10)
        text = tk.Text(text_frame, wrap="word", padx=20, pady=20,
                       font=("Consolas", 11), bg="white", relief="flat", borderwidth=0)
        text.pack(side="left", fill="both", expand=True)
        sb = tk.Scrollbar(text_frame, command=text.yview)
        sb.pack(side="right", fill="y")
        text.config(yscrollcommand=sb.set)
        
        text.tag_configure("title", font=("Arial", 16, "bold"),
                           foreground="#1a1a1a", justify="center")
        text.tag_configure("h2", font=("Arial", 13, "bold"), foreground="#0b5394")
        text.tag_configure("body", font=("Consolas", 10), justify="left")
        text.tag_configure("sep", foreground="gray", justify="center")
        text.tag_configure("author", font=("Arial", 13, "bold"),
                           foreground="blue", justify="center")
        text.tag_configure("copyright", font=("Arial", 10, "italic"),
                           foreground="gray", justify="center")
        text.tag_configure("email_link", font=("Arial", 13, "bold", "underline"),
                           foreground="blue", justify="center")
        text.tag_bind("email_link", "<Button-1>", self.open_email)
        text.tag_bind("email_link", "<Enter>", lambda e, t=text: t.config(cursor="hand2"))
        text.tag_bind("email_link", "<Leave>", lambda e, t=text: t.config(cursor=""))
        
        for chunk, tag in build_help(self.lang):
            text.insert("end", chunk, tag)
        text.insert("end", AUTHOR_EMAIL, "email_link")
        text.insert("end", "\n\n© All rights reserved.\n", "copyright")
        text.config(state="disabled")
        
        bottom_bar = tk.Frame(center_wrap); bottom_bar.pack(fill="x", pady=(5, 15))
        tk.Button(bottom_bar, text="✉", command=self.open_email, width=6,
                  height=2, bg="#0b5394", fg="white").pack(side="left")
        tk.Button(bottom_bar, text="Esc", command=win.destroy,
                  width=15, height=2).pack(side="right")
        win.bind("<Escape>", lambda e: win.destroy())
        win.focus_force()
        win.wait_window()
    
    # ---------------- Browse ----------------
    def browse_source_folder(self):
        folder = filedialog.askdirectory()
        if folder:
            self.folder_path.set(folder)
            if not self.output_folder.get():
                self.output_folder.set(folder)
    
    def browse_output_folder(self):
        initial = self.output_folder.get() or self.folder_path.get() or os.path.expanduser("~")
        folder = filedialog.askdirectory(initialdir=initial)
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
        if mode == "cp1251":
            with open(path, "r", encoding="cp1251", errors="replace") as f:
                return f.read()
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
        if mode == "header":
            return f"\n\n=== {filename or ''} ===\n"
        sep = self.custom_separator.get().replace("\\n", "\n").replace("\\t", "\t")
        return sep if sep else "\n\n"
    
    def ask_insert_position(self, filename):
        dialog = tk.Toplevel(self.root)
        dialog.title(filename)
        dialog.transient(self.root); dialog.grab_set(); dialog.resizable(False, False)
        dialog.update_idletasks()
        sw = dialog.winfo_screenwidth(); sh = dialog.winfo_screenheight()
        dialog.geometry(f"480x200+{(sw-480)//2}+{(sh-200)//2}")
        result = {"position": None}
        tk.Label(dialog, text=filename, font=("Arial", 10, "bold")).pack(pady=10)
        tk.Label(dialog, text="?").pack(pady=5)
        fb = tk.Frame(dialog); fb.pack(pady=15)
        def choose(pos):
            result["position"] = pos; dialog.destroy()
        tk.Button(fb, text="↑", width=10, height=2,
                  command=lambda: choose("beginning")).pack(side="left", padx=5)
        tk.Button(fb, text="↓", width=10, height=2,
                  command=lambda: choose("end")).pack(side="left", padx=5)
        tk.Button(fb, text="✕", width=10, height=2,
                  command=lambda: choose("skip")).pack(side="left", padx=5)
        dialog.protocol("WM_DELETE_WINDOW", lambda: choose("skip"))
        dialog.wait_window()
        return result["position"]
    
    def matches_mask(self, filename):
        raw = self.mask_pattern.get().strip()
        if not raw:
            return True
        masks = [m.strip() for m in raw.split(";") if m.strip()]
        if not masks:
            return True
        name_lower = filename.lower()
        return any(fnmatch.fnmatch(name_lower, m.lower()) for m in masks)
    
    # ---------------- Сбор исходных файлов ----------------
    def collect_source_files(self, out_folder, output_abs):
        mode = self.source_mode.get()
        if mode == "folder":
            src = self.folder_path.get().strip()
            if not src or not os.path.isdir(src):
                raise ValueError("Folder is not set")
            entries = os.listdir(src)
            all_paths, ignored = [], []
            for name in entries:
                full = os.path.join(src, name)
                if os.path.isdir(full):
                    ignored.append((name, "dir")); continue
                _, ext = os.path.splitext(name)
                if ext.lower() != ".txt":
                    ignored.append((name, ext.lower() or "-")); continue
                if not self.matches_mask(name):
                    ignored.append((name, "mask")); continue
                if os.path.abspath(full) == output_abs:
                    continue
                all_paths.append(full)
        else:
            if not self.selected_files:
                raise ValueError("Selected list is empty")
            all_paths, ignored = [], []
            for p in self.selected_files:
                if not os.path.isfile(p):
                    ignored.append((os.path.basename(p), "missing")); continue
                if not p.lower().endswith(".txt"):
                    ignored.append((os.path.basename(p), "not .txt")); continue
                if os.path.abspath(p) == output_abs:
                    continue
                all_paths.append(p)
        numbered, others = [], []
        for p in all_paths:
            (numbered if self.is_numbered_file(os.path.basename(p)) else others).append(p)
        numbered.sort(key=lambda p: int(os.path.splitext(os.path.basename(p))[0]))
        return numbered, others, ignored
    
    # ---------------- Сборка ----------------
    def assemble_files(self):
        out_folder = self.output_folder.get().strip()
        output_name = self.output_filename.get().strip()
        if not output_name:
            messagebox.showerror(self.t("app_title"), "name!"); return
        if not output_name.lower().endswith(".txt"):
            output_name += ".txt"; self.output_filename.set(output_name)
        if not out_folder:
            if self.source_mode.get() == "files" and self.selected_files:
                out_folder = os.path.dirname(self.selected_files[0])
            elif self.source_mode.get() == "folder":
                out_folder = self.folder_path.get().strip()
            if not out_folder:
                messagebox.showerror(self.t("app_title"), "output folder!"); return
            self.output_folder.set(out_folder)
        if not os.path.isdir(out_folder):
            try:
                os.makedirs(out_folder, exist_ok=True)
            except Exception as e:
                messagebox.showerror(self.t("app_title"), str(e)); return
        
        output_path = os.path.join(out_folder, output_name)
        output_abs = os.path.abspath(output_path)
        
        try:
            numbered, others, ignored = self.collect_source_files(out_folder, output_abs)
        except ValueError as e:
            messagebox.showerror(self.t("app_title"), str(e)); return
        except Exception as e:
            messagebox.showerror(self.t("app_title"), str(e)); return
        
        if not numbered and not others:
            messagebox.showwarning(self.t("app_title"), "no files"); return
        
        self.log("-" * 60)
        self.log(f"Source : {self.source_mode.get()}")
        self.log(f"Output : {output_path}")
        self.log(f"Mask   : {self.mask_pattern.get() or '-'}")
        self.log(f"Enc    : {self.encoding_mode.get()}")
        self.log(f"Files  : {len(numbered) + len(others)} (numbered={len(numbered)}, other={len(others)})")
        if ignored:
            self.log(f"Ignored: {len(ignored)}")
        
        begin, end = [], []
        for p in others:
            pos = self.ask_insert_position(os.path.basename(p))
            if pos in (None, "skip"):
                continue
            try:
                content = self.read_file(p)
            except Exception as e:
                self.log(f"read err {os.path.basename(p)}: {e}"); continue
            (begin if pos == "beginning" else end).append((p, content))
        
        total = len(begin) + len(numbered) + len(end)
        done = 0
        self.progress["maximum"] = max(total, 1)
        self.progress["value"] = 0
        try:
            with open(output_path, "w", encoding="utf-8") as out:
                for p, content in begin:
                    out.write(content); out.write(self.get_separator(os.path.basename(p)))
                    done += 1; self.update_progress(done, total, os.path.basename(p))
                for p in numbered:
                    try:
                        content = self.read_file(p)
                        out.write(content); out.write(self.get_separator(os.path.basename(p)))
                    except Exception as e:
                        self.log(f"read err {os.path.basename(p)}: {e}")
                    done += 1; self.update_progress(done, total, os.path.basename(p))
                for p, content in end:
                    out.write(content); out.write(self.get_separator(os.path.basename(p)))
                    done += 1; self.update_progress(done, total, os.path.basename(p))
            size = os.path.getsize(output_path)
            self.last_output_path = output_path
            self.open_folder_btn.config(state="normal")
            self.log(f"✅ {output_path}  ({size:,} bytes)")
            self.progress_label.config(text=f"{total}/{total}")
            self.play_finish_sound()
            messagebox.showinfo(self.t("app_title"), output_path)
        except Exception as e:
            self.log(f"❌ {e}")
            messagebox.showerror(self.t("app_title"), str(e))
    
    def update_progress(self, done, total, current_name):
        self.progress["value"] = done
        self.progress_label.config(text=f"{done}/{total}: {current_name}")
        self.root.update_idletasks()
    
    # ---------------- Экспорт .docx ----------------
    def export_docx(self):
        if not DOCX_AVAILABLE:
            messagebox.showinfo(self.t("export_docx"), "pip install python-docx")
            return
        if not self.last_output_path or not os.path.isfile(self.last_output_path):
            messagebox.showwarning(self.t("export_docx"), "assemble first")
            return
        default = os.path.splitext(self.last_output_path)[0] + ".docx"
        path = filedialog.asksaveasfilename(defaultextension=".docx",
                                            filetypes=[("Word", "*.docx")],
                                            initialfile=os.path.basename(default),
                                            initialdir=os.path.dirname(default))
        if not path:
            return
        try:
            with open(self.last_output_path, "r", encoding="utf-8", errors="replace") as f:
                text = f.read()
            doc = Document()
            style = doc.styles["Normal"]
            style.font.name = "Arial"
            style.font.size = Pt(11)
            for line in text.split("\n"):
                doc.add_paragraph(line)
            doc.save(path)
            self.log(f"📄 DOCX: {path}")
            messagebox.showinfo(self.t("app_title"), path)
        except Exception as e:
            messagebox.showerror(self.t("app_title"), str(e))
    
    # ---------------- Экспорт .pdf ----------------
    def export_pdf(self):
        if not REPORTLAB_AVAILABLE:
            messagebox.showinfo(self.t("export_pdf"), "pip install reportlab")
            return
        if not self.last_output_path or not os.path.isfile(self.last_output_path):
            messagebox.showwarning(self.t("export_pdf"), "assemble first")
            return
        default = os.path.splitext(self.last_output_path)[0] + ".pdf"
        path = filedialog.asksaveasfilename(defaultextension=".pdf",
                                            filetypes=[("PDF", "*.pdf")],
                                            initialfile=os.path.basename(default),
                                            initialdir=os.path.dirname(default))
        if not path:
            return
        try:
            font_name = self._register_cyrillic_font()
            with open(self.last_output_path, "r", encoding="utf-8", errors="replace") as f:
                text = f.read()
            styles = getSampleStyleSheet()
            style = ParagraphStyle("Body", parent=styles["Normal"],
                                   fontName=font_name, fontSize=11, leading=14)
            doc = SimpleDocTemplate(path, pagesize=A4,
                                    leftMargin=2*cm, rightMargin=2*cm,
                                    topMargin=2*cm, bottomMargin=2*cm)
            story = []
            for line in text.split("\n"):
                safe = line.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
                story.append(Paragraph(safe if safe.strip() else "&nbsp;", style))
                story.append(Spacer(1, 4))
            doc.build(story)
            self.log(f"📕 PDF: {path}")
            messagebox.showinfo(self.t("app_title"), path)
        except Exception as e:
            messagebox.showerror(self.t("app_title"), str(e))
    
    def _register_cyrillic_font(self):
        candidates = [
            ("DejaVuSans", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
            ("DejaVuSans", "/usr/share/fonts/dejavu/DejaVuSans.ttf"),
            ("DejaVuSans", "/Library/Fonts/DejaVuSans.ttf"),
            ("DejaVuSans", "C:\\Windows\\Fonts\\DejaVuSans.ttf"),
            ("Arial", "C:\\Windows\\Fonts\\arial.ttf"),
            ("Arial", "/Library/Fonts/Arial.ttf"),
            ("Arial", "/System/Library/Fonts/Supplemental/Arial.ttf"),
        ]
        for name, fp in candidates:
            if os.path.isfile(fp):
                try:
                    pdfmetrics.registerFont(TTFont(name, fp))
                    return name
                except Exception:
                    pass
        return "Helvetica"


if __name__ == "__main__":
    if DND_AVAILABLE:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()
    app = FileAssemblerApp(root)
    root.mainloop()