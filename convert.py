import os
import sys
import threading
import time
from pathlib import Path
from tkinter import *
from tkinter import ttk, filedialog, messagebox
import tkinter as tk

# ========== ПРОВЕРКА И ИМПОРТ БИБЛИОТЕК ==========
print("Загрузка библиотек...")

# 1. Pillow (для изображений) - устанавливается как 'pillow', импортируется как 'PIL'
try:
    from PIL import Image
    PIL_AVAILABLE = True
    print("✓ Pillow (для изображений) - OK")
except ImportError as e:
    PIL_AVAILABLE = False
    print(f"✗ Pillow: {e}")

# 2. PyPDF2 (для PDF) - устанавливается как 'pypdf2', импортируется как 'PyPDF2' в новых версиях
try:
    from PyPDF2 import PdfReader
    PYPDF2_AVAILABLE = True
    print("✓ PyPDF2 (для PDF) - OK")
except ImportError:
    try:
        # Старые версии могут использовать 'pypdf2'
        from PyPDF2 import PdfReader
        PYPDF2_AVAILABLE = True
        print("✓ pypdf2 (старая версия) - OK")
    except ImportError:
        PYPDF2_AVAILABLE = False
        print("✗ PyPDF2 не установлен")

# 3. python-docx (для Word документов)
try:
    from docx import Document
    DOCX_AVAILABLE = True
    print("✓ python-docx (для Word) - OK")
except ImportError:
    DOCX_AVAILABLE = False
    print("✗ python-docx не установлен")

# 4. pandas (для Excel/CSV)
try:
    import pandas as pd
    PANDAS_AVAILABLE = True
    print("✓ pandas (для таблиц) - OK")
except ImportError:
    PANDAS_AVAILABLE = False
    print("✗ pandas не установлен")

# 5. pydub (для аудио)
try:
    from Pydub import AudioSegment
    PYDUB_AVAILABLE = True
    print("✓ pydub (для аудио) - OK")
except ImportError:
    PYDUB_AVAILABLE = False
    print("✗ pydub не установлен")

print("\n" + "="*50)

class FileConverter:
    def __init__(self, root):
        self.root = root
        self.root.title("Конвертер файлов v2.0")
        self.root.geometry("850x650")
        self.root.configure(bg="#f5f7fa")
        
        # Центрирование окна
        self.center_window()
        
        # Поддерживаемые форматы
        self.supported_formats = {
            "Изображения": {
                "extensions": [".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tiff", ".webp"],
                "convert_to": [".jpg", ".png", ".bmp", ".gif", ".webp"],
                "available": PIL_AVAILABLE
            },
            "PDF файлы": {
                "extensions": [".pdf"],
                "convert_to": [".txt"],
                "available": PYPDF2_AVAILABLE
            },
            "Документы Word": {
                "extensions": [".docx"],
                "convert_to": [".txt"],
                "available": DOCX_AVAILABLE
            },
            "Таблицы": {
                "extensions": [".xlsx", ".xls", ".csv"],
                "convert_to": [".csv", ".xlsx"],
                "available": PANDAS_AVAILABLE
            },
            "Аудио": {
                "extensions": [".mp3", ".wav", ".ogg", ".flac"],
                "convert_to": [".mp3", ".wav"],
                "available": PYDUB_AVAILABLE
            }
        }
        
        self.current_file = None
        self.file_info = {}
        self.setup_ui()
        
    def center_window(self):
        """Центрирование окна на экране"""
        self.root.update_idletasks()
        width = self.root.winfo_width()
        height = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f'{width}x{height}+{x}+{y}')
        
    def setup_ui(self):
        # ========== ВЕРХНЯЯ ПАНЕЛЬ ==========
        header_frame = Frame(self.root, bg="#4a6fa5", height=80)
        header_frame.pack(fill=X)
        header_frame.pack_propagate(False)  
        
        Label(header_frame, text="📁 КОНВЕРТЕР ФАЙЛОВ", 
              font=("Arial", 24, "bold"), bg="#4a6fa5", fg="white").pack(pady=20)
        
        # ========== ОСНОВНАЯ ОБЛАСТЬ ==========
        main_frame = Frame(self.root, bg="#f5f7fa")
        main_frame.pack(fill=BOTH, expand=True, padx=30, pady=20)
        
        # Левая панель - загрузка файла
        left_frame = Frame(main_frame, bg="white", relief=SOLID, bd=1)
        left_frame.pack(side=LEFT, fill=BOTH, expand=True, padx=(0, 15))
        
        Label(left_frame, text="ЗАГРУЗКА ФАЙЛА", font=("Arial", 14, "bold"), 
              bg="white", fg="#2c3e50").pack(pady=20)
        
        # Область для перетаскивания
        self.drop_area = Frame(left_frame, bg="#e8f4fd", height=200, 
                               relief=SOLID, bd=2, highlightbackground="#3498db")
        self.drop_area.pack(fill=X, padx=20, pady=10)
        self.drop_area.pack_propagate(False)
        
        self.drop_label = Label(self.drop_area, 
            text="📂 ПЕРЕТАЩИТЕ ФАЙЛ СЮДА\n\nили\n\n🖱️ НАЖМИТЕ ДЛЯ ВЫБОРА",
            font=("Arial", 12), bg="#e8f4fd", fg="#2980b9",
            justify=CENTER, height=8)
        self.drop_label.pack(expand=True)
        
        # Кнопка выбора файла
        Button(left_frame, text="ВЫБРАТЬ ФАЙЛ", font=("Arial", 11, "bold"),
               bg="#3498db", fg="white", padx=30, pady=10,
               command=self.browse_file).pack(pady=20)
        
        # Информация о файле
        self.info_frame = Frame(left_frame, bg="#f8f9fa", relief=SOLID, bd=1)
        self.info_frame.pack(fill=X, padx=20, pady=10)
        
        self.file_name_label = Label(self.info_frame, text="Файл не выбран",
                                    font=("Arial", 10), bg="#f8f9fa", fg="#7f8c8d")
        self.file_name_label.pack(pady=5)
        
        self.file_type_label = Label(self.info_frame, text="",
                                    font=("Arial", 9), bg="#f8f9fa", fg="#95a5a6")
        self.file_type_label.pack(pady=5)
        
        # Правая панель - настройки конвертации
        right_frame = Frame(main_frame, bg="white", relief=SOLID, bd=1)
        right_frame.pack(side=RIGHT, fill=BOTH, expand=True, padx=(15, 0))
        
        Label(right_frame, text="НАСТРОЙКИ КОНВЕРТАЦИИ", 
              font=("Arial", 14, "bold"), bg="white", fg="#2c3e50").pack(pady=20)
        
        # Формат назначения
        format_frame = Frame(right_frame, bg="white")
        format_frame.pack(fill=X, padx=20, pady=10)
        
        Label(format_frame, text="Целевой формат:", font=("Arial", 11),
              bg="white").pack(anchor=W)
        
        self.format_var = StringVar()
        self.format_combo = ttk.Combobox(format_frame, textvariable=self.format_var,
                                        state="readonly", font=("Arial", 10))
        self.format_combo.pack(fill=X, pady=5)
        
        # Папка назначения
        dest_frame = Frame(right_frame, bg="white")
        dest_frame.pack(fill=X, padx=20, pady=10)
        
        Label(dest_frame, text="Сохранить в:", font=("Arial", 11),
              bg="white").pack(anchor=W)
        
        self.dest_var = StringVar(value="Текущая папка")
        dest_entry = Entry(dest_frame, textvariable=self.dest_var, 
                          font=("Arial", 10), state='readonly')
        dest_entry.pack(fill=X, pady=5)
        
        Button(dest_frame, text="Изменить папку", font=("Arial", 9),
               command=self.choose_destination).pack(anchor=E)
        
        # Информация о поддержке
        support_frame = Frame(right_frame, bg="#fff8e1", relief=SOLID, bd=1)
        support_frame.pack(fill=X, padx=20, pady=20)
        
        Label(support_frame, text="ℹ️ ПОДДЕРЖИВАЕМЫЕ ФОРМАТЫ:", 
              font=("Arial", 10, "bold"), bg="#fff8e1").pack(anchor=W, pady=5)
        
        support_text = ""
        for category, info in self.supported_formats.items():
            if info["available"]:
                support_text += f"✓ {category}\n"
            else:
                support_text += f"✗ {category} (требует установки)\n"
        
        Label(support_frame, text=support_text.strip(), font=("Arial", 9),
              bg="#fff8e1", justify=LEFT).pack(anchor=W, padx=10, pady=5)
        
        # ========== НИЖНЯЯ ПАНЕЛЬ ==========
        bottom_frame = Frame(self.root, bg="#f5f7fa")
        bottom_frame.pack(fill=X, pady=20)
        
        # Прогресс-бар
        self.progress = ttk.Progressbar(bottom_frame, mode='indeterminate', length=300)
        
        # Кнопка конвертации
        self.convert_btn = Button(bottom_frame, text="НАЧАТЬ КОНВЕРТАЦИЮ",
                                 font=("Arial", 16, "bold"),
                                 bg="#2ecc71", fg="white",
                                 padx=80, pady=20,
                                 command=self.start_conversion,
                                 state=DISABLED)
        self.convert_btn.pack(pady=10, ipadx=20, ipady=10)
        
        # ========== ПРИВЯЗКА СОБЫТИЙ ПЕРЕТАСКИВАНИЯ ==========
        # Для поддержки перетаскивания в Tkinter нужно использовать события
        self.setup_drag_and_drop()
        
        # Эффект при наведении
        self.drop_area.bind("<Enter>", lambda e: self.drop_area.config(bg="#d4edfc"))
        self.drop_area.bind("<Leave>", lambda e: self.drop_area.config(bg="#e8f4fd"))
        
    def setup_drag_and_drop(self):
        """Настройка перетаскивания файлов"""
        # Привязываем события для области перетаскивания
        self.drop_area.bind("<Button-1>", self.browse_file)
        self.drop_label.bind("<Button-1>", self.browse_file)
        
        # События для перетаскивания
        self.drop_area.bind("<Enter>", self.on_drag_enter)
        self.drop_area.bind("<Leave>", self.on_drag_leave)
        self.drop_area.bind("<B1-Motion>", self.on_drag_motion)
        self.drop_area.bind("<ButtonRelease-1>", self.on_drop)
        
        # Для работы перетаскивания файлов из проводника Windows
        # в Tkinter нет встроенной поддержки, поэтому используем обходной путь
        # через прослушивание событий мыши
        
    def on_drag_enter(self, event):
        """Курсор вошел в область перетаскивания"""
        self.drop_area.config(bg="#c5e1f7", highlightbackground="#2980b9", highlightthickness=2)
        self.drop_label.config(text="⬇️ ОТПУСТИТЕ КНОПКУ МЫШИ\n\nчтобы загрузить файл", fg="#2980b9")
        
    def on_drag_leave(self, event):
        """Курсор вышел из области перетаскивания"""
        self.drop_area.config(bg="#e8f4fd", highlightbackground="#3498db", highlightthickness=1)
        if self.current_file:
            self.drop_label.config(text=f"✓ ФАЙЛ ЗАГРУЖЕН\n\n{self.file_info.get('name', '')}", fg="#27ae60")
        else:
            self.drop_label.config(text="📂 ПЕРЕТАЩИТЕ ФАЙЛ СЮДА\n\nили\n\n🖱️ НАЖМИТЕ ДЛЯ ВЫБОРА", fg="#2980b9")
        
    def on_drag_motion(self, event):
        """Движение мыши при перетаскивании"""
        # Можно добавить визуальную обратную связь
        pass
        
    def on_drop(self, event):
        """Файл сброшен в область"""
        self.drop_area.config(bg="#e8f4fd", highlightbackground="#3498db", highlightthickness=1)
        
        # В Tkinter нет прямой поддержки drag & drop файлов из проводника
        # Поэтому показываем диалог выбора файла
        self.browse_file()
        
    def browse_file(self, event=None):
        """Выбор файла через диалоговое окно"""
        # Собираем все поддерживаемые расширения
        filetypes = []
        for category, info in self.supported_formats.items():
            if info["available"]:
                for ext in info["extensions"]:
                    filetypes.append((f"{category} (*{ext})", f"*{ext}"))
        
        filetypes.append(("Все файлы", "*.*"))
        
        file_path = filedialog.askopenfilename(
            title="Выберите файл для конвертации",
            filetypes=filetypes
        )
        
        if file_path:
            self.load_file(file_path)
    
    def load_file(self, file_path):
        """Загрузка и проверка файла"""
        try:
            self.current_file = file_path
            file_path_obj = Path(file_path)
            
            # Проверяем существование файла
            if not file_path_obj.exists():
                messagebox.showerror("Ошибка", "Файл не найден!")
                return
            
            # Определяем тип файла
            file_ext = file_path_obj.suffix.lower()
            file_category = None
            
            for category, info in self.supported_formats.items():
                if file_ext in info["extensions"] and info["available"]:
                    file_category = category
                    break
            
            if not file_category:
                messagebox.showerror("Ошибка", 
                    f"Формат {file_ext} не поддерживается или\n"
                    f"библиотека для его обработки не установлена.\n\n"
                    f"Установите нужные библиотеки:\n"
                    f"pip install pillow python-docx pandas pypdf2 pydub openpyxl")
                return
            
            # Сохраняем информацию о файле
            self.file_info = {
                "path": file_path,
                "name": file_path_obj.name,
                "size": os.path.getsize(file_path),
                "extension": file_ext,
                "category": file_category
            }
            
            # Обновляем интерфейс
            self.update_file_info()
            
            # Включаем кнопку конвертации
            self.convert_btn.config(state=NORMAL, bg="#27ae60")
            
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось загрузить файл:\n{str(e)}")
    
    def update_file_info(self):
        """Обновление информации о файле в интерфейсе"""
        if not self.file_info:
            return
        
        # Форматируем размер файла
        size = self.file_info["size"]
        if size < 1024:
            size_str = f"{size} байт"
        elif size < 1024 * 1024:
            size_str = f"{size/1024:.1f} KB"
        else:
            size_str = f"{size/(1024*1024):.1f} MB"
        
        self.file_name_label.config(
            text=f"📄 {self.file_info['name']}",
            fg="#2c3e50"
        )
        
        self.file_type_label.config(
            text=f"Тип: {self.file_info['category']} | Размер: {size_str}",
            fg="#34495e"
        )
        
        # Обновляем область перетаскивания
        self.drop_label.config(
            text=f"✓ ФАЙЛ ЗАГРУЖЕН\n\n{self.file_info['name']}",
            fg="#27ae60"
        )
        
        # Обновляем доступные форматы для конвертации
        category = self.file_info["category"]
        available_formats = self.supported_formats[category]["convert_to"]
        self.format_combo['values'] = available_formats
        if available_formats:
            self.format_combo.set(available_formats[0])
    
    def choose_destination(self):
        """Выбор папки для сохранения"""
        folder = filedialog.askdirectory(title="Выберите папку для сохранения")
        if folder:
            self.dest_var.set(folder)
    
    def start_conversion(self):
        """Начало процесса конвертации"""
        if not self.current_file or not self.file_info:
            messagebox.showwarning("Внимание", "Сначала выберите файл!")
            return
        
        target_format = self.format_var.get()
        if not target_format:
            messagebox.showwarning("Внимание", "Выберите целевой формат!")
            return
        
        # Подтверждение
        if not messagebox.askyesno("Подтверждение", 
                                   f"Конвертировать файл {self.file_info['name']}\n"
                                   f"в формат {target_format}?"):
            return
        
        # Показываем прогресс-бар
        self.progress.pack(pady=10)
        self.progress.start()
        self.convert_btn.config(state=DISABLED, bg="#95a5a6", text="КОНВЕРТАЦИЯ...")
        
        # Запускаем в отдельном потоке
        thread = threading.Thread(target=self.convert_file, daemon=True)
        thread.start()
    
    def convert_file(self):
        """Основная функция конвертации"""
        try:
            input_path = Path(self.current_file)
            
            # Определяем папку для сохранения
            dest_folder = self.dest_var.get()
            if dest_folder == "Текущая папка":
                output_folder = input_path.parent
            else:
                output_folder = Path(dest_folder)
                output_folder.mkdir(parents=True, exist_ok=True)
            
            # Генерируем имя выходного файла
            base_name = input_path.stem
            output_ext = self.format_var.get()
            output_path = output_folder / f"{base_name}_converted{output_ext}"
            
            # Проверяем, не существует ли уже файл
            counter = 1
            while output_path.exists():
                output_path = output_folder / f"{base_name}_converted_{counter}{output_ext}"
                counter += 1
            
            # Выполняем конвертацию в зависимости от типа файла
            category = self.file_info["category"]
            
            if category == "Изображения":
                self.convert_image(input_path, output_path)
            elif category == "PDF файлы":
                self.convert_pdf(input_path, output_path)
            elif category == "Документы Word":
                self.convert_docx(input_path, output_path)
            elif category == "Таблицы":
                self.convert_spreadsheet(input_path, output_path)
            elif category == "Аудио":
                self.convert_audio(input_path, output_path)
            else:
                raise ValueError(f"Тип файла не поддерживается: {category}")
            
            # Успешное завершение
            self.root.after(0, self.on_conversion_success, output_path)
            
        except Exception as e:
            self.root.after(0, self.on_conversion_error, str(e))
    
    def convert_image(self, input_path, output_path):
        """Конвертация изображений"""
        if not PIL_AVAILABLE:
            raise ImportError("Установите Pillow: pip install pillow")
        
        with Image.open(input_path) as img:
            # Конвертируем в RGB для форматов, которые его требуют
            if output_path.suffix.lower() in ['.jpg', '.jpeg']:
                if img.mode in ('RGBA', 'LA'):
                    rgb_img = Image.new('RGB', img.size, (255, 255, 255))
                    rgb_img.paste(img, mask=img.split()[-1] if img.mode == 'RGBA' else None)
                    rgb_img.save(output_path)
                else:
                    img.save(output_path)
            else:
                img.save(output_path)
    
    def convert_pdf(self, input_path, output_path):
        """Конвертация PDF в текст"""
        if not PYPDF2_AVAILABLE:
            raise ImportError("Установите PyPDF2: pip install pypdf2")
        
        with open(input_path, 'rb') as file:
            pdf_reader = PdfReader(file)
            text = ""
            
            for page_num, page in enumerate(pdf_reader.pages, 1):
                page_text = page.extract_text()
                if page_text:
                    text += f"\n=== Страница {page_num} ===\n{page_text}\n"
            
            with open(output_path, 'w', encoding='utf-8') as f:
                f.write(text)
    
    def convert_docx(self, input_path, output_path):
        """Конвертация DOCX в текст"""
        if not DOCX_AVAILABLE:
            raise ImportError("Установите python-docx: pip install python-docx")
        
        doc = Document(input_path)
        text = "\n".join([paragraph.text for paragraph in doc.paragraphs])
        
        with open(output_path, 'w', encoding='utf-8') as f:
            f.write(text)
    
    def convert_spreadsheet(self, input_path, output_path):
        """Конвертация таблиц"""
        if not PANDAS_AVAILABLE:
            raise ImportError("Установите pandas: pip install pandas")
        
        # Чтение файла
        if input_path.suffix.lower() == '.csv':
            df = pd.read_csv(input_path, encoding='utf-8')
        else:
            df = pd.read_excel(input_path)
        
        # Запись в новый формат
        if output_path.suffix.lower() == '.csv':
            df.to_csv(output_path, index=False, encoding='utf-8')
        else:
            df.to_excel(output_path, index=False)
    
    def convert_audio(self, input_path, output_path):
        """Конвертация аудио"""
        if not PYDUB_AVAILABLE:
            raise ImportError("Установите pydub: pip install pydub\n"
                            "Также требуется установить ffmpeg:\n"
                            "Windows: скачайте с ffmpeg.org и добавьте в PATH\n"
                            "Linux: sudo apt install ffmpeg\n"
                            "Mac: brew install ffmpeg")
        
        audio = AudioSegment.from_file(str(input_path))
        audio.export(str(output_path), format=output_path.suffix[1:])
    
    def on_conversion_success(self, output_path):
        """Действия при успешной конвертации"""
        self.progress.stop()
        self.progress.pack_forget()
        self.convert_btn.config(text="НАЧАТЬ КОНВЕРТАЦИЮ")
        
        # Показываем сообщение об успехе
        response = messagebox.askyesno(
            "✅ УСПЕШНО!",
            f"Файл успешно сконвертирован!\n\n"
            f"Результат: {output_path.name}\n"
            f"Размер: {os.path.getsize(output_path)/1024:.1f} KB\n\n"
            f"Открыть папку с файлом?",
            icon='info'
        )
        
        if response:
            # Открываем папку с файлом
            try:
                if sys.platform == "win32":
                    os.startfile(output_path.parent)
                elif sys.platform == "darwin":
                    os.system(f'open "{output_path.parent}"')
                else:
                    os.system(f'xdg-open "{output_path.parent}"')
            except:
                messagebox.showinfo("Информация", f"Файл сохранен в:\n{output_path}")
        
        # Сбрасываем интерфейс
        self.reset_interface()
    
    def on_conversion_error(self, error_msg):
        """Действия при ошибке конвертации"""
        self.progress.stop()
        self.progress.pack_forget()
        self.convert_btn.config(text="НАЧАТЬ КОНВЕРТАЦИЮ")
        
        messagebox.showerror(
            "❌ ОШИБКА КОНВЕРТАЦИИ",
            f"Не удалось сконвертировать файл:\n\n{error_msg}\n\n"
            f"Проверьте:\n"
            f"1. Установлены ли все библиотеки\n"
            f"2. Не поврежден ли исходный файл\n"
            f"3. Достаточно ли места на диске"
        )
        
        self.convert_btn.config(state=NORMAL, bg="#3498db")
    
    def reset_interface(self):
        """Сброс интерфейса"""
        self.current_file = None
        self.file_info = {}
        
        self.file_name_label.config(text="Файл не выбран", fg="#7f8c8d")
        self.file_type_label.config(text="")
        
        self.drop_label.config(
            text="📂 ПЕРЕТАЩИТЕ ФАЙЛ СЮДА\n\nили\n\n🖱️ НАЖМИТЕ ДЛЯ ВЫБОРА",
            fg="#2980b9"
        )
        
        self.format_combo.set('')
        self.format_combo['values'] = []
        
        self.convert_btn.config(state=DISABLED, bg="#95a5a6")

# ========== ЗАПУСК ПРОГРАММЫ ==========
def main():
    root = Tk()
    app = FileConverter(root)
    
    # Проверка наличия хотя бы одной библиотеки
    if not any([PIL_AVAILABLE, PYPDF2_AVAILABLE, DOCX_AVAILABLE, 
                PANDAS_AVAILABLE, PYDUB_AVAILABLE]):
        messagebox.showwarning(
            "Внимание!",
            "Не установлены необходимые библиотеки!\n\n"
            "Для полной функциональности установите:\n"
            "pip install pillow python-docx pandas pypdf2 pydub openpyxl\n\n"
            "Программа будет работать в ограниченном режиме."
        )
    else:
        # Проверяем pydub отдельно, так как он требует ffmpeg
        if not PYDUB_AVAILABLE:
            print("\nДля работы с аудиофайлами требуется pydub и ffmpeg")
            print("Установка: pip install pydub")
            print("ffmpeg: скачайте с ffmpeg.org или через пакетный менеджер")
    
    root.mainloop()

if __name__ == "__main__":
    main()