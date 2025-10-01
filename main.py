import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import openpyxl
from openpyxl import Workbook


class ExcelCellExtractorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel Cell Extractor")
        
        # Переменные для хранения данных
        self.cells_var = tk.StringVar()
        self.folder_path_var = tk.StringVar()
        self.output_filename_var = tk.StringVar(value="output.xlsx")
        self.sheet_name_var = tk.StringVar(value="Sheet1")
        self.include_header_var = tk.BooleanVar(value=True)
        self.recursive_search_var = tk.BooleanVar(value=False)
        
        # Создание элементов интерфейса
        self.create_widgets()
    
    def create_widgets(self):
        # Фрейм для выбора ячеек
        cells_frame = ttk.LabelFrame(self.root, text="Выберите ячейки для извлечения")
        cells_frame.grid(row=0, column=0, padx=10, pady=5, sticky="ew")
        
        ttk.Label(cells_frame, text="Введите номера ячеек (через запятую, например A1,B2,C3):").grid(row=0, column=0, sticky="w")
        ttk.Entry(cells_frame, textvariable=self.cells_var, width=50).grid(row=1, column=0, padx=5, pady=5, sticky="w")
        
        # Фрейм для выбора папки
        folder_frame = ttk.LabelFrame(self.root, text="Выберите папку с Excel файлами")
        folder_frame.grid(row=1, column=0, padx=10, pady=5, sticky="ew")
        
        ttk.Label(folder_frame, text="Папка с файлами:").grid(row=0, column=0, sticky="w")
        ttk.Entry(folder_frame, textvariable=self.folder_path_var, width=50).grid(row=1, column=0, padx=5, pady=5, sticky="w")
        ttk.Button(folder_frame, text="Обзор", command=self.browse_folder).grid(row=1, column=1, padx=5, pady=5)
        
        # Фрейм для настроек поиска
        search_frame = ttk.LabelFrame(self.root, text="Настройки поиска файлов")
        search_frame.grid(row=2, column=0, padx=10, pady=5, sticky="ew")
        
        ttk.Checkbutton(search_frame, text="Рекурсивный поиск во вложенных папках", 
                       variable=self.recursive_search_var).grid(row=0, column=0, sticky="w")
        
        # Фрейм для настроек выходного файла
        output_frame = ttk.LabelFrame(self.root, text="Настройки выходного файла")
        output_frame.grid(row=3, column=0, padx=10, pady=5, sticky="ew")
        
        ttk.Label(output_frame, text="Имя выходного файла:").grid(row=0, column=0, sticky="w")
        ttk.Entry(output_frame, textvariable=self.output_filename_var, width=30).grid(row=0, column=1, padx=5, pady=5, sticky="w")
        
        ttk.Label(output_frame, text="Имя листа:").grid(row=1, column=0, sticky="w")
        ttk.Entry(output_frame, textvariable=self.sheet_name_var, width=30).grid(row=1, column=1, padx=5, pady=5, sticky="w")
        
        ttk.Checkbutton(output_frame, text="Включать заголовки", variable=self.include_header_var).grid(row=2, column=0, columnspan=2, sticky="w")
        
        # Кнопка выполнения
        ttk.Button(self.root, text="Извлечь данные", command=self.extract_data).grid(row=4, column=0, padx=10, pady=10, sticky="e")
    
    def browse_folder(self):
        folder_selected = filedialog.askdirectory()
        if folder_selected:
            self.folder_path_var.set(folder_selected)
    
    def find_excel_files(self, folder_path, recursive=False):
        excel_files = []
        
        if recursive:
            for root, dirs, files in os.walk(folder_path):
                for file in files:
                    if file.endswith(('.xlsx', '.xls')):
                        excel_files.append(os.path.join(root, file))
        else:
            for file in os.listdir(folder_path):
                if file.endswith(('.xlsx', '.xls')):
                    excel_files.append(os.path.join(folder_path, file))
        
        return excel_files
    
    def extract_data(self):
        cells = self.cells_var.get().strip()
        folder_path = self.folder_path_var.get()
        output_filename = self.output_filename_var.get()
        sheet_name = self.sheet_name_var.get()
        recursive = self.recursive_search_var.get()
        
        if not cells:
            messagebox.showerror("Ошибка", "Пожалуйста, укажите ячейки для извлечения")
            return
        
        if not folder_path:
            messagebox.showerror("Ошибка", "Пожалуйста, выберите папку с файлами")
            return
        
        try:
            # Разделяем ячейки и очищаем от пробелов
            cell_list = [cell.strip().upper() for cell in cells.split(",") if cell.strip()]
            
            # Создаем новую книгу Excel
            output_wb = Workbook()
            output_ws = output_wb.active
            output_ws.title = sheet_name
            
            # Добавляем заголовки, если нужно
            if self.include_header_var.get():
                header = ["Файл", "Путь"] + cell_list
                output_ws.append(header)
            
            # Получаем список Excel файлов
            excel_files = self.find_excel_files(folder_path, recursive)
            
            if not excel_files:
                messagebox.showerror("Ошибка", "Не найдено Excel файлов в указанной папке")
                return
            
            # Обрабатываем каждый файл
            count = 0
            print(f"{count}/{len(excel_files)}")
            for filepath in excel_files:
                try:
                    wb = openpyxl.load_workbook(filepath, data_only=True)
                    ws = wb.active
                    
                    filename = os.path.basename(filepath)
                    relative_path = os.path.relpath(filepath, folder_path)
                    
                    row_data = [filename, relative_path]
                    
                    for cell in cell_list:
                        try:
                            value = ws[cell].value
                            row_data.append(value if value is not None else "")
                        except:
                            row_data.append("")
                    
                    output_ws.append(row_data)
            
                except Exception as e:
                    print(f"Ошибка при обработке файла {filepath}: {str(e)}")
                    continue
                
                count += 1
                if count % 10 == 0:
                    print(f"{count}/{len(excel_files)}")
                    
            # Сохраняем выходной файл
            output_path = os.path.join(folder_path, output_filename)
            output_wb.save(output_path)
            messagebox.showinfo("Успех", f"Данные успешно извлечены и сохранены в {output_path}")
        
        except Exception as e:
            messagebox.showerror("Ошибка", f"Произошла ошибка: {str(e)}")


if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelCellExtractorApp(root)
    root.mainloop()