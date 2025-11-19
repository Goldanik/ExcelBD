import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import pandas as pd
import os
import csv
from openpyxl import load_workbook
import threading
import queue
from tkinter import TclError


class ComponentDatabaseApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Менеджер базы данных компонентов")
        self.root.geometry("1200x800")

        # Переменные для хранения данных
        self.db_path = None
        self.sheets = []
        self.current_sheet = None
        self.columns = {}
        self.components = {}

        # Переменные для многопоточности
        self.task_queue = queue.Queue()
        self.operation_in_progress = False

        # Создание интерфейса
        self.create_widgets()

        # Запуск обработчика очереди
        self.root.after(100, self.process_queue)

    def create_widgets(self):
        # Создание основных фреймов
        self.top_frame = ttk.Frame(self.root)
        self.top_frame.pack(fill=tk.X, padx=10, pady=5)

        self.main_frame = ttk.Frame(self.root)
        self.main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 5))

        # Верхняя панель - добавление компонента
        ttk.Label(self.top_frame, text="Добавление компонента:", font=("Arial", 10, "bold")).pack(anchor=tk.W,
                                                                                                  pady=(0, 5))

        # Объединяем выбор типа и кнопку в один фрейм
        type_button_frame = ttk.Frame(self.top_frame)
        type_button_frame.pack(fill=tk.X, pady=2)

        ttk.Label(type_button_frame, text="Тип:").pack(side=tk.LEFT, padx=(0, 5))
        self.type_var = tk.StringVar()
        self.type_combo = ttk.Combobox(type_button_frame, textvariable=self.type_var, state="readonly", width=30)
        self.type_combo.pack(side=tk.LEFT, padx=(0, 10))
        self.type_combo.bind("<<ComboboxSelected>>", self.on_type_selected)

        # Кнопка "Добавить компонент" теперь рядом с выпадающим списком
        self.add_button = ttk.Button(type_button_frame, text="Добавить компонент", command=self.add_component)
        self.add_button.pack(side=tk.LEFT)
        self.add_button.config(state=tk.DISABLED)

        # Фрейм для динамических полей ввода (таблицы)
        self.fields_frame = ttk.Frame(self.top_frame)
        self.fields_frame.pack(fill=tk.X, pady=5, expand=False)

        # Левый фрейм - структура
        self.left_frame = ttk.LabelFrame(self.main_frame, text="Структура")
        self.left_frame.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 5), pady=5)

        # Кнопки управления БД
        self.db_button = ttk.Button(self.left_frame, text="Выбор БД", command=self.select_database)
        self.db_button.pack(fill=tk.X, padx=5, pady=5)

        self.export_button = ttk.Button(self.left_frame, text="Экспорт CSV", command=self.export_csv)
        self.export_button.pack(fill=tk.X, padx=5, pady=5)
        self.export_button.config(state=tk.DISABLED)

        ttk.Label(self.left_frame, text="Типы компонентов:").pack(anchor=tk.W, padx=5, pady=(10, 5))

        # Treeview со скроллбаром
        tree_container = ttk.Frame(self.left_frame)
        tree_container.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # Вертикальный скроллбар
        tree_scrollbar = ttk.Scrollbar(tree_container, orient="vertical")
        tree_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.types_tree = ttk.Treeview(tree_container, columns=("count",),
                                       show="tree headings",
                                       yscrollcommand=tree_scrollbar.set,
                                       height=15)
        self.types_tree.pack(fill=tk.BOTH, expand=True)
        tree_scrollbar.config(command=self.types_tree.yview)

        # Настройка колонок
        self.types_tree.heading("#0", text="Тип компонента")
        self.types_tree.heading("count", text="Кол-во")
        self.types_tree.column("#0", width=180, minwidth=150)
        self.types_tree.column("count", width=60, minwidth=50, anchor=tk.CENTER)

        # Привязка события выбора
        self.types_tree.bind("<<TreeviewSelect>>", self.on_type_clicked)

        # Средний фрейм - компоненты
        self.components_frame = ttk.LabelFrame(self.main_frame, text="Компоненты")
        self.components_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 5), pady=5)

        self.search_var = tk.StringVar()
        self.search_var.trace("w", self.filter_components)

        ttk.Label(self.components_frame, text="Поиск:").pack(anchor=tk.W, padx=5)
        search_entry = ttk.Entry(self.components_frame, textvariable=self.search_var, width=40)
        search_entry.pack(fill=tk.X, padx=5, pady=5)

        # Список компонентов
        # Listbox со скроллбаром
        list_container = ttk.Frame(self.components_frame)
        list_container.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # Вертикальный скроллбар
        list_scrollbar = ttk.Scrollbar(list_container, orient="vertical")
        list_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.components_listbox = tk.Listbox(list_container, width=40, height=20,
                                             yscrollcommand=list_scrollbar.set)
        self.components_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        list_scrollbar.config(command=self.components_listbox.yview)

        self.components_listbox.bind("<<ListboxSelect>>", self.on_component_selected)

        # Правый фрейм - параметры
        self.params_frame = ttk.LabelFrame(self.main_frame, text="Параметры")
        self.params_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 5), pady=5)

        # Текстовое поле для отображения параметров
        self.params_text = scrolledtext.ScrolledText(self.params_frame, wrap=tk.WORD, width=50, height=20)
        self.params_text.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        self.params_text.config(state=tk.DISABLED)

        # Статусная строка
        status_frame = ttk.Frame(self.root)
        status_frame.pack(side=tk.BOTTOM, fill=tk.X)

        self.status_var = tk.StringVar()
        self.status_var.set("Готов к работе. Выберите базу данных.")

        status_bar = ttk.Label(status_frame, textvariable=self.status_var, relief=tk.SUNKEN, anchor=tk.W)
        status_bar.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5, pady=2)

        # Инициализация интерфейса
        self.update_interface()

    def process_queue(self):
        """Обработка очереди задач из фоновых потоков"""
        try:
            while True:
                task = self.task_queue.get_nowait()
                task_type, result, error = task

                if error:
                    self.handle_operation_error(task_type, error)
                else:
                    self.handle_operation_result(task_type, result)

                self.task_queue.task_done()
        except queue.Empty:
            pass
        finally:
            # Планируем следующую проверку очереди
            self.root.after(100, self.process_queue)

    def handle_operation_error(self, operation, error):
        """Обработка ошибок из фонового потока"""
        self.operation_in_progress = False
        try:
            messagebox.showerror("Ошибка", f"Ошибка при {operation}:\n{str(error)}")
            self.status_var.set(f"Ошибка при {operation}: {str(error)}")
        except TclError:
            # Если окно уже закрыто
            print(f"Ошибка при {operation}: {str(error)}")

    def handle_operation_result(self, operation, result):
        """Обработка успешных результатов из фонового потока"""
        self.operation_in_progress = False

        if operation == "load_db":
            self.sheets, self.columns, self.components = result
            self.export_button.config(state=tk.NORMAL)
            if self.sheets:
                self.add_button.config(state=tk.NORMAL)
            self.update_interface()
            self.status_var.set(f"Загружена база данных: {os.path.basename(self.db_path)}")

        elif operation == "add_component":
            # Обновление данных в памяти
            self._reload_current_sheet()
            # Очистка полей ввода
            for var in self.entry_vars.values():
                var.set("")
            messagebox.showinfo("Успех", "Компонент успешно добавлен в базу данных")
            self.status_var.set(f"Добавлен компонент в лист '{self.current_sheet}'")

        elif operation == "export_csv":
            created_files, export_dir = result
            final_message = f"Создано {created_files} CSV файлов в папке:\n{export_dir}"
            self.status_var.set(f"Экспорт завершен. Создано {created_files} файлов в: {export_dir}")
            messagebox.showinfo("Успех", final_message)

        elif operation == "reload_sheet":
            sheet_name = result
            self.update_components_list(sheet_name)
            self.update_interface()
            self.status_var.set(f"Данные листа '{sheet_name}' обновлены")

    def show_progress(self, message=None):
        """Обновить статусное сообщение"""
        if message:
            self.status_var.set(message)
        self.root.update_idletasks()  # Обновление интерфейса

    def select_database(self):
        file_path = filedialog.askopenfilename(
            title="Выберите файл базы данных",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        if file_path:
            self.db_path = file_path
            self.show_progress("Загрузка структуры базы данных...")
            # Запускаем загрузку БД в фоновом потоке
            self.operation_in_progress = True
            threading.Thread(target=self._load_database_structure_thread, daemon=True).start()

    def _load_database_structure_thread(self):
        """Фоновый поток для загрузки структуры БД"""
        try:
            # Загрузка списка листов
            xls = pd.ExcelFile(self.db_path)
            sheets = xls.sheet_names

            # Загрузка структуры для каждого листа
            columns = {}
            components = {}

            total_sheets = len(sheets)
            for i, sheet in enumerate(sheets):
                # Обновление статуса через очередь
                self.root.after(0, lambda s=sheet, i=i, t=total_sheets:
                self.status_var.set(f"Загрузка листа '{s}' ({i + 1}/{t})..."))

                try:
                    # Читаем только заголовки для получения структуры
                    df = pd.read_excel(self.db_path, sheet_name=sheet, nrows=0)
                    columns[sheet] = list(df.columns)
                    # Читаем данные для списка компонентов
                    df = pd.read_excel(self.db_path, sheet_name=sheet)
                    components[sheet] = df
                except Exception as e:
                    # Ошибка будет обработана в основном потоке
                    continue

            # Отправляем результат в очередь
            self.task_queue.put(("load_db", (sheets, columns, components), None))
        except Exception as e:
            self.task_queue.put(("load_db", None, e))

    def update_interface(self):
        # Обновление списка типов в выпадающем меню
        self.type_combo['values'] = self.sheets

        # Очистка дерева типов
        for item in self.types_tree.get_children():
            self.types_tree.delete(item)

        # Заполнение дерева типов с количеством компонентов
        for sheet in self.sheets:
            count = 0
            if sheet in self.components:
                # Подсчет количества компонентов в листе
                df = self.components[sheet]
                if not df.empty:
                    # Поиск столбца с именем компонента для подсчета
                    name_col = None
                    for col in df.columns:
                        if col.lower() in ['name', 'название', 'имя', 'компонент']:
                            name_col = col
                            break
                    if name_col:
                        # Подсчитываем непустые значения в столбце имени
                        count = df[name_col].notna().sum()
                    else:
                        # Если нет столбца имени, считаем по количеству строк
                        count = len(df)
            # Добавление в дерево с количеством
            self.types_tree.insert("", tk.END, text=sheet, values=(count,))

        # Очистка других элементов
        self.clear_component_details()
        self.clear_fields_frame()

        if self.sheets:
            self.type_combo.set(self.sheets[0])
            self.on_type_selected(None)

    def clear_fields_frame(self):
        for widget in self.fields_frame.winfo_children():
            widget.destroy()

    def clear_component_details(self):
        self.params_text.config(state=tk.NORMAL)
        self.params_text.delete(1.0, tk.END)
        self.params_text.config(state=tk.DISABLED)
        self.components_listbox.delete(0, tk.END)

    def on_type_selected(self, event):
        selected_type = self.type_var.get()
        if not selected_type or selected_type not in self.columns:
            return

        self.current_sheet = selected_type

        # Очистка предыдущих полей
        self.clear_fields_frame()

        # Создание таблицы с полями ввода
        columns = self.columns[selected_type]
        self.entry_vars = {}

        # Создаем фрейм для таблицы с ограниченной высотой
        table_container = ttk.Frame(self.fields_frame)
        table_container.pack(fill=tk.BOTH, expand=False, padx=5, pady=5)

        # Создаем canvas для прокрутки таблицы с фиксированной высотой
        canvas = tk.Canvas(table_container, height=120)  # Ограничиваем высоту
        scrollbar_x = ttk.Scrollbar(table_container, orient="horizontal", command=canvas.xview)
        scrollable_frame = ttk.Frame(canvas)

        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(xscrollcommand=scrollbar_x.set)

        # Создаем ЕДИНУЮ таблицу с использованием grid для точного выравнивания
        table_frame = ttk.Frame(scrollable_frame)
        table_frame.pack(padx=5, pady=5)

        # Все столбцы (включая ID)
        visible_columns = columns

        # Устанавливаем одинаковую ширину для всех столбцов
        column_width = 15  # Фиксированная ширина для всех столбцов

        # Создаем заголовки таблицы и поля ввода в единой сетке
        for col_idx, col in enumerate(visible_columns):
            # Заголовок
            header_frame = ttk.Frame(table_frame, borderwidth=1, relief="solid")
            header_frame.grid(row=0, column=col_idx, sticky="nsew", padx=1, pady=1)
            label = ttk.Label(header_frame, text=col, wraplength=120, justify="center")
            label.pack(padx=3, pady=2)

            # Поле ввода
            cell_frame = ttk.Frame(table_frame, borderwidth=1, relief="solid")
            cell_frame.grid(row=1, column=col_idx, sticky="nsew", padx=1, pady=1)
            cell_frame.columnconfigure(0, weight=1)

            var = tk.StringVar()
            entry = ttk.Entry(cell_frame, textvariable=var, width=column_width)
            entry.pack(padx=3, pady=3, fill="x")

            self.entry_vars[col] = var

            # Устанавливаем одинаковую ширину для всех столбцов
            table_frame.columnconfigure(col_idx, weight=1, uniform="column")

        # Размещение canvas и скроллбаров
        canvas.pack(side="top", fill="x")
        scrollbar_x.pack(side="bottom", fill="x")

        # Обновляем размеры для корректной прокрутки
        table_frame.update_idletasks()
        canvas.config(scrollregion=canvas.bbox("all"))

        # Обновление списка компонентов для выбранного типа
        self.update_components_list(selected_type)

    def on_type_clicked(self, event):
        selection = self.types_tree.selection()
        if selection:
            item = self.types_tree.item(selection[0])
            selected_type = item['text']
            self.type_var.set(selected_type)
            self.on_type_selected(None)

    def update_components_list(self, sheet_name):
        self.clear_component_details()
        if sheet_name not in self.components or self.components[sheet_name].empty:
            return

        # Получение списка компонентов
        df = self.components[sheet_name]

        # Поиск столбца с именем компонента
        name_col = None
        for col in df.columns:
            if col.lower() in ['name', 'название', 'имя', 'компонент']:
                name_col = col
                break

        if name_col is None and not df.empty:
            # Если нет подходящего столбца, берем первый
            name_col = df.columns[0]

        if name_col:
            component_names = df[name_col].dropna().astype(str).tolist()
            for name in component_names:
                self.components_listbox.insert(tk.END, name)

    def filter_components(self, *args):
        search_term = self.search_var.get().lower()
        sheet_name = self.type_var.get()
        if not sheet_name or sheet_name not in self.components:
            return

        self.components_listbox.delete(0, tk.END)
        df = self.components[sheet_name]

        # Поиск столбца с именем
        name_col = None
        for col in df.columns:
            if col.lower() in ['name', 'название', 'имя', 'компонент']:
                name_col = col
                break

        if name_col is None and not df.empty:
            name_col = df.columns[0]

        if name_col:
            component_names = df[name_col].dropna().astype(str).tolist()
            filtered = [name for name in component_names if search_term in name.lower()]
            for name in filtered:
                self.components_listbox.insert(tk.END, name)

    def on_component_selected(self, event):
        selection = self.components_listbox.curselection()
        if not selection or not self.current_sheet:
            return

        component_name = self.components_listbox.get(selection[0])
        df = self.components[self.current_sheet]

        # Поиск компонента по названию
        name_col = None
        for col in df.columns:
            if col.lower() in ['name', 'название', 'имя', 'компонент']:
                name_col = col
                break

        if name_col is None:
            return

        # Находим строку с выбранным компонентом
        # Используем case-insensitive поиск для соответствия
        mask = df[name_col].astype(str).str.lower() == component_name.lower()
        component_row = df[mask]

        if component_row.empty:
            # Попробуем найти частичное совпадение
            mask = df[name_col].astype(str).str.contains(component_name, case=False, na=False)
            component_row = df[mask]
            if component_row.empty:
                return

        # Отображение параметров
        self.params_text.config(state=tk.NORMAL)
        self.params_text.delete(1.0, tk.END)
        self.params_text.insert(tk.END, f"Компонент: {component_name}\n")
        self.params_text.insert(tk.END, "=" * 50 + "\n")

        # Отображаем ВСЕ столбцы, включая ID
        for col in component_row.columns:
            value = component_row.iloc[0][col]
            # Отображаем даже пустые значения для наглядности структуры
            if pd.isna(value):
                value = "[пусто]"
            self.params_text.insert(tk.END, f"{col}: {value}\n")

        self.params_text.config(state=tk.DISABLED)

    def add_component(self):
        if not self.db_path or not self.current_sheet:
            messagebox.showwarning("Предупреждение", "Сначала выберите базу данных и тип компонента")
            return

        # Сбор данных из полей ввода
        new_component = {}
        for col, var in self.entry_vars.items():
            value = var.get().strip()
            if value:
                new_component[col] = value

        if not new_component:
            messagebox.showwarning("Предупреждение", "Заполните хотя бы одно поле для добавления компонента")
            return

        self.show_progress(f"Добавление компонента в лист '{self.current_sheet}'...")
        self.operation_in_progress = True

        # Запускаем добавление компонента в фоновом потоке
        threading.Thread(target=self._add_component_to_database_thread,
                         args=(new_component,), daemon=True).start()

    def _add_component_to_database_thread(self, new_component):
        """Фоновый поток добавления компонента в БД"""
        try:
            # Загрузка книги Excel
            book = load_workbook(self.db_path)

            if self.current_sheet not in book.sheetnames:
                raise Exception(f"Лист '{self.current_sheet}' не найден в файле")

            sheet = book[self.current_sheet]

            # Определение следующей пустой строки
            next_row = sheet.max_row + 1

            # Запись данных в соответствующие столбцы
            for col_idx, column in enumerate(self.columns[self.current_sheet], 1):
                if column in new_component:
                    sheet.cell(row=next_row, column=col_idx, value=new_component[column])

            # Сохранение изменений
            book.save(self.db_path)

            # Отправляем результат в очередь
            self.task_queue.put(("add_component", None, None))
        except Exception as e:
            self.task_queue.put(("add_component", None, e))

    def _reload_current_sheet(self):
        """Перезагрузка данных текущего листа в фоновом потоке"""
        if not self.current_sheet:
            return

        self.operation_in_progress = True
        threading.Thread(target=self._reload_current_sheet_thread, daemon=True).start()

    def _reload_current_sheet_thread(self):
        """Фоновый поток перезагрузки данных текущего листа"""
        try:
            # Обновление только текущего листа вместо всей базы
            df = pd.read_excel(self.db_path, sheet_name=self.current_sheet)

            # Обновляем данные в памяти
            self.root.after(0, lambda s=self.current_sheet, d=df: self._update_sheet_data(s, d))

            # Отправляем результат в очередь
            self.task_queue.put(("reload_sheet", self.current_sheet, None))
        except Exception as e:
            self.task_queue.put(("reload_sheet", None, e))

    def _update_sheet_data(self, sheet_name, data):
        """Обновление данных листа в основном потоке"""
        self.components[sheet_name] = data

    def export_csv(self):
        if not self.db_path:
            messagebox.showwarning("Предупреждение", "Сначала выберите базу данных")
            return

        # Выбор директории для экспорта
        export_dir = filedialog.askdirectory(title="Выберите папку для экспорта CSV файлов")
        if not export_dir:
            return

        self.show_progress("Экспорт CSV файлов...")
        self.operation_in_progress = True

        # Запускаем экспорт в фоновом потоке
        threading.Thread(target=self._perform_export_csv_thread,
                         args=(export_dir,), daemon=True).start()

    def _perform_export_csv_thread(self, export_dir):
        """Фоновый поток экспорта CSV файлов"""
        try:
            created_files = 0
            total_sheets = len(self.sheets)

            # Экспортируем все листы, включая пустые
            for i, sheet_name in enumerate(self.sheets):
                # Обновление статуса через очередь
                self.root.after(0, lambda s=sheet_name, i=i, t=total_sheets:
                self.status_var.set(f"Экспорт листа '{s}' ({i + 1}/{t})..."))

                try:
                    # Получаем столбцы для текущего листа
                    columns = self.columns.get(sheet_name, [])

                    # Создаем имя файла на основе названия листа
                    safe_name = "".join(c for c in sheet_name if c.isalnum() or c in (' ', '_')).strip()
                    csv_path = os.path.join(export_dir, f"{safe_name}.csv")

                    # Если есть данные и они не пустые - экспортируем с данными
                    if sheet_name in self.components and not self.components[sheet_name].empty:
                        self.components[sheet_name].to_csv(csv_path, index=False, encoding='utf-8-sig')
                    else:
                        # Создаем CSV только с заголовками для пустых листов
                        if columns:  # Если есть структура столбцов
                            with open(csv_path, 'w', newline='', encoding='utf-8-sig') as csvfile:
                                writer = csv.writer(csvfile)
                                writer.writerow(columns)
                        else:
                            # Если даже структура не загружена, создаем пустой файл с предупреждением
                            with open(csv_path, 'w', encoding='utf-8-sig') as csvfile:
                                csvfile.write("Внимание: этот лист был пуст в исходном файле\n")

                    created_files += 1
                except Exception as e:
                    # Продолжаем экспорт остальных файлов при ошибке
                    continue

            # Отправляем результат в очередь
            self.task_queue.put(("export_csv", (created_files, export_dir), None))
        except Exception as e:
            self.task_queue.put(("export_csv", None, e))


if __name__ == "__main__":
    root = tk.Tk()
    app = ComponentDatabaseApp(root)
    root.mainloop()