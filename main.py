import pandas as pd
import os
import tkinter as tk
from tkinter import filedialog, scrolledtext, ttk
from tkinter import messagebox
import threading
import re

class ConsolidationApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Консолидация Excel файлов по месяцам")
        self.root.geometry("900x700")
        
        # Переменные
        self.folder_path = tk.StringVar()
        self.excel_files = []
        self.month_order = [
            'январь', 'февраль', 'март', 'апрель', 'май', 'июнь',
            'июль', 'август', 'сентябрь', 'октябрь', 'ноябрь', 'декабрь'
        ]
        
        # Создаем интерфейс
        self.setup_ui()
        
    def setup_ui(self):
        """Создание элементов интерфейса"""
        
        # Верхняя панель с выбором директории
        top_frame = tk.Frame(self.root, padx=10, pady=10)
        top_frame.pack(fill=tk.X)
        
        tk.Label(top_frame, text="Папка с файлами:").pack(side=tk.LEFT)
        tk.Entry(top_frame, textvariable=self.folder_path, width=60).pack(side=tk.LEFT, padx=5)
        tk.Button(top_frame, text="Обзор", command=self.select_directory).pack(side=tk.LEFT)
        
        # Кнопка создания отчета
        btn_frame = tk.Frame(self.root, padx=10, pady=5)
        btn_frame.pack(fill=tk.X)
        
        self.create_btn = tk.Button(
            btn_frame, 
            text="Создать консолидированный отчет", 
            command=self.start_consolidation,
            bg="#4CAF50",
            fg="white",
            padx=20,
            pady=5,
            state=tk.NORMAL
        )
        self.create_btn.pack()
        
        # Прогресс-бар
        progress_frame = tk.Frame(self.root, padx=10, pady=5)
        progress_frame.pack(fill=tk.X)
        
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(
            progress_frame, 
            variable=self.progress_var,
            maximum=100,
            length=100
        )
        self.progress_bar.pack(fill=tk.X)
        
        self.progress_label = tk.Label(progress_frame, text="")
        self.progress_label.pack()
        
        # Область для логов
        log_frame = tk.Frame(self.root, padx=10, pady=5)
        log_frame.pack(fill=tk.BOTH, expand=True)
        
        # Добавляем поиск по логам
        search_frame = tk.Frame(log_frame)
        search_frame.pack(fill=tk.X, pady=(0, 5))
        
        tk.Label(search_frame, text="Поиск:").pack(side=tk.LEFT)
        self.search_entry = tk.Entry(search_frame, width=30)
        self.search_entry.pack(side=tk.LEFT, padx=5)
        tk.Button(search_frame, text="Найти", command=self.search_logs).pack(side=tk.LEFT)
        tk.Button(search_frame, text="Очистить", command=self.clear_search).pack(side=tk.LEFT, padx=5)
        
        tk.Label(log_frame, text="Логи выполнения:", anchor=tk.W).pack(fill=tk.X)
        
        self.log_area = scrolledtext.ScrolledText(
            log_frame, 
            wrap=tk.WORD, 
            width=90, 
            height=25,
            bg="#f0f0f0",
            font=("Courier", 9)
        )
        self.log_area.pack(fill=tk.BOTH, expand=True)
        
        # Статус бар
        self.status_label = tk.Label(
            self.root, 
            text="Готов к работе", 
            bd=1, 
            relief=tk.SUNKEN, 
            anchor=tk.W
        )
        self.status_label.pack(fill=tk.X)
        
    def search_logs(self):
        """Поиск в логах"""
        search_text = self.search_entry.get().lower()
        if not search_text:
            return
        
        # Очищаем выделение
        self.log_area.tag_remove("search", "1.0", tk.END)
        
        # Ищем текст
        start_pos = "1.0"
        while True:
            start_pos = self.log_area.search(search_text, start_pos, tk.END, nocase=1)
            if not start_pos:
                break
            end_pos = f"{start_pos}+{len(search_text)}c"
            self.log_area.tag_add("search", start_pos, end_pos)
            start_pos = end_pos
        
        self.log_area.tag_config("search", background="yellow", foreground="black")
        
    def clear_search(self):
        """Очищает поиск в логах"""
        self.search_entry.delete(0, tk.END)
        self.log_area.tag_remove("search", "1.0", tk.END)
        
    def select_directory(self):
        """Выбор директории с файлами"""
        directory = filedialog.askdirectory(title="Выберите папку с Excel-файлами")
        if directory:
            self.folder_path.set(directory)
            self.log(f"📁 Выбрана папка: {directory}")
            
            # Проверяем наличие Excel файлов
            all_files = [f for f in os.listdir(directory) if f.endswith('.xlsx') and not f.startswith('~$')]
            month_files = self.filter_month_files(all_files)
            
            self.log(f"📊 Найдено Excel файлов: {len(all_files)}")
            self.log(f"📅 Из них с названиями месяцев: {len(month_files)}")
            if month_files:
                self.log("📋 Файлы с месяцами:")
                for f in month_files:
                    self.log(f"  • {f}")
            else:
                self.log("⚠️ Внимание: не найдено файлов с названиями месяцев!")
    
    def filter_month_files(self, files):
        """Оставляет только файлы, в названии которых есть месяц"""
        month_files = []
        for file in files:
            file_lower = file.lower()
            for month in self.month_order:
                if month in file_lower:
                    month_files.append(file)
                    break
        return month_files
    
    def log(self, message):
        """Добавление сообщения в лог"""
        self.log_area.insert(tk.END, message + "\n")
        self.log_area.see(tk.END)
        self.root.update()
    
    def update_progress(self, value, status=""):
        """Обновление прогресс-бара"""
        self.progress_var.set(value)
        if status:
            self.status_label.config(text=status)
        self.root.update()
    
    def get_month_index(self, file_name):
        """Определяет индекс месяца в названии файла"""
        file_lower = file_name.lower()
        for i, month in enumerate(self.month_order):
            if month in file_lower:
                return i
        return 999
    
    def sort_files_by_month(self, files):
        """Сортирует файлы по порядку месяцев"""
        # Сначала фильтруем только файлы с месяцами
        month_files = self.filter_month_files(files)
        
        # Сортируем по индексу месяца
        month_files.sort(key=lambda x: self.get_month_index(x))
        
        return month_files
    
    def start_consolidation(self):
        """Запуск консолидации в отдельном потоке"""
        if not self.folder_path.get():
            messagebox.showwarning("Предупреждение", "Сначала выберите папку с файлами!")
            return
        
        # Блокируем кнопку
        self.create_btn.config(state=tk.DISABLED)
        self.log_area.delete(1.0, tk.END)
        self.progress_var.set(0)
        
        # Запускаем в отдельном потоке
        thread = threading.Thread(target=self.consolidate_excel_files)
        thread.daemon = True
        thread.start()
    
    def consolidate_excel_files(self):
        """Основная функция консолидации Excel-файлов"""
        
        folder_path = self.folder_path.get()
        
        try:
            # Получаем все Excel файлы
            all_excel_files = [f for f in os.listdir(folder_path) if f.endswith('.xlsx') and not f.startswith('~$')]
            
            # Фильтруем только файлы с месяцами
            excel_files = self.sort_files_by_month(all_excel_files)
            
            if not excel_files:
                self.log("❌ В выбранной папке нет файлов с названиями месяцев!")
                messagebox.showwarning("Предупреждение", "Нет файлов с названиями месяцев!")
                self.create_btn.config(state=tk.NORMAL)
                self.update_progress(0, "Готов к работе")
                return
            
            self.log(f"✅ Найдено файлов с месяцами: {len(excel_files)}")
            self.log("\n📁 Файлы в порядке месяцев:")
            for i, file in enumerate(excel_files, 1):
                month = self.get_month_name(file)
                self.log(f"  {i}. {file} [{month}]")
            self.log("")
            
            self.update_progress(5, "Начинаем обработку файлов...")
            
            # Словарь для хранения данных по всем файлам
            all_data = {}
            processed_files = 0
            file_stats = {}  # Статистика по каждому файлу
            
            # Обрабатываем каждый файл
            for i, file_name in enumerate(excel_files):
                file_path = os.path.join(folder_path, file_name)
                
                try:
                    # === ИСПРАВЛЕНИЕ: читаем все колонки как строки, чтобы избежать появления .0 у чисел ===
                    df = pd.read_excel(file_path, dtype=str)
                    
                    # Получаем названия колонок для отладки
                    column_names = list(df.columns)
                    
                    # Используем позиционный подход: первая колонка - номера карт, вторая - поездки
                    if len(df.columns) < 2:
                        self.log(f"⚠️ Пропущен файл {file_name}: недостаточно колонок (найдено {len(df.columns)})")
                        file_stats[file_name] = {'status': 'error', 'reason': 'недостаточно колонок'}
                        continue
                    
                    # Берем первую колонку как номера карт, вторую как поездки
                    card_col = df.columns[0]
                    trips_col = df.columns[1]
                    
                    self.log(f"📊 Файл {file_name}: колонка карт: '{card_col}', колонка поездок: '{trips_col}'")
                    
                    # === ИСПРАВЛЕНИЕ: сохраняем исходные значения для фильтрации итогов ===
                    original_card = df[card_col].copy()
                    
                    # Удаляем строки, где в исходной колонке карт есть слова "итог", "total" и т.п.
                    mask = ~original_card.astype(str).str.contains(
                        'итог|total|сумма|всего|итого', 
                        case=False, 
                        na=False
                    )
                    df = df[mask]
                    
                    # Очищаем колонку с номерами карт
                    # Удаляем пробелы по краям
                    df[card_col] = df[card_col].str.strip()
                    # Удаляем все нецифровые символы (оставляем только цифры)
                    df[card_col] = df[card_col].str.replace(r'\D', '', regex=True)
                    # Удаляем строки, где после очистки получилась пустая строка или 'nan'
                    df = df[df[card_col] != '']
                    df = df[df[card_col].str.lower() != 'nan']
                    
                    # Преобразуем колонку с поездками в числа
                    df[trips_col] = pd.to_numeric(df[trips_col], errors='coerce').fillna(0)
                    
                    # Создаем словарь для текущего файла
                    file_data = dict(zip(df[card_col], df[trips_col]))
                    
                    # Добавляем данные в общий словарь
                    for card_num, trips in file_data.items():
                        if card_num not in all_data:
                            all_data[card_num] = {}
                        all_data[card_num][file_name] = trips
                    
                    processed_files += 1
                    total_trips = df[trips_col].sum()
                    file_stats[file_name] = {
                        'status': 'success', 
                        'records': len(file_data),
                        'total_trips': total_trips,
                        'card_col': card_col,
                        'trips_col': trips_col
                    }
                    
                    self.log(f"✅ Обработан файл: {file_name} (записей: {len(file_data):,}, поездок: {total_trips:,.0f})")
                    
                    # Обновляем прогресс (5% - 85%)
                    progress = 5 + (i + 1) * 80 / len(excel_files)
                    self.update_progress(progress, f"Обработка файла {i+1} из {len(excel_files)}")
                    
                except Exception as e:
                    self.log(f"❌ Ошибка в файле {file_name}: {str(e)}")
                    file_stats[file_name] = {'status': 'error', 'reason': str(e)}
            
            if not all_data:
                self.log("❌ Нет данных для консолидации!")
                messagebox.showerror("Ошибка", "Не удалось получить данные из файлов")
                self.create_btn.config(state=tk.NORMAL)
                self.update_progress(0, "Готов к работе")
                return
            
            self.update_progress(85, "Создание итогового отчета...")
            
            # Создаем итоговый DataFrame
            result_data = []
            total_cards = len(all_data)
            
            for j, (card_num, files_data) in enumerate(all_data.items()):
                row = {'Номер карты': card_num}
                for file_name in excel_files:
                    row[file_name] = files_data.get(file_name, 0)
                result_data.append(row)
                
                if j % 100 == 0:  # Обновляем прогресс каждые 100 карт
                    progress = 85 + (j + 1) * 14 / total_cards
                    self.update_progress(progress, f"Формирование отчета... ({j+1:,} из {total_cards:,})")
            
            result_df = pd.DataFrame(result_data)
            
            # Сортируем номера карт как числа (если возможно)
            try:
                result_df['Номер карты'] = result_df['Номер карты'].astype(int)
                result_df = result_df.sort_values('Номер карты')
                result_df['Номер карты'] = result_df['Номер карты'].astype(str)
            except:
                # Если не получается как числа, сортируем как строки
                result_df = result_df.sort_values('Номер карты')
            
            # Переупорядочиваем колонки
            columns = ['Номер карты'] + excel_files
            result_df = result_df[columns]
            
            # Добавляем итоговую строку с суммами по месяцам
            total_row = {'Номер карты': 'ВСЕГО:'}
            for file_name in excel_files:
                total_row[file_name] = result_df[file_name].sum()
            
            # Добавляем итоговую строку в DataFrame
            result_df = pd.concat([result_df, pd.DataFrame([total_row])], ignore_index=True)
            
            # Сохраняем результат
            output_path = os.path.join(folder_path, 'консолидированный_отчет.xlsx')
            
            # Используем openpyxl для сохранения с форматированием
            with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                result_df.to_excel(writer, sheet_name='Консолидация', index=False)
                
                # Получаем книгу и лист для форматирования
                workbook = writer.book
                worksheet = writer.sheets['Консолидация']
                
                # Автоподбор ширины колонок
                for column in worksheet.columns:
                    max_length = 0
                    column_letter = column[0].column_letter
                    for cell in column:
                        try:
                            if len(str(cell.value)) > max_length:
                                max_length = len(str(cell.value))
                        except:
                            pass
                    adjusted_width = min(max_length + 2, 50)
                    worksheet.column_dimensions[column_letter].width = adjusted_width
                
                # Выделяем итоговую строку жирным
                last_row = len(result_df) + 1
                for col in range(1, len(excel_files) + 2):
                    cell = worksheet.cell(row=last_row, column=col)
                    cell.font = cell.font.copy(bold=True)
            
            self.update_progress(100, "Готово!")
            
            # === ИСПРАВЛЕНИЕ: статистика по файлам теперь корректно исключает итоговую строку ===
            data_without_total = result_df.iloc[:-1]  # все строки кроме последней (итоговой)
            
            self.log(f"\n{'='*70}")
            self.log(f"✅ КОНСОЛИДАЦИЯ ЗАВЕРШЕНА!")
            self.log(f"{'='*70}")
            self.log(f"📊 Всего уникальных карт: {total_cards:,}")
            self.log(f"📁 Обработано файлов: {processed_files} из {len(excel_files)}")
            self.log(f"💾 Результат сохранен в: {output_path}")
            
            # Статистика по файлам
            self.log(f"\n📈 Статистика по месяцам:")
            self.log(f"{'-'*70}")
            for file_name in excel_files:
                if file_name in file_stats:
                    if file_stats[file_name]['status'] == 'success':
                        # Количество карт с ненулевыми поездками в этом месяце
                        count = data_without_total[data_without_total[file_name] > 0][file_name].count()
                        # Общая сумма поездок
                        total = data_without_total[file_name].sum()
                        card_col = file_stats[file_name]['card_col']
                        trips_col = file_stats[file_name]['trips_col']
                        self.log(f"  📅 {file_name:<25} | карт: {count:>6,} | поездок: {total:>9,.0f} | колонки: '{card_col}'/'{trips_col}'")
                    else:
                        reason = file_stats[file_name].get('reason', 'неизвестная ошибка')
                        self.log(f"  ⚠️ {file_name:<25} | ПРОПУЩЕН: {reason}")
                else:
                    self.log(f"  ⚠️ {file_name:<25} | ПРОПУЩЕН: нет статистики")
            
            self.log(f"{'-'*70}")
            
            messagebox.showinfo("Успех", f"Отчет создан!\nНайдено карт: {total_cards:,}\nОбработано файлов: {processed_files} из {len(excel_files)}")
            
        except Exception as e:
            self.log(f"❌ Критическая ошибка: {str(e)}")
            import traceback
            self.log(traceback.format_exc())
            messagebox.showerror("Ошибка", str(e))
        
        finally:
            self.create_btn.config(state=tk.NORMAL)
            self.update_progress(0, "Готов к работе")
    
    def get_month_name(self, file_name):
        """Возвращает название месяца из имени файла"""
        file_lower = file_name.lower()
        for month in self.month_order:
            if month in file_lower:
                return month
        return "неизвестный месяц"

def main():
    root = tk.Tk()
    app = ConsolidationApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()