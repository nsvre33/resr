#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Интеллектуальный скрипт для слияния двух Excel-файлов с нечетким сопоставлением строк.

ИНСТРУКЦИЯ ПО УСТАНОВКЕ ЗАВИСИМОСТЕЙ:
--------------------------------------
Перед запуском установите необходимые библиотеки командой:
    pip install pandas openpyxl rapidfuzz customtkinter

ОПИСАНИЕ:
---------
Скрипт позволяет объединить два Excel-файла ("Источник" и "Приемник") по ключевым полям:
- "Шифр проекта"
- "Наименование и техническая характеристика"

Алгоритм учитывает несовпадения в названиях (формулы, массы, лишние символы) за счет:
1. Предобработки текста (удаление хвостовых формул, нормализация пробелов, регистра).
2. Нечеткого сравнения (fuzzy matching) с порогом 85%.
3. Логики подстрок (если одно название является частью другого после очистки).

Автор: Senior Python Developer
Версия: 1.0
"""

import os
import re
import threading
import tkinter as tk
from tkinter import filedialog, messagebox
from typing import Optional, Tuple, List, Dict, Any

import pandas as pd
from rapidfuzz import fuzz, process
import customtkinter as ctk

# Настройка внешнего вида customtkinter
ctk.set_appearance_mode("System")  # Modes: "System" (standard), "Dark", "Light"
ctk.set_default_color_theme("blue")  # Themes: "blue" (standard), "green", "dark-blue"


class TextPreprocessor:
    """
    Класс для предобработки текста наименований.
    Удаляет формулы, массы, технические приписки и нормализует строку.
    """

    # Паттерны для удаления хвостовых элементов
    PATTERNS_TO_REMOVE = [
        r'\s*МАТ=.*$',                      # МАТ=(...)
        r'\s*ПЗ=.*$',                       # ПЗ=...
        r'\s*масса\s*\d+([.,]\d+)?\s*кг?.*$',  # масса 3,0 кг
        r'\s*вес\s*\d+([.,]\d+)?\s*кг?.*$',    # вес ...
        r'\s*№\s*\d+.*$',                   # № ...
        r'\s*\(.*\)$',                      # (...) в конце, если похоже на формулу
    ]

    @staticmethod
    def clean_text(text: str) -> str:
        """
        Основная функция очистки текста.
        :param text: Исходная строка
        :return: Очищенная и нормализованная строка
        """
        if not isinstance(text, str):
            return ""

        original_text = text.strip()

        # 1. Замена кавычек-ёлочек на обычные
        text = text.replace('«', '"').replace('»', '"').replace('„', '"').replace('“', '"')

        # 2. Приведение к нижнему регистру для сравнения
        text = text.lower()

        # 3. Удаление паттернов (формулы, массы и т.д.)
        for pattern in TextPreprocessor.PATTERNS_TO_REMOVE:
            text = re.sub(pattern, '', text, flags=re.IGNORECASE)

        # 4. Нормализация пробелов (замена множественных пробелов на один)
        text = re.sub(r'\s+', ' ', text)

        # 5. Удаление специальных символов, которые могут мешать, но оставляем основные
        # Оставляем буквы, цифры, основные знаки препинания и спецсимволы типа ×, °, %, /
        # Удаляем лишние дефисы в конце, лишние запятые в конце
        text = text.strip(' ,;-:')

        return text.strip()

    @staticmethod
    def extract_key_parts(text: str) -> List[str]:
        """
        Разбивает текст на ключевые слова для более гибкого сравнения.
        Например, для "Труба 159×8 ГОСТ..." вернет набор токенов.
        """
        cleaned = TextPreprocessor.clean_text(text)
        # Разбиваем по пробелам и знакам препинания, оставляя только значимые токены
        tokens = re.split(r'[\s,/;:-]+', cleaned)
        return [t for t in tokens if len(t) > 2]  # Игнорируем слишком короткие токены


class FuzzyMatcher:
    """
    Класс для нечеткого сопоставления строк с использованием rapidfuzz.
    """

    def __init__(self, threshold: int = 85):
        """
        :param threshold: Порог схожести в процентах (0-100)
        """
        self.threshold = threshold

    def is_match(self, source_name: str, target_name: str) -> bool:
        """
        Проверяет, совпадают ли две строки наименования.
        Логика:
        1. Точное совпадение после очистки.
        2. Одна строка является подстрокой другой (после очистки).
        3. Нечеткое совпадение (ratio) выше порога.
        4. Частичное совпадение (partial ratio) выше порога.
        """
        src_clean = TextPreprocessor.clean_text(source_name)
        tgt_clean = TextPreprocessor.clean_text(target_name)

        if not src_clean or not tgt_clean:
            return False

        # 1. Точное совпадение
        if src_clean == tgt_clean:
            return True

        # 2. Проверка на подстроку (важно для случаев, когда в источнике название длиннее)
        if src_clean in tgt_clean or tgt_clean in src_clean:
            return True

        # 3. Нечеткое сравнение (Levenshtein distance based)
        ratio = fuzz.ratio(src_clean, tgt_clean)
        if ratio >= self.threshold:
            return True

        # 4. Частичное сравнение (полезно, если одна строка значительно длиннее)
        partial_ratio = fuzz.partial_ratio(src_clean, tgt_clean)
        if partial_ratio >= self.threshold:
            return True

        # 5. Сравнение по набору токенов (игнорирует порядок слов, полезно для "Труба 159х8" vs "159х8 Труба")
        token_sort_ratio = fuzz.token_sort_ratio(src_clean, tgt_clean)
        if token_sort_ratio >= self.threshold:
            return True

        return False

    def find_best_match(self, query: str, choices: List[str]) -> Optional[Tuple[str, int, int]]:
        """
        Ищет наилучшее совпадение для query в списке choices.
        :return: (matched_string, score, index) или None
        """
        if not choices:
            return None

        # Используем process.extractOne из rapidfuzz для быстрого поиска
        result = process.extractOne(
            query,
            choices,
            processor=lambda x: TextPreprocessor.clean_text(x),
            scorer=fuzz.WRatio,  # Комбинированный скорер
            score_cutoff=self.threshold
        )

        if result:
            match_str, score, idx = result
            # Дополнительная проверка на подстроку для надежности
            if self.is_match(query, match_str):
                return match_str, score, idx

        return None


class ExcelMergerApp(ctk.CTk):
    """
    Основное приложение с графическим интерфейсом.
    """

    def __init__(self):
        super().__init__()

        self.title("Интеллектуальное слияние Excel файлов")
        self.geometry("900x700")
        self.minsize(800, 600)

        # Переменные для путей
        self.source_path = tk.StringVar()
        self.target_path = tk.StringVar()
        self.output_path = tk.StringVar()

        # Флаг активности
        self.is_processing = False

        # Инициализация UI
        self._create_widgets()

    def _create_widgets(self):
        """Создание элементов интерфейса"""
        
        # Заголовок
        title_label = ctk.CTkLabel(
            self, 
            text="📊 Интеллектуальное слияние Excel", 
            font=ctk.CTkFont(size=20, weight="bold")
        )
        title_label.pack(pady=20)

        # Фрейм для выбора файлов
        files_frame = ctk.CTkFrame(self)
        files_frame.pack(fill="x", padx=20, pady=10)

        # Источник
        ctk.CTkLabel(files_frame, text="Файл ИСТОЧНИК (откуда берем данные):").grid(row=0, column=0, sticky="w", padx=10, pady=10)
        self.source_entry = ctk.CTkEntry(files_frame, textvariable=self.source_path, width=500)
        self.source_entry.grid(row=0, column=1, padx=10, pady=10)
        ctk.CTkButton(files_frame, text="Обзор...", command=self._browse_source, width=100).grid(row=0, column=2, padx=10, pady=10)

        # Приемник
        ctk.CTkLabel(files_frame, text="Файл ПРИЕМНИК (основная таблица):").grid(row=1, column=0, sticky="w", padx=10, pady=10)
        self.target_entry = ctk.CTkEntry(files_frame, textvariable=self.target_path, width=500)
        self.target_entry.grid(row=1, column=1, padx=10, pady=10)
        ctk.CTkButton(files_frame, text="Обзор...", command=self._browse_target, width=100).grid(row=1, column=2, padx=10, pady=10)

        # Выходной файл
        ctk.CTkLabel(files_frame, text="Сохранить результат в:").grid(row=2, column=0, sticky="w", padx=10, pady=10)
        self.output_entry = ctk.CTkEntry(files_frame, textvariable=self.output_path, width=500)
        self.output_entry.grid(row=2, column=1, padx=10, pady=10)
        ctk.CTkButton(files_frame, text="Обзор...", command=self._browse_output, width=100).grid(row=2, column=2, padx=10, pady=10)

        # Настройки (опционально)
        settings_frame = ctk.CTkFrame(self)
        settings_frame.pack(fill="x", padx=20, pady=10)
        
        ctk.CTkLabel(settings_frame, text="Порог схожести (%):").pack(side="left", padx=10)
        self.threshold_slider = ctk.CTkSlider(settings_frame, from_=50, to=100, number_of_steps=50, width=200)
        self.threshold_slider.set(85)  # Default 85%
        self.threshold_slider.pack(side="left", padx=10)
        self.threshold_label = ctk.CTkLabel(settings_frame, text="85%")
        self.threshold_label.pack(side="left", padx=10)
        self.threshold_slider.configure(command=lambda v: self.threshold_label.configure(text=f"{int(v)}%"))

        # Кнопка запуска
        self.merge_button = ctk.CTkButton(
            self, 
            text="🚀 ОБЪЕДИНИТЬ ФАЙЛЫ", 
            font=ctk.CTkFont(size=16, weight="bold"),
            height=50,
            command=self._start_merge_process
        )
        self.merge_button.pack(pady=20)

        # Progressbar
        self.progress_bar = ctk.CTkProgressBar(self, mode='determinate')
        self.progress_bar.pack(fill="x", padx=20, pady=10)
        self.progress_bar.set(0)

        # Лог
        log_frame = ctk.CTkFrame(self)
        log_frame.pack(fill="both", expand=True, padx=20, pady=10)
        
        ctk.CTkLabel(log_frame, text="Журнал операций:").pack(anchor="w", padx=10, pady=5)
        self.log_text = ctk.CTkTextbox(log_frame, state="disabled")
        self.log_text.pack(fill="both", expand=True, padx=10, pady=10)

    def _log(self, message: str):
        """Добавление сообщения в лог"""
        self.log_text.configure(state="normal")
        self.log_text.insert("end", f"{message}\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _browse_source(self):
        filename = filedialog.askopenfilename(title="Выберите файл ИСТОЧНИК", filetypes=[("Excel files", "*.xlsx *.xls")])
        if filename:
            self.source_path.set(filename)
            # Автозаполнение выхода, если пусто
            if not self.output_path.get():
                base, ext = os.path.splitext(filename)
                self.output_path.set(f"{base}_merged.xlsx")

    def _browse_target(self):
        filename = filedialog.askopenfilename(title="Выберите файл ПРИЕМНИК", filetypes=[("Excel files", "*.xlsx *.xls")])
        if filename:
            self.target_path.set(filename)

    def _browse_output(self):
        filename = filedialog.asksaveasfilename(title="Сохранить результат как", defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")])
        if filename:
            self.output_path.set(filename)

    def _start_merge_process(self):
        """Запуск процесса слияния в отдельном потоке"""
        if self.is_processing:
            return

        source_file = self.source_path.get()
        target_file = self.target_path.get()
        output_file = self.output_path.get()

        if not source_file or not target_file:
            messagebox.showerror("Ошибка", "Пожалуйста, выберите оба файла (Источник и Приемник).")
            return

        if not os.path.exists(source_file):
            messagebox.showerror("Ошибка", f"Файл Источник не найден: {source_file}")
            return

        if not os.path.exists(target_file):
            messagebox.showerror("Ошибка", f"Файл Приемник не найден: {target_file}")
            return

        if not output_file:
            messagebox.showerror("Ошибка", "Укажите путь для сохранения результата.")
            return

        self.is_processing = True
        self.merge_button.configure(state="disabled", text="Обработка...")
        self.progress_bar.set(0)
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

        # Запуск в потоке, чтобы не замораживать GUI
        thread = threading.Thread(
            target=self._run_merge_logic,
            args=(source_file, target_file, output_file)
        )
        thread.start()

    def _run_merge_logic(self, source_file: str, target_file: str, output_file: str):
        """Основная логика слияния (выполняется в фоне)"""
        try:
            threshold = int(self.threshold_slider.get())
            matcher = FuzzyMatcher(threshold=threshold)

            self._log(f"📂 Чтение файла ИСТОЧНИК: {os.path.basename(source_file)}")
            df_source = pd.read_excel(source_file, engine='openpyxl')
            df_source = df_source.fillna('')  # Заменяем NaN на пустые строки
            
            self._log(f"📂 Чтение файла ПРИЕМНИК: {os.path.basename(target_file)}")
            df_target = pd.read_excel(target_file, engine='openpyxl')
            df_target = df_target.fillna('')

            # Проверка наличия обязательных столбцов
            required_cols = ["Шифр проекта", "Наименование и техническая характеристика"]
            
            # Приведем названия столбцов к строкам и удалим пробелы вокруг
            df_source.columns = df_source.columns.astype(str).str.strip()
            df_target.columns = df_target.columns.astype(str).str.strip()

            missing_in_source = [col for col in required_cols if col not in df_source.columns]
            missing_in_target = [col for col in required_cols if col not in df_target.columns]

            if missing_in_source:
                raise ValueError(f"В файле ИСТОЧНИК отсутствуют столбцы: {missing_in_source}")
            if missing_in_target:
                raise ValueError(f"В файле ПРИЕМНИК отсутствуют столбцы: {missing_in_target}")

            self._log(f"✅ Файлы загружены. Строк в Источнике: {len(df_source)}, в Приемнике: {len(df_target)}")
            self._log(f"⚙️ Порог схожести установлен: {threshold}%")

            # Подготовка итогового DataFrame
            # Начинаем с копии Приемника
            df_result = df_target.copy()
            
            # Список новых строк (из Источника, которые не нашли совпадения или дубликаты)
            new_rows_list = []
            
            stats = {
                "processed": 0,
                "matched": 0,
                "added_new": 0,
                "columns_added": 0
            }

            # Получаем список столбцов Источника, которых нет в Приемнике
            source_cols = set(df_source.columns)
            target_cols = set(df_target.columns)
            new_columns = list(source_cols - target_cols)
            
            # Добавляем новые столбцы в результат (для заполнения данными при совпадении)
            for col in new_columns:
                df_result[col] = ''  # Создаем пустые столбцы
            
            self._log(f"➕ Добавлено новых столбцов из Источника: {len(new_columns)}")
            if new_columns:
                self._log(f"   Столбцы: {', '.join(new_columns[:5])}{'...' if len(new_columns) > 5 else ''}")

            # Основной цикл обработки строк Источника
            total_source_rows = len(df_source)
            
            for idx, source_row in df_source.iterrows():
                stats["processed"] += 1
                
                # Обновление прогресса каждые 10 строк или в конце
                if stats["processed"] % 10 == 0 or stats["processed"] == total_source_rows:
                    progress = stats["processed"] / total_source_rows
                    self.progress_bar.set(progress)
                    self._log(f"⏳ Обработка строки {stats['processed']}/{total_source_rows}...")

                src_project_code = str(source_row["Шифр проекта"]).strip()
                src_name = str(source_row["Наименование и техническая характеристика"]).strip()

                if not src_project_code and not src_name:
                    continue  # Пропускаем полностью пустые строки

                # Поиск совпадения в Приемнике
                best_match_idx = None
                best_score = 0

                # Итерируемся по строкам Приемника для поиска совпадения
                # Оптимизация: можно сначала фильтровать по Шифру проекта, если он есть
                for target_idx, target_row in df_target.iterrows():
                    tgt_project_code = str(target_row["Шифр проекта"]).strip()
                    tgt_name = str(target_row["Наименование и техническая характеристика"]).strip()

                    # 1. Точное или нечеткое совпадение по Шифру проекта (если оба не пустые)
                    project_match = False
                    if src_project_code and tgt_project_code:
                        if src_project_code == tgt_project_code:
                            project_match = True
                        elif matcher.is_match(src_project_code, tgt_project_code):
                            project_match = True
                    
                    if not project_match:
                        continue

                    # 2. Совпадение по Наименованию
                    if matcher.is_match(src_name, tgt_name):
                        best_match_idx = target_idx
                        break  # Нашли точное совпадение по ключам

                if best_match_idx is not None:
                    stats["matched"] += 1
                    self._log(f"✅ Найдено совпадение (строка {stats['processed']}): '{src_name[:50]}...'")
                    
                    # Переносим данные из Источника в найденную строку Результата
                    for col in new_columns:
                        val_source = source_row[col]
                        val_target = df_result.loc[best_match_idx, col]
                        
                        # Если в Приемнике уже было значение, оставляем его, а значение из Источника пишем в новый столбец
                        if pd.notna(val_target) and str(val_target).strip() != '':
                            new_col_name = f"{col}_из_источника"
                            if new_col_name not in df_result.columns:
                                df_result[new_col_name] = ''
                                stats["columns_added"] += 1
                            df_result.loc[best_match_idx, new_col_name] = val_source
                        else:
                            df_result.loc[best_match_idx, col] = val_source
                else:
                    # Совпадение не найдено -> добавляем как новую строку
                    stats["added_new"] += 1
                    self._log(f"➕ Добавлена новая строка (нет совпадения): '{src_name[:50]}...'")
                    
                    new_row = source_row.to_dict()
                    # Убеждаемся, что все столбцы Приемника присутствуют (пустые)
                    for col in df_target.columns:
                        if col not in new_row:
                            new_row[col] = ''
                    new_rows_list.append(new_row)

            # Добавляем новые строки в конец
            if new_rows_list:
                df_new = pd.DataFrame(new_rows_list)
                # Переупорядочиваем столбцы, чтобы совпадали с df_result
                df_new = df_new.reindex(columns=df_result.columns, fill_value='')
                df_result = pd.concat([df_result, df_new], ignore_index=True)

            # Сохранение результата
            self._log(f"💾 Сохранение результата в: {output_file}")
            
            # Автосширение столбцов при сохранении (через ExcelWriter)
            with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
                df_result.to_excel(writer, index=False, sheet_name='Результат')
                
                # Автоширина столбцов
                worksheet = writer.sheets['Результат']
                for column in worksheet.columns:
                    max_length = 0
                    column_letter = column[0].column_letter
                    for cell in column:
                        try:
                            if len(str(cell.value)) > max_length:
                                max_length = len(str(cell.value))
                        except:
                            pass
                    adjusted_width = min(max_length + 2, 50)  # Ограничение ширины
                    worksheet.column_dimensions[column_letter].width = adjusted_width

            self._log("✅ ГОТОВО! Файл успешно сохранен.")
            
            # Вывод статистики
            summary = (
                f"\n📊 ИТОГИ:\n"
                f"• Обработано строк Источника: {stats['processed']}\n"
                f"• Найдено совпадений: {stats['matched']}\n"
                f"• Добавлено новых строк: {stats['added_new']}\n"
                f"• Добавлено столбцов для сверки: {stats['columns_added']}\n"
                f"• Всего строк в итоге: {len(df_result)}"
            )
            self._log(summary)
            
            # Всплывающее окно
            self.after(0, lambda: messagebox.showinfo("Завершено", summary))

        except Exception as e:
            error_msg = f"❌ Ошибка: {str(e)}"
            self._log(error_msg)
            self.after(0, lambda: messagebox.showerror("Ошибка выполнения", error_msg))
        
        finally:
            # Возврат интерфейса в исходное состояние
            self.is_processing = False
            self.after(0, lambda: self.merge_button.configure(state="normal", text="🚀 ОБЪЕДИНИТЬ ФАЙЛЫ"))
            self.after(0, lambda: self.progress_bar.set(1.0))

    def run(self):
        """Запуск приложения"""
        self.mainloop()


if __name__ == "__main__":
    # Запуск приложения
    app = ExcelMergerApp()
    app.run()
