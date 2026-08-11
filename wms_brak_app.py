#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
WMS Брак - Объединение 4 файлов
Графический интерфейс для обработки складских актов брака
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import re
import os
import sys
from datetime import datetime


class WMSBrakApp:
    def __init__(self, root):
        self.root = root
        self.root.title("WMS Брак - Объединение файлов")
        self.root.geometry("650x520")
        self.root.resizable(False, False)

        # Пути к файлам
        self.files = {
            'wms': None,
            'rmb': None,
            'zabr': None,
            'perm': None
        }

        self.save_path = os.path.expanduser("~/Desktop")

        self._build_ui()

    def _build_ui(self):
        # Заголовок
        title = tk.Label(self.root, text="Объединение WMS-отчётов по браку", 
                         font=("Arial", 14, "bold"))
        title.pack(pady=10)

        desc = tk.Label(self.root, text="Загрузите 4 файла и нажмите 'Сформировать отчёт'",
                       font=("Arial", 10))
        desc.pack(pady=5)

        # Рамка для кнопок загрузки
        frame = tk.LabelFrame(self.root, text="Загрузка файлов", font=("Arial", 10, "bold"))
        frame.pack(padx=20, pady=10, fill="x")

        # Кнопки загрузки
        buttons = [
            ('wms', 'WMS', '#4a90d9'),
            ('rmb', 'РМБ', '#5cb85c'),
            ('zabr', 'ЗАБРАКОВКА', '#d9534f'),
            ('perm', 'ПЕРЕМЕЩЕНИЕ', '#f0ad4e'),
        ]

        self.btn_refs = {}
        self.lbl_refs = {}

        for i, (key, name, color) in enumerate(buttons):
            row = tk.Frame(frame)
            row.pack(padx=10, pady=8, fill="x")

            btn = tk.Button(row, text=f"📁 {name}", width=20, height=2,
                           bg=color, fg="white", font=("Arial", 10, "bold"),
                           command=lambda k=key: self._load_file(k))
            btn.pack(side="left", padx=5)
            self.btn_refs[key] = btn

            lbl = tk.Label(row, text="❌ Файл не выбран", fg="gray", 
                          font=("Arial", 9), width=45, anchor="w")
            lbl.pack(side="left", padx=10)
            self.lbl_refs[key] = lbl

        # Папка сохранения
        save_frame = tk.LabelFrame(self.root, text="Сохранение", font=("Arial", 10, "bold"))
        save_frame.pack(padx=20, pady=5, fill="x")

        save_row = tk.Frame(save_frame)
        save_row.pack(padx=10, pady=8, fill="x")

        self.save_lbl = tk.Label(save_row, text=self.save_path, 
                                font=("Arial", 9), width=50, anchor="w",
                                relief="sunken", bg="#f5f5f5")
        self.save_lbl.pack(side="left", padx=5)

        tk.Button(save_row, text="📂 Изменить", command=self._choose_save_dir,
                 font=("Arial", 9)).pack(side="left", padx=5)

        # Кнопка запуска
        self.run_btn = tk.Button(self.root, text="▶ СФОРМИРОВАТЬ ОТЧЁТ", 
                                font=("Arial", 12, "bold"),
                                bg="#337ab7", fg="white", height=2,
                                command=self._process)
        self.run_btn.pack(padx=20, pady=15, fill="x")

        # Статус
        self.status = tk.Label(self.root, text="Готов к работе", 
                              font=("Arial", 9), fg="gray")
        self.status.pack(pady=5)

        # Прогресс
        self.progress = ttk.Progressbar(self.root, mode='determinate', length=600)
        self.progress.pack(padx=20, pady=5)

    def _load_file(self, key):
        path = filedialog.askopenfilename(
            title=f"Выберите файл {key.upper()}",
            filetypes=[("Excel файлы", "*.xlsx *.xls"), ("Все файлы", "*.*")]
        )
        if path:
            self.files[key] = path
            fname = os.path.basename(path)
            self.lbl_refs[key].config(text=f"✅ {fname}", fg="green")
            self._update_status(f"Загружен: {fname}")

    def _choose_save_dir(self):
        path = filedialog.askdirectory(title="Выберите папку для сохранения")
        if path:
            self.save_path = path
            self.save_lbl.config(text=path)

    def _update_status(self, text):
        self.status.config(text=text, fg="black")
        self.root.update()

    def _find_column(self, df, keywords):
        """Найти колонку по ключевым словам (частичное совпадение)"""
        keywords = [k.lower() for k in keywords]
        for col in df.columns:
            col_str = str(col).lower().strip()
            for kw in keywords:
                if kw in col_str:
                    return col
        return None

    def _read_excel_flexible(self, path, required_cols):
        """Прочитать Excel, автоматически определив строку заголовка"""
        # Пробуем разные варианты header
        for header in range(15):
            try:
                df = pd.read_excel(path, header=header)
                if len(df) == 0:
                    continue
                # Проверяем, есть ли нужные колонки
                found = 0
                for keywords in required_cols:
                    if self._find_column(df, keywords) is not None:
                        found += 1
                # Если нашли хотя бы половину — считаем это заголовком
                if found >= len(required_cols) // 2:
                    return df
            except Exception:
                continue
        # Если не нашли — читаем без заголовка и ищем
        df_raw = pd.read_excel(path, header=None)
        for row_idx in range(min(20, len(df_raw))):
            row_vals = [str(v).lower().strip() if pd.notna(v) else "" for v in df_raw.iloc[row_idx]]
            found = 0
            for keywords in required_cols:
                for val in row_vals:
                    if any(kw in val for kw in keywords):
                        found += 1
                        break
            if found >= len(required_cols) // 2:
                df = pd.read_excel(path, header=row_idx)
                return df
        raise ValueError(f"Не удалось определить заголовки в файле {os.path.basename(path)}")

    def _process(self):
        # Проверка
        missing = [k.upper() for k, v in self.files.items() if v is None]
        if missing:
            messagebox.showerror("Ошибка", f"Не загружены файлы: {', '.join(missing)}")
            return

        try:
            self.run_btn.config(state="disabled")
            self.progress['value'] = 0

            # === 1. WMS ===
            self._update_status("Обработка WMS...")
            df_wms = self._read_excel_flexible(self.files['wms'], [
                ['продукт'], ['наименовани'], ['операци'], ['дата']
            ])
            col_product = self._find_column(df_wms, ['продукт'])
            if col_product is None:
                raise ValueError("В WMS не найдена колонка 'Продукт'")
            df_wms = df_wms[df_wms[col_product].notna()]
            # Убираем строки, где в колонке Продукт само слово "Продукт" (дубли заголовков)
            df_wms = df_wms[df_wms[col_product].astype(str).str.lower() != 'продукт']
            self.progress['value'] = 15
            self.root.update()

            # === 2. Забраковка ===
            self._update_status("Обработка Забраковки...")
            df_z = self._read_excel_flexible(self.files['zabr'], [
                ['артикул'], ['номенклатура'], ['комментарий'], ['склад'], ['классификац']
            ])

            z_art = self._find_column(df_z, ['артикул', 'приходовани'])
            z_name = self._find_column(df_z, ['номенклатура', 'приходовани'])
            z_comment = self._find_column(df_z, ['комментарий'])
            z_sklad = self._find_column(df_z, ['склад'])
            z_class = self._find_column(df_z, ['классификац'])
            z_desc = self._find_column(df_z, ['текстовое', 'описани'])
            z_qty = self._find_column(df_z, ['количест'])

            if z_art is None:
                raise ValueError("В Забраковке не найдена колонка с артикулом")

            df_z = df_z[df_z[z_art].notna()]
            df_z = df_z[df_z[z_art].astype(str).str.lower() != 'артикул']

            # Извлекаем номер документа
            def extract_doc(comment):
                if pd.isna(comment):
                    return None
                m = re.search(r'(?:Перемещение товаров|Возврат от курьера)\s+(\d{4}-\d{7})', str(comment))
                return m.group(1) if m else None

            df_z['doc_num'] = df_z[z_comment].apply(extract_doc) if z_comment else None
            self.progress['value'] = 35
            self.root.update()

            # === 3. РМБ ===
            self._update_status("Обработка РМБ...")
            df_r = self._read_excel_flexible(self.files['rmb'], [
                ['артикул'], ['номенклатура'], ['себестоимост'], ['текстовое']
            ])
            r_art = self._find_column(df_r, ['артикул'])
            r_name = self._find_column(df_r, ['номенклатура'])
            r_cost = self._find_column(df_r, ['себестоимост'])
            r_desc = self._find_column(df_r, ['текстовое', 'описани'])
            r_class = self._find_column(df_r, ['классификац'])

            if r_art is None:
                raise ValueError("В РМБ не найдена колонка с артикулом")

            df_r = df_r[df_r[r_art].notna()]
            df_r = df_r[df_r[r_art].astype(str).str.lower() != 'артикул']
            self.progress['value'] = 50
            self.root.update()

            # === 4. Перемещения ===
            self._update_status("Обработка Перемещений...")
            df_p = self._read_excel_flexible(self.files['perm'], [
                ['номер'], ['отправитель'], ['дата']
            ])
            p_num = self._find_column(df_p, ['номер'])
            p_sender = self._find_column(df_p, ['отправитель'])
            p_date = self._find_column(df_p, ['дата'])

            if p_num is None:
                raise ValueError("В Перемещениях не найдена колонка 'Номер'")
            self.progress['value'] = 65
            self.root.update()

            # === 5. Формирование итоговой таблицы ===
            self._update_status("Формирование отчёта...")

            # Множества артикулов
            wms_arts = set(df_wms[col_product].dropna().astype(str))
            z_arts = set(df_z[z_art].dropna().astype(str))
            r_arts = set(df_r[r_art].dropna().astype(str))

            # Берём пересечение (артикулы во всех трёх)
            common = sorted(list(wms_arts & z_arts & r_arts))

            result_rows = []
            for art in common:
                z_rows = df_z[df_z[z_art] == art]
                r_row = df_r[df_r[r_art] == art]
                r_data = r_row.iloc[0] if len(r_row) > 0 else None

                for _, z in z_rows.iterrows():
                    doc_num = z.get('doc_num') if 'doc_num' in z else None
                    p_row = df_p[df_p[p_num] == doc_num] if doc_num and p_num else pd.DataFrame()
                    p_data = p_row.iloc[0] if len(p_row) > 0 else None

                    # Описание: приоритет Забраковка, иначе РМБ
                    desc = ""
                    if z_desc and pd.notna(z.get(z_desc)):
                        desc = str(z[z_desc])
                    elif r_data is not None and r_desc and pd.notna(r_data.get(r_desc)):
                        desc = str(r_data[r_desc])

                    # Номенклатура: приоритет Забраковка, иначе РМБ
                    name = ""
                    if z_name and pd.notna(z.get(z_name)):
                        name = str(z[z_name])
                    elif r_data is not None and r_name and pd.notna(r_data.get(r_name)):
                        name = str(r_data[r_name])

                    # Себестоимость
                    cost = ""
                    if r_data is not None and r_cost and pd.notna(r_data.get(r_cost)):
                        cost = str(r_data[r_cost]).replace('.', ',')

                    result_rows.append({
                        'Артикул': art,
                        'Номенклатура': name,
                        'Себестоимость': cost,
                        'Текстовое описание': desc,
                        'Склад': str(z[z_sklad]) if z_sklad and pd.notna(z.get(z_sklad)) else '',
                        'Классификация брака': str(z[z_class]) if z_class and pd.notna(z.get(z_class)) else '',
                        'Отправитель': str(p_data[p_sender]) if p_data is not None and p_sender and pd.notna(p_data.get(p_sender)) else '',
                        'Дата': str(p_data[p_date]) if p_data is not None and p_date and pd.notna(p_data.get(p_date)) else '',
                        'Номер документа': doc_num if doc_num else '',
                    })

            result_df = pd.DataFrame(result_rows)
            self.progress['value'] = 85
            self.root.update()

            # === 6. Сохранение ===
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            out_name = f"WMS_Брак_Итог_{timestamp}.xlsx"
            out_path = os.path.join(self.save_path, out_name)

            result_df.to_excel(out_path, index=False, sheet_name='Итог')
            self.progress['value'] = 100
            self.root.update()

            messagebox.showinfo("Готово!", 
                f"Отчёт сохранён:
{out_path}

Строк в отчёте: {len(result_df)}")
            self._update_status(f"Готово! Сохранено: {out_name}")

        except Exception as e:
            messagebox.showerror("Ошибка обработки", str(e))
            self._update_status(f"Ошибка: {str(e)}")
        finally:
            self.run_btn.config(state="normal")
            self.progress['value'] = 0


def main():
    root = tk.Tk()
    app = WMSBrakApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
