import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import psycopg2
from psycopg2 import sql
import os
import subprocess
import platform
from datetime import datetime, timedelta
import markdown
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.drawing.image import Image as XLImage
import matplotlib.pyplot as plt
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
import sys


class PortfolioApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Электронный портфолио студента-исследователя")
        self.root.geometry("1200x800")

        self.db_connection = self.connect_db()
        self.create_tables()
        self.portfolio_dir = "portfolio_md"
        self.reports_dir = "reports"
        os.makedirs(self.portfolio_dir, exist_ok=True)
        os.makedirs(self.reports_dir, exist_ok=True)

        self.current_entry_id = None
        self.current_coauthors = []

        self.setup_ui()
        self.load_entries()

    def connect_db(self):
        try:
            conn = psycopg2.connect(
                host="localhost",
                port = "5432",
                database="research_portfolio",
                user="postgres1",
                password="1111"
            )
            return conn
        except Exception as e:
            messagebox.showerror("Ошибка БД", f"Не удалось подключиться к БД: {e}")
            sys.exit(1)

    def create_tables(self):
        cursor = self.db_connection.cursor()

        cursor.execute("""
            CREATE TABLE IF NOT EXISTS entries (
                id SERIAL PRIMARY KEY,
                title VARCHAR(255) NOT NULL,
                entry_type VARCHAR(50) NOT NULL,
                file_path VARCHAR(500) UNIQUE NOT NULL,
                year INTEGER NOT NULL,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)

        cursor.execute("""
            CREATE TABLE IF NOT EXISTS coauthors (
                id SERIAL PRIMARY KEY,
                name VARCHAR(255) NOT NULL UNIQUE
            )
        """)

        cursor.execute("""
            CREATE TABLE IF NOT EXISTS entry_coauthors (
                entry_id INTEGER REFERENCES entries(id) ON DELETE CASCADE,
                coauthor_id INTEGER REFERENCES coauthors(id) ON DELETE CASCADE,
                PRIMARY KEY (entry_id, coauthor_id)
            )
        """)

        cursor.execute("""
            CREATE TABLE IF NOT EXISTS activity_log (
                id SERIAL PRIMARY KEY,
                entry_id INTEGER REFERENCES entries(id) ON DELETE CASCADE,
                event_type VARCHAR(10) NOT NULL,
                event_time TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)

        self.db_connection.commit()
        cursor.close()

    def log_activity(self, entry_id, event_type):
        cursor = self.db_connection.cursor()
        cursor.execute(
            "INSERT INTO activity_log (entry_id, event_type) VALUES (%s, %s)",
            (entry_id, event_type)
        )
        self.db_connection.commit()
        cursor.close()

    def setup_ui(self):
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)

        left_frame = ttk.Frame(main_frame)
        left_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), padx=(0, 10))

        control_frame = ttk.LabelFrame(left_frame, text="Панель управления", padding="10")
        control_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N), pady=(0, 10))

        ttk.Label(control_frame, text="Название:").grid(row=0, column=0, sticky=tk.W, pady=2)
        self.title_entry = ttk.Entry(control_frame, width=40)
        self.title_entry.grid(row=0, column=1, columnspan=2, pady=2, padx=(5, 0))

        ttk.Label(control_frame, text="Тип записи:").grid(row=1, column=0, sticky=tk.W, pady=2)
        self.type_combo = ttk.Combobox(control_frame,
                                       values=["Публикация", "Конференция", "Грант", "Преподавание", "Достижение"],
                                       state="readonly")
        self.type_combo.grid(row=1, column=1, columnspan=2, pady=2, padx=(5, 0))

        ttk.Label(control_frame, text="Год:").grid(row=2, column=0, sticky=tk.W, pady=2)
        self.year_entry = ttk.Entry(control_frame, width=10)
        self.year_entry.grid(row=2, column=1, pady=2, padx=(5, 0), sticky=tk.W)

        button_frame = ttk.Frame(control_frame)
        button_frame.grid(row=3, column=0, columnspan=3, pady=10)

        ttk.Button(button_frame, text="Создать", command=self.create_entry).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="Сохранить", command=self.save_entry).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="Удалить", command=self.delete_entry).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="Открыть описание", command=self.open_description).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="Экспорт в Excel", command=self.export_to_excel).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="Экспорт в Word", command=self.export_to_word).pack(side=tk.LEFT, padx=2)

        list_frame = ttk.LabelFrame(left_frame, text="Список записей", padding="10")
        list_frame.grid(row=1, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        columns = ("Название", "Тип", "Год", "Дата создания")
        self.tree = ttk.Treeview(list_frame, columns=columns, show="headings", height=15)

        for col in columns:
            self.tree.heading(col, text=col, command=lambda _col=col: self.sort_treeview(_col, False))
            self.tree.column(col, width=150)

        scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)

        self.tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))

        list_frame.columnconfigure(0, weight=1)
        list_frame.rowconfigure(0, weight=1)

        left_frame.columnconfigure(0, weight=1)
        left_frame.rowconfigure(1, weight=1)

        right_frame = ttk.Frame(main_frame)
        right_frame.grid(row=0, column=1, sticky=(tk.W, tk.E, tk.N, tk.S))

        edit_frame = ttk.LabelFrame(right_frame, text="Редактирование описания", padding="10")
        edit_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(0, 10))

        self.text_edit = tk.Text(edit_frame, wrap=tk.WORD, width=60, height=20)
        text_scrollbar = ttk.Scrollbar(edit_frame, orient=tk.VERTICAL, command=self.text_edit.yview)
        self.text_edit.configure(yscrollcommand=text_scrollbar.set)

        self.text_edit.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        text_scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))

        edit_frame.columnconfigure(0, weight=1)
        edit_frame.rowconfigure(0, weight=1)

        coauthor_frame = ttk.LabelFrame(right_frame, text="Соавторы", padding="10")
        coauthor_frame.grid(row=1, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        input_frame = ttk.Frame(coauthor_frame)
        input_frame.grid(row=0, column=0, sticky=(tk.W, tk.E), pady=(0, 10))

        ttk.Label(input_frame, text="Имя соавтора:").pack(side=tk.LEFT, padx=(0, 5))
        self.coauthor_entry = ttk.Entry(input_frame, width=30)
        self.coauthor_entry.pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(input_frame, text="Добавить", command=self.add_coauthor).pack(side=tk.LEFT)

        self.coauthors_label = ttk.Label(coauthor_frame, text="Нет соавторов", wraplength=400, justify=tk.LEFT)
        self.coauthors_label.grid(row=1, column=0, sticky=(tk.W, tk.E))

        coauthor_frame.columnconfigure(0, weight=1)

        right_frame.columnconfigure(0, weight=1)
        right_frame.rowconfigure(0, weight=1)

        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(0, weight=1)

        notebook = ttk.Notebook(main_frame)
        notebook.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(10, 0))

        analytics_frame = ttk.Frame(notebook, padding="20")
        notebook.add(analytics_frame, text="Аналитика и отчётность")

        ttk.Button(analytics_frame, text="Сформировать отчёт", command=self.generate_report, width=30).pack(pady=20)

        main_frame.rowconfigure(1, weight=1)

        self.tree.bind("<<TreeviewSelect>>", self.on_entry_select)

    def sort_treeview(self, col, reverse):
        data = [(self.tree.set(child, col), child) for child in self.tree.get_children('')]
        data.sort(reverse=reverse)

        for index, (_, child) in enumerate(data):
            self.tree.move(child, '', index)

        self.tree.heading(col, command=lambda: self.sort_treeview(col, not reverse))

    def load_entries(self):
        for item in self.tree.get_children():
            self.tree.delete(item)

        cursor = self.db_connection.cursor()
        cursor.execute("SELECT id, title, entry_type, year, created_at FROM entries ORDER BY created_at DESC")
        rows = cursor.fetchall()
        cursor.close()

        for row in rows:
            created_date = row[4].strftime("%Y-%m-%d %H:%M") if row[4] else ""
            self.tree.insert("", "end", values=(row[1], row[2], row[3], created_date), iid=row[0])

    def on_entry_select(self, event):
        selection = self.tree.selection()
        if not selection:
            return

        entry_id = int(selection[0])
        self.current_entry_id = entry_id

        cursor = self.db_connection.cursor()
        cursor.execute("SELECT title, entry_type, year, file_path FROM entries WHERE id = %s", (entry_id,))
        entry = cursor.fetchone()
        cursor.close()

        if entry:
            self.title_entry.delete(0, tk.END)
            self.title_entry.insert(0, entry[0])
            self.type_combo.set(entry[1])
            self.year_entry.delete(0, tk.END)
            self.year_entry.insert(0, str(entry[2]))

            file_path = entry[3]
            if os.path.exists(file_path):
                with open(file_path, 'r', encoding='utf-8') as f:
                    content = f.read()
                self.text_edit.delete(1.0, tk.END)
                self.text_edit.insert(1.0, content)

            self.load_coauthors(entry_id)
            self.log_activity(entry_id, "VIEW")

    def load_coauthors(self, entry_id):
        cursor = self.db_connection.cursor()
        cursor.execute("""
            SELECT c.name FROM coauthors c
            JOIN entry_coauthors ec ON c.id = ec.coauthor_id
            WHERE ec.entry_id = %s
        """, (entry_id,))
        coauthors = cursor.fetchall()
        cursor.close()

        self.current_coauthors = [coauthor[0] for coauthor in coauthors]
        if self.current_coauthors:
            self.coauthors_label.config(text="\n".join(self.current_coauthors))
        else:
            self.coauthors_label.config(text="Нет соавторов")

    def create_entry(self):
        title = self.title_entry.get().strip()
        entry_type = self.type_combo.get()
        year = self.year_entry.get().strip()

        if not title or not entry_type or not year:
            messagebox.showwarning("Предупреждение", "Заполните все поля: Название, Тип, Год")
            return

        if not year.isdigit() or len(year) != 4:
            messagebox.showwarning("Предупреждение", "Год должен быть четырёхзначным числом")
            return

        safe_title = "".join(c if c.isalnum() or c in " -_" else "_" for c in title)
        file_name = f"{safe_title}.md"
        file_path = os.path.join(self.portfolio_dir, file_name)

        counter = 1
        while os.path.exists(file_path):
            file_name = f"{safe_title}_{counter}.md"
            file_path = os.path.join(self.portfolio_dir, file_name)
            counter += 1

        try:
            with open(file_path, 'w', encoding='utf-8') as f:
                f.write(f"# {title}\n\nОписание будет добавлено позже...")
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось создать файл: {e}")
            return

        cursor = self.db_connection.cursor()
        cursor.execute("""
            INSERT INTO entries (title, entry_type, file_path, year)
            VALUES (%s, %s, %s, %s) RETURNING id
        """, (title, entry_type, file_path, int(year)))
        entry_id = cursor.fetchone()[0]
        self.db_connection.commit()
        cursor.close()

        self.log_activity(entry_id, "CREATE")
        self.load_entries()
        self.clear_form()

        messagebox.showinfo("Успех", "Запись успешно создана")

    def save_entry(self):
        if not self.current_entry_id:
            messagebox.showwarning("Предупреждение", "Выберите запись для сохранения")
            return

        title = self.title_entry.get().strip()
        entry_type = self.type_combo.get()
        year = self.year_entry.get().strip()
        content = self.text_edit.get(1.0, tk.END).strip()

        if not title or not entry_type or not year:
            messagebox.showwarning("Предупреждение", "Заполните все поля: Название, Тип, Год")
            return

        cursor = self.db_connection.cursor()
        cursor.execute("SELECT file_path FROM entries WHERE id = %s", (self.current_entry_id,))
        file_path = cursor.fetchone()[0]
        cursor.close()

        try:
            with open(file_path, 'w', encoding='utf-8') as f:
                f.write(content)
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось сохранить файл: {e}")
            return

        cursor = self.db_connection.cursor()
        cursor.execute("""
            UPDATE entries 
            SET title = %s, entry_type = %s, year = %s, updated_at = CURRENT_TIMESTAMP
            WHERE id = %s
        """, (title, entry_type, int(year), self.current_entry_id))
        self.db_connection.commit()
        cursor.close()

        self.log_activity(self.current_entry_id, "UPDATE")
        self.load_entries()

        messagebox.showinfo("Успех", "Изменения сохранены")

    def delete_entry(self):
        if not self.current_entry_id:
            messagebox.showwarning("Предупреждение", "Выберите запись для удаления")
            return

        if not messagebox.askyesno("Подтверждение", "Удалить выбранную запись?"):
            return

        cursor = self.db_connection.cursor()
        cursor.execute("SELECT file_path FROM entries WHERE id = %s", (self.current_entry_id,))
        file_path = cursor.fetchone()[0]
        cursor.close()

        try:
            if os.path.exists(file_path):
                os.remove(file_path)
        except Exception as e:
            messagebox.showwarning("Предупреждение", f"Не удалось удалить файл: {e}")

        cursor = self.db_connection.cursor()
        cursor.execute("DELETE FROM entries WHERE id = %s", (self.current_entry_id,))
        self.db_connection.commit()
        cursor.close()

        self.clear_form()
        self.load_entries()
        messagebox.showinfo("Успех", "Запись удалена")

    def open_description(self):
        if not self.current_entry_id:
            messagebox.showwarning("Предупреждение", "Выберите запись")
            return

        cursor = self.db_connection.cursor()
        cursor.execute("SELECT file_path FROM entries WHERE id = %s", (self.current_entry_id,))
        file_path = cursor.fetchone()[0]
        cursor.close()

        if not os.path.exists(file_path):
            messagebox.showerror("Ошибка", "Файл не найден")
            return

        if platform.system() == "Windows":
            os.startfile(file_path)
        elif platform.system() == "Darwin":
            subprocess.run(["open", file_path])
        else:
            subprocess.run(["xdg-open", file_path])

    def add_coauthor(self):
        if not self.current_entry_id:
            messagebox.showwarning("Предупреждение", "Выберите запись")
            return

        name = self.coauthor_entry.get().strip()
        if not name:
            messagebox.showwarning("Предупреждение", "Введите имя соавтора")
            return

        cursor = self.db_connection.cursor()

        cursor.execute("SELECT id FROM coauthors WHERE name = %s", (name,))
        coauthor = cursor.fetchone()

        if coauthor:
            coauthor_id = coauthor[0]
        else:
            cursor.execute("INSERT INTO coauthors (name) VALUES (%s) RETURNING id", (name,))
            coauthor_id = cursor.fetchone()[0]

        cursor.execute("SELECT 1 FROM entry_coauthors WHERE entry_id = %s AND coauthor_id = %s",
                       (self.current_entry_id, coauthor_id))
        exists = cursor.fetchone()

        if not exists:
            cursor.execute("INSERT INTO entry_coauthors (entry_id, coauthor_id) VALUES (%s, %s)",
                           (self.current_entry_id, coauthor_id))

        self.db_connection.commit()
        cursor.close()

        self.coauthor_entry.delete(0, tk.END)
        self.load_coauthors(self.current_entry_id)

    def clear_form(self):
        self.current_entry_id = None
        self.title_entry.delete(0, tk.END)
        self.type_combo.set('')
        self.year_entry.delete(0, tk.END)
        self.text_edit.delete(1.0, tk.END)
        self.coauthor_entry.delete(0, tk.END)
        self.coauthors_label.config(text="Нет соавторов")
        self.current_coauthors = []

    def export_to_excel(self):
        if not self.current_entry_id:
            messagebox.showwarning("Предупреждение", "Выберите запись")
            return

        cursor = self.db_connection.cursor()
        cursor.execute("""
            SELECT title, entry_type, year, file_path, created_at, updated_at 
            FROM entries WHERE id = %s
        """, (self.current_entry_id,))
        entry = cursor.fetchone()
        cursor.close()

        if not entry:
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )

        if not file_path:
            return

        wb = Workbook()
        ws = wb.active
        ws.title = "Портфолио"

        ws.append(["Параметр", "Значение"])
        ws.append(["Название", entry[0]])
        ws.append(["Тип", entry[1]])
        ws.append(["Год", entry[2]])
        ws.append(["Дата создания", entry[4]])
        ws.append(["Дата обновления", entry[5]])
        ws.append(["Путь к файлу", entry[3]])

        cursor = self.db_connection.cursor()
        cursor.execute("""
            SELECT c.name FROM coauthors c
            JOIN entry_coauthors ec ON c.id = ec.coauthor_id
            WHERE ec.entry_id = %s
        """, (self.current_entry_id,))
        coauthors = cursor.fetchall()
        cursor.close()

        if coauthors:
            ws.append(["Соавторы", ", ".join([c[0] for c in coauthors])])

        wb.save(file_path)
        messagebox.showinfo("Успех", f"Данные экспортированы в {file_path}")

    def export_to_word(self):
        if not self.current_entry_id:
            messagebox.showwarning("Предупреждение", "Выберите запись")
            return

        cursor = self.db_connection.cursor()
        cursor.execute("""
            SELECT title, entry_type, year, file_path, created_at 
            FROM entries WHERE id = %s
        """, (self.current_entry_id,))
        entry = cursor.fetchone()
        cursor.close()

        if not entry:
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word documents", "*.docx"), ("All files", "*.*")]
        )

        if not file_path:
            return

        doc = Document()

        title = doc.add_heading('Запись портфолио', 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER

        doc.add_paragraph(f"Дата формирования: {datetime.now().strftime('%Y-%m-%d %H:%M')}")
        doc.add_paragraph()

        table = doc.add_table(rows=5, cols=2)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER

        table.cell(0, 0).text = "Название:"
        table.cell(0, 1).text = entry[0]
        table.cell(1, 0).text = "Тип:"
        table.cell(1, 1).text = entry[1]
        table.cell(2, 0).text = "Год:"
        table.cell(2, 1).text = str(entry[2])
        table.cell(3, 0).text = "Дата создания:"
        table.cell(3, 1).text = entry[4].strftime('%Y-%m-%d %H:%M') if entry[4] else ""
        table.cell(4, 0).text = "Путь к файлу:"
        table.cell(4, 1).text = entry[3]

        doc.add_heading('Соавторы', level=1)

        cursor = self.db_connection.cursor()
        cursor.execute("""
            SELECT c.name FROM coauthors c
            JOIN entry_coauthors ec ON c.id = ec.coauthor_id
            WHERE ec.entry_id = %s
        """, (self.current_entry_id,))
        coauthors = cursor.fetchall()
        cursor.close()

        if coauthors:
            for coauthor in coauthors:
                doc.add_paragraph(coauthor[0], style='List Bullet')
        else:
            doc.add_paragraph("Нет соавторов")

        for paragraph in doc.paragraphs:
            for run in paragraph.runs:
                run.font.name = 'Times New Roman'
                run.font.size = Pt(12)

        doc.save(file_path)
        messagebox.showinfo("Успех", f"Документ сохранён: {file_path}")

    def generate_report(self):
        cursor = self.db_connection.cursor()

        cursor.execute("SELECT entry_type, year FROM entries")
        entries = cursor.fetchall()

        cursor.execute("SELECT COUNT(DISTINCT name) FROM coauthors")
        unique_coauthors = cursor.fetchone()[0]

        one_year_ago = datetime.now() - timedelta(days=365)
        cursor.execute("""
            SELECT DATE_TRUNC('month', event_time) as month, 
                   COUNT(*) as activity_count 
            FROM activity_log 
            WHERE event_time >= %s 
            GROUP BY DATE_TRUNC('month', event_time)
            ORDER BY month
        """, (one_year_ago,))
        monthly_activity = cursor.fetchall()

        cursor.execute("""
            SELECT title, entry_type, year, created_at 
            FROM entries 
            ORDER BY created_at DESC 
            LIMIT 5
        """)
        recent_entries = cursor.fetchall()

        cursor.close()

        excel_path = os.path.join(self.reports_dir, "portfolio_report.xlsx")
        wb = Workbook()

        ws_stats = wb.active
        ws_stats.title = "Статистика"

        ws_stats.append(["Показатель", "Значение"])
        ws_stats.append(["Всего записей", len(entries)])

        type_counts = {}
        year_counts = {}
        for entry_type, year in entries:
            type_counts[entry_type] = type_counts.get(entry_type, 0) + 1
            year_counts[year] = year_counts.get(year, 0) + 1

        for entry_type, count in type_counts.items():
            ws_stats.append([f"Записей типа '{entry_type}'", count])

        ws_stats.append(["Уникальных соавторов", unique_coauthors])

        for month_data in monthly_activity:
            month_str = month_data[0].strftime("%Y-%m")
            ws_stats.append([f"Активность за {month_str}", month_data[1]])

        ws_charts = wb.create_sheet("Графики")

        years = sorted(year_counts.keys())
        counts = [year_counts.get(year, 0) for year in years]

        for i, year in enumerate(years, start=1):
            ws_charts.cell(row=i, column=1, value=year)
            ws_charts.cell(row=i, column=2, value=year_counts.get(year, 0))

        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = "Записи по годам"
        chart.x_axis.title = "Год"
        chart.y_axis.title = "Количество"

        data = Reference(ws_charts, min_col=2, min_row=1, max_row=len(years))
        cats = Reference(ws_charts, min_col=1, min_row=1, max_row=len(years))
        chart.add_data(data, titles_from_data=False)
        chart.set_categories(cats)

        ws_charts.add_chart(chart, "D2")

        plt.figure(figsize=(10, 6))
        plt.bar(years, counts)
        plt.xlabel("Год")
        plt.ylabel("Количество записей")
        plt.title("Распределение записей по годам")
        plt.tight_layout()

        chart_path = os.path.join(self.reports_dir, "chart.png")
        plt.savefig(chart_path, dpi=300)
        plt.close()

        img = XLImage(chart_path)
        ws_charts.add_image(img, "D20")

        wb.save(excel_path)

        word_path = os.path.join(self.reports_dir, "portfolio_report.docx")
        doc = Document()

        title = doc.add_heading('Аналитический отчёт по портфолио', 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER

        doc.add_paragraph(f"Дата формирования: {datetime.now().strftime('%d.%m.%Y %H:%M')}")
        doc.add_paragraph()

        doc.add_heading('Ключевые показатели', level=1)

        table_data = [
            ["Всего записей", len(entries)],
            ["Уникальных соавторов", unique_coauthors],
        ]

        for entry_type, count in type_counts.items():
            table_data.append([f"Записей типа '{entry_type}'", count])

        table = doc.add_table(rows=len(table_data), cols=2)
        for i, row_data in enumerate(table_data):
            table.cell(i, 0).text = row_data[0]
            table.cell(i, 1).text = str(row_data[1])

        table.alignment = WD_TABLE_ALIGNMENT.CENTER

        doc.add_heading('Визуализация данных', level=1)
        doc.add_picture(chart_path, width=Inches(6))

        doc.add_heading('Последние 5 записей', level=1)

        recent_table = doc.add_table(rows=len(recent_entries) + 1, cols=4)
        header_cells = recent_table.rows[0].cells
        header_cells[0].text = "Название"
        header_cells[1].text = "Тип"
        header_cells[2].text = "Год"
        header_cells[3].text = "Дата создания"

        for i, entry in enumerate(recent_entries, start=1):
            row_cells = recent_table.rows[i].cells
            row_cells[0].text = entry[0]
            row_cells[1].text = entry[1]
            row_cells[2].text = str(entry[2])
            row_cells[3].text = entry[3].strftime('%d.%m.%Y') if entry[3] else ""

        recent_table.alignment = WD_TABLE_ALIGNMENT.CENTER

        for paragraph in doc.paragraphs:
            for run in paragraph.runs:
                run.font.name = 'Times New Roman'
                run.font.size = Pt(12)

        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        for run in paragraph.runs:
                            run.font.name = 'Times New Roman'
                            run.font.size = Pt(12)

        doc.save(word_path)

        if os.path.exists(chart_path):
            os.remove(chart_path)

        messagebox.showinfo("Успех", f"Отчёт сформирован:\nExcel: {excel_path}\nWord: {word_path}")


if __name__ == "__main__":
    root = tk.Tk()
    app = PortfolioApp(root)
    root.mainloop()