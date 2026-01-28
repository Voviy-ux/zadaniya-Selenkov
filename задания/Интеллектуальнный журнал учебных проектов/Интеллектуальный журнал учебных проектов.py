import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import psycopg2
from psycopg2.extras import DictCursor
import os
import markdown
from datetime import datetime, timedelta
import subprocess
import sys
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.drawing.image import Image as XLImage
import matplotlib.pyplot as plt
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
import matplotlib

matplotlib.use('Agg')


class Database:
    def __init__(self):
        try:
            self.conn = psycopg2.connect(
                host="localhost",
                port="5432",
                dbname="student_projects",
                user="Databases",
                password="1111",
            )
            self.cursor = self.conn.cursor(cursor_factory=DictCursor)
            self.create_tables()
        except psycopg2.OperationalError as e:
            messagebox.showerror("Ошибка подключения",
                                 f"Не удалось подключиться к базе данных:\n{str(e)}\n\n"
                                 f"Проверьте:\n"
                                 f"1. Запущен ли PostgreSQL\n"
                                 f"2. Существует ли база данных 'student_projects'\n"
                                 f"3. Правильность логина/пароля\n"
                                 f"4. Разрешены ли подключения в pg_hba.conf")
            raise e
        except Exception as e:
            messagebox.showerror("Ошибка", f"Неизвестная ошибка: {str(e)}")
            raise e

    def create_tables(self):
        queries = [
            """
            CREATE TABLE IF NOT EXISTS projects (
                id SERIAL PRIMARY KEY,
                title VARCHAR NOT NULL,
                file_path VARCHAR UNIQUE NOT NULL,
                created_at TIMESTAMP DEFAULT NOW(),
                updated_at TIMESTAMP DEFAULT NOW(),
                discipline VARCHAR,
                status VARCHAR
            )
            """,
            """
            CREATE TABLE IF NOT EXISTS technologies (
                id SERIAL PRIMARY KEY,
                name VARCHAR UNIQUE NOT NULL
            )
            """,
            """
            CREATE TABLE IF NOT EXISTS project_technologies (
                project_id INT REFERENCES projects(id) ON DELETE CASCADE,
                technology_id INT REFERENCES technologies(id) ON DELETE CASCADE,
                PRIMARY KEY (project_id, technology_id)
            )
            """,
            """
            CREATE TABLE IF NOT EXISTS activity_log (
                id SERIAL PRIMARY KEY,
                project_id INT REFERENCES projects(id) ON DELETE CASCADE,
                event_type VARCHAR,
                event_time TIMESTAMP DEFAULT NOW()
            )
            """
        ]
        for query in queries:
            try:
                self.cursor.execute(query)
            except Exception as e:
                print(f"Ошибка при создании таблицы: {e}")
        self.conn.commit()

    def add_project(self, title, discipline, status, file_path):
        try:
            self.cursor.execute(
                "INSERT INTO projects (title, discipline, status, file_path) VALUES (%s, %s, %s, %s) RETURNING id",
                (title, discipline, status, file_path)
            )
            project_id = self.cursor.fetchone()['id']
            self.cursor.execute(
                "INSERT INTO activity_log (project_id, event_type) VALUES (%s, %s)",
                (project_id, 'CREATE')
            )
            self.conn.commit()
            return project_id
        except Exception as e:
            self.conn.rollback()
            raise e

    def update_project(self, project_id, title, discipline, status):
        try:
            self.cursor.execute(
                "UPDATE projects SET title=%s, discipline=%s, status=%s, updated_at=NOW() WHERE id=%s",
                (title, discipline, status, project_id)
            )
            self.cursor.execute(
                "INSERT INTO activity_log (project_id, event_type) VALUES (%s, %s)",
                (project_id, 'UPDATE')
            )
            self.conn.commit()
        except Exception as e:
            self.conn.rollback()
            raise e

    def delete_project(self, project_id):
        try:
            self.cursor.execute("DELETE FROM projects WHERE id=%s", (project_id,))
            self.conn.commit()
        except Exception as e:
            self.conn.rollback()
            raise e

    def get_all_projects(self):
        try:
            self.cursor.execute("SELECT * FROM projects ORDER BY created_at DESC")
            return self.cursor.fetchall()
        except Exception as e:
            print(f"Ошибка при получении проектов: {e}")
            return []

    def get_project(self, project_id):
        try:
            self.cursor.execute("SELECT * FROM projects WHERE id=%s", (project_id,))
            return self.cursor.fetchone()
        except Exception as e:
            print(f"Ошибка при получении проекта: {e}")
            return None

    def add_technology(self, name):
        try:
            self.cursor.execute("INSERT INTO technologies (name) VALUES (%s) RETURNING id", (name,))
            self.conn.commit()
            return self.cursor.fetchone()['id']
        except psycopg2.IntegrityError:
            self.conn.rollback()
            self.cursor.execute("SELECT id FROM technologies WHERE name=%s", (name,))
            result = self.cursor.fetchone()
            return result['id'] if result else None
        except Exception as e:
            self.conn.rollback()
            raise e

    def add_technology_to_project(self, project_id, technology_id):
        try:
            self.cursor.execute(
                "INSERT INTO project_technologies (project_id, technology_id) VALUES (%s, %s)",
                (project_id, technology_id)
            )
            self.conn.commit()
        except psycopg2.IntegrityError:
            self.conn.rollback()
        except Exception as e:
            self.conn.rollback()
            raise e

    def get_project_technologies(self, project_id):
        try:
            self.cursor.execute("""
                SELECT t.name FROM technologies t
                JOIN project_technologies pt ON t.id = pt.technology_id
                WHERE pt.project_id = %s
            """, (project_id,))
            return [row['name'] for row in self.cursor.fetchall()]
        except Exception as e:
            print(f"Ошибка при получении технологий: {e}")
            return []

    def get_activity_stats(self, days):
        try:
            self.cursor.execute("""
                SELECT event_type, COUNT(*) as count FROM activity_log
                WHERE event_time >= NOW() - INTERVAL '%s days'
                GROUP BY event_type
            """, (days,))
            return {row['event_type']: row['count'] for row in self.cursor.fetchall()}
        except Exception as e:
            print(f"Ошибка при получении статистики активности: {e}")
            return {}

    def get_projects_by_discipline(self):
        try:
            self.cursor.execute("SELECT discipline, COUNT(*) as count FROM projects GROUP BY discipline")
            return {row['discipline']: row['count'] for row in self.cursor.fetchall()}
        except Exception as e:
            print(f"Ошибка при получении проектов по дисциплинам: {e}")
            return {}

    def get_projects_by_status(self):
        try:
            self.cursor.execute("SELECT status, COUNT(*) as count FROM projects GROUP BY status")
            return {row['status']: row['count'] for row in self.cursor.fetchall()}
        except Exception as e:
            print(f"Ошибка при получении проектов по статусам: {e}")
            return {}

    def get_top_technologies(self, limit=5):
        try:
            self.cursor.execute("""
                SELECT t.name, COUNT(*) as count FROM technologies t
                JOIN project_technologies pt ON t.id = pt.technology_id
                GROUP BY t.name ORDER BY count DESC LIMIT %s
            """, (limit,))
            return {row['name']: row['count'] for row in self.cursor.fetchall()}
        except Exception as e:
            print(f"Ошибка при получении топ технологий: {e}")
            return {}

    def get_recent_projects(self, limit=5):
        try:
            self.cursor.execute("SELECT title, discipline, status FROM projects ORDER BY created_at DESC LIMIT %s",
                                (limit,))
            return self.cursor.fetchall()
        except Exception as e:
            print(f"Ошибка при получении последних проектов: {e}")
            return []

    def __del__(self):
        if hasattr(self, 'cursor'):
            self.cursor.close()
        if hasattr(self, 'conn'):
            self.conn.close()


class App:
    def __init__(self, root):
        self.root = root
        self.root.title("Интеллектуальный журнал учебных проектов")
        self.root.geometry("1200x800")

        try:
            self.db = Database()
        except:
            self.root.destroy()
            return

        self.current_project_id = None
        self.projects_md_dir = "projects_md"
        self.reports_dir = "reports"

        if not os.path.exists(self.projects_md_dir):
            os.makedirs(self.projects_md_dir)
        if not os.path.exists(self.reports_dir):
            os.makedirs(self.reports_dir)

        self.setup_ui()
        self.load_projects()

    def setup_ui(self):
        main_frame = ttk.Frame(self.root)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        control_frame = ttk.LabelFrame(main_frame, text="Панель управления")
        control_frame.pack(fill=tk.X, pady=(0, 10))

        ttk.Label(control_frame, text="Название проекта:").grid(row=0, column=0, padx=5, pady=5)
        self.title_entry = ttk.Entry(control_frame, width=30)
        self.title_entry.grid(row=0, column=1, padx=5, pady=5)

        ttk.Label(control_frame, text="Дисциплина:").grid(row=0, column=2, padx=5, pady=5)
        self.discipline_entry = ttk.Entry(control_frame, width=20)
        self.discipline_entry.grid(row=0, column=3, padx=5, pady=5)

        ttk.Label(control_frame, text="Статус:").grid(row=0, column=4, padx=5, pady=5)
        self.status_combobox = ttk.Combobox(control_frame, values=["В работе", "Завершён", "Приостановлен"], width=15)
        self.status_combobox.grid(row=0, column=5, padx=5, pady=5)
        self.status_combobox.set("В работе")

        button_frame = ttk.Frame(control_frame)
        button_frame.grid(row=0, column=6, padx=20)

        ttk.Button(button_frame, text="Создать", command=self.create_project).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="Сохранить", command=self.save_project).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="Удалить", command=self.delete_project).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="Открыть описание", command=self.open_description).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="Экспорт в Excel", command=self.export_to_excel).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="Экспорт в Word", command=self.export_to_word).pack(side=tk.LEFT, padx=2)

        paned = ttk.PanedWindow(main_frame, orient=tk.HORIZONTAL)
        paned.pack(fill=tk.BOTH, expand=True)

        left_frame = ttk.Frame(paned)
        right_frame = ttk.Frame(paned)

        paned.add(left_frame, weight=1)
        paned.add(right_frame, weight=2)

        projects_frame = ttk.LabelFrame(left_frame, text="Список проектов")
        projects_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        columns = ("Название", "Дисциплина", "Статус", "Дата создания", "Дата обновления")
        self.tree = ttk.Treeview(projects_frame, columns=columns, show="headings", height=15)

        for col in columns:
            self.tree.heading(col, text=col, command=lambda c=col: self.sort_treeview(c, False))
            self.tree.column(col, width=100)

        scrollbar = ttk.Scrollbar(projects_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)

        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.bind("<<TreeviewSelect>>", self.on_project_select)

        tech_frame = ttk.LabelFrame(left_frame, text="Технологии проекта")
        tech_frame.pack(fill=tk.BOTH, expand=True)

        self.tech_listbox = tk.Listbox(tech_frame, height=6)
        self.tech_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 5))

        tech_input_frame = ttk.Frame(tech_frame)
        tech_input_frame.pack(side=tk.RIGHT, fill=tk.Y)

        ttk.Label(tech_input_frame, text="Новая технология:").pack(pady=(0, 5))
        self.tech_entry = ttk.Entry(tech_input_frame, width=15)
        self.tech_entry.pack(pady=(0, 5))
        ttk.Button(tech_input_frame, text="Добавить", command=self.add_technology).pack()

        edit_frame = ttk.LabelFrame(right_frame, text="Описание проекта (Markdown)")
        edit_frame.pack(fill=tk.BOTH, expand=True)

        hint_frame = ttk.Frame(edit_frame)
        hint_frame.pack(fill=tk.X, pady=(0, 5))
        ttk.Label(hint_frame, text="Подсказки: **жирный**, *курсив*, # Заголовок, - список").pack()

        self.text_area = tk.Text(edit_frame, wrap=tk.WORD, font=("Consolas", 10))
        scrollbar_text = ttk.Scrollbar(edit_frame, orient=tk.VERTICAL, command=self.text_area.yview)
        self.text_area.configure(yscrollcommand=scrollbar_text.set)

        self.text_area.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar_text.pack(side=tk.RIGHT, fill=tk.Y)

        notebook = ttk.Notebook(right_frame)
        notebook.pack(fill=tk.BOTH, expand=True, pady=(10, 0))

        analytics_frame = ttk.Frame(notebook)
        notebook.add(analytics_frame, text="Аналитика и отчётность")

        ttk.Button(analytics_frame, text="Сформировать отчёт", command=self.generate_report).pack(pady=20)

    def sort_treeview(self, col, reverse):
        data = [(self.tree.set(child, col), child) for child in self.tree.get_children('')]
        data.sort(reverse=reverse)

        for index, (_, child) in enumerate(data):
            self.tree.move(child, '', index)

        self.tree.heading(col, command=lambda: self.sort_treeview(col, not reverse))

    def load_projects(self):
        for item in self.tree.get_children():
            self.tree.delete(item)

        projects = self.db.get_all_projects()
        for project in projects:
            self.tree.insert("", tk.END, values=(
                project['title'],
                project['discipline'],
                project['status'],
                project['created_at'].strftime("%Y-%m-%d %H:%M"),
                project['updated_at'].strftime("%Y-%m-%d %H:%M")
            ), iid=project['id'])

    def create_project(self):
        title = self.title_entry.get().strip()
        discipline = self.discipline_entry.get().strip()
        status = self.status_combobox.get()

        if not title or not discipline:
            messagebox.showwarning("Ошибка", "Заполните название и дисциплину")
            return

        file_name = f"{title.replace(' ', '_')}.md"
        file_path = os.path.join(self.projects_md_dir, file_name)

        if os.path.exists(file_path):
            messagebox.showwarning("Ошибка", "Файл с таким именем уже существует")
            return

        try:
            with open(file_path, 'w', encoding='utf-8') as f:
                f.write(f"# {title}\n\n")

            project_id = self.db.add_project(title, discipline, status, file_path)
            self.load_projects()
            self.clear_form()
            messagebox.showinfo("Успех", "Проект создан")
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось создать проект: {str(e)}")

    def save_project(self):
        if not self.current_project_id:
            messagebox.showwarning("Ошибка", "Выберите проект")
            return

        title = self.title_entry.get().strip()
        discipline = self.discipline_entry.get().strip()
        status = self.status_combobox.get()

        if not title or not discipline:
            messagebox.showwarning("Ошибка", "Заполните название и дисциплину")
            return

        project = self.db.get_project(self.current_project_id)
        if not project:
            messagebox.showerror("Ошибка", "Проект не найден")
            return

        old_file_path = project['file_path']
        new_file_name = f"{title.replace(' ', '_')}.md"
        new_file_path = os.path.join(self.projects_md_dir, new_file_name)

        if old_file_path != new_file_path and os.path.exists(new_file_path):
            messagebox.showwarning("Ошибка", "Файл с таким именем уже существует")
            return

        try:
            content = self.text_area.get("1.0", tk.END)
            with open(new_file_path, 'w', encoding='utf-8') as f:
                f.write(content)

            if old_file_path != new_file_path:
                if os.path.exists(old_file_path):
                    os.remove(old_file_path)
                self.db.cursor.execute(
                    "UPDATE projects SET file_path=%s WHERE id=%s",
                    (new_file_path, self.current_project_id)
                )
                self.db.conn.commit()

            self.db.update_project(self.current_project_id, title, discipline, status)
            self.load_projects()
            messagebox.showinfo("Успех", "Проект сохранён")
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось сохранить проект: {str(e)}")

    def delete_project(self):
        if not self.current_project_id:
            return

        if messagebox.askyesno("Подтверждение", "Удалить проект?"):
            project = self.db.get_project(self.current_project_id)
            if project:
                try:
                    if os.path.exists(project['file_path']):
                        os.remove(project['file_path'])
                except Exception as e:
                    print(f"Ошибка при удалении файла: {e}")

            try:
                self.db.delete_project(self.current_project_id)
                self.clear_form()
                self.load_projects()
                messagebox.showinfo("Успех", "Проект удалён")
            except Exception as e:
                messagebox.showerror("Ошибка", f"Не удалось удалить проект: {str(e)}")

    def open_description(self):
        if not self.current_project_id:
            return

        project = self.db.get_project(self.current_project_id)
        if not project:
            return

        if os.path.exists(project['file_path']):
            try:
                if sys.platform == "win32":
                    os.startfile(project['file_path'])
                elif sys.platform == "darwin":
                    subprocess.call(["open", project['file_path']])
                else:
                    subprocess.call(["xdg-open", project['file_path']])

                self.db.cursor.execute(
                    "INSERT INTO activity_log (project_id, event_type) VALUES (%s, %s)",
                    (self.current_project_id, 'VIEW')
                )
                self.db.conn.commit()
            except Exception as e:
                messagebox.showerror("Ошибка", f"Не удалось открыть файл: {str(e)}")
        else:
            messagebox.showwarning("Файл не найден", "Файл с описанием проекта не найден")

    def add_technology(self):
        if not self.current_project_id:
            messagebox.showwarning("Ошибка", "Выберите проект")
            return

        tech_name = self.tech_entry.get().strip()
        if not tech_name:
            return

        try:
            tech_id = self.db.add_technology(tech_name)
            if tech_id:
                self.db.add_technology_to_project(self.current_project_id, tech_id)
                self.update_tech_list()
                self.tech_entry.delete(0, tk.END)
            else:
                messagebox.showerror("Ошибка", "Не удалось добавить технологию")
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось добавить технологию: {str(e)}")

    def on_project_select(self, event):
        selection = self.tree.selection()
        if not selection:
            return

        self.current_project_id = int(selection[0])
        project = self.db.get_project(self.current_project_id)

        if not project:
            return

        self.title_entry.delete(0, tk.END)
        self.title_entry.insert(0, project['title'])

        self.discipline_entry.delete(0, tk.END)
        self.discipline_entry.insert(0, project['discipline'])

        self.status_combobox.set(project['status'])

        try:
            with open(project['file_path'], 'r', encoding='utf-8') as f:
                content = f.read()
            self.text_area.delete("1.0", tk.END)
            self.text_area.insert("1.0", content)
        except:
            self.text_area.delete("1.0", tk.END)

        self.update_tech_list()

    def update_tech_list(self):
        self.tech_listbox.delete(0, tk.END)
        if self.current_project_id:
            technologies = self.db.get_project_technologies(self.current_project_id)
            for tech in technologies:
                self.tech_listbox.insert(tk.END, tech)

    def clear_form(self):
        self.current_project_id = None
        self.title_entry.delete(0, tk.END)
        self.discipline_entry.delete(0, tk.END)
        self.status_combobox.set("В работе")
        self.text_area.delete("1.0", tk.END)
        self.tech_listbox.delete(0, tk.END)
        self.tech_entry.delete(0, tk.END)

    def generate_report(self):
        try:
            excel_path = os.path.join(self.reports_dir, "projects_report.xlsx")
            word_path = os.path.join(self.reports_dir, "projects_report.docx")

            self.create_excel_report(excel_path)
            self.create_word_report(word_path, excel_path)

            messagebox.showinfo("Успех", f"Отчёты созданы:\n{excel_path}\n{word_path}")
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось создать отчёты: {str(e)}")

    def create_excel_report(self, path):
        wb = Workbook()

        ws_stats = wb.active
        ws_stats.title = "Статистика"

        stats_data = [
            ["Метрика", "Значение"],
            ["Всего проектов", len(self.db.get_all_projects())]
        ]

        discipline_stats = self.db.get_projects_by_discipline()
        for discipline, count in discipline_stats.items():
            stats_data.append([f"Проектов по дисциплине '{discipline}'", count])

        status_stats = self.db.get_projects_by_status()
        for status, count in status_stats.items():
            stats_data.append([f"Проектов со статусом '{status}'", count])

        activity_7 = self.db.get_activity_stats(7)
        for event_type, count in activity_7.items():
            stats_data.append([f"Действий '{event_type}' за 7 дней", count])

        activity_30 = self.db.get_activity_stats(30)
        for event_type, count in activity_30.items():
            stats_data.append([f"Действий '{event_type}' за 30 дней", count])

        top_tech = self.db.get_top_technologies(5)
        for tech, count in top_tech.items():
            stats_data.append([f"Использований технологии '{tech}'", count])

        for row in stats_data:
            ws_stats.append(row)

        for col in ws_stats.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws_stats.column_dimensions[column].width = adjusted_width

        ws_charts = wb.create_sheet("Графики")

        if status_stats:
            chart1 = BarChart()
            chart1.type = "col"
            chart1.style = 10
            chart1.title = "Распределение проектов по статусам"
            chart1.y_axis.title = 'Количество'
            chart1.x_axis.title = 'Статус'

            data = Reference(ws_stats, min_col=2, min_row=3, max_row=3 + len(status_stats) - 1)
            cats = Reference(ws_stats, min_col=1, min_row=3, max_row=3 + len(status_stats) - 1)
            chart1.add_data(data, titles_from_data=False)
            chart1.set_categories(cats)
            ws_charts.add_chart(chart1, "A1")

        if discipline_stats:
            chart2 = BarChart()
            chart2.type = "col"
            chart2.style = 10
            chart2.title = "Распределение проектов по дисциплинам"
            chart2.y_axis.title = 'Количество'
            chart2.x_axis.title = 'Дисциплина'

            start_row = 3 + len(status_stats)
            data = Reference(ws_stats, min_col=2, min_row=start_row, max_row=start_row + len(discipline_stats) - 1)
            cats = Reference(ws_stats, min_col=1, min_row=start_row, max_row=start_row + len(discipline_stats) - 1)
            chart2.add_data(data, titles_from_data=False)
            chart2.set_categories(cats)
            ws_charts.add_chart(chart2, "A20")

        chart_path = os.path.join(self.reports_dir, "chart.png")
        if status_stats:
            plt.figure(figsize=(10, 6))
            plt.bar(status_stats.keys(), status_stats.values())
            plt.title("Распределение проектов по статусам")
            plt.xlabel("Статус")
            plt.ylabel("Количество")
            plt.tight_layout()
            plt.savefig(chart_path, dpi=100)
            plt.close()

            img = XLImage(chart_path)
            ws_charts.add_image(img, "A40")

        wb.save(path)

    def create_word_report(self, word_path, excel_path):
        doc = Document()

        title = doc.add_heading('Отчёт по учебным проектам', 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER

        date_str = datetime.now().strftime("%d.%m.%Y %H:%M")
        doc.add_paragraph(f"Дата формирования: {date_str}").alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.add_page_break()

        doc.add_heading('Ключевые показатели', level=1)

        table = doc.add_table(rows=1, cols=2)
        table.style = 'LightShading-Accent1'
        table.alignment = WD_TABLE_ALIGNMENT.CENTER

        hdr_cells = table.rows[0].cells
        hdr_cells[0].text = 'Показатель'
        hdr_cells[1].text = 'Значение'

        all_projects = self.db.get_all_projects()
        row_cells = table.add_row().cells
        row_cells[0].text = 'Всего проектов'
        row_cells[1].text = str(len(all_projects))

        discipline_stats = self.db.get_projects_by_discipline()
        for discipline, count in discipline_stats.items():
            row_cells = table.add_row().cells
            row_cells[0].text = f'Проекты по дисциплине "{discipline}"'
            row_cells[1].text = str(count)

        status_stats = self.db.get_projects_by_status()
        for status, count in status_stats.items():
            row_cells = table.add_row().cells
            row_cells[0].text = f'Проекты со статусом "{status}"'
            row_cells[1].text = str(count)

        activity_7 = self.db.get_activity_stats(7)
        for event_type, count in activity_7.items():
            row_cells = table.add_row().cells
            row_cells[0].text = f'Действия "{event_type}" (7 дней)'
            row_cells[1].text = str(count)

        doc.add_paragraph()

        doc.add_heading('Визуализация данных', level=1)
        doc.add_paragraph('Распределение проектов по статусам:')

        chart_path = os.path.join(self.reports_dir, "chart.png")
        if os.path.exists(chart_path):
            try:
                doc.add_picture(chart_path, width=Inches(6))
            except:
                doc.add_paragraph("График недоступен")

        doc.add_page_break()

        doc.add_heading('Последние проекты', level=1)

        recent_projects = self.db.get_recent_projects(5)
        if recent_projects:
            table2 = doc.add_table(rows=1, cols=3)
            table2.style = 'LightGrid-Accent1'
            table2.alignment = WD_TABLE_ALIGNMENT.CENTER

            hdr_cells = table2.rows[0].cells
            hdr_cells[0].text = 'Название'
            hdr_cells[1].text = 'Дисциплина'
            hdr_cells[2].text = 'Статус'

            for project in recent_projects:
                row_cells = table2.add_row().cells
                row_cells[0].text = project['title']
                row_cells[1].text = project['discipline']
                row_cells[2].text = project['status']
        else:
            doc.add_paragraph("Нет доступных проектов")

        for paragraph in doc.paragraphs:
            for run in paragraph.runs:
                run.font.name = 'Times New Roman'
                run.font.size = Pt(12)

        doc.save(word_path)

    def export_to_excel(self):
        if not self.current_project_id:
            messagebox.showwarning("Ошибка", "Выберите проект")
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )

        if file_path:
            try:
                wb = Workbook()
                ws = wb.active
                ws.title = "Проект"

                project = self.db.get_project(self.current_project_id)
                if not project:
                    messagebox.showerror("Ошибка", "Проект не найден")
                    return

                technologies = self.db.get_project_technologies(self.current_project_id)

                data = [
                    ["Название проекта:", project['title']],
                    ["Дисциплина:", project['discipline']],
                    ["Статус:", project['status']],
                    ["Дата создания:", project['created_at'].strftime("%Y-%m-%d %H:%M")],
                    ["Дата обновления:", project['updated_at'].strftime("%Y-%m-%d %H:%M")],
                    ["Технологии:", ", ".join(technologies)],
                    ["Описание:", ""]
                ]

                for row in data:
                    ws.append(row)

                try:
                    with open(project['file_path'], 'r', encoding='utf-8') as f:
                        content = f.read()
                    ws.append(["", ""])
                    ws.append(["Содержание:", ""])
                    lines = content.split('\n')
                    for line in lines:
                        ws.append(["", line])
                except:
                    ws.append(["", "Описание недоступно"])

                for col in ws.columns:
                    max_length = 0
                    column = col[0].column_letter
                    for cell in col:
                        try:
                            if len(str(cell.value)) > max_length:
                                max_length = len(str(cell.value))
                        except:
                            pass
                    adjusted_width = min(max_length + 2, 50)
                    ws.column_dimensions[column].width = adjusted_width

                wb.save(file_path)
                messagebox.showinfo("Успех", f"Файл сохранён: {file_path}")
            except Exception as e:
                messagebox.showerror("Ошибка", f"Не удалось экспортировать в Excel: {str(e)}")

    def export_to_word(self):
        if not self.current_project_id:
            messagebox.showwarning("Ошибка", "Выберите проект")
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word files", "*.docx"), ("All files", "*.*")]
        )

        if file_path:
            try:
                doc = Document()

                project = self.db.get_project(self.current_project_id)
                if not project:
                    messagebox.showerror("Ошибка", "Проект не найден")
                    return

                technologies = self.db.get_project_technologies(self.current_project_id)

                title = doc.add_heading(project['title'], 0)
                title.alignment = WD_ALIGN_PARAGRAPH.CENTER

                doc.add_heading('Основная информация', level=1)

                info_table = doc.add_table(rows=5, cols=2)
                info_table.style = 'LightShading-Accent1'

                rows = [
                    ("Дисциплина:", project['discipline']),
                    ("Статус:", project['status']),
                    ("Дата создания:", project['created_at'].strftime("%Y-%m-%d %H:%M")),
                    ("Дата обновления:", project['updated_at'].strftime("%Y-%m-%d %H:%M")),
                    ("Используемые технологии:", ", ".join(technologies))
                ]

                for i, (key, value) in enumerate(rows):
                    info_table.rows[i].cells[0].text = key
                    info_table.rows[i].cells[1].text = value

                doc.add_heading('Описание проекта', level=1)

                try:
                    with open(project['file_path'], 'r', encoding='utf-8') as f:
                        content = f.read()
                    doc.add_paragraph(content)
                except:
                    doc.add_paragraph("Описание недоступно")

                for paragraph in doc.paragraphs:
                    for run in paragraph.runs:
                        run.font.name = 'Times New Roman'
                        run.font.size = Pt(12)

                doc.save(file_path)
                messagebox.showinfo("Успех", f"Файл сохранён: {file_path}")
            except Exception as e:
                messagebox.showerror("Ошибка", f"Не удалось экспортировать в Word: {str(e)}")


if __name__ == "__main__":
    root = tk.Tk()
    app = App(root)
    root.mainloop()