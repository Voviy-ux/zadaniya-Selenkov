import tkinter as tk
from tkinter import ttk, messagebox
import sqlite3
from datetime import datetime
import json
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH


class AcademicTracker:
    def __init__(self, root):
        self.root = root
        self.root.title("Трекер академического роста")
        self.root.geometry("900x700")

        self.conn = sqlite3.connect('../../academic_tracker.db', check_same_thread=False)
        self.create_tables()

        self.specialty = "Информационные системы"
        self.competencies = self.load_competencies()

        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill='both', expand=True, padx=10, pady=10)

        self.create_portfolio_tab()
        self.create_research_map_tab()
        self.create_achievements_tab()
        self.create_competencies_tab()
        self.create_goals_tab()
        self.create_settings_tab()

        self.check_achievements()

    def create_tables(self):
        cursor = self.conn.cursor()

        cursor.execute('''
            CREATE TABLE IF NOT EXISTS записи (
                id INTEGER PRIMARY KEY,
                название TEXT NOT NULL,
                тип TEXT NOT NULL,
                дата TEXT NOT NULL,
                описание TEXT,
                соавторы TEXT
            )
        ''')

        cursor.execute('''
            CREATE TABLE IF NOT EXISTS ключевые_слова (
                id INTEGER PRIMARY KEY,
                слово TEXT UNIQUE
            )
        ''')

        cursor.execute('''
            CREATE TABLE IF NOT EXISTS записи_ключевые_слова (
                id_записи INTEGER,
                id_слова INTEGER,
                FOREIGN KEY (id_записи) REFERENCES записи(id),
                FOREIGN KEY (id_слова) REFERENCES ключевые_слова(id)
            )
        ''')

        cursor.execute('''
            CREATE TABLE IF NOT EXISTS достижения (
                id INTEGER PRIMARY KEY,
                название TEXT UNIQUE,
                описание TEXT,
                получено INTEGER DEFAULT 0
            )
        ''')

        cursor.execute('''
            CREATE TABLE IF NOT EXISTS компетенции (
                id INTEGER PRIMARY KEY,
                название TEXT,
                категория TEXT
            )
        ''')

        cursor.execute('''
            CREATE TABLE IF NOT EXISTS записи_компетенции (
                id_записи INTEGER,
                id_компетенции INTEGER,
                уровень INTEGER,
                FOREIGN KEY (id_записи) REFERENCES записи(id),
                FOREIGN KEY (id_компетенции) REFERENCES компетенции(id)
            )
        ''')


        cursor.execute('''
            CREATE TABLE IF NOT EXISTS цели (
                id INTEGER PRIMARY KEY,
                описание TEXT,
                текущее INTEGER DEFAULT 0,
                целевое INTEGER
            )
        ''')

        initial_achievements = [
            ('Первый шаг', 'Создана первая запись'),
            ('Командный игрок', 'Три и более записи с соавторами'),
            ('Разносторонний', 'Записи минимум трёх разных типов'),
            ('Плодотворный год', 'Три и более записи за один календарный год'),
            ('Словобог', 'Суммарный объём описаний превысил 5000 символов')
        ]

        for name, desc in initial_achievements:
            cursor.execute('INSERT OR IGNORE INTO достижения (название, описание) VALUES (?, ?)', (name, desc))

        self.conn.commit()

    def load_competencies(self):
        try:
            with open('../../личный трекер.json', 'r', encoding='utf-8') as f:
                data = json.load(f)
                return data.get(self.specialty, [])
        except FileNotFoundError:
            default_competencies = {
                "Информационные системы": [
                    {"название": "Программирование", "категория": "Технические навыки"},
                    {"название": "Базы данных", "категория": "Технические навыки"},
                    {"название": "Проектирование систем", "категория": "Проектные навыки"},
                    {"название": "Презентация результатов", "категория": "Мягкие навыки"},
                    {"название": "Командная работа", "категория": "Мягкие навыки"},
                    {"название": "Анализ требований", "категория": "Проектные навыки"},
                    {"название": "Тестирование ПО", "категория": "Технические навыки"},
                    {"название": "Документирование", "категория": "Мягкие навыки"}
                ]
            }
            with open('../../competencies.json', 'w', encoding='utf-8') as f:
                json.dump(default_competencies, f, ensure_ascii=False, indent=2)
            return default_competencies.get(self.specialty, [])
        except:
            return []

    def create_settings_tab(self):
        self.settings_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.settings_frame, text='Настройки')

        ttk.Label(self.settings_frame, text='Выберите специальность:').pack(pady=10)

        self.specialty_var = tk.StringVar(value=self.specialty)
        self.specialty_combo = ttk.Combobox(self.settings_frame,
                                            textvariable=self.specialty_var,
                                            values=["Информационные системы", "Программная инженерия",
                                                    "Кибербезопасность",
                                                    "Data Science", "Веб-разработка", "Мобильная разработка",
                                                    "Искусственный интеллект"])
        self.specialty_combo.pack(pady=5)

        ttk.Button(self.settings_frame,
                   text='Сохранить настройки',
                   command=self.save_settings).pack(pady=20)

        ttk.Button(self.settings_frame,
                   text='Экспорт в Word',
                   command=self.generate_report).pack(pady=10)

    def save_settings(self):
        self.specialty = self.specialty_var.get()
        self.competencies = self.load_competencies()
        self.update_competency_suggestions()
        self.update_competencies()
        messagebox.showinfo("Успех", "Настройки сохранены")

    def create_portfolio_tab(self):
        self.portfolio_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.portfolio_frame, text='Портфолио')

        main_frame = ttk.Frame(self.portfolio_frame)
        main_frame.pack(fill='both', expand=True, padx=10, pady=10)

        left_frame = ttk.Frame(main_frame)
        left_frame.grid(row=0, column=0, sticky='nsew', padx=5)

        right_frame = ttk.Frame(main_frame)
        right_frame.grid(row=0, column=1, sticky='nsew', padx=5)

        main_frame.columnconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(0, weight=1)

        ttk.Label(left_frame, text='Название:').grid(row=0, column=0, sticky='w', padx=5, pady=5)
        self.title_entry = ttk.Entry(left_frame, width=40)
        self.title_entry.grid(row=0, column=1, padx=5, pady=5, sticky='ew')

        ttk.Label(left_frame, text='Тип:').grid(row=1, column=0, sticky='w', padx=5, pady=5)
        self.type_combo = ttk.Combobox(left_frame,
                                       values=['Проект', 'Публикация', 'Конференция', 'Практика', 'Грант'],
                                       width=38)
        self.type_combo.grid(row=1, column=1, padx=5, pady=5, sticky='ew')

        ttk.Label(left_frame, text='Дата (ГГГГ-ММ-ДД):').grid(row=2, column=0, sticky='w', padx=5, pady=5)
        self.date_entry = ttk.Entry(left_frame, width=40)
        self.date_entry.grid(row=2, column=1, padx=5, pady=5, sticky='ew')
        self.date_entry.insert(0, datetime.now().strftime('%Y-%m-%d'))

        ttk.Label(left_frame, text='Описание:').grid(row=3, column=0, sticky='nw', padx=5, pady=5)
        self.description_text = tk.Text(left_frame, width=40, height=8)
        self.description_text.grid(row=3, column=1, padx=5, pady=5, sticky='ew')

        ttk.Label(left_frame, text='Соавторы (через запятую):').grid(row=4, column=0, sticky='w', padx=5, pady=5)
        self.authors_entry = ttk.Entry(left_frame, width=40)
        self.authors_entry.grid(row=4, column=1, padx=5, pady=5, sticky='ew')

        ttk.Label(left_frame, text='Ключевые слова (до 5):').grid(row=5, column=0, sticky='w', padx=5, pady=5)
        self.keywords_frame = ttk.Frame(left_frame)
        self.keywords_frame.grid(row=5, column=1, padx=5, pady=5, sticky='ew')

        self.keyword_entries = []
        for i in range(5):
            entry = ttk.Combobox(self.keywords_frame, width=15)
            entry.grid(row=0, column=i, padx=2)
            self.keyword_entries.append(entry)

        self.update_keyword_suggestions()

        ttk.Label(left_frame, text='Компетенции (1-3):').grid(row=6, column=0, sticky='w', padx=5, pady=5)
        self.competencies_frame = ttk.Frame(left_frame)
        self.competencies_frame.grid(row=6, column=1, padx=5, pady=5, sticky='ew')

        self.competency_vars = []
        self.level_vars = []

        for i in range(3):
            comp_frame = ttk.Frame(self.competencies_frame)
            comp_frame.grid(row=i, column=0, sticky='w', pady=2)

            comp_var = tk.StringVar()
            level_var = tk.IntVar(value=1)

            ttk.Label(comp_frame, text=f'{i + 1}.').grid(row=0, column=0, padx=2)
            comp_combo = ttk.Combobox(comp_frame, textvariable=comp_var, width=25)
            comp_combo.grid(row=0, column=1, padx=2)

            ttk.Label(comp_frame, text='Уровень:').grid(row=0, column=2, padx=2)
            level_combo = ttk.Combobox(comp_frame, textvariable=level_var, values=[1, 2, 3, 4, 5], width=5)
            level_combo.grid(row=0, column=3, padx=2)

            self.competency_vars.append(comp_var)
            self.level_vars.append(level_var)

        self.update_competency_suggestions()

        ttk.Button(left_frame, text='Добавить запись', command=self.add_entry).grid(row=7, column=0, columnspan=2,
                                                                                    pady=10)

        self.entries_tree = ttk.Treeview(right_frame, columns=('ID', 'Название', 'Тип', 'Дата'), show='headings')

        scrollbar = ttk.Scrollbar(right_frame, orient="vertical", command=self.entries_tree.yview)
        self.entries_tree.configure(yscrollcommand=scrollbar.set)

        self.entries_tree.grid(row=0, column=0, sticky='nsew')
        scrollbar.grid(row=0, column=1, sticky='ns')

        right_frame.rowconfigure(0, weight=1)
        right_frame.columnconfigure(0, weight=1)

        for col in ('ID', 'Название', 'Тип', 'Дата'):
            self.entries_tree.heading(col, text=col)
            if col == 'ID':
                self.entries_tree.column(col, width=50)
            else:
                self.entries_tree.column(col, width=150)

        self.load_entries()

    def update_keyword_suggestions(self):
        cursor = self.conn.cursor()
        cursor.execute('SELECT слово FROM ключевые_слова ORDER BY слово')
        keywords = [row[0] for row in cursor.fetchall()]

        for entry in self.keyword_entries:
            entry['values'] = keywords

    def update_competency_suggestions(self):
        suggestions = [comp['название'] for comp in self.competencies]
        for var in self.competency_vars:
            widget = self.get_widget_by_var(var)
            if widget:
                widget['values'] = suggestions

    def get_widget_by_var(self, var):
        for child in self.competencies_frame.winfo_children():
            for widget in child.winfo_children():
                if isinstance(widget, ttk.Combobox) and widget.cget('textvariable') == str(var):
                    return widget
        return None

    def add_entry(self):
        title = self.title_entry.get()
        entry_type = self.type_combo.get()
        date = self.date_entry.get()
        description = self.description_text.get("1.0", tk.END).strip()
        authors = self.authors_entry.get()

        if not all([title, entry_type, date]):
            messagebox.showerror("Ошибка", "Заполните обязательные поля: название, тип, дата")
            return

        cursor = self.conn.cursor()
        cursor.execute('''
            INSERT INTO записи (название, тип, дата, описание, соавторы)
            VALUES (?, ?, ?, ?, ?)
        ''', (title, entry_type, date, description, authors))

        entry_id = cursor.lastrowid

        keywords = []
        for entry in self.keyword_entries:
            keyword = entry.get().strip()
            if keyword:
                keywords.append(keyword)

        for keyword in keywords[:5]:
            if keyword:
                cursor.execute('INSERT OR IGNORE INTO ключевые_слова (слово) VALUES (?)', (keyword,))
                cursor.execute('SELECT id FROM ключевые_слова WHERE слово = ?', (keyword,))
                keyword_id = cursor.fetchone()[0]
                cursor.execute('INSERT INTO записи_ключевые_слова (id_записи, id_слова) VALUES (?, ?)',
                               (entry_id, keyword_id))

        competencies_added = 0
        for i in range(3):
            comp_name = self.competency_vars[i].get()
            level = self.level_vars[i].get()

            if comp_name and level:
                competencies_added += 1
                if competencies_added > 3:
                    continue

                comp_id = None
                for comp in self.competencies:
                    if comp['название'] == comp_name:
                        cursor.execute('INSERT OR IGNORE INTO компетенции (название, категория) VALUES (?, ?)',
                                       (comp_name, comp['категория']))
                        cursor.execute('SELECT id FROM компетенции WHERE название = ?', (comp_name,))
                        result = cursor.fetchone()
                        if result:
                            comp_id = result[0]
                        break

                if comp_id:
                    cursor.execute('''
                        INSERT INTO записи_компетенции (id_записи, id_компетенции, уровень)
                        VALUES (?, ?, ?)
                    ''', (entry_id, comp_id, level))

        self.conn.commit()

        self.clear_form()
        self.load_entries()
        self.check_achievements()
        self.update_keyword_suggestions()
        self.update_research_map()
        self.update_competencies()
        self.update_goals()

        messagebox.showinfo("Успех", "Запись добавлена")

    def clear_form(self):
        self.title_entry.delete(0, tk.END)
        self.type_combo.set('')
        self.date_entry.delete(0, tk.END)
        self.date_entry.insert(0, datetime.now().strftime('%Y-%m-%d'))
        self.description_text.delete("1.0", tk.END)
        self.authors_entry.delete(0, tk.END)

        for entry in self.keyword_entries:
            entry.set('')

        for var in self.competency_vars:
            var.set('')

        for var in self.level_vars:
            var.set(1)

    def load_entries(self):
        for item in self.entries_tree.get_children():
            self.entries_tree.delete(item)

        cursor = self.conn.cursor()
        cursor.execute('SELECT id, название, тип, дата FROM записи ORDER BY дата DESC')

        for row in cursor.fetchall():
            self.entries_tree.insert('', tk.END, values=row)

    def create_research_map_tab(self):
        self.map_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.map_frame, text='Исследовательская карта')

        self.map_text = tk.Text(self.map_frame, wrap=tk.WORD, width=80, height=30)
        scrollbar = ttk.Scrollbar(self.map_frame, command=self.map_text.yview)
        self.map_text.configure(yscrollcommand=scrollbar.set)

        self.map_text.pack(side='left', fill='both', expand=True, padx=10, pady=10)
        scrollbar.pack(side='right', fill='y')

        self.update_research_map()

    def update_research_map(self):
        cursor = self.conn.cursor()

        cursor.execute('''
            SELECT кс.слово, COUNT(зкс.id_слова) as количество
            FROM ключевые_слова кс
            LEFT JOIN записи_ключевые_слова зкс ON кс.id = зкс.id_слова
            GROUP BY кс.слово
            HAVING количество > 0
            ORDER BY количество DESC
        ''')

        keywords = cursor.fetchall()

        cursor.execute('''
            SELECT з.соавторы
            FROM записи з
            WHERE з.соавторы IS NOT NULL AND з.соавторы != ''
        ''')

        authors_dict = {}
        for row in cursor.fetchall():
            authors = [a.strip() for a in row[0].split(',') if a.strip()]
            for author in authors:
                authors_dict[author] = authors_dict.get(author, 0) + 1

        result = "════════════════════════════════════════\n"
        result += "       ИССЛЕДОВАТЕЛЬСКАЯ КАРТА\n"
        result += "════════════════════════════════════════\n\n"

        result += "КЛЮЧЕВЫЕ СЛОВА:\n"
        result += "────────────────\n"
        if keywords:
            for word, count in keywords:
                if word and count > 0:
                    result += f"• {word}: {count} записи\n"
        else:
            result += "Нет данных\n"

        result += "\nСОАВТОРЫ:\n"
        result += "──────────\n"
        if authors_dict:
            for author, count in sorted(authors_dict.items(), key=lambda x: x[1], reverse=True):
                if count == 1:
                    result += f"• {author}: {count} работа\n"
                else:
                    result += f"• {author}: {count} работ\n"
        else:
            result += "Нет данных\n"

        self.map_text.delete(1.0, tk.END)
        self.map_text.insert(1.0, result)

    def create_achievements_tab(self):
        self.achievements_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.achievements_frame, text='Достижения')

        self.achievements_text = tk.Text(self.achievements_frame, wrap=tk.WORD, width=80, height=30)
        scrollbar = ttk.Scrollbar(self.achievements_frame, command=self.achievements_text.yview)
        self.achievements_text.configure(yscrollcommand=scrollbar.set)

        self.achievements_text.pack(side='left', fill='both', expand=True, padx=10, pady=10)
        scrollbar.pack(side='right', fill='y')

        self.update_achievements()

    def check_achievements(self):
        cursor = self.conn.cursor()

        cursor.execute('SELECT COUNT(*) FROM записи')
        total_entries = cursor.fetchone()[0]

        if total_entries >= 1:
            cursor.execute("UPDATE достижения SET получено = 1 WHERE название = 'Первый шаг'")

        cursor.execute('''
            SELECT COUNT(*) FROM записи 
            WHERE соавторы IS NOT NULL AND соавторы != ''
        ''')
        team_entries = cursor.fetchone()[0]

        if team_entries >= 3:
            cursor.execute("UPDATE достижения SET получено = 1 WHERE название = 'Командный игрок'")

        cursor.execute('SELECT COUNT(DISTINCT тип) FROM записи')
        distinct_types = cursor.fetchone()[0]

        if distinct_types >= 3:
            cursor.execute("UPDATE достижения SET получено = 1 WHERE название = 'Разносторонний'")

        cursor.execute('''
            SELECT strftime('%Y', дата) as год, COUNT(*) as количество
            FROM записи
            GROUP BY год
        ''')

        for year, count in cursor.fetchall():
            if count >= 3:
                cursor.execute("UPDATE достижения SET получено = 1 WHERE название = 'Плодотворный год'")
                break

        cursor.execute('SELECT SUM(LENGTH(описание)) FROM записи')
        total_chars = cursor.fetchone()[0] or 0

        if total_chars > 5000:
            cursor.execute("UPDATE достижения SET получено = 1 WHERE название = 'Словобог'")

        self.conn.commit()
        self.update_achievements()

    def update_achievements(self):
        cursor = self.conn.cursor()
        cursor.execute('SELECT название, описание, получено FROM достижения ORDER BY получено DESC, название')

        self.achievements_text.delete(1.0, tk.END)

        result = "════════════════════════════════════════\n"
        result += "           ДОСТИЖЕНИЯ\n"
        result += "════════════════════════════════════════\n\n"

        for name, desc, obtained in cursor.fetchall():
            if obtained:
                result += f"✓ {name}\n"
                result += f"  {desc}\n\n"
            else:
                result += f"○ {name}\n"
                result += f"  {desc}\n\n"

        self.achievements_text.insert(1.0, result)

    def create_competencies_tab(self):
        self.comp_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.comp_frame, text='Компетенции')

        main_frame = ttk.Frame(self.comp_frame)
        main_frame.pack(fill='both', expand=True, padx=10, pady=10)

        self.comp_text = tk.Text(main_frame, wrap=tk.WORD, height=20)
        scrollbar = ttk.Scrollbar(main_frame, command=self.comp_text.yview)
        self.comp_text.configure(yscrollcommand=scrollbar.set)

        self.comp_text.grid(row=0, column=0, sticky='nsew', padx=(0, 5))
        scrollbar.grid(row=0, column=1, sticky='ns')

        main_frame.columnconfigure(0, weight=1)
        main_frame.rowconfigure(0, weight=1)

        button_frame = ttk.Frame(self.comp_frame)
        button_frame.pack(fill='x', padx=10, pady=5)

        ttk.Button(button_frame, text='Обновить', command=self.update_competencies).pack(side='left', padx=5)
        ttk.Button(button_frame, text='Сформировать отчёт', command=self.generate_report).pack(side='left', padx=5)

        self.update_competencies()

    def update_competencies(self):
        cursor = self.conn.cursor()

        cursor.execute('''
            SELECT к.название, к.категория, AVG(зк.уровень), COUNT(зк.id_компетенции)
            FROM компетенции к
            LEFT JOIN записи_компетенции зк ON к.id = зк.id_компетенции
            GROUP BY к.id, к.название, к.категория
            ORDER BY к.категория, к.название
        ''')

        self.comp_text.delete(1.0, tk.END)

        weak_zones = []
        result = "════════════════════════════════════════\n"
        result += "          МОИ КОМПЕТЕНЦИИ\n"
        result += "════════════════════════════════════════\n\n"

        current_category = ""
        for name, category, avg_level, count in cursor.fetchall():
            if name:
                if category != current_category:
                    result += f"\n{category.upper()}:\n"
                    result += "─" * len(category) + "\n"
                    current_category = category

                if avg_level:
                    avg_level = round(avg_level, 1)
                    level_str = "★" * int(avg_level) + "☆" * (5 - int(avg_level))
                    result += f"• {name}: {avg_level} {level_str} ({count} оценок)\n"

                    if avg_level < 3:
                        weak_zones.append((name, avg_level))
                else:
                    result += f"• {name}: нет оценок\n"

        result += "\n════════════════════════════════════════\n"
        result += "          СЛАБЫЕ ЗОНЫ\n"
        result += "════════════════════════════════════════\n"

        if weak_zones:
            for zone, level in weak_zones:
                result += f"\n• {zone} (уровень: {level})\n"
        else:
            result += "\nПоздравляем! У вас нет слабых зон.\n"

        result += "\n════════════════════════════════════════\n"
        result += "        РЕКОМЕНДАЦИИ\n"
        result += "════════════════════════════════════════\n"

        if weak_zones:
            for zone, level in weak_zones:
                if "презентация" in zone.lower():
                    result += f"\n• Вы почти не развиваете компетенцию \"{zone}\". "
                    result += "Рекомендуем выступить на студенческой конференции или подготовить доклад.\n"
                elif "баз" in zone.lower() or "бд" in zone.lower():
                    result += f"\n• Для развития компетенции \"{zone}\" "
                    result += "рекомендуется выполнить проект с использованием СУБД или пройти курс по базам данных.\n"
                elif "команд" in zone.lower():
                    result += f"\n• Для улучшения компетенции \"{zone}\" "
                    result += "участвуйте в групповых проектах и хакатонах.\n"
                elif "программир" in zone.lower():
                    result += f"\n• Развивайте компетенцию \"{zone}\" "
                    result += "через решение задач на CodeWars, LeetCode или участие в open-source проектах.\n"
                else:
                    result += f"\n• Обратите внимание на развитие компетенции \"{zone}\". "
                    result += "Рассмотрите возможность прохождения специализированных курсов.\n"
        else:
            result += "\nВсе ваши компетенции развиты хорошо. Продолжайте в том же духе!\n"

        self.comp_text.insert(1.0, result)

    def create_goals_tab(self):
        self.goals_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.goals_frame, text='Цели')

        main_frame = ttk.Frame(self.goals_frame)
        main_frame.pack(fill='both', expand=True, padx=10, pady=10)

        left_frame = ttk.Frame(main_frame)
        left_frame.grid(row=0, column=0, sticky='nsew', padx=5)

        right_frame = ttk.Frame(main_frame)
        right_frame.grid(row=0, column=1, sticky='nsew', padx=5)

        main_frame.columnconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=2)
        main_frame.rowconfigure(0, weight=1)

        form_frame = ttk.LabelFrame(left_frame, text='Добавить/редактировать цель')
        form_frame.pack(fill='x', padx=5, pady=5)

        ttk.Label(form_frame, text='Описание цели:').grid(row=0, column=0, sticky='w', padx=5, pady=5)
        self.new_goal_entry = ttk.Entry(form_frame, width=30)
        self.new_goal_entry.grid(row=0, column=1, padx=5, pady=5, sticky='ew')

        ttk.Label(form_frame, text='Целевое значение:').grid(row=1, column=0, sticky='w', padx=5, pady=5)
        self.goal_target_entry = ttk.Entry(form_frame, width=10)
        self.goal_target_entry.grid(row=1, column=1, padx=5, pady=5, sticky='w')

        ttk.Label(form_frame, text='Выполнено:').grid(row=2, column=0, sticky='w', padx=5, pady=5)
        self.goal_current_entry = ttk.Entry(form_frame, width=10)
        self.goal_current_entry.grid(row=2, column=1, padx=5, pady=5, sticky='w')
        self.goal_current_entry.insert(0, '0')

        self.current_goal_id = None

        button_frame = ttk.Frame(form_frame)
        button_frame.grid(row=3, column=0, columnspan=2, pady=10)

        ttk.Button(button_frame, text='Добавить цель', command=self.add_goal).pack(side='left', padx=2)
        ttk.Button(button_frame, text='Обновить цель', command=self.update_selected_goal).pack(side='left', padx=2)
        ttk.Button(button_frame, text='Удалить цель', command=self.delete_selected_goal).pack(side='left', padx=2)

        list_frame = ttk.LabelFrame(right_frame, text='Список целей')
        list_frame.pack(fill='both', expand=True, padx=5, pady=5)

        tree_frame = ttk.Frame(list_frame)
        tree_frame.pack(fill='both', expand=True, padx=5, pady=5)

        self.goals_tree = ttk.Treeview(tree_frame, columns=('ID', 'Описание', 'Выполнено', 'Целевое', 'Прогресс'),
                                       show='headings', height=10)

        scrollbar = ttk.Scrollbar(tree_frame, orient="vertical", command=self.goals_tree.yview)
        self.goals_tree.configure(yscrollcommand=scrollbar.set)

        self.goals_tree.grid(row=0, column=0, sticky='nsew')
        scrollbar.grid(row=0, column=1, sticky='ns')

        tree_frame.columnconfigure(0, weight=1)
        tree_frame.rowconfigure(0, weight=1)

        columns = [
            ('ID', 50),
            ('Описание', 200),
            ('Выполнено', 80),
            ('Целевое', 80),
            ('Прогресс', 100)
        ]

        for col, width in columns:
            self.goals_tree.heading(col, text=col)
            self.goals_tree.column(col, width=width)

        control_frame = ttk.Frame(list_frame)
        control_frame.pack(fill='x', padx=5, pady=5)

        ttk.Button(control_frame, text='Обновить список', command=self.update_goals_tree).pack(side='left', padx=2)

        self.goals_tree.bind('<<TreeviewSelect>>', self.on_goal_select)

        progress_frame = ttk.LabelFrame(left_frame, text='Прогресс по целям')
        progress_frame.pack(fill='both', expand=True, padx=5, pady=5)

        self.goals_text = tk.Text(progress_frame, wrap=tk.WORD, width=40, height=15)
        scrollbar2 = ttk.Scrollbar(progress_frame, command=self.goals_text.yview)
        self.goals_text.configure(yscrollcommand=scrollbar2.set)

        self.goals_text.pack(side='left', fill='both', expand=True)
        scrollbar2.pack(side='right', fill='y')

        self.update_goals_tree()
        self.update_goals_text()

    def on_goal_select(self, event):
        """Обработчик выбора цели в дереве"""
        selection = self.goals_tree.selection()
        if selection:
            item = self.goals_tree.item(selection[0])
            values = item['values']
            if values:
                self.current_goal_id = values[0]
                self.new_goal_entry.delete(0, tk.END)
                self.new_goal_entry.insert(0, values[1])
                self.goal_current_entry.delete(0, tk.END)
                self.goal_current_entry.insert(0, str(values[2]))
                self.goal_target_entry.delete(0, tk.END)
                self.goal_target_entry.insert(0, str(values[3]))

    def add_goal(self):
        """Добавление новой цели"""
        description = self.new_goal_entry.get()
        current_str = self.goal_current_entry.get()
        target_str = self.goal_target_entry.get()

        if not description:
            messagebox.showerror("Ошибка", "Введите описание цели")
            return

        if not current_str.isdigit():
            messagebox.showerror("Ошибка", "Значение 'Выполнено' должно быть числом")
            return

        if not target_str.isdigit():
            messagebox.showerror("Ошибка", "Целевое значение должно быть числом")
            return

        current = int(current_str)
        target = int(target_str)

        if current > target:
            messagebox.showwarning("Предупреждение", "Выполненных задач не может быть больше целевого значения")
            current = target

        cursor = self.conn.cursor()
        cursor.execute('INSERT INTO цели (описание, текущее, целевое) VALUES (?, ?, ?)',
                       (description, current, target))
        self.conn.commit()

        self.clear_goal_form()
        self.update_goals_tree()
        self.update_goals_text()

        messagebox.showinfo("Успех", "Цель добавлена")

    def update_selected_goal(self):
        """Обновление выбранной цели"""
        if not self.current_goal_id:
            messagebox.showerror("Ошибка", "Выберите цель для редактирования")
            return

        description = self.new_goal_entry.get()
        current_str = self.goal_current_entry.get()
        target_str = self.goal_target_entry.get()

        if not description:
            messagebox.showerror("Ошибка", "Введите описание цели")
            return

        if not current_str.isdigit():
            messagebox.showerror("Ошибка", "Значение 'Выполнено' должно быть числом")
            return

        if not target_str.isdigit():
            messagebox.showerror("Ошибка", "Целевое значение должно быть числом")
            return

        current = int(current_str)
        target = int(target_str)

        if current > target:
            messagebox.showwarning("Предупреждение", "Выполненных задач не может быть больше целевого значения")
            current = target

        cursor = self.conn.cursor()
        cursor.execute('UPDATE цели SET описание = ?, текущее = ?, целевое = ? WHERE id = ?',
                       (description, current, target, self.current_goal_id))
        self.conn.commit()

        self.clear_goal_form()
        self.update_goals_tree()
        self.update_goals_text()

        messagebox.showinfo("Успех", "Цель обновлена")

    def delete_selected_goal(self):
        """Удаление выбранной цели"""
        selection = self.goals_tree.selection()
        if not selection:
            messagebox.showerror("Ошибка", "Выберите цель для удаления")
            return

        if messagebox.askyesno("Подтверждение", "Вы уверены, что хотите удалить выбранную цель?"):
            item = self.goals_tree.item(selection[0])
            goal_id = item['values'][0]

            cursor = self.conn.cursor()
            cursor.execute('DELETE FROM цели WHERE id = ?', (goal_id,))
            self.conn.commit()

            self.clear_goal_form()
            self.update_goals_tree()
            self.update_goals_text()

            messagebox.showinfo("Успех", "Цель удалена")

    def clear_goal_form(self):
        """Очистка формы ввода цели"""
        self.current_goal_id = None
        self.new_goal_entry.delete(0, tk.END)
        self.goal_current_entry.delete(0, tk.END)
        self.goal_current_entry.insert(0, '0')
        self.goal_target_entry.delete(0, tk.END)

    def update_goals_tree(self):
        """Обновление дерева целей"""
        for item in self.goals_tree.get_children():
            self.goals_tree.delete(item)

        cursor = self.conn.cursor()
        cursor.execute('SELECT id, описание, текущее, целевое FROM цели ORDER BY id')
        goals = cursor.fetchall()

        for goal_id, desc, current, target in goals:
            progress = 0
            if target > 0:
                progress = int((current / target) * 100)

            self.goals_tree.insert('', tk.END, values=(goal_id, desc, current, target, f"{progress}%"))

    def update_goals_text(self):
        """Обновление текстового отображения прогресса"""
        cursor = self.conn.cursor()
        cursor.execute('SELECT описание, текущее, целевое FROM цели ORDER BY id')

        self.goals_text.delete(1.0, tk.END)

        result = "════════════════════════════════════════\n"
        result += "           ПРОГРЕСС ПО ЦЕЛЯМ\n"
        result += "════════════════════════════════════════\n\n"

        goals = cursor.fetchall()
        if not goals:
            result += "Цели пока не установлены. Добавьте первую цель!\n"
        else:
            total_goals = len(goals)
            total_completed = 0
            total_target = 0

            for desc, current, target in goals:
                progress = int((current / target) * 100) if target > 0 else 0
                progress_bar = "█" * (progress // 10) + "░" * (10 - (progress // 10))

                result += f"Цель: {desc}\n"
                result += f"Выполнено: {current} из {target} ({progress}%)\n"
                result += f"[{progress_bar}]\n\n"

                total_completed += current
                total_target += target

            # Общая статистика
            result += "════════════════════════════════════════\n"
            result += "          ОБЩАЯ СТАТИСТИКА\n"
            result += "════════════════════════════════════════\n\n"

            if total_target > 0:
                total_progress = int((total_completed / total_target) * 100)
                total_progress_bar = "█" * (total_progress // 10) + "░" * (10 - (total_progress // 10))

                result += f"Всего целей: {total_goals}\n"
                result += f"Выполнено задач: {total_completed} из {total_target}\n"
                result += f"Общий прогресс: {total_progress}%\n"
                result += f"[{total_progress_bar}]\n"
            else:
                result += "Нет активных целей\n"

        self.goals_text.insert(1.0, result)
        self.conn.commit()

    def generate_report(self):
        try:
            doc = Document()

            title = doc.add_heading('ОТЧЁТ ПО АКАДЕМИЧЕСКОМУ РОСТУ', 0)
            title.alignment = WD_ALIGN_PARAGRAPH.CENTER

            doc.add_paragraph(f'Дата формирования: {datetime.now().strftime("%d.%m.%Y %H:%M")}')
            doc.add_paragraph(f'Специальность: {self.specialty}')
            doc.add_paragraph()

            doc.add_heading('1. ЗАПИСИ ПОРТФОЛИО', level=1)

            cursor = self.conn.cursor()
            cursor.execute('''
                SELECT название, тип, дата, описание, соавторы 
                FROM записи 
                ORDER BY дата DESC
            ''')

            records = cursor.fetchall()
            if records:
                doc.add_paragraph(f'Всего записей: {len(records)}')
                doc.add_paragraph()

                for title_text, type_text, date_text, desc, authors in records:
                    doc.add_heading(title_text, level=2)

                    p = doc.add_paragraph()
                    p.add_run('Тип: ').bold = True
                    p.add_run(type_text)

                    p = doc.add_paragraph()
                    p.add_run('Дата: ').bold = True
                    p.add_run(date_text)

                    if authors and authors.strip():
                        p = doc.add_paragraph()
                        p.add_run('Соавторы: ').bold = True
                        p.add_run(authors)

                    if desc and desc.strip():
                        p = doc.add_paragraph()
                        p.add_run('Описание: ').bold = True
                        p.add_run(desc)

                    doc.add_paragraph()
            else:
                doc.add_paragraph('Записи отсутствуют')
                doc.add_paragraph()

            doc.add_heading('2. ИССЛЕДОВАТЕЛЬСКАЯ КАРТА', level=1)

            cursor.execute('''
                SELECT кс.слово, COUNT(зкс.id_слова) as количество
                FROM ключевые_слова кс
                LEFT JOIN записи_ключевые_слова зкс ON кс.id = зкс.id_слова
                GROUP BY кс.слово
                HAVING количество > 0
                ORDER BY количество DESC
            ''')

            keywords = cursor.fetchall()

            cursor.execute('''
                SELECT з.соавторы
                FROM записи з
                WHERE з.соавторы IS NOT NULL AND з.соавторы != ''
            ''')

            authors_dict = {}
            for row in cursor.fetchall():
                authors = [a.strip() for a in row[0].split(',') if a.strip()]
                for author in authors:
                    authors_dict[author] = authors_dict.get(author, 0) + 1

            doc.add_heading('Ключевые слова:', level=2)
            if keywords:
                for word, count in keywords:
                    if word and count > 0:
                        p = doc.add_paragraph(style='ListBullet')
                        p.add_run(f'{word}: {count} записи')
            else:
                doc.add_paragraph('Нет данных')

            doc.add_heading('Соавторы:', level=2)
            if authors_dict:
                for author, count in sorted(authors_dict.items(), key=lambda x: x[1], reverse=True):
                    p = doc.add_paragraph(style='ListBullet')
                    if count == 1:
                        p.add_run(f'{author}: {count} работа')
                    else:
                        p.add_run(f'{author}: {count} работ')
            else:
                doc.add_paragraph('Нет данных')

            doc.add_paragraph()

            doc.add_heading('3. ПРОФИЛЬ КОМПЕТЕНЦИЙ', level=1)

            cursor.execute('''
                SELECT к.название, к.категория, AVG(зк.уровень), COUNT(зк.id_компетенции)
                FROM компетенции к
                LEFT JOIN записи_компетенции зк ON к.id = зк.id_компетенции
                GROUP BY к.id, к.название, к.категория
                ORDER BY к.категория, к.название
            ''')

            competencies_data = cursor.fetchall()

            current_category = ""
            for name, category, avg_level, count in competencies_data:
                if name:
                    if category != current_category:
                        doc.add_heading(category.upper(), level=2)
                        current_category = category

                    if avg_level:
                        avg_level = round(avg_level, 1)
                        p = doc.add_paragraph(style='ListBullet')
                        p.add_run(f'{name}: {avg_level}/5.0 ({count} оценок)')
                    else:
                        p = doc.add_paragraph(style='ListBullet')
                        p.add_run(f'{name}: нет оценок')

            doc.add_paragraph()

            doc.add_heading('4. СЛАБЫЕ ЗОНЫ И РЕКОМЕНДАЦИИ', level=1)

            weak_zones = []
            for name, category, avg_level, count in competencies_data:
                if avg_level and avg_level < 3:
                    weak_zones.append((name, avg_level))

            if weak_zones:
                doc.add_heading('Слабые зоны:', level=2)
                for zone, level in weak_zones:
                    p = doc.add_paragraph(style='ListBullet')
                    p.add_run(f'{zone} (уровень: {level}/5.0)')

                doc.add_heading('Рекомендации:', level=2)
                for zone, level in weak_zones:
                    p = doc.add_paragraph()
                    if "презентация" in zone.lower():
                        p.add_run(f'• Для компетенции "{zone}": ').bold = True
                        p.add_run('Рекомендуем выступить на студенческой конференции или подготовить доклад.')
                    elif "баз" in zone.lower() or "бд" in zone.lower():
                        p.add_run(f'• Для компетенции "{zone}": ').bold = True
                        p.add_run(
                            'Рекомендуется выполнить проект с использованием СУБД или пройти курс по базам данных.')
                    elif "команд" in zone.lower():
                        p.add_run(f'• Для компетенции "{zone}": ').bold = True
                        p.add_run('Участвуйте в групповых проектах и хакатонах.')
                    elif "программир" in zone.lower():
                        p.add_run(f'• Для компетенции "{zone}": ').bold = True
                        p.add_run(
                            'Развивайте через решение задач на CodeWars, LeetCode или участие в open-source проектах.')
                    else:
                        p.add_run(f'• Для компетенции "{zone}": ').bold = True
                        p.add_run('Рассмотрите возможность прохождения специализированных курсов.')
            else:
                doc.add_paragraph('Поздравляем! У вас нет слабых зон. Все компетенции развиты хорошо.')

            doc.add_paragraph()

            doc.add_heading('5. ДОСТИЖЕНИЯ', level=1)

            cursor.execute('SELECT название, описание FROM достижения WHERE получено = 1')
            achievements = cursor.fetchall()

            if achievements:
                for name, desc in achievements:
                    p = doc.add_paragraph(style='ListBullet')
                    p.add_run(name).bold = True
                    p.add_run(f': {desc}')
            else:
                doc.add_paragraph('Достижения пока не получены')

            doc.add_paragraph()

            doc.add_heading('6. ЦЕЛИ НА СЕМЕСТР', level=1)

            cursor.execute('SELECT описание, текущее, целевое FROM цели')
            goals = cursor.fetchall()

            if goals:
                for desc, current, target in goals:
                    progress = int((current / target) * 100) if target > 0 else 0
                    p = doc.add_paragraph(style='ListBullet')
                    p.add_run(f'{desc}: {current} из {target} ({progress}%)')
            else:
                doc.add_paragraph('Цели не установлены')

            filename = f'Отчет_академический_рост_{datetime.now().strftime("%Y%m%d_%H%M%S")}.docx'
            doc.save(filename)

            messagebox.showinfo("Успех", f"Отчёт успешно сохранён как:\n{filename}")

        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось создать отчёт:\n{str(e)}")


if __name__ == "__main__":
    root = tk.Tk()
    app = AcademicTracker(root)
    root.mainloop()