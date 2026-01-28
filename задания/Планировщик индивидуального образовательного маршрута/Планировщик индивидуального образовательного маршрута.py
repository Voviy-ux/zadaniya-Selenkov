import sqlite3
import json
from tkinter import *
from tkinter import ttk, messagebox
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH


class EducationalPlanner:
    def __init__(self, root):
        self.root = root
        self.root.title("Планировщик индивидуального образовательного маршрута")
        self.root.geometry("900x700")

        self.conn = None
        self.setup_database()
        self.create_ui()

    def setup_database(self):
        self.conn = sqlite3.connect('../../planner.db', check_same_thread=False)
        cursor = self.conn.cursor()

        cursor.execute('''
            CREATE TABLE IF NOT EXISTS цели (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                название TEXT NOT NULL UNIQUE,
                тип TEXT NOT NULL,
                статус TEXT NOT NULL,
                план_дата TEXT,
                факт_дата TEXT,
                описание TEXT
            )
        ''')

        cursor.execute('''
            CREATE TABLE IF NOT EXISTS навыки (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                название TEXT NOT NULL
            )
        ''')

        cursor.execute('''
            CREATE TABLE IF NOT EXISTS цель_навыки (
                цель_id INTEGER,
                навык_id INTEGER,
                FOREIGN KEY (цель_id) REFERENCES цели (id),
                FOREIGN KEY (навык_id) REFERENCES навыки (id)
            )
        ''')

        cursor.execute('''
            CREATE TABLE IF NOT EXISTS компетенция (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                название TEXT NOT NULL,
                категория TEXT
            )
        ''')

        cursor.execute('''
            CREATE TABLE IF NOT EXISTS цель_компетенции (
                цель_id INTEGER,
                компетенция_id INTEGER,
                уровень INTEGER CHECK (уровень >= 1 AND уровень <= 5),
                FOREIGN KEY (цель_id) REFERENCES цели (id),
                FOREIGN KEY (компетенция_id) REFERENCES компетенция (id)
            )
        ''')

        cursor.execute('''
            CREATE TABLE IF NOT EXISTS достижения (
                код TEXT PRIMARY KEY,
                название TEXT NOT NULL,
                описание TEXT,
                получено INTEGER DEFAULT 0
            )
        ''')

        cursor.execute('''
            CREATE TABLE IF NOT EXISTS цели_на_семестр (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                текст_цели TEXT NOT NULL,
                тип_цели TEXT,
                параметр TEXT,
                текущий_прогресс INTEGER DEFAULT 0,
                целевой_прогресс INTEGER NOT NULL
            )
        ''')

        cursor.execute("SELECT COUNT(*) FROM достижения")
        if cursor.fetchone()[0] == 0:
            achievements = [
                ('старт', 'Старт', 'Создана хотя бы одна цель', 0),
                ('пунктуальный', 'Пунктуальный', 'Три или более завершённых цели с фактической датой не позже плановой', 0),
                ('многоцелевой', 'Многоцелевой', 'Есть цели минимум трех разных типов', 0),
                ('навыковый_рост', 'Навыковый рост', 'У одного навыка четыре или более связанных завершённых целей', 0),
                ('планировщик', 'Планировщик', 'Одновременно в статусе "В процессе" пять или более целей', 0)
            ]
            cursor.executemany("INSERT INTO достижения VALUES (?, ?, ?, ?)", achievements)

        cursor.execute("SELECT COUNT(*) FROM компетенция")
        if cursor.fetchone()[0] == 0:
            try:
                with open('competencies.json', 'r', encoding='utf-8') as f:
                    competencies = json.load(f)
                    for comp in competencies:
                        cursor.execute("INSERT INTO компетенция (название, категория) VALUES (?, ?)",
                                       (comp['название'], comp['категория']))
            except FileNotFoundError:
                pass

        self.conn.commit()

    def create_ui(self):
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=BOTH, expand=True, padx=10, pady=10)

        self.create_goals_tab()
        self.create_profile_tab()
        self.create_competencies_tab()
        self.create_achievements_tab()
        self.create_semester_tab()
        self.create_settings_tab()

    def create_goals_tab(self):
        frame = Frame(self.notebook)
        self.notebook.add(frame, text='Мои цели')

        toolbar = Frame(frame)
        toolbar.pack(fill=X, padx=5, pady=5)

        Button(toolbar, text='Добавить цель', command=self.add_goal).pack(side=LEFT, padx=2)
        Button(toolbar, text='Редактировать', command=self.edit_goal).pack(side=LEFT, padx=2)
        Button(toolbar, text='Удалить', command=self.delete_goal).pack(side=LEFT, padx=2)

        columns = ('id', 'название', 'тип', 'статус', 'план_дата', 'факт_дата')
        self.goals_tree = ttk.Treeview(frame, columns=columns, show='headings')
        for col in columns:
            self.goals_tree.heading(col, text=col.replace('_', ' ').title())
            self.goals_tree.column(col, width=100)
        self.goals_tree.pack(fill=BOTH, expand=True, padx=5, pady=5)
        self.load_goals()

    def create_profile_tab(self):
        frame = Frame(self.notebook)
        self.notebook.add(frame, text='Мой профиль')

        self.profile_text = Text(frame, wrap=WORD, height=30)
        self.profile_text.pack(fill=BOTH, expand=True, padx=10, pady=10)
        self.update_profile()

    def create_competencies_tab(self):
        frame = Frame(self.notebook)
        self.notebook.add(frame, text='Компетенции')

        self.competencies_text = Text(frame, wrap=WORD, height=30)
        self.competencies_text.pack(fill=BOTH, expand=True, padx=10, pady=10)
        self.update_competencies()

    def create_achievements_tab(self):
        frame = Frame(self.notebook)
        self.notebook.add(frame, text='Достижения')

        self.achievements_text = Text(frame, wrap=WORD, height=30)
        self.achievements_text.pack(fill=BOTH, expand=True, padx=10, pady=10)
        self.update_achievements()

    def create_semester_tab(self):
        frame = Frame(self.notebook)
        self.notebook.add(frame, text='Цели на семестр')

        toolbar = Frame(frame)
        toolbar.pack(fill=X, padx=5, pady=5)

        Button(toolbar, text='Добавить цель', command=self.add_semester_goal).pack(side=LEFT, padx=2)
        Button(toolbar, text='Сформировать отчёт', command=self.generate_report).pack(side=LEFT, padx=2)

        columns = ('id', 'текст_цели', 'тип_цели', 'параметр', 'текущий_прогресс', 'целевой_прогресс')
        self.semester_tree = ttk.Treeview(frame, columns=columns, show='headings')
        for col in columns:
            self.semester_tree.heading(col, text=col.replace('_', ' ').title())
            self.semester_tree.column(col, width=100)
        self.semester_tree.pack(fill=BOTH, expand=True, padx=5, pady=5)
        self.load_semester_goals()

    def create_settings_tab(self):
        frame = Frame(self.notebook)
        self.notebook.add(frame, text='Настройки')

        Label(frame, text='Выберите специальность:').pack(pady=10)

        self.specialty_var = StringVar()
        specialties = ['Информационные системы', 'Программная инженерия', 'Прикладная информатика']
        for spec in specialties:
            Radiobutton(frame, text=spec, variable=self.specialty_var,
                        value=spec, command=self.load_competencies).pack(anchor=W, padx=20)

    def load_competencies(self):
        specialty = self.specialty_var.get()
        try:
            with open('competencies.json', 'r', encoding='utf-8') as f:
                all_comp = json.load(f)
                cursor = self.conn.cursor()
                cursor.execute("DELETE FROM компетенция")
                for comp in all_comp:
                    cursor.execute("INSERT INTO компетенция (название, категория) VALUES (?, ?)",
                                   (comp['название'], comp['категория']))
                self.conn.commit()
                messagebox.showinfo('Настройки', f'Компетенции для специальности "{specialty}" загружены')
        except FileNotFoundError:
            messagebox.showerror('Ошибка', 'Файл competencies.json не найден')

    def add_goal(self):
        self.goal_dialog('Добавить цель')

    def edit_goal(self):
        selection = self.goals_tree.selection()
        if not selection:
            messagebox.showwarning('Редактирование', 'Выберите цель для редактирования')
            return
        item = self.goals_tree.item(selection[0])
        goal_id = item['values'][0]
        cursor = self.conn.cursor()
        cursor.execute("SELECT * FROM цели WHERE id = ?", (goal_id,))
        goal = cursor.fetchone()
        if goal:
            self.goal_dialog('Редактировать цель', goal)

    def goal_dialog(self, title, goal_data=None):
        dialog = Toplevel(self.root)
        dialog.title(title)
        dialog.geometry('800x600')

        frame = Frame(dialog)
        frame.pack(fill=BOTH, expand=True, padx=10, pady=10)

        Label(frame, text='Название:').grid(row=0, column=0, sticky=W, pady=5)
        name_entry = Entry(frame, width=50)
        name_entry.grid(row=0, column=1, columnspan=2, sticky=EW, pady=5)

        Label(frame, text='Тип:').grid(row=1, column=0, sticky=W, pady=5)
        type_var = StringVar()
        types = ['Курс', 'Проект', 'Самообразование', 'Практика', 'Экзамен']
        type_combo = ttk.Combobox(frame, textvariable=type_var, values=types, state='readonly')
        type_combo.grid(row=1, column=1, columnspan=2, sticky=EW, pady=5)

        Label(frame, text='Статус:').grid(row=2, column=0, sticky=W, pady=5)
        status_var = StringVar()
        statuses = ['В процессе', 'Завершено', 'Отложено', 'Отменено']
        status_combo = ttk.Combobox(frame, textvariable=status_var, values=statuses, state='readonly')
        status_combo.grid(row=2, column=1, columnspan=2, sticky=EW, pady=5)

        Label(frame, text='Плановая дата (ГГГГ-ММ-ДД):').grid(row=3, column=0, sticky=W, pady=5)
        plan_date_entry = Entry(frame, width=20)
        plan_date_entry.grid(row=3, column=1, sticky=W, pady=5)

        Label(frame, text='Фактическая дата (ГГГГ-ММ-ДД):').grid(row=4, column=0, sticky=W, pady=5)
        fact_date_entry = Entry(frame, width=20)
        fact_date_entry.grid(row=4, column=1, sticky=W, pady=5)

        Label(frame, text='Описание:').grid(row=5, column=0, sticky=NW, pady=5)
        description_text = Text(frame, width=50, height=10)
        description_text.grid(row=5, column=1, columnspan=2, sticky=EW, pady=5)

        Label(frame, text='Навыки (до 3):').grid(row=6, column=0, sticky=W, pady=5)
        skills_frame = Frame(frame)
        skills_frame.grid(row=6, column=1, columnspan=2, sticky=EW, pady=5)

        skill_vars = []
        for i in range(3):
            var = StringVar()
            skill_vars.append(var)
            entry = ttk.Combobox(skills_frame, textvariable=var, width=30)
            entry.grid(row=0, column=i, padx=5)
            cursor = self.conn.cursor()
            cursor.execute("SELECT название FROM навыки")
            skills = [row[0] for row in cursor.fetchall()]
            entry['values'] = skills

        Label(frame, text='Компетенции:').grid(row=7, column=0, sticky=W, pady=5)
        comp_frame = Frame(frame)
        comp_frame.grid(row=7, column=1, columnspan=2, sticky=EW, pady=5)

        cursor = self.conn.cursor()
        cursor.execute("SELECT id, название FROM компетенция")
        competencies = cursor.fetchall()

        comp_vars = []
        level_vars = []
        for i, (comp_id, comp_name) in enumerate(competencies[:3]):
            var = BooleanVar()
            comp_vars.append((comp_id, var))
            Checkbutton(comp_frame, text=comp_name, variable=var).grid(row=i, column=0, sticky=W, padx=5)
            level_var = StringVar(value='1')
            levels = ['1', '2', '3', '4', '5']
            ttk.Combobox(comp_frame, textvariable=level_var, values=levels,
                         width=5, state='readonly').grid(row=i, column=1, padx=5)
            level_vars.append(level_var)

        preview_frame = Frame(dialog)
        preview_frame.pack(fill=BOTH, expand=True, padx=10, pady=10)

        Label(preview_frame, text='Предпросмотр:').pack(anchor=W)
        preview_text = Text(preview_frame, width=60, height=8, state=DISABLED)
        preview_text.pack(fill=BOTH, expand=True, pady=5)

        def update_preview(*args):
            description = description_text.get('1.0', END).strip()
            preview_text.config(state=NORMAL)
            preview_text.delete('1.0', END)
            lines = description.split('\n')
            for line in lines:
                if line.startswith('# '):
                    preview_text.insert(END, f'ЗАГОЛОВОК: {line[2:]}\n')
                elif line.startswith('- '):
                    preview_text.insert(END, f'• {line[2:]}\n')
                elif '*' in line and line.count('*') >= 2:
                    if line.startswith('*') and line.endswith('*'):
                        preview_text.insert(END, f'{line[1:-1].upper()}\n')
                    else:
                        preview_text.insert(END, f'{line}\n')
                elif '(' in line and ')' in line and '(' in line.split(')')[0]:
                    parts = line.split('(')
                    for part in parts:
                        if ')' in part:
                            text, link = part.split(')', 1)
                            preview_text.insert(END, f'ссылка ({link}) ')
                        else:
                            preview_text.insert(END, part)
                    preview_text.insert(END, '\n')
                else:
                    preview_text.insert(END, f'{line}\n')
            preview_text.config(state=DISABLED)

        description_text.bind('<KeyRelease>', update_preview)

        def save_goal():
            name = name_entry.get().strip()
            goal_type = type_var.get()
            status = status_var.get()
            plan_date = plan_date_entry.get().strip()
            fact_date = fact_date_entry.get().strip()
            description = description_text.get('1.0', END).strip()

            if not name or not goal_type or not status:
                messagebox.showwarning('Ошибка', 'Заполните обязательные поля')
                return

            cursor = self.conn.cursor()

            if goal_data:
                cursor.execute('''
                    UPDATE цели SET название=?, тип=?, статус=?, план_дата=?, факт_дата=?, описание=?
                    WHERE id=?
                ''', (name, goal_type, status, plan_date, fact_date, description, goal_data[0]))
                goal_id = goal_data[0]
                cursor.execute("DELETE FROM цель_навыки WHERE цель_id=?", (goal_id,))
                cursor.execute("DELETE FROM цель_компетенции WHERE цель_id=?", (goal_id,))
            else:
                cursor.execute('''
                    INSERT INTO цели (название, тип, статус, план_дата, факт_дата, описание)
                    VALUES (?, ?, ?, ?, ?, ?)
                ''', (name, goal_type, status, plan_date, fact_date, description))
                goal_id = cursor.lastrowid

            for skill_var in skill_vars:
                skill_name = skill_var.get().strip()
                if skill_name:
                    cursor.execute("SELECT id FROM навыки WHERE название = ?", (skill_name,))
                    skill_row = cursor.fetchone()
                    if not skill_row:
                        cursor.execute("INSERT INTO навыки (название) VALUES (?)", (skill_name,))
                        skill_id = cursor.lastrowid
                    else:
                        skill_id = skill_row[0]
                    cursor.execute("INSERT INTO цель_навыки VALUES (?, ?)", (goal_id, skill_id))

            for (comp_id, comp_var), level_var in zip(comp_vars, level_vars):
                if comp_var.get():
                    cursor.execute("INSERT INTO цель_компетенции VALUES (?, ?, ?)",
                                   (goal_id, comp_id, int(level_var.get())))

            self.conn.commit()
            dialog.destroy()
            self.load_goals()
            self.update_profile()
            self.update_competencies()
            self.check_achievements()
            self.update_achievements()
            self.update_semester_progress()

        Button(dialog, text='Сохранить', command=save_goal).pack(pady=10)

        if goal_data:
            name_entry.insert(0, goal_data[1])
            type_var.set(goal_data[2])
            status_var.set(goal_data[3])
            plan_date_entry.insert(0, goal_data[4] if goal_data[4] else '')
            fact_date_entry.insert(0, goal_data[5] if goal_data[5] else '')
            description_text.insert('1.0', goal_data[6] if goal_data[6] else '')
            update_preview()

    def delete_goal(self):
        selection = self.goals_tree.selection()
        if not selection:
            messagebox.showwarning('Удаление', 'Выберите цель для удаления')
            return
        if messagebox.askyesno('Удаление', 'Удалить выбранную цель?'):
            item = self.goals_tree.item(selection[0])
            goal_id = item['values'][0]
            cursor = self.conn.cursor()
            cursor.execute("DELETE FROM цель_навыки WHERE цель_id=?", (goal_id,))
            cursor.execute("DELETE FROM цель_компетенции WHERE цель_id=?", (goal_id,))
            cursor.execute("DELETE FROM цели WHERE id=?", (goal_id,))
            self.conn.commit()
            self.load_goals()
            self.update_profile()
            self.update_competencies()
            self.check_achievements()
            self.update_achievements()
            self.update_semester_progress()

    def load_goals(self):
        for item in self.goals_tree.get_children():
            self.goals_tree.delete(item)
        cursor = self.conn.cursor()
        cursor.execute("SELECT * FROM цели ORDER BY id")
        for row in cursor.fetchall():
            self.goals_tree.insert('', END, values=row)

    def update_profile(self):
        self.profile_text.delete('1.0', END)
        cursor = self.conn.cursor()

        cursor.execute('''
            SELECT н.название, COUNT(DISTINCT цн.цель_id) as количество
            FROM навыки н
            LEFT JOIN цель_навыки цн ON н.id = цн.навык_id
            LEFT JOIN цели ц ON цн.цель_id = ц.id AND ц.статус = 'Завершено'
            GROUP BY н.id
            HAVING количество > 0
            ORDER BY количество DESC
        ''')
        skills_data = cursor.fetchall()
        self.profile_text.insert(END, 'Навыки:\n')
        for skill_name, count in skills_data:
            self.profile_text.insert(END, f'  {skill_name}: {count} цели\n')

        self.profile_text.insert(END, '\nСтатистика по типам целей:\n')
        cursor.execute('''
            SELECT тип, 
                   COUNT(*) as всего,
                   SUM(CASE WHEN статус = 'Завершено' THEN 1 ELSE 0 END) as завершено
            FROM цели
            GROUP BY тип
        ''')
        for goal_type, total, completed in cursor.fetchall():
            self.profile_text.insert(END, f'  {goal_type}: {completed} из {total} завершено\n')

        cursor.execute('''
            SELECT COUNT(*) as всего,
                   SUM(CASE WHEN факт_дата IS NOT NULL AND факт_дата <= план_дата THEN 1 ELSE 0 END) as в_срок
            FROM цели
            WHERE статус = 'Завершено' AND план_дата IS NOT NULL
        ''')
        row = cursor.fetchone()
        if row and row[0] > 0:
            percentage = (row[1] / row[0]) * 100
            self.profile_text.insert(END, f'\nЦели, завершённые в срок: {percentage:.1f}%\n')

    def update_competencies(self):
        self.competencies_text.delete('1.0', END)
        cursor = self.conn.cursor()

        cursor.execute('''
            SELECT к.название, к.категория, AVG(цк.уровень) as средний_уровень
            FROM компетенция к
            LEFT JOIN цель_компетенции цк ON к.id = цк.компетенция_id
            LEFT JOIN цели ц ON цк.цель_id = ц.id
            GROUP BY к.id
        ''')
        weak_zones = []
        for name, category, avg_level in cursor.fetchall():
            if avg_level:
                level_text = f'{avg_level:.1f}'
                self.competencies_text.insert(END, f'{name} ({category}): {level_text}\n')
                if avg_level < 3:
                    weak_zones.append(name)
            else:
                self.competencies_text.insert(END, f'{name} ({category}): нет данных\n')

        if weak_zones:
            self.competencies_text.insert(END, '\nСлабые зоны:\n')
            for zone in weak_zones:
                self.competencies_text.insert(END, f'  {zone}\n')

        self.competencies_text.insert(END, '\nРекомендации:\n')
        recommendations = []
        cursor.execute('''
            SELECT к.название, AVG(цк.уровень) as средний_уровень
            FROM компетенция к
            LEFT JOIN цель_компетенции цк ON к.id = цк.компетенция_id
            GROUP BY к.id
            HAVING COUNT(цк.цель_id) < 2 OR AVG(цк.уровень) < 2
        ''')
        for name, avg_level in cursor.fetchall():
            if avg_level is None or avg_level < 2:
                recommendations.append(
                    f'Вы почти не развиваете компетенцию "{name}". Рекомендуем добавить цели с этой компетенцией.')

        if not recommendations:
            recommendations.append('Вы равномерно развиваете компетенции. Продолжайте в том же духе!')
        for rec in recommendations:
            self.competencies_text.insert(END, f'  {rec}\n')

    def update_achievements(self):
        self.achievements_text.delete('1.0', END)
        cursor = self.conn.cursor()
        cursor.execute("SELECT название, описание FROM достижения WHERE получено = 1")
        for name, description in cursor.fetchall():
            self.achievements_text.insert(END, f'● {name}\n')
            self.achievements_text.insert(END, f'  {description}\n\n')

    def check_achievements(self):
        cursor = self.conn.cursor()

        cursor.execute("SELECT COUNT(*) FROM цели")
        total_goals = cursor.fetchone()[0]
        if total_goals > 0:
            cursor.execute("UPDATE достижения SET получено = 1 WHERE код = 'старт'")

        cursor.execute('''
            SELECT COUNT(*) FROM цели 
            WHERE статус = 'Завершено' 
            AND факт_дата IS NOT NULL 
            AND план_дата IS NOT NULL 
            AND факт_дата <= план_дата
        ''')
        on_time = cursor.fetchone()[0]
        if on_time >= 3:
            cursor.execute("UPDATE достижения SET получено = 1 WHERE код = 'пунктуальный'")

        cursor.execute("SELECT COUNT(DISTINCT тип) FROM цели")
        type_count = cursor.fetchone()[0]
        if type_count >= 3:
            cursor.execute("UPDATE достижения SET получено = 1 WHERE код = 'многоцелевой'")

        cursor.execute('''
            SELECT н.название, COUNT(DISTINCT цн.цель_id) as количество
            FROM навыки н
            JOIN цель_навыки цн ON н.id = цн.навык_id
            JOIN цели ц ON цн.цель_id = ц.id AND ц.статус = 'Завершено'
            GROUP BY н.id
            HAVING COUNT(DISTINCT цн.цель_id) >= 4
        ''')
        if cursor.fetchone():
            cursor.execute("UPDATE достижения SET получено = 1 WHERE код = 'навыковый_рост'")

        cursor.execute("SELECT COUNT(*) FROM цели WHERE статус = 'В процессе'")
        in_progress = cursor.fetchone()[0]
        if in_progress >= 5:
            cursor.execute("UPDATE достижения SET получено = 1 WHERE код = 'планировщик'")

        self.conn.commit()

    def add_semester_goal(self):
        dialog = Toplevel(self.root)
        dialog.title('Добавить цель на семестр')
        dialog.geometry('500x300')

        frame = Frame(dialog)
        frame.pack(fill=BOTH, expand=True, padx=20, pady=20)

        Label(frame, text='Текст цели:').grid(row=0, column=0, sticky=W, pady=5)
        goal_entry = Entry(frame, width=40)
        goal_entry.grid(row=0, column=1, sticky=EW, pady=5)

        Label(frame, text='Тип цели:').grid(row=1, column=0, sticky=W, pady=5)
        type_var = StringVar()
        types = ['Количество', 'Поднять компетенцию']
        type_combo = ttk.Combobox(frame, textvariable=type_var, values=types, state='readonly')
        type_combo.grid(row=1, column=1, sticky=EW, pady=5)

        Label(frame, text='Параметр:').grid(row=2, column=0, sticky=W, pady=5)
        param_entry = Entry(frame, width=40)
        param_entry.grid(row=2, column=1, sticky=EW, pady=5)

        Label(frame, text='Целевой прогресс:').grid(row=3, column=0, sticky=W, pady=5)
        target_entry = Entry(frame, width=20)
        target_entry.grid(row=3, column=1, sticky=W, pady=5)

        def save_semester_goal():
            goal_text = goal_entry.get().strip()
            goal_type = type_var.get()
            param = param_entry.get().strip()
            target = target_entry.get().strip()

            if not goal_text or not goal_type or not target:
                messagebox.showwarning('Ошибка', 'Заполните обязательные поля')
                return

            try:
                target_value = int(target)
            except ValueError:
                messagebox.showwarning('Ошибка', 'Целевой прогресс должен быть числом')
                return

            cursor = self.conn.cursor()
            cursor.execute('''
                INSERT INTO цели_на_семестр (текст_цели, тип_цели, параметр, целевой_прогресс)
                VALUES (?, ?, ?, ?)
            ''', (goal_text, goal_type, param, target_value))
            self.conn.commit()
            dialog.destroy()
            self.load_semester_goals()

        Button(frame, text='Сохранить', command=save_semester_goal).grid(row=4, column=1, sticky=E, pady=20)

    def load_semester_goals(self):
        for item in self.semester_tree.get_children():
            self.semester_tree.delete(item)
        cursor = self.conn.cursor()
        cursor.execute("SELECT * FROM цели_на_семестр")
        for row in cursor.fetchall():
            self.semester_tree.insert('', END, values=row)

    def update_semester_progress(self):
        cursor = self.conn.cursor()
        cursor.execute("SELECT id, тип_цели, параметр, целевой_прогресс FROM цели_на_семестр")
        semester_goals = cursor.fetchall()

        for goal_id, goal_type, param, target in semester_goals:
            progress = 0
            if goal_type == 'Количество':
                if param:
                    cursor.execute("SELECT COUNT(*) FROM цели WHERE тип = ? AND статус = 'Завершено'", (param,))
                    progress = cursor.fetchone()[0]
            elif goal_type == 'Поднять компетенцию':
                if param:
                    cursor.execute('''
                        SELECT AVG(уровень) 
                        FROM цель_компетенции цк
                        JOIN компетенция к ON цк.компетенция_id = к.id
                        WHERE к.название = ?
                    ''', (param,))
                    avg_level = cursor.fetchone()[0]
                    if avg_level:
                        progress = int(float(avg_level))

            cursor.execute('''
                UPDATE цели_на_семестр SET текущий_прогресс = ? WHERE id = ?
            ''', (min(progress, target), goal_id))

        self.conn.commit()
        self.load_semester_goals()

    def generate_report(self):
        doc = Document()

        title = doc.add_heading('Индивидуальный образовательный маршрут', 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER

        doc.add_heading('Цели', level=1)
        cursor = self.conn.cursor()
        cursor.execute("SELECT * FROM цели ORDER BY id")

        for goal in cursor.fetchall():
            goal_id, name, goal_type, status, plan_date, fact_date, description = goal
            doc.add_heading(name, level=2)
            p = doc.add_paragraph()
            p.add_run(f'Тип: ').bold = True
            p.add_run(f'{goal_type}\n')
            p.add_run(f'Статус: ').bold = True
            p.add_run(f'{status}\n')
            if plan_date:
                p.add_run(f'Плановая дата: ').bold = True
                p.add_run(f'{plan_date}\n')
            if fact_date:
                p.add_run(f'Фактическая дата: ').bold = True
                p.add_run(f'{fact_date}\n')
            if description:
                doc.add_heading('Описание', level=3)
                lines = description.split('\n')
                for line in lines:
                    if line.startswith('# '):
                        doc.add_heading(line[2:], level=2)
                    elif line.startswith('- '):
                        doc.add_paragraph(line[2:], style='List Bullet')
                    elif '*' in line and line.count('*') >= 2:
                        if line.startswith('*') and line.endswith('*'):
                            run = doc.add_paragraph().add_run(line[1:-1])
                            run.bold = True
                        else:
                            doc.add_paragraph(line)
                    elif '(' in line and ')' in line and '(' in line.split(')')[0]:
                        parts = line.split('(')
                        paragraph = doc.add_paragraph()
                        for part in parts:
                            if ')' in part:
                                text, link = part.split(')', 1)
                                paragraph.add_run(text).bold = True
                                paragraph.add_run(' ')
                                paragraph.add_run(link).italic = True
                            else:
                                paragraph.add_run(part)
                    else:
                        doc.add_paragraph(line)

        doc.add_heading('Навыки', level=1)
        cursor.execute('''
            SELECT н.название, COUNT(DISTINCT цн.цель_id) as количество
            FROM навыки н
            LEFT JOIN цель_навыки цн ON н.id = цн.навык_id
            LEFT JOIN цели ц ON цн.цель_id = ц.id AND ц.статус = 'Завершено'
            GROUP BY н.id
            HAVING количество > 0
            ORDER BY количество DESC
        ''')
        for skill_name, count in cursor.fetchall():
            doc.add_paragraph(f'{skill_name}: {count} цели', style='List Bullet')

        doc.add_heading('Компетенции', level=1)
        table = doc.add_table(rows=1, cols=2)
        table.style = 'Table Grid'
        hdr_cells = table.rows[0].cells
        hdr_cells[0].text = 'Название'
        hdr_cells[1].text = 'Средний уровень'

        cursor.execute('''
            SELECT к.название, к.категория, AVG(цк.уровень) as средний_уровень
            FROM компетенция к
            LEFT JOIN цель_компетенции цк ON к.id = цк.компетенция_id
            LEFT JOIN цели ц ON цк.цель_id = ц.id
            GROUP BY к.id
        ''')
        for name, category, avg_level in cursor.fetchall():
            if avg_level:
                row_cells = table.add_row().cells
                row_cells[0].text = f'{name} ({category})'
                row_cells[1].text = f'{avg_level:.1f}'

        doc.add_heading('Достижения', level=1)
        cursor.execute("SELECT название, описание FROM достижения WHERE получено = 1")
        for name, description in cursor.fetchall():
            doc.add_paragraph(name, style='List Bullet')
            doc.add_paragraph(description).paragraph_format.left_indent = Pt(20)

        doc.add_heading('Слабые зоны', level=1)
        cursor.execute('''
            SELECT к.название, AVG(цк.уровень) as средний_уровень
            FROM компетенция к
            LEFT JOIN цель_компетенции цк ON к.id = цк.компетенция_id
            GROUP BY к.id
            HAVING AVG(цк.уровень) < 3 OR AVG(цк.уровень) IS NULL
        ''')
        for name, avg_level in cursor.fetchall():
            doc.add_paragraph(name, style='List Bullet')

        doc.add_heading('Рекомендации', level=1)
        recommendations = []
        cursor.execute('''
            SELECT к.название, AVG(цк.уровень) as средний_уровень
            FROM компетенция к
            LEFT JOIN цель_компетенции цк ON к.id = цк.компетенция_id
            GROUP BY к.id
            HAVING COUNT(цк.цель_id) < 2 OR AVG(цк.уровень) < 2
        ''')
        for name, avg_level in cursor.fetchall():
            if avg_level is None or avg_level < 2:
                recommendations.append(
                    f'Вы почти не развиваете компетенцию "{name}". Рекомендуем добавить цели с этой компетенцией.')

        if not recommendations:
            recommendations.append('Вы равномерно развиваете компетенции. Продолжайте в том же духе!')

        for rec in recommendations:
            doc.add_paragraph(rec, style='List Bullet')

        doc.add_heading('Цели на семестр', level=1)
        cursor.execute("SELECT * FROM цели_на_семестр")
        for goal in cursor.fetchall():
            goal_id, text, goal_type, param, current, target = goal
            doc.add_paragraph(f'{text}: выполнено {current} из {target}', style='List Bullet')

        filename = 'отчет.docx'
        doc.save(filename)
        messagebox.showinfo('Отчёт', f'Отчёт сохранён в файл {filename}')


if __name__ == '__main__':
    root = Tk()
    app = EducationalPlanner(root)
    root.mainloop()