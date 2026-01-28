import tkinter as tk
from tkinter import ttk
import sqlite3
import os
import json
from docx import Document

def init_db():
    if not os.path.exists("../../достижения.db"):
        conn = sqlite3.connect("../../достижения.db")
        cur = conn.cursor()
        cur.execute("""
        CREATE TABLE достижения (
        id INTEGER PRIMARY KEY,
        название TEXT NOT NULL,
        дата TEXT NOT NULL,
        тип TEXT NOT NULL,
        уровень TEXT NOT NULL,
        описание TEXT
        )
        """)
        conn.commit()
        conn.close()

def load_types():
    try:
        with open("types.json", "r", encoding="utf-8") as f:
            data = json.load(f)
            if isinstance(data, list):
                return data
            return list(data)
    except:
        return ["Олимпиада", "Сертификат", "Проект", "Экзамен", "Конференция"]

def save_to_db(name, date, typ, level, desc):
    conn = sqlite3.connect("../../достижения.db")
    cur = conn.cursor()
    cur.execute("INSERT INTO достижения (название, дата, тип, уровень, описание) VALUES (?, ?, ?, ?, ?)",
    (name, date, typ, level, desc))
    conn.commit()
    conn.close()

def load_records():
    conn = sqlite3.connect("../../достижения.db")
    cur = conn.cursor()
    cur.execute("SELECT дата, название, тип, уровень FROM достижения ORDER BY дата DESC")
    rows = cur.fetchall()
    conn.close()
    return rows

def load_records_with_desc():
    conn = sqlite3.connect("../../достижения.db")
    cur = conn.cursor()
    cur.execute("SELECT дата, название, тип, уровень, описание FROM достижения ORDER BY дата DESC")
    rows = cur.fetchall()
    conn.close()
    return rows

def export_to_word():
    doc = Document()
    doc.add_heading("Личные учебные достижения", 0)
    records = load_records_with_desc()
    for date, name, typ, level, desc in records:
        p = doc.add_paragraph()
        p.add_run(name).bold = True
        p.add_run(f" — {date}").italic = True
        p.add_run(f" ({typ}, {level})")
        if desc:
            doc.add_paragraph(desc)
    doc.save("достижения.docx")
    print("Отчёт сохранён: достижения.docx")

def on_save():
    name = name_entry.get().strip()
    date = date_entry.get().strip()
    typ = type_combo.get()
    level = level_combo.get()
    desc = desc_text.get("1.0", "end-1c").strip()
    if name and date:
        save_to_db(name, date, typ, level, desc)
        print("Сохранил: ", name)
        refresh_list()
    else:
        print("Заполните название и дату")

def refresh_list():
    listbox.delete(0, tk.END)
    records = load_records()
    for date, name, typ, level in records:
        listbox.insert(tk.END, f"{date} {name} ({typ}, {level})")

def create_add_form(parent):
    tk.Label(parent, text="Название:").pack(anchor="w", padx=10, pady=5)
    name_entry = tk.Entry(parent, width=50)
    name_entry.pack(pady=10, padx=5)
    tk.Label(parent, text="Дата (ГГГГ-ММ-ДД):").pack(anchor="w", padx=10, pady=5)
    date_entry = tk.Entry(parent, width=20)
    date_entry.pack(pady=10, padx=5)
    tk.Label(parent, text="Тип:").pack(anchor="w", padx=10, pady=5)
    types = load_types()
    type_combo = ttk.Combobox(parent, values=types, state="readonly")
    type_combo.pack(pady=10, padx=5)
    if types:
        type_combo.set(types[0])
    tk.Label(parent, text="Уровень:").pack(anchor="w", padx=10, pady=5)
    level_combo = ttk.Combobox(parent, values=["локальный", "региональный", "национальный"], state="readonly")
    level_combo.pack(pady=10, padx=5)
    level_combo.set("локальный")
    tk.Label(parent, text="Описание:").pack(anchor="w", padx=10, pady=5)
    desc_text = tk.Text(parent, height=4, width=50)
    desc_text.pack(pady=10, padx=5)
    save_btn = tk.Button(parent, text="Сохранить", command=on_save)
    save_btn.pack(pady=10)
    return name_entry, date_entry, type_combo, level_combo, desc_text, save_btn

root = tk.Tk()
root.title("Журнал достижений")
root.geometry("600x400")

notebook = ttk.Notebook(root)
notebook.pack(fill="both", expand=True)

tab_add = ttk.Frame(notebook)
tab_list = ttk.Frame(notebook)

name_entry, date_entry, type_combo, level_combo, desc_text, save_btn = create_add_form(tab_add)

listbox = tk.Listbox(tab_list, width=80, height=15)
listbox.pack(pady=10, padx=10)

export_btn = tk.Button(tab_list, text="Экспорт в Word", command=export_to_word)
export_btn.pack(pady=10)

notebook.add(tab_add, text="Добавить")
notebook.add(tab_list, text="Мои достижения")

init_db()
refresh_list()
root.mainloop()