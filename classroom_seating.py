
import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext, filedialog
from docx import Document
from typing import List, Dict, Tuple
from dataclasses import dataclass
from enum import Enum
import random
from PIL import Image, ImageDraw, ImageGrab, ImageFont
import io
import json
import os

class Vision(Enum):
    PLUS_1_0 = "+1.0"
    PLUS_0_5 = "+0.5"
    NORMAL = "Нормальное"
    MINUS_0_25 = "-0.25"
    MINUS_0_5 = "-0.5"
    MINUS_0_75 = "-0.75"
    MINUS_1_0 = "-1.0"
    MINUS_1_5 = "-1.5"
    MINUS_2_0 = "-2.0"
    MINUS_3_0 = "-3.0"
    MINUS_4_0 = "-4.0"
    MINUS_5_0 = "-5.0"

class Hearing(Enum):
    NORMAL = "Нормальный"
    IMPAIRED = "Пониженный"

@dataclass
class Student:
    full_name: str
    height: int
    gender: str
    vision: Vision
    hearing: Hearing
    number: int

    def needs_front_seat(self) -> bool:
        return (self.vision.value.startswith("-") or self.hearing == Hearing.IMPAIRED)

@dataclass
class Desk:
    row: int
    position: int
    height_group: int
    students: List[Student] = None
    def __post_init__(self):
        if self.students is None: self.students = []
    def is_full(self) -> bool: return len(self.students) >= 2

class ClassroomSeatingSystem:
    def __init__(self, num_rows: int = 3, desks_per_row: int = 4):
        self.num_rows = num_rows
        self.desks_per_row = desks_per_row
        self.students: List[Student] = []
        self.student_counter = 0

    def add_student(self, name, height, gender, vision, hearing):
        self.student_counter += 1
        self.students.append(Student(name, height, gender, vision, hearing, self.student_counter))

    def _create_seating_arrangement(self, seed: int = 0) -> List[Desk]:
        random.seed(seed)
        desks = []
        for p in range(1, self.desks_per_row + 1):
            for r in range(1, self.num_rows + 1):
                desks.append(Desk(row=r, position=p, height_group=0))
        for d in desks: d.students = []

        # 1. Сортировка и подготовка
        all_st = sorted(self.students, key=lambda s: s.height)
        
        # Добавляем немного шума в рост для вариативности (в пределах 3см)
        # Это позволит детям с почти одинаковым ростом меняться местами в разных вариантах
        for i in range(len(all_st)-1):
            if abs(all_st[i].height - all_st[i+1].height) <= 3 and random.random() > 0.5:
                all_st[i], all_st[i+1] = all_st[i+1], all_st[i]

        # Определяем "высоких" (топ 35% класса)
        h_vals = sorted([s.height for s in self.students])
        t_thresh = h_vals[int(len(h_vals) * 0.65)] if h_vals else 170

        sn_tall = [s for s in all_st if s.needs_front_seat() and s.height >= t_thresh]
        sn_med = [s for s in all_st if s.needs_front_seat() and s.height < t_thresh]
        regular = [s for s in all_st if not s.needs_front_seat()]
        
        # 2. Очередь заполнения
        # Для вариативности каждый раз меняем порядок рядов (например: 2-1-3 или 3-2-1)
        row_order = list(range(1, self.num_rows + 1))
        random.shuffle(row_order)
        
        # Генерируем последовательность мест (парта 1 во всех рядах, потом парта 2...)
        fill_order = []
        for p in range(1, self.desks_per_row + 1):
            for r in row_order:
                fill_order.append(next(d for d in desks if d.row == r and d.position == p))

        # 3. Рассадка спец-учеников
        placed = set()
        
        # Высокие со зрением -> ряды 1 или 3 (крайние), парты 1-3
        for s in sn_tall:
            target_rows = [r for r in [1, self.num_rows] if r <= self.num_rows]
            random.shuffle(target_rows)
            done = False
            for p in range(1, 4):
                for r in target_rows:
                    d = next(dk for dk in desks if dk.row == r and dk.position == p)
                    if not d.is_full():
                        d.students.append(s); placed.add(id(s)); done = True; break
                if done: break

        # Средние со зрением -> любые ряды, парты 1-4
        for s in sn_med:
            if id(s) in placed: continue
            done = False
            for p in range(1, 5):
                for r in row_order:
                    d = next(dk for dk in desks if dk.row == r and dk.position == p)
                    if not d.is_full():
                        d.students.append(s); placed.add(id(s)); done = True; break
                if done: break

        # 4. Рассадка остальных строго по росту (Правило 2)
        rem = [s for s in all_st if id(s) not in placed]
        # rem уже отсортированы по росту (с учетом небольшого шума)
        
        for d in fill_order:
            while not d.is_full() and rem:
                # Правило 5: Пробуем найти напарника другого пола в ближайшем окне роста
                idx = 0
                if len(d.students) == 1:
                    first = d.students[0]
                    # Ищем среди следующих 6 человек по росту
                    for i in range(min(6, len(rem))):
                        if rem[i].gender != first.gender:
                            idx = i; break
                s = rem.pop(idx)
                d.students.append(s)
        return desks

    def generate_seating_options(self, n=6):
        return [self._create_seating_arrangement(seed=i*100 + random.randint(0,99)) for i in range(n)]

class SeatingApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Система рассадки учеников (Улучшенный алгоритм)")
        self.root.geometry("1250x850")
        self.system = ClassroomSeatingSystem()
        self.current_arrangements = []
        self.current_option = 0
        self.setup_ui()

    def setup_ui(self):
        main = ttk.PanedWindow(self.root, orient=tk.HORIZONTAL)
        main.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        left = ttk.Frame(main); main.add(left, weight=1)
        right = ttk.Frame(main); main.add(right, weight=2)
        self.setup_input_panel(left)
        self.setup_visualization_panel(right)

    def setup_input_panel(self, parent):
        ttk.Label(parent, text="Ученики", font=("Tahoma", 14, "bold")).pack(pady=10)
        f = ttk.Frame(parent); f.pack(fill=tk.X, padx=10)
        
        ttk.Label(f, text="ФИО:").grid(row=0, column=0, sticky=tk.W)
        self.name_e = ttk.Entry(f, width=30); self.name_e.grid(row=0, column=1, pady=5, padx=5)
        
        ttk.Label(f, text="Рост:").grid(row=1, column=0, sticky=tk.W)
        self.height_e = ttk.Entry(f, width=30); self.height_e.grid(row=1, column=1, pady=5, padx=5)
        
        self.gender_v = tk.StringVar(value="М")
        gf = ttk.Frame(f); gf.grid(row=2, column=1, sticky=tk.W)
        ttk.Radiobutton(gf, text="М", variable=self.gender_v, value="М").pack(side=tk.LEFT)
        ttk.Radiobutton(gf, text="Ж", variable=self.gender_v, value="Ж").pack(side=tk.LEFT, padx=10)
        
        self.vision_v = tk.StringVar(value="Нормальное")
        ttk.Combobox(f, textvariable=self.vision_v, values=[v.value for v in Vision], state="readonly", width=27).grid(row=3, column=1, pady=5, padx=5)
        
        self.hearing_v = tk.StringVar(value="Нормальный")
        ttk.Combobox(f, textvariable=self.hearing_v, values=[h.value for h in Hearing], state="readonly", width=27).grid(row=4, column=1, pady=5, padx=5)
        
        self.add_btn = ttk.Button(f, text="Добавить ученика", command=self.add_st); self.add_btn.grid(row=6, column=0, columnspan=2, pady=10)
        
        # База данных
        db_f = ttk.Frame(f); db_f.grid(row=8, column=0, columnspan=2, pady=5)
        ttk.Button(db_f, text="Сохранить класс", command=self.save_db).pack(side=tk.LEFT, padx=2)
        ttk.Button(db_f, text="Загрузить класс", command=self.load_db).pack(side=tk.LEFT, padx=2)
        
        # Word
        w_f = ttk.Frame(f); w_f.grid(row=9, column=0, columnspan=2, pady=5)
        ttk.Button(w_f, text="Импорт Word", command=self.import_w).pack(side=tk.LEFT, padx=2)
        ttk.Button(w_f, text="Экспорт Word", command=self.export_w).pack(side=tk.LEFT, padx=2)
        
        self.lb = tk.Listbox(parent, height=10, font=("Tahoma", 9))
        self.lb.pack(fill=tk.BOTH, padx=10, pady=5)
        self.lb.bind('<Double-Button-1>', self.load_edit)
        ttk.Button(parent, text="Удалить выбранного", command=self.delete_st).pack()

        sf = ttk.LabelFrame(parent, text="Кабинет", padding=10); sf.pack(fill=tk.X, padx=10, pady=10)
        self.rows_v = tk.StringVar(value="3"); ttk.Spinbox(sf, from_=1, to=5, textvariable=self.rows_v, width=5).pack(side=tk.RIGHT)
        ttk.Label(sf, text="Рядов:").pack(side=tk.RIGHT)
        self.desks_v = tk.StringVar(value="4"); ttk.Spinbox(sf, from_=1, to=10, textvariable=self.desks_v, width=5).pack(side=tk.RIGHT)
        ttk.Label(sf, text="Парт:").pack(side=tk.RIGHT)
        
        ttk.Button(parent, text="ГЕНЕРИРОВАТЬ РАССАДКУ", command=self.generate).pack(pady=10, ipady=5)

    def setup_visualization_panel(self, parent):
        self.var_label = ttk.Label(parent, text="Готов к работе", font=("Tahoma", 12, "bold")); self.var_label.pack(pady=10)
        nav = ttk.Frame(parent); nav.pack()
        self.prev_b = ttk.Button(nav, text="<- Пред", command=self.prev, state=tk.DISABLED); self.prev_b.pack(side=tk.LEFT, padx=2)
        self.next_b = ttk.Button(nav, text="След ->", command=self.next, state=tk.DISABLED); self.next_b.pack(side=tk.LEFT, padx=2)
        self.canvas = tk.Canvas(parent, bg="white", width=800, height=600); self.canvas.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

    def add_st(self):
        try:
            h = int(self.height_e.get())
            v = next(v for v in Vision if v.value == self.vision_v.get())
            he = next(h for h in Hearing if h.value == self.hearing_v.get())
            self.system.add_student(self.name_e.get(), h, self.gender_v.get(), v, he)
            self.update_lb(); self.name_e.delete(0, tk.END); self.height_e.delete(0, tk.END)
        except: messagebox.showwarning("!", "Ошибка в данных")

    def load_edit(self, e):
        sel = self.lb.curselection()
        if not sel: return
        s = self.system.students[sel[0]]
        self.name_e.delete(0, tk.END); self.name_e.insert(0, s.full_name)
        self.height_e.delete(0, tk.END); self.height_e.insert(0, str(s.height))
        self.gender_v.set(s.gender); self.vision_v.set(s.vision.value); self.hearing_v.set(s.hearing.value)
        self.add_btn.config(text="Сохранить изменения", command=lambda: self.save_edit(sel[0]))

    def save_edit(self, idx):
        try:
            s = self.system.students[idx]
            s.full_name, s.height = self.name_e.get(), int(self.height_e.get())
            s.gender = self.gender_v.get()
            s.vision = next(v for v in Vision if v.value == self.vision_v.get())
            s.hearing = next(h for h in Hearing if h.value == self.hearing_v.get())
            self.update_lb(); self.add_btn.config(text="Добавить ученика", command=self.add_st)
            self.name_e.delete(0, tk.END); self.height_e.delete(0, tk.END)
        except: pass

    def delete_st(self):
        sel = self.lb.curselection()
        if sel: self.system.students.pop(sel[0]); self.update_lb()

    def update_lb(self):
        self.lb.delete(0, tk.END)
        for s in self.system.students: self.lb.insert(tk.END, f"#{s.number} {s.gender} {s.full_name} ({s.height}см)")

    def generate(self):
        if not self.system.students: return
        self.system.num_rows = int(self.rows_v.get()); self.system.desks_per_row = int(self.desks_v.get())
        self.current_arrangements = self.system.generate_seating_options()
        self.current_option = 0; self.show(); self.prev_b.config(state=tk.NORMAL); self.next_b.config(state=tk.NORMAL)

    def show(self):
        self.var_label.config(text=f"Вариант {self.current_option + 1} из 6")
        self.draw(self.current_arrangements[self.current_option])

    def prev(self):
        if self.current_option > 0: self.current_option -= 1; self.show()
    def next(self):
        if self.current_option < 5: self.current_option += 1; self.show()

    def draw(self, desks):
        self.canvas.delete("all")
        self.canvas.create_rectangle(250, 5, 550, 35, fill="#2c3e50")
        self.canvas.create_text(400, 20, text="ДОСКА / ЭКРАН", fill="white", font=("Tahoma", 12, "bold"))
        for d in desks:
            x, y = 100 + (d.row-1)*160, 70 + (d.position-1)*110
            self.canvas.create_rectangle(x, y, x+110, y+70, outline="#95a5a6", width=2)
            for i, s in enumerate(d.students):
                sx, sy = (x+28 if i==0 else x+82), y+35
                color = "#ffb6c1" if s.gender=="Ж" else "#87ceeb"
                # Жирная обводка для здоровья (Rule 3/4)
                w = 4 if s.needs_front_seat() else 1
                self.canvas.create_oval(sx-24, sy-24, sx+24, sy+24, fill=color, outline="#2c3e50", width=w)
                self.canvas.create_text(sx, sy, text=str(s.number), font=("Tahoma", 11, "bold"))
                name = s.full_name.split()[0][:10]
                self.canvas.create_text(sx, sy+38, text=name, font=("Tahoma", 10, "bold"))

    def export_w(self):
        if not self.system.students: return
        path = filedialog.asksaveasfilename(defaultextension=".docx", initialfile="Список.docx")
        if not path: return
        doc = Document(); doc.add_heading('Список класса', 0); table = doc.add_table(rows=1, cols=5); table.style = 'Table Grid'
        hdr = table.rows[0].cells; hdr[0].text, hdr[1].text, hdr[2].text, hdr[3].text, hdr[4].text = '№', 'ФИО', 'Рост', 'Пол', 'Здоровье'
        for s in self.system.students:
            row = table.add_row().cells
            row[0].text, row[1].text, row[2].text, row[3].text = str(s.number), s.full_name, str(s.height), s.gender
            row[4].text = f"Зрение: {s.vision.value}" if s.vision != Vision.NORMAL else "Норма"
        doc.save(path); messagebox.showinfo("OK", "Экспорт завершен")

    def import_w(self):
        path = filedialog.askopenfilename(filetypes=[("Word", "*.docx")])
        if not path: return
        try:
            doc = Document(path); added = 0
            for table in doc.tables:
                for row in table.rows[1:]:
                    cells = [c.text.strip() for c in row.cells]
                    if len(cells) >= 2:
                        name = cells[1] if len(cells) > 2 else cells[0]
                        h = int(''.join(filter(str.isdigit, cells[2]))) if len(cells)>2 else 155
                        g = "Ж" if "Ж" in " ".join(cells).upper() else "М"
                        self.system.add_student(name, h, g, Vision.NORMAL, Hearing.NORMAL); added += 1
            self.update_lb(); messagebox.showinfo("OK", f"Добавлено {added} учеников")
        except: pass

    def save_db(self):
        if not self.system.students: return
        win = tk.Toplevel(self.root); win.title("Сохранить"); win.geometry("300x100")
        ttk.Label(win, text="Имя класса:").pack(); ev = tk.StringVar(); ttk.Entry(win, textvariable=ev).pack()
        def ok():
            n = ev.get().strip(); df = "seating_data.json"; data = {}
            if not n: return
            if os.path.exists(df):
                with open(df, 'r', encoding='utf-8') as f: data = json.load(f)
            data[n] = {"rows": self.rows_v.get(), "desks": self.desks_v.get(),
                       "students": [{"name": s.full_name, "height": s.height, "gender": s.gender,
                                     "vision": s.vision.value, "hearing": s.hearing.value} for s in self.system.students]}
            with open(df, 'w', encoding='utf-8') as f: json.dump(data, f, ensure_ascii=False)
            win.destroy(); messagebox.showinfo("OK", "Сохранено")
        ttk.Button(win, text="OK", command=ok).pack()

    def load_db(self):
        if not os.path.exists("seating_data.json"): return
        win = tk.Toplevel(self.root); win.title("Загрузить"); lb = tk.Listbox(win, font=("Tahoma", 10)); lb.pack(fill=tk.BOTH, expand=True)
        with open("seating_data.json", 'r', encoding='utf-8') as f: data = json.load(f)
        for k in data.keys(): lb.insert(tk.END, k)
        def ok():
            s = lb.curselection()
            if not s: return
            d = data[lb.get(s[0])]; self.system.students = []; self.system.student_counter = 0
            self.rows_v.set(d["rows"]); self.desks_v.set(d["desks"])
            for st in d["students"]:
                v = next((v for v in Vision if v.value == st["vision"]), Vision.NORMAL)
                h = next((h for h in Hearing if h.value == st["hearing"]), Hearing.NORMAL)
                self.system.add_student(st["name"], st["height"], st["gender"], v, h)
            self.update_lb(); win.destroy()
        ttk.Button(win, text="Загрузить", command=ok).pack()

if __name__ == "__main__":
    root = tk.Tk(); app = SeatingApp(root); root.mainloop()
