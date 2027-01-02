import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime
import os
import random

from config import load_settings, MONTHS_RU, season_by_month
from utils import read_names_file
from calculator import compute_counts, total_stats
from scheduler import generate_schedule
from documents import (
    export_txt_report, export_journal_docx,
    build_report_docx, build_razdatka_docx
)
from settings_window import SettingsWindow


class LaundryApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.withdraw()
        self.title("ПорошокPRO v1.0 — Счётчик расхода порошка")
        self.geometry("1050x850")
        self.configure(bg="#F4F6F9")

        self.settings = load_settings()
        self.names = []
        self.platoon_names = {1: [], 2: []}
        self.balanced_counts = None
        self.schedule = []

        self.style = ttk.Style()
        self.style.theme_use('clam')
        self.style.configure("Treeview",
                             background="#FFFFFF",
                             foreground="#333333",
                             rowheight=25,
                             fieldbackground="#FFFFFF",
                             font=("Segoe UI", 9))
        self.style.configure("Treeview.Heading",
                             font=("Segoe UI", 10, "bold"),
                             background="#E0E6ED",
                             foreground="#1F2D3D")
        self.style.map("Treeview", background=[('selected', '#4A90E2')])

        self.create_menu()
        self.create_widgets()
        self.after(60, lambda: SplashScreen(self, on_finish=self._after_splash))

    def _after_splash(self):
        self.deiconify()
        self.lift()
        self.focus_force()

    def create_menu(self):
        menubar = tk.Menu(self)
        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(label="Импорт ФИО (общий список)", command=self.import_names)
        file_menu.add_command(label="Импорт ФИО (1 взвод)", command=lambda: self.import_platoon(1))
        file_menu.add_command(label="Импорт ФИО (2 взвод)", command=lambda: self.import_platoon(2))
        file_menu.add_separator()
        file_menu.add_command(label="Настройки", command=self.open_settings)
        file_menu.add_separator()
        file_menu.add_command(label="Рапорт (TXT)", command=self.export_report)
        file_menu.add_command(label="Журнал (DOCX)", command=self.generate_and_export_journal)
        file_menu.add_command(label="Создать рапорт и раздатку (DOCX)", command=self.create_report_and_razdatka)
        file_menu.add_separator()
        file_menu.add_command(label="Выход", command=self.quit)
        menubar.add_cascade(label="Файл", menu=file_menu)
        self.config(menu=menubar)

    def create_widgets(self):
        self._create_banner()

        table_frame = tk.Frame(self, bg="#F4F6F9")
        table_frame.pack(fill="both", expand=True, padx=20, pady=(10, 10))

        columns = ("name", "costume", "socks", "tshirt", "shorts", "form", "total")
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings", height=15)

        self.tree.heading("name", text="Имя ФИО")
        self.tree.heading("total", text="кол-во вещей")

        self.tree.column("name", width=200)
        self.tree.column("total", width=100, anchor="center")
        for col in columns[1:-1]:
            self.tree.column(col, width=90, anchor="center")

        scrollbar = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)

        self.tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        self.info_frame = tk.Frame(self, bg="#FFFFFF", bd=1, relief="solid")
        self.info_frame.pack(fill="x", padx=20, pady=5)

        font_bold = ("Segoe UI", 10, "bold")

        self.lbl_weight = tk.Label(self.info_frame, text="Вес: 0.00000", bg="#FFFFFF", fg="#2C3E50", font=font_bold)
        self.lbl_weight.pack(side="left", padx=20, pady=10)

        self.lbl_powder = tk.Label(self.info_frame, text="Порошок: 0.00000", bg="#FFFFFF", fg="#2C3E50", font=font_bold)
        self.lbl_powder.pack(side="left", padx=20, pady=10)

        self.lbl_total_items = tk.Label(self.info_frame, text="Всего вещей: 0", bg="#FFFFFF", fg="#2C3E50", font=font_bold)
        self.lbl_total_items.pack(side="right", padx=20, pady=10)

        self.lbl_per_day = tk.Label(self.info_frame, text="Вещей на день: 0.00", bg="#FFFFFF", fg="#2C3E50", font=font_bold)
        self.lbl_per_day.pack(side="right", padx=20, pady=10)

        control_frame = tk.LabelFrame(self, text=" Параметры расчёта ", bg="#F4F6F9", fg="#2C3E50", font=font_bold, padx=10, pady=10)
        control_frame.pack(fill="x", padx=20, pady=10)

        tk.Label(control_frame, text="Дата начала:", bg="#F4F6F9", font=("Segoe UI", 9)).grid(row=0, column=0, padx=5, sticky="e")
        self.start_date = tk.Entry(control_frame, width=12, font=("Segoe UI", 9), relief="solid", bd=1)
        self.start_date.insert(0, "26.11.2026")
        self.start_date.grid(row=0, column=1, padx=5)

        tk.Label(control_frame, text="Дата конца:", bg="#F4F6F9", font=("Segoe UI", 9)).grid(row=0, column=2, padx=5, sticky="e")
        self.end_date = tk.Entry(control_frame, width=12, font=("Segoe UI", 9), relief="solid", bd=1)
        self.end_date.insert(0, "25.12.2026")
        self.end_date.grid(row=0, column=3, padx=5)

        tk.Label(control_frame, text="Взвод:", bg="#F4F6F9", font=("Segoe UI", 9)).grid(row=0, column=4, padx=(20, 5), sticky="e")
        self.platoon_var = tk.IntVar(value=1)
        tk.Radiobutton(control_frame, text="1", variable=self.platoon_var, value=1, bg="#F4F6F9").grid(row=0, column=5)
        tk.Radiobutton(control_frame, text="2", variable=self.platoon_var, value=2, bg="#F4F6F9").grid(row=0, column=6)

        tk.Label(control_frame, text="Сезон:", bg="#F4F6F9", font=("Segoe UI", 9)).grid(row=0, column=7, padx=(20, 5), sticky="e")
        self.season_var = tk.StringVar(value="Лето")
        self.rb_summer = tk.Radiobutton(control_frame, text="Лето", variable=self.season_var, value="Лето", command=self.update_headers, bg="#F4F6F9")
        self.rb_summer.grid(row=0, column=8)
        self.rb_winter = tk.Radiobutton(control_frame, text="Зима", variable=self.season_var, value="Зима", command=self.update_headers, bg="#F4F6F9")
        self.rb_winter.grid(row=0, column=9)

        self.start_date.bind("<FocusOut>", self.update_season_from_date)
        self.end_date.bind("<FocusOut>", self.update_season_from_date)
        self.start_date.bind("<KeyRelease>", self.update_season_from_date)
        self.end_date.bind("<KeyRelease>", self.update_season_from_date)

        btn_frame = tk.Frame(self, bg="#F4F6F9")
        btn_frame.pack(fill="x", padx=20, pady=(10, 20))

        btn_style = {"font": ("Segoe UI", 11, "bold"), "relief": "flat", "bd": 0, "height": 2, "cursor": "hand2"}

        tk.Button(btn_frame, text="АВТОБАЛАНС", bg="#4CAF50", fg="white", activebackground="#45a049", command=self.autobalance, **btn_style).pack(side="left", expand=True, fill="x", padx=5)

        self.update_season_from_date()

    def _create_banner(self):
        banner = tk.Frame(self, bg="#1F2D3D", height=78)
        banner.pack(fill="x")
        banner.pack_propagate(False)

        c = tk.Canvas(banner, bg="#1F2D3D", height=78, highlightthickness=0)
        c.pack(fill="both", expand=True)
        self._banner_canvas = c
        c.bind("<Configure>", lambda e: self._draw_banner())
        self.after(60, self._draw_banner)

    def _draw_banner(self):
        c = self._banner_canvas
        c.delete("all")
        w = c.winfo_width()
        if w < 100:
            w = 1000
        cx = w // 2

        ex = cx - 190
        c.create_rectangle(ex, 18, ex + 52, 62, fill="#FFFFFF", outline="#4A90E2", width=2)
        c.create_oval(ex + 11, 29, ex + 41, 59, fill="#AED6F1", outline="#4A90E2", width=2)
        c.create_oval(ex + 16, 34, ex + 36, 54, fill="#D6EAF8", outline="#5DADE2", width=1)

        c.create_oval(ex + 58, 14, ex + 70, 26, outline="#F4D03F", width=2)
        c.create_oval(ex + 72, 28, ex + 80, 36, outline="#F4D03F", width=2)
        c.create_oval(ex + 54, 30, ex + 62, 38, outline="#F4D03F", width=2)

        c.create_text(cx, 26, text="ПорошокPRO",
                      fill="#FFFFFF", font=("Segoe UI", 18, "bold"), anchor="center")
        c.create_text(cx, 52, text="v1.0 — Счётчик расхода порошка",
                      fill="#AED6F1", font=("Segoe UI", 10), anchor="center")

        c.create_line(0, 76, w, 76, fill="#4A90E2", width=2)

    def update_season_from_date(self, event=None):
        try:
            end_dt = datetime.strptime(self.end_date.get(), "%d.%m.%Y")
        except ValueError:
            return
        correct = season_by_month(end_dt.month)
        self.season_var.set(correct)
        if correct == "Зима":
            self.rb_summer.config(state="disabled")
            self.rb_winter.config(state="normal")
        else:
            self.rb_winter.config(state="disabled")
            self.rb_summer.config(state="normal")
        self.update_headers()

    def update_headers(self):
        season = self.season_var.get()
        keys = list(self.settings[season].keys())
        self.tree.heading("costume", text=keys[0])
        self.tree.heading("socks", text=keys[1])
        self.tree.heading("tshirt", text=keys[2])
        self.tree.heading("shorts", text=keys[3])
        self.tree.heading("form", text=keys[4])

    def import_names(self):
        filepath = filedialog.askopenfilename(filetypes=[("Text files", "*.txt")])
        if not filepath:
            return
        names = read_names_file(filepath)
        if names is None:
            messagebox.showerror("Ошибка", "Не удалось определить кодировку файла.")
            return
        self.names = names
        self.balanced_counts = None
        self.schedule = []
        self.tree.delete(*self.tree.get_children())
        for name in self.names:
            self.tree.insert("", "end", values=(name, 0, 0, 0, 0, 0, 0))
        self.lbl_weight.config(text="Вес: 0.00000")
        self.lbl_powder.config(text="Порошок: 0.00000")
        self.lbl_total_items.config(text="Всего вещей: 0")
        self.lbl_per_day.config(text="Вещей на день: 0.00")
        messagebox.showinfo("Успех", f"Загружено {len(self.names)} человек.\nНажмите «АВТОБАЛАНС» для пересчёта.")

    def import_platoon(self, num):
        filepath = filedialog.askopenfilename(filetypes=[("Text files", "*.txt")])
        if not filepath:
            return
        names = read_names_file(filepath)
        if names is None:
            messagebox.showerror("Ошибка", "Не удалось определить кодировку файла.")
            return
        self.platoon_names[num] = names
        self.balanced_counts = None
        self.schedule = []
        self.lbl_weight.config(text="Вес: 0.00000")
        self.lbl_powder.config(text="Порошок: 0.00000")
        self.lbl_total_items.config(text="Всего вещей: 0")
        self.lbl_per_day.config(text="Вещей на день: 0.00")
        if self.names:
            self.tree.delete(*self.tree.get_children())
            for name in self.names:
                self.tree.insert("", "end", values=(name, 0, 0, 0, 0, 0, 0))
        messagebox.showinfo("Успех", f"Взвод {num}: загружено {len(names)} человек.\nНажмите «АВТОБАЛАНС» для пересчёта.")

    def open_settings(self):
        SettingsWindow(self)

    def autobalance(self):
        if not self.names:
            messagebox.showwarning("Внимание", "Сначала импортируйте список ФИО!")
            return

        try:
            start_dt = datetime.strptime(self.start_date.get(), "%d.%m.%Y")
            end_dt = datetime.strptime(self.end_date.get(), "%d.%m.%Y")
        except ValueError:
            messagebox.showerror("Ошибка", "Неверный формат даты.")
            return

        season = self.season_var.get()
        items = self.settings[season]
        n = len(self.names)
        form_limit = 2 * n

        counts = compute_counts(self.settings, n, start_dt, end_dt, season, form_limit)
        self.balanced_counts = counts

        total_items, total_w, total_p = total_stats(counts, self.settings, season)
        self.lbl_weight.config(text=f"Вес: {total_w:.5f}")
        self.lbl_powder.config(text=f"Порошок: {total_p:.5f}")
        self.lbl_total_items.config(text=f"Всего вещей: {total_items}")

        days_count = (end_dt - start_dt).days + 1
        self.lbl_per_day.config(text=f"Вещей на день: {total_items / days_count:.2f}")

        flat_pool = []
        for item, c in counts.items():
            flat_pool.extend([item] * c)
        random.shuffle(flat_pool)

        person_counts = {name: {item: 0 for item in items} for name in self.names}
        for i, item in enumerate(flat_pool):
            name = self.names[i % len(self.names)]
            person_counts[name][item] += 1

        self.tree.delete(*self.tree.get_children())
        keys = list(items.keys())
        for name in self.names:
            row = [name]
            total_person = 0
            for key in keys:
                c = person_counts[name][key]
                row.append(c)
                total_person += c
            row.append(total_person)
            self.tree.insert("", "end", values=tuple(row))

        messagebox.showinfo("Автобаланс", "Балансировка завершена!")

    def generate_and_export_journal(self):
        if not self.balanced_counts:
            messagebox.showwarning("Внимание", "Сначала нажмите 'Автобаланс'!")
            return

        try:
            start_dt = datetime.strptime(self.start_date.get(), "%d.%m.%Y")
            end_dt = datetime.strptime(self.end_date.get(), "%d.%m.%Y")
        except ValueError:
            messagebox.showerror("Ошибка", "Неверный формат даты.")
            return

        season = self.season_var.get()
        self.schedule = generate_schedule(self.balanced_counts, self.names, start_dt, end_dt, season, self.platoon_var.get())

        month_name = MONTHS_RU[end_dt.month - 1].lower()
        filename = f"Журнал {self.platoon_var.get()} взвод {month_name.capitalize()} {season}.docx"

        filepath = filedialog.asksaveasfilename(
            defaultextension=".docx", initialfile=filename,
            filetypes=[("Word Document", "*.docx")]
        )
        if not filepath:
            return

        export_journal_docx(filepath, self.schedule)
        messagebox.showinfo("Успех", f"Журнал создан и сохранен:\n{filepath}")

    def export_report(self):
        if not self.balanced_counts:
            messagebox.showwarning("Внимание", "Сначала нажмите 'Автобаланс'!")
            return

        season = self.season_var.get()
        end_dt = datetime.strptime(self.end_date.get(), "%d.%m.%Y")
        month_name = MONTHS_RU[end_dt.month - 1].lower()
        filename = f"Рапорт {self.platoon_var.get()} взвод {month_name.capitalize()} {season}.txt"

        filepath = filedialog.asksaveasfilename(
            defaultextension=".txt", initialfile=filename,
            filetypes=[("Text files", "*.txt")]
        )
        if not filepath:
            return

        export_txt_report(
            filepath, self.balanced_counts, self.settings, season,
            self.start_date.get(), self.end_date.get()
        )
        messagebox.showinfo("Успех", f"Рапорт сохранен:\n{filepath}")

    def create_report_and_razdatka(self):
        if not self.platoon_names[1]:
            filepath = filedialog.askopenfilename(
                title="Выберите список 1 взвода",
                filetypes=[("Text files", "*.txt")]
            )
            if not filepath:
                return
            names = read_names_file(filepath)
            if names is None:
                messagebox.showerror("Ошибка", "Не удалось определить кодировку файла (1 взвод).")
                return
            self.platoon_names[1] = names

        if not self.platoon_names[2]:
            filepath = filedialog.askopenfilename(
                title="Выберите список 2 взвода",
                filetypes=[("Text files", "*.txt")]
            )
            if not filepath:
                return
            names = read_names_file(filepath)
            if names is None:
                messagebox.showerror("Ошибка", "Не удалось определить кодировку файла (2 взвод).")
                return
            self.platoon_names[2] = names

        p1 = self.platoon_names[1]
        p2 = self.platoon_names[2]
        all_names = p1 + p2
        names_str = "\n".join(all_names)
        if not messagebox.askyesno(
            "Подтверждение",
            f"Список всей роты загружен, создаём раздатку?\n\n{names_str}"
        ):
            return

        try:
            start_dt = datetime.strptime(self.start_date.get(), "%d.%m.%Y")
            end_dt = datetime.strptime(self.end_date.get(), "%d.%m.%Y")
        except ValueError:
            messagebox.showerror("Ошибка", "Неверный формат даты.")
            return

        month_idx = end_dt.month
        month_name = MONTHS_RU[month_idx - 1].lower()
        year = end_dt.year
        season = season_by_month(month_idx)
        total_names = all_names
        total_people = len(total_names)

        form_limit = 2 * total_people
        counts = compute_counts(self.settings, total_people, start_dt, end_dt, season, form_limit)

        folder = filedialog.askdirectory(title="Выберите папку для сохранения документов")
        if not folder:
            return

        report_path = os.path.join(folder, f"Рапорт на порошок {month_name}.docx")
        razd_path = os.path.join(folder, f"Р(С)В порошок {month_name}.docx")

        import traceback
        try:
            build_report_docx(report_path, counts, self.settings, season, start_dt, end_dt,
                              month_name, month_idx, year, total_names)
        except Exception as e:
            messagebox.showerror("Ошибка (рапорт)", f"{e}\n\n{traceback.format_exc()}")
            return

        try:
            build_razdatka_docx(razd_path, month_name, year, start_dt, end_dt, p1, p2, total_people, counts, season, self.settings)
        except Exception as e:
            messagebox.showerror("Ошибка (раздатка)", f"{e}\n\n{traceback.format_exc()}")
            return

        messagebox.showinfo("Успех", f"Документы сохранены:\n{report_path}\n{razd_path}")


class SplashScreen(tk.Toplevel):
    MESSAGES = [
        (0, 33, "Взвешиваем порошок…"),
        (33, 66, "Засыпаем в стиральную машинку…"),
        (66, 101, "Запускаем…"),
    ]

    def __init__(self, master, on_finish=None):
        super().__init__(master)
        self.on_finish = on_finish
        self.overrideredirect(True)

        w, h = 420, 200
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        x = (sw - w) // 2
        y = (sh - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.configure(bg="#1F2D3D")

        tk.Label(self, text="ПорошокPRO", bg="#1F2D3D", fg="#FFFFFF",
                 font=("Segoe UI", 22, "bold")).pack(pady=(26, 2))
        tk.Label(self, text="v1.0 — Счётчик расхода порошка", bg="#1F2D3D",
                 fg="#AED6F1", font=("Segoe UI", 10)).pack()

        self.msg_label = tk.Label(self, text="", bg="#1F2D3D", fg="#F4D03F",
                                  font=("Segoe UI", 10))
        self.msg_label.pack(pady=(16, 8))

        self.progress = ttk.Progressbar(self, mode="determinate",
                                        length=340, maximum=100)
        self.progress.pack(pady=(0, 18))

        self._p = 0.0
        self.after(60, self._tick)

    def _current_message(self):
        for a, b, msg in self.MESSAGES:
            if a <= self._p < b:
                return msg
        return self.MESSAGES[-1][2]

    def _tick(self):
        self._p += random.uniform(2.0, 5.0)
        if self._p > 100:
            self._p = 100
        self.progress["value"] = self._p
        self.msg_label.config(text=self._current_message())
        if self._p >= 100:
            self.after(280, self._finish)
        else:
            self.after(90, self._tick)

    def _finish(self):
        if self.on_finish:
            self.on_finish()
        self.destroy()


if __name__ == "__main__":
    app = LaundryApp()
    app.mainloop()
