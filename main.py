import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime, timedelta
import random
import json
import os
from docx import Document

# --- Настройки по умолчанию ---
DEFAULT_SETTINGS = {
    "Зима": {
        "Костюм сп.": {"weight": 0.640, "powder": 0.0192},
        "носки х/б.": {"weight": 0.090, "powder": 0.0027},
        "футболка сп.": {"weight": 0.200, "powder": 0.0060},
        "шорты": {"weight": 0.125, "powder": 0.00375},
        "форма ВКПО": {"weight": 1.280, "powder": 0.0384}
    },
    "Лето": {
        "Костюм сп.": {"weight": 0.640, "powder": 0.0192},
        "носки беж.": {"weight": 0.090, "powder": 0.0027},
        "футболка сп.": {"weight": 0.200, "powder": 0.0060},
        "шорты": {"weight": 0.125, "powder": 0.00375},
        "форма беж.": {"weight": 1.280, "powder": 0.0384}
    }
}
SETTINGS_FILE = "settings.json"


def load_settings():
    if os.path.exists(SETTINGS_FILE):
        try:
            with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return DEFAULT_SETTINGS


def save_settings(settings):
    with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
        json.dump(settings, f, ensure_ascii=False, indent=4)


class LaundryApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Счётчик расхода порошка")
        self.geometry("1050x850")
        self.configure(bg="#F4F6F9")

        self.settings = load_settings()
        self.names = []
        self.balanced_counts = None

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

    def create_menu(self):
        menubar = tk.Menu(self)
        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(label="Импорт ФИО", command=self.import_names)
        file_menu.add_command(label="Настройки", command=self.open_settings)
        file_menu.add_separator()
        file_menu.add_command(label="Рапорт (TXT)", command=self.export_report)
        file_menu.add_command(label="Журнал (DOCX)", command=self.generate_and_export_journal)
        file_menu.add_separator()
        file_menu.add_command(label="Выход", command=self.quit)
        menubar.add_cascade(label="Файл", menu=file_menu)
        self.config(menu=menubar)

    def create_widgets(self):
        table_frame = tk.Frame(self, bg="#F4F6F9")
        table_frame.pack(fill="both", expand=True, padx=20, pady=(20, 10))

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
        rb_summer = tk.Radiobutton(control_frame, text="Лето", variable=self.season_var, value="Лето", command=self.update_headers, bg="#F4F6F9")
        rb_summer.grid(row=0, column=8)
        rb_winter = tk.Radiobutton(control_frame, text="Зима", variable=self.season_var, value="Зима", command=self.update_headers, bg="#F4F6F9")
        rb_winter.grid(row=0, column=9)

        btn_frame = tk.Frame(self, bg="#F4F6F9")
        btn_frame.pack(fill="x", padx=20, pady=(10, 20))

        btn_style = {"font": ("Segoe UI", 11, "bold"), "relief": "flat", "bd": 0, "height": 2, "cursor": "hand2"}

        tk.Button(btn_frame, text="АВТОБАЛАНС", bg="#4CAF50", fg="white", activebackground="#45a049", command=self.autobalance, **btn_style).pack(side="left", expand=True, fill="x", padx=5)
        tk.Button(btn_frame, text="СОЗДАТЬ ЖУРНАЛ (DOCX)", bg="#2196F3", fg="white", activebackground="#1e88e5", command=self.generate_and_export_journal, **btn_style).pack(side="left", expand=True, fill="x", padx=5)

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

        encodings = ['utf-8', 'windows-1251', 'cp866']
        content = None
        for enc in encodings:
            try:
                with open(filepath, "r", encoding=enc) as f:
                    content = f.read()
                break
            except UnicodeDecodeError:
                continue

        if content is None:
            messagebox.showerror("Ошибка", "Не удалось определить кодировку файла.")
            return

        self.names = [line.strip() for line in content.splitlines() if line.strip()]
        self.tree.delete(*self.tree.get_children())
        for name in self.names:
            self.tree.insert("", "end", values=(name, 0, 0, 0, 0, 0, 0))
        messagebox.showinfo("Успех", f"Загружено {len(self.names)} человек.")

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

        small = len(self.names) < 20
        scale = len(self.names) / 20.0
        eff_scale = 0.5 if small else scale

        if small:
            base_w = 50.0
            target_items = 148
            form_limit = 20
        else:
            base_w = 100.0 * scale
            target_items = int(297 * scale)
            form_limit = 40

        min_w = round(base_w - 0.01, 4)
        max_w = round(base_w + 0.01, 4)
        min_p = round(base_w * 0.03 - 0.0003, 5)
        max_p = round(base_w * 0.03 + 0.0003, 5)

        possible_targets = []
        steps = int(round((max_w - min_w) / 0.005))
        for i in range(steps + 1):
            val = round(min_w + i * 0.005, 3)
            if val <= max_w + 1e-6:
                possible_targets.append(val)

        chosen_target_w = random.choice(possible_targets)
        chosen_target_p = round(chosen_target_w * 0.03, 5)

        saturdays = []
        curr = start_dt
        while curr <= end_dt:
            if curr.weekday() == 5:
                saturdays.append(curr)
            curr += timedelta(days=1)

        form_name = "форма ВКПО" if season == "Зима" else "форма беж."
        form_count = min(len(saturdays) * 10, form_limit)
        form_w = form_count * items[form_name]["weight"]
        form_p = form_count * items[form_name]["powder"]

        socks_name = "носки х/б." if season == "Зима" else "носки беж."
        min_socks = max(1, int(115 * eff_scale))
        max_socks = max(min_socks, int(130 * eff_scale))

        costume_key = "Костюм сп."
        tshirt_key = "футболка сп."
        shorts_key = "шорты"

        min_costume = 1
        min_tshirt = 1
        min_shorts = max(1, int(30 * eff_scale))

        best = None

        for socks_count in range(min_socks, max_socks + 1):
            rem_items = target_items - socks_count - form_count
            if rem_items < min_costume + min_tshirt + min_shorts:
                continue

            socks_w = socks_count * items[socks_name]["weight"]
            socks_p = socks_count * items[socks_name]["powder"]

            for x in range(min_costume, rem_items - min_tshirt - min_shorts + 1):
                max_z = rem_items - x - min_tshirt
                for z in range(min_shorts, max_z + 1):
                    y = rem_items - x - z
                    if y < min_tshirt:
                        continue

                    cand_w = round(
                        socks_w + form_w +
                        x * items[costume_key]["weight"] +
                        y * items[tshirt_key]["weight"] +
                        z * items[shorts_key]["weight"], 4
                    )

                    if cand_w < min_w - 1e-6 or cand_w > max_w + 1e-6:
                        continue

                    cand_p = round(
                        socks_p + form_p +
                        x * items[costume_key]["powder"] +
                        y * items[tshirt_key]["powder"] +
                        z * items[shorts_key]["powder"], 5
                    )

                    if cand_p < min_p - 1e-6 or cand_p > max_p + 1e-6:
                        continue

                    diff = abs(cand_w - chosen_target_w) + abs(cand_p - chosen_target_p) * 50

                    if best is None or diff < best[0]:
                        best = (diff, socks_count, x, y, z)

        if best is None:
            socks_count = min_socks
            rem_items = target_items - socks_count - form_count
            x = max(min_costume, rem_items // 3)
            z = max(min_shorts, rem_items // 3)
            y = max(min_tshirt, rem_items - x - z)
        else:
            _, socks_count, x, y, z = best

        pool_others = [costume_key] * x + [tshirt_key] * y + [shorts_key] * z

        counts = {k: 0 for k in items.keys()}
        counts[socks_name] = socks_count
        counts[form_name] = form_count
        for item in pool_others:
            counts[item] += 1

        self.balanced_counts = counts
        total_w = round(sum(counts[k] * items[k]["weight"] for k in counts), 5)
        total_p = round(sum(counts[k] * items[k]["powder"] for k in counts), 5)

        self.lbl_weight.config(text=f"Вес: {total_w:.5f}")
        self.lbl_powder.config(text=f"Порошок: {total_p:.5f}")
        self.lbl_total_items.config(text=f"Всего вещей: {sum(counts.values())}")

        days_count = (end_dt - start_dt).days + 1
        self.lbl_per_day.config(text=f"Вещей на день: {sum(counts.values()) / days_count:.2f}")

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

    def _build_nonform_sequence(self, counts, max_run=3):
        """Строит последовательность не-форм так, чтобы не было больше max_run одинаковых подряд."""
        remaining = {k: v for k, v in counts.items() if v > 0}
        seq = []
        last = None
        run = 0
        total = sum(remaining.values())

        for _ in range(total):
            candidates = [
                k for k, v in remaining.items()
                if v > 0 and not (k == last and run >= max_run)
            ]
            if not candidates:
                candidates = [k for k, v in remaining.items() if v > 0]

            max_cnt = max(remaining[k] for k in candidates)
            top = [k for k in candidates if remaining[k] == max_cnt]
            choice = random.choice(top)

            seq.append(choice)
            remaining[choice] -= 1

            if choice == last:
                run += 1
            else:
                last = choice
                run = 1

        return seq

    def generate_schedule(self):
        if not self.balanced_counts:
            messagebox.showwarning("Внимание", "Сначала нажмите 'Автобаланс'!")
            return None

        start_dt = datetime.strptime(self.start_date.get(), "%d.%m.%Y")
        end_dt = datetime.strptime(self.end_date.get(), "%d.%m.%Y")
        season = self.season_var.get()
        form_name = "форма ВКПО" if season == "Зима" else "форма беж."

        dates = []
        curr = start_dt
        while curr <= end_dt:
            dates.append(curr)
            curr += timedelta(days=1)

        days_count = len(dates)

        # 1. Формы — только по субботам, до 10 шт. Формы исключены из правила "не более 3 подряд".
        forms_per_day = [0] * days_count
        forms_left = self.balanced_counts.get(form_name, 0)
        for i, date in enumerate(dates):
            if date.weekday() == 5 and forms_left > 0:
                take = min(10, forms_left)
                forms_per_day[i] = take
                forms_left -= take

        # 2. Остальные вещи — последовательность с ограничением max_run=3.
        others_counts = {
            k: v for k, v in self.balanced_counts.items()
            if k != form_name and v > 0
        }
        others_seq = self._build_nonform_sequence(others_counts, max_run=3)
        others_total = len(others_seq)

        # 3. Распределяем остальные вещи по дням, балансируя общее количество (формы + остальные).
        others_per_day = [0] * days_count
        for _ in range(others_total):
            min_total = min(
                forms_per_day[i] + others_per_day[i] for i in range(days_count)
            )
            candidates = [
                i for i in range(days_count)
                if forms_per_day[i] + others_per_day[i] == min_total
            ]
            idx = random.choice(candidates)
            others_per_day[idx] += 1

        # 4. Гарантия, что в последний день не менее 3 вещей.
        last = days_count - 1
        while forms_per_day[last] + others_per_day[last] < 3:
            donor = None
            for j in range(days_count - 1, -1, -1):
                if j == last:
                    continue
                if forms_per_day[j] + others_per_day[j] > 3 and others_per_day[j] > 0:
                    donor = j
                    break
            if donor is None:
                break
            others_per_day[donor] -= 1
            others_per_day[last] += 1

        # 5. Собираем журнал.
        self.schedule = []
        name_idx = 0
        pos = 0

        for i, date in enumerate(dates):
            day_items = []

            # В субботу сначала идут формы (их может быть много подряд — это разрешено).
            if forms_per_day[i] > 0:
                day_items.extend([form_name] * forms_per_day[i])

            cnt = others_per_day[i]
            day_items.extend(others_seq[pos:pos + cnt])
            pos += cnt

            for item in day_items:
                name = self.names[name_idx % len(self.names)]
                self.schedule.append((date.strftime("%d.%m.%Y"), name, item))
                name_idx += 1

        return True

    def export_report(self):
        if not self.balanced_counts:
            messagebox.showwarning("Внимание", "Сначала нажмите 'Автобаланс'!")
            return

        season = self.season_var.get()
        items = self.settings[season]
        end_dt = datetime.strptime(self.end_date.get(), "%d.%m.%Y")
        months_ru = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
                     "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]
        month_name = months_ru[end_dt.month - 1]
        filename = f"Рапорт {self.platoon_var.get()} взвод {month_name} {season}.txt"

        filepath = filedialog.asksaveasfilename(
            defaultextension=".txt", initialfile=filename,
            filetypes=[("Text files", "*.txt")]
        )
        if not filepath:
            return

        counts = self.balanced_counts
        total_items = sum(counts.values())
        total_w = round(sum(counts[k] * items[k]["weight"] for k in counts), 5)
        total_p = round(sum(counts[k] * items[k]["powder"] for k in counts), 5)

        with open(filepath, "w", encoding="utf-8") as f:
            f.write("=================================================================\n")
            f.write("СВОДКА ПО КОЛИЧЕСТВУ ВЕЩЕЙ\n")
            f.write("=================================================================\n\n")
            f.write(f"Дата создания: {datetime.now().strftime('%d.%m.%Y %H:%M:%S')}\n\n")
            f.write(f"Период: {self.start_date.get()} - {self.end_date.get()}\n\n")
            f.write("-----------------------------------------------------------------\n")
            f.write("КОЛИЧЕСТВО ВЕЩЕЙ КАЖДОГО ВИДА:\n")
            f.write("-----------------------------------------------------------------\n\n")

            idx = 1
            for item_name, count in counts.items():
                if count > 0:
                    w = count * items[item_name]["weight"]
                    p = count * items[item_name]["powder"]
                    f.write(f"{idx}. {item_name:<20} : {count:5} шт. : {w:8.3f} кг. : {p:8.5f} кг. \n")
                    idx += 1

            f.write("\n-----------------------------------------------------------------\n")
            f.write(f"ВСЕГО ВЕЩЕЙ             : {total_items:5} шт. : {total_w:8.3f} кг. : {total_p:8.5f} кг. \n")
            f.write("-----------------------------------------------------------------\n")

        messagebox.showinfo("Успех", f"Рапорт сохранен:\n{filepath}")

    def generate_and_export_journal(self):
        if not self.generate_schedule():
            return

        season = self.season_var.get()
        end_dt = datetime.strptime(self.end_date.get(), "%d.%m.%Y")
        months_ru = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
                     "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]
        month_name = months_ru[end_dt.month - 1]
        filename = f"Журнал {self.platoon_var.get()} взвод {month_name} {season}.docx"

        filepath = filedialog.asksaveasfilename(
            defaultextension=".docx", initialfile=filename,
            filetypes=[("Word Document", "*.docx")]
        )
        if not filepath:
            return

        doc = Document()
        table = doc.add_table(rows=0, cols=3)

        for row_data in self.schedule:
            row_cells = table.add_row().cells
            row_cells[0].text = row_data[0]
            row_cells[1].text = row_data[1]
            row_cells[2].text = row_data[2]

        doc.save(filepath)
        messagebox.showinfo("Успех", f"Журнал создан и сохранен:\n{filepath}")


class SettingsWindow(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("Настройки веса и порошка")
        self.geometry("550x500")
        self.configure(bg="#F4F6F9")
        self.parent = parent
        self.entries = {}

        row = 0
        tk.Label(self, text="Сезон", bg="#F4F6F9", font=("Segoe UI", 9, "bold")).grid(row=row, column=0, pady=5)
        tk.Label(self, text="Вещь", bg="#F4F6F9", font=("Segoe UI", 9, "bold")).grid(row=row, column=1, pady=5)
        tk.Label(self, text="Вес (кг)", bg="#F4F6F9", font=("Segoe UI", 9, "bold")).grid(row=row, column=2, pady=5)
        tk.Label(self, text="Порошок (кг)", bg="#F4F6F9", font=("Segoe UI", 9, "bold")).grid(row=row, column=3, pady=5)
        row += 1

        for season, items in parent.settings.items():
            for item_name, values in items.items():
                tk.Label(self, text=season, bg="#F4F6F9").grid(row=row, column=0, sticky="w", padx=5)
                tk.Label(self, text=item_name, bg="#F4F6F9").grid(row=row, column=1, sticky="w", padx=5)

                w_entry = tk.Entry(self, width=10, font=("Segoe UI", 9), relief="solid", bd=1)
                w_entry.insert(0, str(values["weight"]))
                w_entry.grid(row=row, column=2, padx=5, pady=2)

                p_entry = tk.Entry(self, width=10, font=("Segoe UI", 9), relief="solid", bd=1)
                p_entry.insert(0, str(values["powder"]))
                p_entry.grid(row=row, column=3, padx=5, pady=2)

                self.entries[(season, item_name)] = (w_entry, p_entry)
                row += 1

        tk.Button(self, text="СОХРАНИТЬ", bg="#4CAF50", fg="white",
                  font=("Segoe UI", 10, "bold"), relief="flat", bd=0, height=2,
                  command=self.save, cursor="hand2").grid(row=row, column=0, columnspan=4, pady=20, sticky="ew", padx=20)

    def save(self):
        for (season, item_name), (w_entry, p_entry) in self.entries.items():
            try:
                self.parent.settings[season][item_name]["weight"] = float(w_entry.get())
                self.parent.settings[season][item_name]["powder"] = float(p_entry.get())
            except ValueError:
                messagebox.showerror("Ошибка", "Введите корректные числа!")
                return

        save_settings(self.parent.settings)
        messagebox.showinfo("Успех", "Настройки сохранены!")
        self.destroy()


if __name__ == "__main__":
    app = LaundryApp()
    app.mainloop()
