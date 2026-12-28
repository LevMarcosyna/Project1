import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime, timedelta
import random
import json
import os
from docx import Document

POWDER_RATIO = 0.03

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

MONTHS_RU = [
    "Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
    "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"
]


def normalize_settings(settings):
    for season, items in settings.items():
        for item_name, values in items.items():
            try:
                w = float(values.get("weight", 0))
            except Exception:
                w = 0.0
            values["weight"] = w
            values["powder"] = round(w * POWDER_RATIO, 6)
    return settings


def load_settings():
    if os.path.exists(SETTINGS_FILE):
        try:
            with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            return normalize_settings(data)
        except Exception:
            pass
    return normalize_settings(json.loads(json.dumps(DEFAULT_SETTINGS)))


def save_settings(settings):
    normalize_settings(settings)
    with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
        json.dump(settings, f, ensure_ascii=False, indent=4)


def kg_g(kg):
    g = int(round(kg * 1000))
    return g // 1000, g % 1000


class LaundryApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Счётчик расхода порошка")
        self.geometry("1050x850")
        self.configure(bg="#F4F6F9")

        self.settings = load_settings()
        self.names = []
        self.platoon_names = {1: [], 2: []}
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

    def _read_names_file(self):
        filepath = filedialog.askopenfilename(filetypes=[("Text files", "*.txt")])
        if not filepath:
            return None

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
            return None

        lines = [line.strip() for line in content.splitlines() if line.strip()]
        cleaned = []
        for line in lines:
            if line[:1].isdigit():
                parts = line.split('.', 1)
                if len(parts) == 2 and parts[0].strip().isdigit():
                    line = parts[1].strip()
            cleaned.append(line)
        return cleaned

    def import_names(self):
        names = self._read_names_file()
        if names is None:
            return
        self.names = names
        self.tree.delete(*self.tree.get_children())
        for name in self.names:
            self.tree.insert("", "end", values=(name, 0, 0, 0, 0, 0, 0))
        messagebox.showinfo("Успех", f"Загружено {len(self.names)} человек.")

    def import_platoon(self, num):
        names = self._read_names_file()
        if names is None:
            return
        self.platoon_names[num] = names
        messagebox.showinfo("Успех", f"Взвод {num}: загружено {len(names)} человек.")

    def open_settings(self):
        SettingsWindow(self)

    def _compute_report_counts(self, names, start_dt, end_dt, season, form_limit):
        items = self.settings[season]
        normalize_settings(self.settings)

        total_people = len(names)
        scale = total_people / 20.0
        base_w = 100.0 * scale
        target_items = int(297 * scale)

        min_w = round(base_w - 0.01, 4)
        max_w = round(base_w + 0.01, 4)
        min_p = round(base_w * POWDER_RATIO - 0.0003, 5)
        max_p = round(base_w * POWDER_RATIO + 0.0003, 5)

        chosen_target_w = random.uniform(min_w, max_w)
        chosen_target_p = round(chosen_target_w * POWDER_RATIO, 5)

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
        min_socks = max(1, int(115 * scale))
        max_socks = max(min_socks, int(130 * scale))

        costume_key = "Костюм сп."
        tshirt_key = "футболка сп."
        shorts_key = "шорты"

        min_costume = 1
        min_tshirt = 1
        min_shorts = max(1, int(30 * scale))

        best_valid = None
        best_any = None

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

                    cand_p = round(
                        socks_p + form_p +
                        x * items[costume_key]["powder"] +
                        y * items[tshirt_key]["powder"] +
                        z * items[shorts_key]["powder"], 5
                    )

                    diff_any = abs(cand_w - base_w)
                    if best_any is None or diff_any < best_any[0]:
                        best_any = (diff_any, socks_count, x, y, z)

                    if cand_w < min_w - 1e-6 or cand_w > max_w + 1e-6:
                        continue
                    if cand_p < min_p - 1e-6 or cand_p > max_p + 1e-6:
                        continue

                    diff = abs(cand_w - chosen_target_w) + abs(cand_p - chosen_target_p) * 50
                    if best_valid is None or diff < best_valid[0]:
                        best_valid = (diff, socks_count, x, y, z)

        if best_valid is not None:
            _, socks_count, x, y, z = best_valid
        elif best_any is not None:
            _, socks_count, x, y, z = best_any
        else:
            socks_count = min_socks
            rem_items = target_items - socks_count - form_count
            x = max(min_costume, rem_items // 3)
            z = max(min_shorts, rem_items // 3)
            y = max(min_tshirt, rem_items - x - z)

        pool_others = [costume_key] * x + [tshirt_key] * y + [shorts_key] * z

        counts = {k: 0 for k in items.keys()}
        counts[socks_name] = socks_count
        counts[form_name] = form_count
        for item in pool_others:
            counts[item] += 1

        return counts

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
        normalize_settings(self.settings)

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
        min_p = round(base_w * POWDER_RATIO - 0.0003, 5)
        max_p = round(base_w * POWDER_RATIO + 0.0003, 5)

        chosen_target_w = random.uniform(min_w, max_w)
        chosen_target_p = round(chosen_target_w * POWDER_RATIO, 5)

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

        best_valid = None
        best_any = None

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

                    cand_p = round(
                        socks_p + form_p +
                        x * items[costume_key]["powder"] +
                        y * items[tshirt_key]["powder"] +
                        z * items[shorts_key]["powder"], 5
                    )

                    diff_any = abs(cand_w - base_w)
                    if best_any is None or diff_any < best_any[0]:
                        best_any = (diff_any, socks_count, x, y, z)

                    if cand_w < min_w - 1e-6 or cand_w > max_w + 1e-6:
                        continue
                    if cand_p < min_p - 1e-6 or cand_p > max_p + 1e-6:
                        continue

                    diff = abs(cand_w - chosen_target_w) + abs(cand_p - chosen_target_p) * 50
                    if best_valid is None or diff < best_valid[0]:
                        best_valid = (diff, socks_count, x, y, z)

        if best_valid is not None:
            _, socks_count, x, y, z = best_valid
        elif best_any is not None:
            _, socks_count, x, y, z = best_any
        else:
            socks_count = min_socks
            rem_items = target_items - socks_count - form_count
            x = max(min_costume, rem_items // 3)
            z = max(min_shorts, rem_items // 3)
            y = max(min_tshirt, rem_items - x - z)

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

    def _randomize_sequence(self, seq, max_run=3, attempts=2000):
        n = len(seq)
        if n < 2:
            return seq
        for _ in range(attempts):
            i, j = random.sample(range(n), 2)
            if seq[i] == seq[j]:
                continue
            seq[i], seq[j] = seq[j], seq[i]
            ok = True
            run = 1
            for k in range(1, n):
                if seq[k] == seq[k - 1]:
                    run += 1
                    if run > max_run:
                        ok = False
                        break
                else:
                    run = 1
            if not ok:
                seq[i], seq[j] = seq[j], seq[i]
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

        forms_per_day = [0] * days_count
        forms_left = self.balanced_counts.get(form_name, 0)
        for i, date in enumerate(dates):
            if date.weekday() == 5 and forms_left > 0:
                take = min(10, forms_left)
                forms_per_day[i] = take
                forms_left -= take

        others_counts = {
            k: v for k, v in self.balanced_counts.items()
            if k != form_name and v > 0
        }
        others_seq = self._build_nonform_sequence(others_counts, max_run=3)
        others_seq = self._randomize_sequence(others_seq, max_run=3)
        others_total = len(others_seq)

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

        self.schedule = []
        name_idx = 0
        pos = 0

        for i, date in enumerate(dates):
            day_items = []

            if forms_per_day[i] > 0:
                day_items.extend([form_name] * forms_per_day[i])

            cnt = others_per_day[i]
            day_items.extend(others_seq[pos:pos + cnt])
            pos += cnt

            for item in day_items:
                name = self.names[name_idx % len(self.names)]
                display_item = "костюм сп." if item == "Костюм сп." else item
                self.schedule.append((date.strftime("%d.%m.%Y"), name, display_item))
                name_idx += 1

        return True

    def export_report(self):
        if not self.balanced_counts:
            messagebox.showwarning("Внимание", "Сначала нажмите 'Автобаланс'!")
            return

        season = self.season_var.get()
        items = self.settings[season]
        end_dt = datetime.strptime(self.end_date.get(), "%d.%m.%Y")
        month_name = MONTHS_RU[end_dt.month - 1].lower()
        filename = f"Рапорт {self.platoon_var.get()} взвод {month_name.capitalize()} {season}.txt"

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
        month_name = MONTHS_RU[end_dt.month - 1].lower()
        filename = f"Журнал {self.platoon_var.get()} взвод {month_name.capitalize()} {season}.docx"

        filepath = filedialog.asksaveasfilename(
            defaultextension=".docx", initialfile=filename,
            filetypes=[("Word Document", "*.docx")]
        )
        if not filepath:
            return

        doc = Document()
        table = doc.add_table(rows=0, cols=3)
        table.style = "Table Grid"

        for row_data in self.schedule:
            row_cells = table.add_row().cells
            row_cells[0].text = row_data[0]
            row_cells[1].text = row_data[1]
            row_cells[2].text = row_data[2]

        doc.save(filepath)
        messagebox.showinfo("Успех", f"Журнал создан и сохранен:\n{filepath}")

    def _season_by_month(self, month):
        if month in (10, 11, 12, 1, 2, 3, 4, 5):
            return "Зима"
        return "Лето"

    def _distribute_daily(self, total, days):
        base = total // days
        rem = total % days
        arr = [base] * days
        indices = list(range(days))
        random.shuffle(indices)
        for i in indices[:rem]:
            arr[i] += 1
        return arr

    def create_report_and_razdatka(self):
        p1 = self.platoon_names[1]
        p2 = self.platoon_names[2]
        if not p1 or not p2:
            messagebox.showwarning("Внимание", "Сначала загрузите списки 1 и 2 взвода!")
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
        season = self._season_by_month(month_idx)
        total_names = p1 + p2
        total_people = len(total_names)

        form_limit = 20 if total_people <= 20 else total_people
        counts = self._compute_report_counts(total_names, start_dt, end_dt, season, form_limit)

        folder = filedialog.askdirectory(title="Выберите папку для сохранения документов")
        if not folder:
            return

        report_path = os.path.join(folder, f"Рапорт на порошок {month_name}.docx")
        razd_path = os.path.join(folder, f"Р(С)В порошок {month_name}.docx")

        self._build_report_docx(report_path, counts, season, start_dt, end_dt, month_name, month_idx, year, total_names)
        self._build_razdatka_docx(razd_path, month_name, year, start_dt, end_dt, p1, p2, total_people)

        messagebox.showinfo("Успех", f"Документы сохранены:\n{report_path}\n{razd_path}")

    def _build_report_docx(self, filepath, counts, season, start_dt, end_dt, month_name, month_idx, year, total_names):
        doc = Document()
        items = self.settings[season]

        total_w = round(sum(counts[k] * items[k]["weight"] for k in counts), 5)
        total_p = round(sum(counts[k] * items[k]["powder"] for k in counts), 5)

        kg_p, g_p = kg_g(total_p)
        kg_w, g_w = kg_g(total_w)

        prev_month = MONTHS_RU[(month_idx - 2) % 12].lower()
        next_month = MONTHS_RU[month_idx % 12].lower()

        doc.add_paragraph("Начальнику службы-начальнику отделения")
        doc.add_paragraph("вещевого обеспечения Военного инновационного ")
        doc.add_paragraph("технополиса «ЭРА»")
        doc.add_paragraph("Рапорт")
        doc.add_paragraph(
            f"Настоящим докладываю, что 6 ротой (научной) на {month_name} месяц с вещевого склада "
            f"Военного инновационного технополиса «ЭРА» получено {kg_p} килограмм {g_p} грамм порошка стирального."
        )
        doc.add_paragraph(f"Остаток за {prev_month} месяц – 0 килограмм 0 грамм порошка стирального.")
        doc.add_paragraph(
            f"Израсходованного за {month_name} месяц – {kg_p} килограмм {g_p} грамм порошка стирального."
        )
        doc.add_paragraph(f"Остаток на {next_month} месяц – 0 килограмм 0 грамм порошка стирального.")
        doc.add_paragraph(
            f"Выстирано белья за {month_name} месяц – {kg_w} килограмм {g_w} грамм."
        )

        table = doc.add_table(rows=1, cols=6)
        table.style = "Table Grid"
        hdr = table.rows[0].cells
        hdr[0].text = "№ п/п"
        hdr[1].text = "Наименование вещевого имущества"
        hdr[2].text = "Ед. изм."
        hdr[3].text = "Кол-во"
        hdr[4].text = "Вес за ед., кг"
        hdr[5].text = "Общий вес, кг"

        form_key = "форма ВКПО" if season == "Зима" else "форма беж."
        socks_key = "носки х/б." if season == "Зима" else "носки беж."
        sport_key = "Костюм сп."
        shorts_key = "шорты"
        tshirt_key = "футболка сп."

        form_name = "Костюм зимний, расцветки \"Цифра\" нового образца ВКПО" if season == "Зима" else "Костюм летний, расцветки \"Цифра\" нового образца ВКПО"
        socks_name = "Носки зимние" if season == "Зима" else "Носки летние"

        row_num = 1

        def add_row(num, name, unit, count, weight):
            row = table.add_row().cells
            row[0].text = str(num) if num is not None else ""
            row[1].text = name
            row[2].text = unit
            row[3].text = str(count)
            row[4].text = f"{weight:.3f}"
            row[5].text = f"{count * weight:.3f}"

        if counts.get(form_key, 0) > 0:
            cnt = counts[form_key]
            w = items[form_key]["weight"]
            add_row(row_num, form_name, "к-т", cnt, w)
            add_row(None, "   – куртка", "шт.", cnt, 0.640)
            add_row(None, "   – брюки", "шт.", cnt, max(0.0, w - 0.640))
            row_num += 1

        if counts.get(sport_key, 0) > 0:
            cnt = counts[sport_key]
            w = items[sport_key]["weight"]
            add_row(row_num, "Костюм спортивный", "к-т", cnt, w)
            add_row(None, "   – джемпер (куртка)", "шт.", cnt, 0.340)
            add_row(None, "   – брюки", "шт.", cnt, max(0.0, w - 0.340))
            row_num += 1

        if counts.get(shorts_key, 0) > 0:
            add_row(row_num, "Трусы (шорты) спортивные", "шт.", counts[shorts_key], items[shorts_key]["weight"])
            row_num += 1

        if counts.get(tshirt_key, 0) > 0:
            add_row(row_num, "Футболка спортивная (синего/красного цвета)", "шт.", counts[tshirt_key], items[tshirt_key]["weight"])
            row_num += 1

        if counts.get(socks_key, 0) > 0:
            add_row(row_num, socks_name, "пар", counts[socks_key], items[socks_key]["weight"])
            row_num += 1

        total_row = table.add_row().cells
        total_row[1].text = "Итого:"
        total_row[5].text = f"{total_w:.3f}"

        doc.add_paragraph("")
        doc.add_paragraph("Врио командира 6 роты (научной)")
        doc.add_paragraph("Военного инновационного технополиса «ЭРА»")
        doc.add_paragraph("старший лейтенант")
        doc.add_paragraph("С. Головин")
        doc.add_paragraph(f"«____»  {month_name}  {year}")

        doc.save(filepath)

    def _build_razdatka_docx(self, filepath, month_name, year, start_dt, end_dt, p1, p2, total_people):
        doc = Document()

        doc.add_paragraph("УТВЕРЖДАЮ")
        doc.add_paragraph("Врио командира 6 роты (научной) ВИТ «ЭРА»")
        doc.add_paragraph("старший лейтенант")
        doc.add_paragraph("С. Головин")
        doc.add_paragraph(f"«___» {month_name} {year} г.")
        doc.add_paragraph("РАЗДАТОЧНАЯ ВЕДОМОСТЬ №")
        doc.add_paragraph("МАТЕРИАЛЬНЫХ ЦЕННОСТЕЙ")
        doc.add_paragraph(f"за   {month_name}    {year} г.")
        doc.add_paragraph("Военный инновационный технополис «ЭРА»")
        doc.add_paragraph("Структурное подразделение    6 рота (научная) ЭРА")
        doc.add_paragraph("Материальное ответственное лицо    старший прапорщик Бочуров Д.А.")

        table = doc.add_table(rows=2, cols=10)
        table.style = "Table Grid"

        for c in (0, 1, 2, 8, 9):
            table.cell(0, c).merge(table.cell(1, c))
        table.cell(0, 3).merge(table.cell(0, 7))

        table.cell(0, 0).text = "№\nп/п"
        table.cell(0, 1).text = "Получатель\n(Сдатчик)"
        table.cell(0, 2).text = "Код получателя\n(сдатчика)"
        table.cell(0, 3).text = "Стиральный порошок"
        table.cell(0, 8).text = "Дата\nполучения\n(сдачи)"
        table.cell(0, 9).text = "Расписка\nполучателя\n(сдатчика)"

        table.cell(1, 3).text = "Наименование материальных ценностей"
        table.cell(1, 4).text = "Код номенклатуры"
        table.cell(1, 5).text = "Единица измерения"
        table.cell(1, 6).text = "Количество, гр."
        table.cell(1, 7).text = "Категория (сорт, плотность, партия)"

        days = (end_dt - start_dt).days + 1
        if days < 1:
            days = 1

        total_g = total_people * 150
        g1 = total_g // 2
        g2 = total_g - g1

        arr1 = self._distribute_daily(g1, days)
        arr2 = self._distribute_daily(g2, days)

        recipient1 = p1[0] if p1 else "___"
        recipient2 = p2[0] if p2 else "___"
        if not recipient1.lower().startswith("ряд"):
            recipient1 = "ряд. " + recipient1
        if not recipient2.lower().startswith("ряд"):
            recipient2 = "ряд. " + recipient2

        num = 1
        for i in range(days):
            date = start_dt + timedelta(days=i)
            date_str = date.strftime("%d.%m.%Y")

            row = table.add_row().cells
            row[0].text = str(num)
            row[1].text = recipient1
            row[5].text = "гр."
            row[6].text = str(arr1[i])
            row[8].text = date_str
            num += 1

            row = table.add_row().cells
            row[0].text = str(num)
            row[1].text = recipient2
            row[5].text = "гр."
            row[6].text = str(arr2[i])
            row[8].text = date_str
            num += 1

        total_row = table.add_row().cells
        total_row[0].text = "Итого"
        total_row[6].text = str(total_g)

        doc.add_paragraph("Цена за единицу")
        doc.add_paragraph("Сумма")
        doc.add_paragraph("Выдал: Старшина 6 роты (научной), старший прапорщик")
        doc.add_paragraph("Д.Бочуров")
        doc.add_paragraph("Правильность выдачи (приема) проверил:")
        doc.add_paragraph("Врио начальника службы ресурсного обеспечения ВИТ «ЭРА», ")
        doc.add_paragraph("лейтенант")
        doc.add_paragraph("В.Н. Кондратов")
        doc.add_paragraph(f"«___» {month_name} {year} г.")
        doc.add_paragraph("Бухгалтер")
        doc.add_paragraph(f"«___» {month_name} {year} г.")

        doc.save(filepath)


class SettingsWindow(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("Настройки веса и порошка")
        self.geometry("600x550")
        self.configure(bg="#F4F6F9")
        self.parent = parent
        self.weight_entries = {}
        self.powder_entries = {}

        row = 0
        tk.Label(self, text="Сезон", bg="#F4F6F9", font=("Segoe UI", 9, "bold")).grid(row=row, column=0, pady=5)
        tk.Label(self, text="Вещь", bg="#F4F6F9", font=("Segoe UI", 9, "bold")).grid(row=row, column=1, pady=5)
        tk.Label(self, text="Вес (кг)", bg="#F4F6F9", font=("Segoe UI", 9, "bold")).grid(row=row, column=2, pady=5)
        tk.Label(self, text="Порошок (кг, авто 3%)", bg="#F4F6F9", font=("Segoe UI", 9, "bold")).grid(row=row, column=3, pady=5)
        row += 1

        for season, items in parent.settings.items():
            for item_name, values in items.items():
                tk.Label(self, text=season, bg="#F4F6F9").grid(row=row, column=0, sticky="w", padx=5)
                tk.Label(self, text=item_name, bg="#F4F6F9").grid(row=row, column=1, sticky="w", padx=5)

                w_entry = tk.Entry(self, width=10, font=("Segoe UI", 9), relief="solid", bd=1)
                w_entry.insert(0, f"{values['weight']:.4f}")
                w_entry.grid(row=row, column=2, padx=5, pady=2)

                p_entry = tk.Entry(self, width=12, font=("Segoe UI", 9), relief="solid", bd=1)
                p_entry.insert(0, f"{values['powder']:.6f}")
                p_entry.config(state="readonly")
                p_entry.grid(row=row, column=3, padx=5, pady=2)

                self.weight_entries[(season, item_name)] = w_entry
                self.powder_entries[(season, item_name)] = p_entry

                w_entry.bind("<KeyRelease>", lambda e, s=season, n=item_name: self.update_powder(s, n))
                w_entry.bind("<FocusOut>", lambda e, s=season, n=item_name: self.update_powder(s, n))
                row += 1

        tk.Button(self, text="СОХРАНИТЬ", bg="#4CAF50", fg="white",
                  font=("Segoe UI", 10, "bold"), relief="flat", bd=0, height=2,
                  command=self.save, cursor="hand2").grid(row=row, column=0, columnspan=4, pady=20, sticky="ew", padx=20)

    def update_powder(self, season, item_name):
        w_entry = self.weight_entries[(season, item_name)]
        p_entry = self.powder_entries[(season, item_name)]
        try:
            w = float(w_entry.get().replace(',', '.'))
        except ValueError:
            return
        p = round(w * POWDER_RATIO, 6)
        p_entry.config(state="normal")
        p_entry.delete(0, tk.END)
        p_entry.insert(0, f"{p:.6f}")
        p_entry.config(state="readonly")

    def save(self):
        for (season, item_name), w_entry in self.weight_entries.items():
            try:
                w = float(w_entry.get().replace(',', '.'))
            except ValueError:
                messagebox.showerror("Ошибка", f"Некорректный вес для «{item_name}»!")
                return
            self.parent.settings[season][item_name]["weight"] = w
            self.parent.settings[season][item_name]["powder"] = round(w * POWDER_RATIO, 6)

        save_settings(self.parent.settings)
        messagebox.showinfo("Успех", "Настройки сохранены!")
        self.destroy()


if __name__ == "__main__":
    app = LaundryApp()
    app.mainloop()
