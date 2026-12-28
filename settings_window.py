import tkinter as tk
from tkinter import messagebox
from config import POWDER_RATIO, save_settings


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
