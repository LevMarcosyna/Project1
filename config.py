import json
import os
import sys

POWDER_RATIO = 0.03

DEFAULT_SETTINGS = {
    "Зима": {
        "костюм сп.": {"weight": 0.640, "powder": 0.0192},
        "носки х/б.": {"weight": 0.090, "powder": 0.0027},
        "футболка сп.": {"weight": 0.200, "powder": 0.0060},
        "шорты": {"weight": 0.125, "powder": 0.00375},
        "форма ВКПО": {"weight": 1.280, "powder": 0.0384}
    },
    "Лето": {
        "костюм сп.": {"weight": 0.640, "powder": 0.0192},
        "носки беж.": {"weight": 0.090, "powder": 0.0027},
        "футболка сп.": {"weight": 0.200, "powder": 0.0060},
        "шорты": {"weight": 0.125, "powder": 0.00375},
        "форма беж.": {"weight": 1.280, "powder": 0.0384}
    }
}

MONTHS_RU = [
    "Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
    "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"
]


def get_app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


SETTINGS_FILE = os.path.join(get_app_dir(), "settings.json")


def resource_path(name):
    if hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, name)
    return os.path.join(get_app_dir(), name)


def normalize_settings(settings):
    for season in list(settings.keys()):
        items = settings[season]
        new_items = {}
        for k, v in items.items():
            # миграция старого ключа "Костюм сп." -> "костюм сп."
            if k == "Костюм сп." and "костюм сп." in items:
                continue
            new_k = "костюм сп." if k == "Костюм сп." else k
            try:
                w = float(v.get("weight", 0))
            except Exception:
                w = 0.0
            new_items[new_k] = {"weight": w, "powder": round(w * POWDER_RATIO, 6)}
        settings[season] = new_items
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


def season_by_month(month):
    if month in (5, 6, 7, 8, 9, 10):
        return "Лето"
    return "Зима"
