from datetime import timedelta
import math
import random
from config import POWDER_RATIO, normalize_settings


def compute_counts(settings, names_count, start_dt, end_dt, season, form_limit):
    items = settings[season]
    normalize_settings(settings)

    small = names_count < 20
    scale = names_count / 20.0
    eff_scale = 0.5 if small else scale

    if small:
        base_w = 50.0
        target_items = 148
    else:
        base_w = 100.0 * scale
        target_items = int(round(297 * scale))

    min_w = round(base_w - 0.01, 4)
    max_w = round(base_w + 0.01, 4)

    chosen_target_w = random.uniform(min_w, max_w)

    days_total = max(1, (end_dt - start_dt).days + 1)
    rate_min = max(1, int(math.ceil(names_count * days_total / 14.0)))

    form_name = "форма ВКПО" if season == "Зима" else "форма беж."
    form_count = min(2 * names_count, form_limit)

    socks_name = "носки х/б." if season == "Зима" else "носки беж."
    costume_key = "костюм сп."
    tshirt_key = "футболка сп."
    shorts_key = "шорты"

    sw = items[socks_name]["weight"]
    cw = items[costume_key]["weight"]
    tw = items[tshirt_key]["weight"]
    shw = items[shorts_key]["weight"]
    fw = items[form_name]["weight"]

    form_w = form_count * fw

    min_socks_pref = max(1, int(115 * eff_scale))
    max_socks_pref = max(min_socks_pref, int(130 * eff_scale))
    max_socks_search = max_socks_pref + int(50 * eff_scale)

    min_each = max(1, names_count)

    best = {"all_ok": None, "avg_ok": None, "pref": None, "any": None}

    for socks in range(1, max_socks_search + 1):
        N = target_items - socks - form_count
        if N < 3 * min_each:
            continue

        for x in range(min_each, N - 2 * min_each + 1):
            num = chosen_target_w - form_w - socks * sw - x * cw - (N - x) * shw
            y_float = num / (tw - shw)
            y = round(y_float)
            if y < min_each:
                continue
            z = N - x - y
            if z < min_each:
                continue

            weight = round(form_w + socks * sw + x * cw + y * tw + z * shw, 6)
            diff = abs(weight - chosen_target_w)
            if diff > 0.01 + 1e-6:
                continue

            avg_rate = (x + y + z) / 3.0
            in_pref = min_socks_pref <= socks <= max_socks_pref

            if in_pref and x >= rate_min and y >= rate_min and z >= rate_min:
                key = "all_ok"
            elif in_pref and avg_rate >= rate_min:
                key = "avg_ok"
            elif in_pref:
                key = "pref"
            else:
                key = "any"

            cur = best[key]
            if cur is None or diff < cur[0]:
                best[key] = (diff, socks, x, y, z)

    found = False
    for key in ["all_ok", "avg_ok", "pref", "any"]:
        if best[key] is not None:
            _, socks_count, x, y, z = best[key]
            found = True
            break

    if not found:
        socks_count = min_socks_pref
        N = target_items - socks_count - form_count
        if N < 3 * min_each:
            N = 3 * min_each
        x = y = z = N // 3
        socks_count = target_items - form_count - x - y - z
        if socks_count < 1:
            socks_count = 1

    counts = {k: 0 for k in items.keys()}
    counts[socks_name] = socks_count
    counts[form_name] = form_count
    counts[costume_key] = x
    counts[tshirt_key] = y
    counts[shorts_key] = z
    return counts


def total_stats(counts, settings, season):
    items = settings[season]
    total_items = sum(counts.values())
    total_w = round(sum(counts[k] * items[k]["weight"] for k in counts), 5)
    total_p = round(sum(counts[k] * items[k]["powder"] for k in counts), 5)
    return total_items, total_w, total_p
