from datetime import timedelta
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
