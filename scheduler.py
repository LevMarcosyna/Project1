from datetime import timedelta
import random


def build_nonform_sequence(counts, max_run=3):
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


def randomize_sequence(seq, max_run=3, attempts=2000):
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


def generate_schedule(counts, names, start_dt, end_dt, season):
    form_name = "форма ВКПО" if season == "Зима" else "форма беж."

    dates = []
    curr = start_dt
    while curr <= end_dt:
        dates.append(curr)
        curr += timedelta(days=1)

    days_count = len(dates)

    forms_per_day = [0] * days_count
    forms_left = counts.get(form_name, 0)
    for i, date in enumerate(dates):
        if date.weekday() == 5 and forms_left > 0:
            take = min(10, forms_left)
            forms_per_day[i] = take
            forms_left -= take

    others_counts = {k: v for k, v in counts.items() if k != form_name and v > 0}
    others_seq = build_nonform_sequence(others_counts, max_run=3)
    others_seq = randomize_sequence(others_seq, max_run=3)
    others_total = len(others_seq)

    others_per_day = [0] * days_count
    for _ in range(others_total):
        min_total = min(forms_per_day[i] + others_per_day[i] for i in range(days_count))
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

    schedule = []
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
            name = names[name_idx % len(names)]
            display_item = "костюм сп." if item == "Костюм сп." else item
            schedule.append((date.strftime("%d.%m.%Y"), name, display_item))
            name_idx += 1

    return schedule
