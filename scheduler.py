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


def generate_schedule(counts, names, start_dt, end_dt, season, platoon=2):
    form_name = "форма ВКПО" if season == "Зима" else "форма беж."

    dates = []
    curr = start_dt
    while curr <= end_dt:
        dates.append(curr)
        curr += timedelta(days=1)

    days_count = len(dates)

    target_weekday = 5 if int(platoon) == 2 else 6
    target_days = [i for i, d in enumerate(dates) if d.weekday() == target_weekday][:4]

    forms_per_day = [0] * days_count
    form_assignments = {}
    forms_left = counts.get(form_name, 0)

    if target_days and forms_left > 0 and names:
        base = forms_left // len(target_days)
        rem = forms_left % len(target_days)
        for k, idx in enumerate(target_days):
            forms_per_day[idx] = base + (1 if k < rem else 0)

        n = len(names)
        half = n // 2
        group1 = names[:half]
        group2 = names[half:]
        for event_num, idx in enumerate(target_days):
            cnt = forms_per_day[idx]
            if cnt == 0:
                continue
            group = group1 if event_num % 2 == 0 else group2
            assigned = group[:cnt]
            if len(assigned) < cnt:
                other = group2 if event_num % 2 == 0 else group1
                assigned = assigned + other[:cnt - len(assigned)]
            form_assignments[idx] = assigned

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
        date_str = date.strftime("%d.%m.%Y")
        day_items = []

        if forms_per_day[i] > 0:
            day_items.extend([form_name] * forms_per_day[i])

        cnt = others_per_day[i]
        day_items.extend(others_seq[pos:pos + cnt])
        pos += cnt

        assigned = form_assignments.get(i, [])
        assigned_idx = 0

        for item in day_items:
            if item == form_name and assigned_idx < len(assigned):
                person = assigned[assigned_idx]
                assigned_idx += 1
            else:
                person = names[name_idx % len(names)]
                name_idx += 1
            schedule.append((date_str, person, item))

    return schedule
