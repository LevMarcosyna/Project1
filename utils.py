import random


def kg_g(kg):
    g = int(round(kg * 1000))
    return g // 1000, g % 1000


def read_names_file(filepath):
    encodings = ["utf-8", "windows-1251", "cp866"]
    content = None
    for enc in encodings:
        try:
            with open(filepath, "r", encoding=enc) as f:
                content = f.read()
            break
        except UnicodeDecodeError:
            continue
    if content is None:
        return None

    lines = [line.strip() for line in content.splitlines() if line.strip()]
    cleaned = []
    for line in lines:
        if line[:1].isdigit():
            parts = line.split(".", 1)
            if len(parts) == 2 and parts[0].strip().isdigit():
                line = parts[1].strip()
        cleaned.append(line)
    return cleaned


def distribute_daily(total, days):
    base = total // days
    rem = total % days
    arr = [base] * days
    indices = list(range(days))
    random.shuffle(indices)
    for i in indices[:rem]:
        arr[i] += 1
    return arr


def distribute_random(total, days, variance=0.5, min_val=1):
    """Случайно распределяет total на days частей с суммой total.
    variance — доля разброса от среднего (0.5 = ±50%)."""
    if days <= 0:
        return []
    if days == 1:
        return [total]

    avg = total / days
    lo = max(min_val, int(avg * (1 - variance)))
    hi = max(lo + 1, int(avg * (1 + variance)))

    weights = [random.randint(lo, hi) for _ in range(days)]
    s = sum(weights)
    arr = [max(min_val, round(w * total / s)) for w in weights]

    diff = total - sum(arr)
    order = list(range(days))
    random.shuffle(order)
    i = 0
    while diff != 0 and i < days * 100:
        j = order[i % days]
        if diff > 0:
            arr[j] += 1
            diff -= 1
        else:
            if arr[j] > min_val:
                arr[j] -= 1
                diff += 1
        i += 1

    return arr
