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
