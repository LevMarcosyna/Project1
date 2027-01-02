import os
import re
import copy
import random
from datetime import datetime, timedelta
from docx import Document
from docx.table import _Row
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from config import MONTHS_RU, resource_path, POWDER_RATIO
from utils import kg_g, distribute_daily

MONTHS_GEN = {
    1: "января", 2: "февраля", 3: "марта", 4: "апреля", 5: "мая", 6: "июня",
    7: "июля", 8: "августа", 9: "сентября", 10: "октября", 11: "ноября", 12: "декабря"
}

MONTH_WORDS = [
    "январь", "февраль", "март", "апрель", "май", "июнь",
    "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь",
    "января", "февраля", "марта", "апреля", "мая", "июня",
    "июля", "августа", "сентября", "октября", "ноября", "декабря",
]


def replace_month_year_runs(p, month_nom, year):
    for r in p.runs:
        t = r.text
        if not t:
            continue
        nt = t
        for m in MONTH_WORDS:
            nt = re.sub(r'(?<![А-Яа-яЁё])' + m + r'(?![А-Яа-яЁё])', month_nom, nt)
        nt = re.sub(r'\b20\d{2}\b', str(year), nt)
        if nt != t:
            r.text = nt


def normalize(s):
    return "".join(s.split())


def set_run_font(run):
    run.font.name = "Times New Roman"
    run.font.size = Pt(12)
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.append(rFonts)
    rFonts.set(qn('w:ascii'), "Times New Roman")
    rFonts.set(qn('w:hAnsi'), "Times New Roman")
    rFonts.set(qn('w:cs'), "Times New Roman")


def set_paragraph_text(paragraph, text):
    if paragraph.runs:
        run = paragraph.runs[0]
        run.text = text
        set_run_font(run)
        for r in paragraph.runs[1:]:
            r.text = ""
    else:
        run = paragraph.add_run(text)
        set_run_font(run)


def set_cell_text(cell, text):
    paragraphs = cell.paragraphs
    if not paragraphs:
        cell.add_paragraph(text)
        return
    set_paragraph_text(paragraphs[0], text)
    for p in paragraphs[1:]:
        p._element.getparent().remove(p._element)


def replace_in_paragraph(paragraph, mapping):
    full = paragraph.text
    if not full:
        return
    new = full
    for k, v in mapping.items():
        if k in new:
            new = new.replace(k, v)
    if new != full:
        set_paragraph_text(paragraph, new)


def replace_in_cell(cell, mapping):
    full = cell.text
    if not full:
        return
    norm = normalize(full)
    new_norm = norm
    replaced = False
    for k, v in mapping.items():
        nk = normalize(k)
        if nk and nk in new_norm:
            new_norm = new_norm.replace(nk, v)
            replaced = True
    if replaced:
        set_cell_text(cell, new_norm)
    else:
        for p in cell.paragraphs:
            replace_in_paragraph(p, mapping)


def _replace_cross_run(p, token, replacement):
    if not p.runs:
        return
    full = "".join(r.text for r in p.runs)
    while token in full:
        idx = full.index(token)
        end_idx = idx + len(token)
        pos = 0
        first_run_idx = None
        for i, r in enumerate(p.runs):
            if pos <= idx < pos + len(r.text):
                first_run_idx = i
                break
            pos += len(r.text)
        if first_run_idx is None:
            break
        pos = 0
        for i, r in enumerate(p.runs):
            r_start = pos
            r_end = pos + len(r.text)
            pos = r_end
            if r_end <= idx or r_start >= end_idx:
                continue
            a = max(0, idx - r_start)
            b = min(len(r.text), end_idx - r_start)
            if i == first_run_idx:
                r.text = r.text[:a] + replacement + r.text[b:]
            else:
                r.text = r.text[:a] + r.text[b:]
        full = "".join(r.text for r in p.runs)


def iter_paragraphs(doc):
    for p in doc.paragraphs:
        yield p
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield p


def fmt_weight(val):
    s = f"{val:.3f}".rstrip('0').rstrip('.')
    return s if s else "0"


def random_partition(total, n):
    if n <= 0:
        return []
    if total <= 0:
        return [0] * n
    if total < n:
        arr = [0] * n
        for i in range(total):
            arr[i] = 1
        random.shuffle(arr)
        return arr

    arr = [1] * n
    rem = total - n
    if rem > 0:
        weights = [random.random() + 0.05 for _ in range(n)]
        s = sum(weights)
        additions = [int(rem * w / s) for w in weights]
        arr = [a + b for a, b in zip(arr, additions)]
        leftover = total - sum(arr)
        idxs = list(range(n))
        random.shuffle(idxs)
        for i in range(leftover):
            arr[idxs[i % n]] += 1
    return arr


def export_txt_report(filepath, counts, settings, season, start_date_str, end_date_str):
    items = settings[season]
    total_items = sum(counts.values())
    total_w = round(sum(counts[k] * items[k]["weight"] for k in counts), 5)
    total_p = round(sum(counts[k] * items[k]["powder"] for k in counts), 5)

    with open(filepath, "w", encoding="utf-8") as f:
        f.write("=================================================================\n")
        f.write("СВОДКА ПО КОЛИЧЕСТВУ ВЕЩЕЙ\n")
        f.write("=================================================================\n\n")
        f.write(f"Дата создания: {datetime.now().strftime('%d.%m.%Y %H:%M:%S')}\n\n")
        f.write(f"Период: {start_date_str} - {end_date_str}\n\n")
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


def export_journal_docx(filepath, schedule):
    doc = Document()
    table = doc.add_table(rows=0, cols=3)
    table.style = "Table Grid"

    for row_data in schedule:
        row_cells = table.add_row().cells
        row_cells[0].text = row_data[0]
        row_cells[1].text = row_data[1]
        row_cells[2].text = row_data[2]

    doc.save(filepath)


def build_report_docx(filepath, counts, settings, season, start_dt, end_dt,
                      month_name, month_idx, year, total_names):
    tpl = resource_path("template_report.docx")
    doc = Document(tpl)
    items = settings[season]

    total_people = len(total_names)
    total_w = round(sum(counts[k] * items[k]["weight"] for k in counts), 5)
    total_p = round(total_people * 0.15, 6)

    kg_p, g_p = kg_g(total_p)
    kg_w, g_w = kg_g(total_w)

    prev_month = MONTHS_RU[(month_idx - 2) % 12].lower()
    next_month = MONTHS_RU[month_idx % 12].lower()
    month_nom = month_name
    month_gen = MONTHS_GEN[month_idx]

    form_key = "форма ВКПО" if season == "Зима" else "форма беж."
    socks_key = "носки х/б." if season == "Зима" else "носки беж."

    for p in doc.paragraphs:
        text = p.text
        if not text:
            continue

        mapping = {
            "{{PREV_MONTH}}": prev_month,
            "{{NEXT_MONTH}}": next_month,
            "{{YEAR}}": str(year),
            "{{POWDER_KG}}": str(kg_p),
            "{{WEIGHT_KG}}": str(kg_w),
        }

        if "«____»" in text:
            mapping["{{MONTH}}"] = month_gen
        else:
            mapping["{{MONTH}}"] = month_nom

        if "Выстирано" in text:
            mapping["{{POWDER_G}}"] = str(g_w)

        if "получено" in text or "Израсходованного" in text:
            mapping["0 грамм"] = f"{g_p} грамм"

        new = text
        for k, v in mapping.items():
            new = new.replace(k, v)

        new = new.replace("{MONTH}}", month_nom)

        if new != text:
            set_paragraph_text(p, new)

    if doc.tables:
        table = doc.tables[0]
        current_key = None
        for row in table.rows:
            cells = row.cells
            if len(cells) < 2:
                continue
            nt = cells[1].text.lower()

            if "вкпо" in nt:
                current_key = form_key
            elif "костюм спортивный" in nt:
                current_key = "костюм сп."
            elif "трусы" in nt or "шорты" in nt:
                current_key = "шорты"
            elif "футболка" in nt:
                current_key = "футболка сп."
            elif "носки" in nt:
                current_key = socks_key

            if "итого" in nt:
                for cell in cells:
                    replace_in_cell(cell, {
                        "{{WEIGHT_KG}}": str(kg_w),
                        "{{POWDER_G}}": f"{g_w:03d}",
                    })
                continue

            if current_key:
                count = counts.get(current_key, 0)
                weight = items[current_key]["weight"]
                total = count * weight
                mapping = {
                    "{{ROW_COUNT}}": str(count),
                    "{{ROW_TOTAL_WEIGHT}}": fmt_weight(total),
                }
                for cell in cells:
                    replace_in_cell(cell, mapping)

    if season == "Зима":
        replacements = [("летний", "зимний"), ("летние", "зимние")]
    else:
        replacements = [("зимний", "летний"), ("зимние", "летние")]

    for p in iter_paragraphs(doc):
        for old, new in replacements:
            for r in p.runs:
                if old in r.text:
                    r.text = r.text.replace(old, new)
                    set_run_font(r)

    doc.save(filepath)


def _fill_razdatka_row(row, num, qty, date_str):
    mapping = {
        "{{ROW_NUM}}": str(num),
        "{{ROW_QTY}}": str(qty),
        "{{ROW_DATE}}": date_str,
    }
    for cell in row.cells:
        replace_in_cell(cell, mapping)


def build_razdatka_docx(filepath, month_name, year, start_dt, end_dt, p1, p2, total_people, counts, season, settings):
    tpl = resource_path("template_razdatka.docx")
    if not os.path.exists(tpl):
        raise FileNotFoundError(f"Шаблон раздатки не найден: {tpl}")

    doc = Document(tpl)

    month_idx = MONTHS_RU.index(month_name.capitalize()) + 1
    month_gen = MONTHS_GEN[month_idx]
    month_nom = month_name

    for p in doc.paragraphs:
        text = p.text
        if not text:
            continue
        replace_month_year_runs(p, month_nom, year)
        if "«___»" in text or "«____»" in text:
            _replace_cross_run(p, "{{MONTH}}", month_gen)
        else:
            _replace_cross_run(p, "{{MONTH}}", month_nom)
        _replace_cross_run(p, "{{YEAR}}", str(year))

    table = None
    for t in doc.tables:
        found = False
        for row in t.rows:
            for cell in row.cells:
                if "ROW_NUM" in normalize(cell.text):
                    found = True
                    break
            if found:
                break
        if found:
            table = t
            break

    if table is None:
        doc.save(filepath)
        return

    template_rows = []
    tpl1 = None
    tpl2 = None
    for row in table.rows:
        norm_all = "".join(normalize(c.text) for c in row.cells)
        if "ROW_NUM" in norm_all or "ROW_QTY" in norm_all:
            template_rows.append(row)
            if tpl1 is None and "Кириллов" in norm_all:
                tpl1 = row
            if tpl2 is None and "Маркосьян" in norm_all:
                tpl2 = row

    if not template_rows:
        doc.save(filepath)
        return

    if tpl1 is None:
        tpl1 = template_rows[0]
    if tpl2 is None:
        tpl2 = template_rows[1] if len(template_rows) > 1 else tpl1

    tpl1_tr = copy.deepcopy(tpl1._tr)
    tpl2_tr = copy.deepcopy(tpl2._tr)

    for row in template_rows:
        row._tr.getparent().remove(row._tr)

    total_row = None
    for row in table.rows:
        norm_all = "".join(normalize(c.text) for c in row.cells)
        if "TOTAL_GRAMS" in norm_all:
            total_row = row
            break
        found_itogo = False
        for c in row.cells:
            if "итого" in c.text.lower():
                found_itogo = True
                break
        if found_itogo:
            total_row = row
            break

    tr_list = list(table._tbl.tr_lst)
    if total_row is not None:
        total_tr = total_row._tr
        anchor_tr = None
        for tr in tr_list:
            if tr is total_tr:
                break
            anchor_tr = tr
    else:
        anchor_tr = tr_list[-1] if tr_list else None

    all_dates = []
    curr = start_dt
    while curr <= end_dt:
        all_dates.append(curr)
        curr += timedelta(days=1)

    saturdays = [d for d in all_dates if d.weekday() == 5]
    sundays = [d for d in all_dates if d.weekday() == 6]

    selected = []
    selected.extend(saturdays[:4])
    selected.extend(sundays[:4])

    if len(selected) < 8:
        for d in all_dates:
            if d.weekday() in (5, 6) and d not in selected:
                selected.append(d)
                if len(selected) >= 8:
                    break

    selected = sorted(selected[:8])

    form_name = "форма ВКПО" if season == "Зима" else "форма беж."
    form_count = counts.get(form_name, 0)
    form_weight = settings[season][form_name]["weight"]
    form_grams_per_set = form_weight * POWDER_RATIO * 1000.0

    total_g = total_people * 150
    event_map = {}

    if selected and form_count > 0:
        base_sets = form_count // len(selected)
        rem_sets = form_count % len(selected)
        for idx, d in enumerate(selected):
            sets = base_sets + (1 if idx < rem_sets else 0)
            grams = int(round(sets * form_grams_per_set))
            platoon = 2 if d.weekday() == 5 else 1
            event_map[d] = (platoon, grams)

    form_total_g = sum(g for _, g in event_map.values())
    remaining_g = total_g - form_total_g

    cells_count = 2 * len(all_dates)
    if remaining_g < cells_count:
        remaining_g = cells_count
        total_g = form_total_g + remaining_g

    partition = random_partition(remaining_g, cells_count)

    num = 1
    for i, date in enumerate(all_dates):
        date_str = date.strftime("%d.%m.%Y")

        qty1 = partition[2 * i]
        qty2 = partition[2 * i + 1]

        if date in event_map:
            platoon, grams = event_map[date]
            if platoon == 1:
                qty1 += grams
            else:
                qty2 += grams

        new_tr1 = copy.deepcopy(tpl1_tr)
        if anchor_tr is not None:
            anchor_tr.addnext(new_tr1)
        else:
            table._tbl.append(new_tr1)
        anchor_tr = new_tr1
        row1 = _Row(new_tr1, table)
        _fill_razdatka_row(row1, num, qty1, date_str)
        num += 1

        new_tr2 = copy.deepcopy(tpl2_tr)
        anchor_tr.addnext(new_tr2)
        anchor_tr = new_tr2
        row2 = _Row(new_tr2, table)
        _fill_razdatka_row(row2, num, qty2, date_str)
        num += 1

    if total_row is not None:
        for cell in total_row.cells:
            replace_in_cell(cell, {"{{TOTAL_GRAMS}}": str(total_g)})

    for row in table.rows:
        for cell in row.cells:
            if "{{" in cell.text:
                replace_in_cell(cell, {
                    "{{ROW_NUM}}": "",
                    "{{ROW_QTY}}": "",
                    "{{ROW_DATE}}": "",
                    "{{TOTAL_GRAMS}}": "",
                })

    doc.save(filepath)
