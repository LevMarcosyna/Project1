from datetime import datetime, timedelta
from docx import Document
from config import MONTHS_RU
from utils import kg_g, distribute_daily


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
    doc = Document()
    items = settings[season]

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

    if season == "Зима":
        form_name = "Костюм зимний, расцветки \"Цифра\" нового образца ВКПО"
        socks_name = "Носки зимние"
    else:
        form_name = "Костюм летний, расцветки \"Цифра\" нового образца ВКПО"
        socks_name = "Носки летние"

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
        add_row(row_num, "Футболка спортивная (синего/красного цвета)", "шт.",
                counts[tshirt_key], items[tshirt_key]["weight"])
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


def build_razdatka_docx(filepath, month_name, year, start_dt, end_dt, p1, p2, total_people):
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

    arr1 = distribute_daily(g1, days)
    arr2 = distribute_daily(g2, days)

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
