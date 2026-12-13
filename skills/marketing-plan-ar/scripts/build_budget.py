"""Build a marketing budget workbook (Arabic, right to left, live formulas).

Usage: python build_budget.py budget.json marketing-budget.xlsx
The input format is described in references/budget.md. No network access.
"""
import json
import re
import sys

try:
    import xlsxwriter
    from xlsxwriter.utility import xl_col_to_name
except ImportError:
    sys.exit("xlsxwriter is missing. Install it with: pip install xlsxwriter")

PRIORITIES = ["أ", "ب", "ج"]
STATUSES = ["مؤكد", "تقدير", "ناقص"]
EVENTS_CATEGORY = "المناسبات"
MONTH_NAMES = ["كانون الثاني", "شباط", "آذار", "نيسان", "أيار", "حزيران",
               "تموز", "آب", "أيلول", "تشرين الأول", "تشرين الثاني", "كانون الأول"]
MONTH_NAMES_ALT = ["يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو",
                   "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"]


def is_number(value):
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def check_line(line, where, errors):
    """Validate quantity, cost and status. Returns the line total (0 when the price is missing)."""
    qty, cost, status = line.get("qty", 1), line.get("unit_cost"), line.get("status", "تقدير")
    line["qty"], line["status"] = qty, status
    if not is_number(qty) or qty <= 0:
        errors.append(f"{where}: qty يجب أن يكون رقمًا أكبر من صفر")
        return 0
    if cost is not None and (not is_number(cost) or cost < 0):
        errors.append(f"{where}: unit_cost يجب أن يكون رقمًا غير سالب، أو null إن كان ناقصًا")
        return 0
    if status not in STATUSES:
        errors.append(f"{where}: status يجب أن يكون واحدًا من {'، '.join(STATUSES)}")
    elif (cost is None) != (status == "ناقص"):
        errors.append(f"{where}: البند بلا سعر حالته «ناقص»، والبند الذي له سعر حالته «مؤكد» أو «تقدير»")
    return qty * (cost or 0)


def load(path):
    with open(path, encoding="utf-8-sig") as handle:
        data = json.load(handle)
    errors = []
    months = data.get("months", 12)
    if not isinstance(months, int) or not 1 <= months <= 24:
        sys.exit("months يجب أن يكون عددًا صحيحًا بين 1 و24")
    if not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", str(data.get("start", ""))):
        sys.exit("start يجب أن يكون بالشكل 2027-01")
    cap, pct = data.get("cap"), data.get("contingency_pct", 10)
    if cap is not None and (not is_number(cap) or cap <= 0):
        errors.append("cap يجب أن يكون رقمًا أكبر من صفر، أو احذفه")
    if not is_number(pct) or not 0 <= pct <= 100:
        errors.append("contingency_pct يجب أن يكون بين 0 و100")
    data["contingency_pct"] = pct

    items, seen = list(data.get("items", [])), set()
    for number, item in enumerate(items, 1):
        where = f"البند {number} ({item.get('item', 'بلا اسم')})"
        if not item.get("item") or not item.get("category"):
            errors.append(f"{where}: يلزمه item وcategory")
        key = (item.get("category"), item.get("item"))
        if key in seen:
            errors.append(f"{where}: مكرر في الفئة نفسها. ادمجه أو ميّز اسمه")
        seen.add(key)
        if item.get("category") == EVENTS_CATEGORY and data.get("events"):
            errors.append(f"{where}: ضع المناسبات في events فقط حتى لا تُحسب مرتين")
        item["_total"] = check_line(item, where, errors)

    events = data.get("events", [])
    names = [event.get("name") for event in events]
    if len(set(names)) != len(names):
        errors.append("لكل مناسبة اسم مختلف")
    for event in events:
        where = f"المناسبة ({event.get('name', 'بلا اسم')})"
        if not event.get("name") or not event.get("items"):
            errors.append(f"{where}: يلزمها name وitems")
            continue
        total = sum(check_line(line, f"{where}، {line.get('item', 'بند بلا اسم')}", errors)
                    for line in event["items"])
        missing = sum(line.get("unit_cost") is None for line in event["items"])
        items.append({"category": EVENTS_CATEGORY, "item": event["name"], "goal": event.get("goal", ""),
                      "audience": event.get("audience", ""), "priority": event.get("priority", "ب"),
                      "qty": 1, "unit_cost": total, "months": [event.get("month")],
                      "status": "مؤكد" if all(l["status"] == "مؤكد" for l in event["items"]) else "تقدير",
                      "owner": event.get("owner", ""),
                      "note": "من ورقة المناسبات" + (f"، بنود بلا سعر: {missing}" if missing else ""),
                      "_total": total, "_event": event})

    for item in items:
        item.setdefault("priority", "ب")
        if item["priority"] not in PRIORITIES:
            errors.append(f"{item.get('item')}: priority يجب أن يكون أ أو ب أو ج")
        spread = item.setdefault("months", list(range(1, months + 1)))
        if (not isinstance(spread, list) or not spread or len(set(map(str, spread))) != len(spread)
                or any(not isinstance(m, int) or not 1 <= m <= months for m in spread)):
            errors.append(f"{item.get('item')}: الأشهر أرقام غير مكررة بين 1 و{months}")
    if not items:
        errors.append("لا توجد بنود")
    if errors:
        sys.exit("لم يُنشأ الملف. صحّح ما يلي:\n- " + "\n- ".join(errors))
    data["items"] = items
    return data


def build(data, path):
    items, months, events = data["items"], data.get("months", 12), data.get("events", [])
    year, first = map(int, data["start"].split("-"))
    names = MONTH_NAMES_ALT if data.get("month_names") == "يناير" else MONTH_NAMES
    labels = [f"{names[(first - 1 + i) % 12]} {year + (first - 1 + i) // 12}" for i in range(months)]
    currency, pct = data.get("currency", ""), data["contingency_pct"]

    book = xlsxwriter.Workbook(path)
    base = {"font_name": "Arial", "font_size": 11, "valign": "vcenter", "reading_order": 2}
    made = {}

    def fmt(**extra):
        key = tuple(sorted(extra.items()))
        if key not in made:
            made[key] = book.add_format({**base, **extra})
        return made[key]

    money, unit = "#,##0;[Red]-#,##0;0", "#,##0.00"
    title = fmt(bold=True, font_size=16)
    note = fmt(font_color="#666666", align="right")
    head = fmt(bold=True, bg_color="#1F3A4D", font_color="#FFFFFF", border=1, border_color="#D0D5D9",
               text_wrap=True, align="center")
    text = fmt(border=1, border_color="#D0D5D9", text_wrap=True, align="right")
    mid = fmt(border=1, border_color="#D0D5D9", align="center")
    num = fmt(border=1, border_color="#D0D5D9", num_format=money)
    price = fmt(border=1, border_color="#D0D5D9", num_format=unit)
    entry = fmt(border=1, border_color="#D0D5D9", num_format=money, bg_color="#FFF8E1")
    gap = fmt(border=1, border_color="#D0D5D9", num_format=money, bg_color="#FDE2DC")
    total_text = fmt(bold=True, border=1, border_color="#D0D5D9", bg_color="#E8EEF2", align="right")
    total_num = fmt(bold=True, border=1, border_color="#D0D5D9", bg_color="#E8EEF2", num_format=money)

    summary, budget, calendar, tracking = (book.add_worksheet(n) for n in
                                           ("الملخص", "الموازنة", "التقويم", "المتابعة"))
    event_sheet = book.add_worksheet("المناسبات") if events else None
    for sheet in book.worksheets():
        sheet.right_to_left()
        sheet.hide_gridlines(2)
        sheet.set_landscape()
        sheet.set_paper(9)
        sheet.fit_to_pages(1, 1 if sheet.get_name() == "الملخص" else 0)

    # Events first: the budget lines point at their totals.
    event_cells = {}
    if event_sheet:
        sheet, row = event_sheet, 0
        sheet.set_column(0, 1, 24)
        sheet.set_column(2, 7, 14)
        for event in events:
            sheet.write(row, 0, f"{event['name']} · {labels[event['month'] - 1]}", title)
            for col, name in enumerate(["المجموعة", "البند", "العدد", "كلفة الوحدة", "المقدّر",
                                        "الفعلي", "الفرق", "حالة السعر"]):
                sheet.write(row + 1, col, name, head)
            top = row + 3
            for offset, line in enumerate(event["items"]):
                r, cost = row + 2 + offset, line.get("unit_cost")
                value = line["qty"] * (cost or 0)
                sheet.write(r, 0, line.get("group", ""), text)
                sheet.write(r, 1, line.get("item", ""), text)
                sheet.write(r, 2, line["qty"], num)
                if cost is None:
                    sheet.write_blank(r, 3, None, gap)
                else:
                    sheet.write(r, 3, cost, price)
                sheet.write_formula(r, 4, f"=C{r + 1}*D{r + 1}", num, value)
                sheet.write_blank(r, 5, None, entry)
                sheet.write_formula(r, 6, f'=IF(F{r + 1}="","",F{r + 1}-E{r + 1})', num, "")
                sheet.write(r, 7, line["status"], mid)
            end = row + 2 + len(event["items"])
            sheet.merge_range(end, 0, end, 3, "المجموع", total_text)
            value = sum(l["qty"] * (l.get("unit_cost") or 0) for l in event["items"])
            sheet.write_formula(end, 4, f"=SUM(E{top}:E{end})", total_num, value)
            sheet.write_formula(end, 5, f"=SUM(F{top}:F{end})", total_num, 0)
            sheet.write_formula(end, 6, f"=SUM(G{top}:G{end})", total_num, 0)
            sheet.write_blank(end, 7, None, total_text)
            event_cells[event["name"]] = f"='المناسبات'!E{end + 1}"
            row = end + 3

    # Budget lines, grouped by category in order of first appearance.
    categories = list(dict.fromkeys(item["category"] for item in items))
    items = sorted(items, key=lambda item: categories.index(item["category"]))
    columns = [("الفئة", 18), ("البند", 28), ("الهدف الذي يخدمه", 26), ("الفئة المستهدفة", 16), ("الأولوية", 9),
               ("العدد", 9), ("كلفة الوحدة", 13), ("المجموع", 14), ("حالة السعر", 11), ("المسؤول", 13),
               ("ملاحظات", 30)]
    budget.freeze_panes(1, 2)
    for col, (name, width) in enumerate(columns):
        budget.set_column(col, col, width)
        budget.write(0, col, name, head)
    for r, item in enumerate(items, 1):
        for col, key in ((0, "category"), (1, "item"), (2, "goal"), (3, "audience")):
            budget.write(r, col, item.get(key, ""), text)
        budget.write(r, 4, item["priority"], mid)
        budget.write(r, 5, item["qty"], num)
        if "_event" in item:
            budget.write_formula(r, 6, event_cells[item["item"]], price, item["_total"])
        elif item.get("unit_cost") is None:
            budget.write_blank(r, 6, None, gap)
        else:
            budget.write(r, 6, item["unit_cost"], price)
        budget.write_formula(r, 7, f"=F{r + 1}*G{r + 1}", num, item["_total"])
        budget.write(r, 8, item["status"], mid)
        budget.write(r, 9, item.get("owner", ""), text)
        budget.write(r, 10, item.get("note", ""), text)
    last = len(items) + 1
    grand = sum(item["_total"] for item in items)
    budget.merge_range(last, 0, last, 6, "المجموع قبل الاحتياطي", total_text)
    budget.write_formula(last, 7, f"=SUM(H2:H{last})", total_num, grand)
    budget.data_validation(1, 4, last - 1, 4, {"validate": "list", "source": PRIORITIES})
    budget.data_validation(1, 8, last - 1, 8, {"validate": "list", "source": STATUSES})
    budget.autofilter(0, 0, last - 1, len(columns) - 1)

    # Monthly calendar.
    calendar.freeze_panes(1, 2)
    calendar.set_column(0, 0, 18)
    calendar.set_column(1, 1, 28)
    calendar.set_column(2, months + 2, 13)
    for col, name in enumerate(["الفئة", "البند", *labels, "المجموع"]):
        calendar.write(0, col, name, head)
    by_month = [0] * months
    for r, item in enumerate(items, 1):
        calendar.write_formula(r, 0, f"='الموازنة'!A{r + 1}", text, item["category"])
        calendar.write_formula(r, 1, f"='الموازنة'!B{r + 1}", text, item["item"])
        share = item["_total"] / len(item["months"])
        for m in range(months):
            if m + 1 in item["months"]:
                by_month[m] += share
                calendar.write_formula(r, m + 2, f"='الموازنة'!H{r + 1}/{len(item['months'])}", num, share)
            else:
                calendar.write_blank(r, m + 2, None, num)
        calendar.write_formula(r, months + 2, f"=SUM(C{r + 1}:{xl_col_to_name(months + 1)}{r + 1})",
                               num, item["_total"])
    calendar.merge_range(last, 0, last, 1, "مجموع الشهر", total_text)
    for col in range(2, months + 3):
        letter = xl_col_to_name(col)
        calendar.write_formula(last, col, f"=SUM({letter}2:{letter}{last})", total_num,
                               grand if col == months + 2 else by_month[col - 2])

    # Planned against actual.
    tracking.set_column(0, 0, 20)
    tracking.set_column(1, 4, 16)
    tracking.set_column(5, 5, 40)
    for col, name in enumerate(["الشهر", "المقدّر", "الفعلي", "الفرق", "الباقي من الموازنة", "ماذا تعلّمنا؟"]):
        tracking.write(0, col, name, head)
    for m in range(months):
        r, letter = m + 2, xl_col_to_name(m + 2)
        tracking.write(m + 1, 0, labels[m], text)
        tracking.write_formula(m + 1, 1, f"='التقويم'!{letter}{last + 1}", num, by_month[m])
        tracking.write_blank(m + 1, 2, None, entry)
        tracking.write_formula(m + 1, 3, f'=IF(C{r}="","",C{r}-B{r})', num, "")
        tracking.write_formula(m + 1, 4, f'=IF(C{r}="","",$B${months + 2}-SUM($C$2:C{r}))', num, "")
        tracking.write_blank(m + 1, 5, None, text)
    tracking.write(months + 1, 0, "المجموع", total_text)
    tracking.write_formula(months + 1, 1, f"=SUM(B2:B{months + 1})", total_num, grand)
    tracking.write_formula(months + 1, 2, f"=SUM(C2:C{months + 1})", total_num, 0)
    tracking.write_formula(months + 1, 3, f"=SUM(D2:D{months + 1})", total_num, 0)

    # Summary.
    missing = sum(i.get("unit_cost") is None for i in items if "_event" not in i) + sum(
        l.get("unit_cost") is None for e in events for l in e["items"])
    reserve, cap = grand * pct / 100, data.get("cap")
    summary.set_column(0, 0, 34)
    summary.set_column(1, 2, 18)
    summary.write(0, 0, f"موازنة التسويق: {data.get('name', '')}", title)
    summary.write(1, 0, f"{labels[0]} – {labels[-1]}" + (f" · العملة: {currency}" if currency else ""), note)
    total_ref = f"'الموازنة'!H{last + 1}"
    missing_parts = [f"COUNTIFS('الموازنة'!B2:B{last},\"<>\",'الموازنة'!G2:G{last},\"\")"]
    if events:
        missing_parts.append("COUNTIFS('المناسبات'!H:H,\"ناقص\",'المناسبات'!D:D,\"\")")
    rows = [("المجموع قبل الاحتياطي", f"={total_ref}", grand, num),
            ("نسبة الاحتياطي", None, pct / 100, fmt(border=1, border_color="#D0D5D9", num_format="0%",
                                                    bg_color="#FFF8E1")),
            ("الاحتياطي", "=B4*B5", reserve, num),
            ("المجموع الكلي", "=B4+B6", grand + reserve, total_num),
            ("بنود بلا سعر (خارج المجموع)", "=" + "+".join(missing_parts), missing, gap if missing else num)]
    if cap:
        rows += [("سقف الميزانية", None, cap, entry), ("الباقي تحت السقف", "=B9-B7", cap - grand - reserve, num)]
    for r, (label, formula, value, style) in enumerate(rows, 3):
        summary.write(r, 0, label, total_text if label == "المجموع الكلي" else text)
        if formula:
            summary.write_formula(r, 1, formula, style, value)
        else:
            summary.write(r, 1, value, style)

    r = 4 + len(rows)
    for col, name in enumerate(["النسخة", "قبل الاحتياطي", "مع الاحتياطي"]):
        summary.write(r, col, name, head)
    scenarios, running, terms = [], 0, []
    for name, priority in (("المركّزة (أ)", "أ"), ("المتوسطة (أ + ب)", "ب"), ("الموسّعة (أ + ب + ج)", "ج")):
        running += sum(i["_total"] for i in items if i["priority"] == priority)
        terms.append(f"SUMIFS('الموازنة'!H2:H{last},'الموازنة'!E2:E{last},\"{priority}\")")
        r += 1
        summary.write(r, 0, name, text)
        summary.write_formula(r, 1, "=" + "+".join(terms), num, running)
        summary.write_formula(r, 2, f"=B{r + 1}*(1+$B$5)", num, running * (1 + pct / 100))
        scenarios.append((name, running, running * (1 + pct / 100)))

    r += 2
    for col, name in enumerate(["الفئة", "المبلغ", "الحصة"]):
        summary.write(r, col, name, head)
    start, shares = r + 2, []
    share_style = fmt(border=1, border_color="#D0D5D9", num_format="0.0%")
    for category in categories:
        r += 1
        value = sum(i["_total"] for i in items if i["category"] == category)
        summary.write(r, 0, category, text)
        summary.write_formula(r, 1, f"=SUMIFS('الموازنة'!H2:H{last},'الموازنة'!A2:A{last},A{r + 1})", num, value)
        summary.write_formula(r, 2, f"=IF($B$4=0,0,B{r + 1}/$B$4)", share_style, value / grand if grand else 0)
        shares.append((category, value))
    r += 1
    summary.write(r, 0, "فحص: الفئات = المجموع", total_text)
    summary.write_formula(r, 1, f"=SUM(B{start}:B{r})", total_num, grand)
    summary.write_formula(r, 2, f'=IF(ABS(B{r + 1}-B4)<0.01,"متطابق","راجع البنود")',
                          fmt(bold=True, border=1, border_color="#D0D5D9", align="center"), "متطابق")
    summary.write(r + 2, 0, "الخانات الصفراء للإدخال، والحمراء بنود تنتظر سعرًا.", note)
    book.close()

    print(f"الملف: {path}")
    print(f"البنود: {len(items)} · بلا سعر: {missing}")
    print(f"المجموع قبل الاحتياطي: {grand:,.2f} {currency}")
    print(f"الاحتياطي {pct:g}%: {reserve:,.2f} · المجموع الكلي: {grand + reserve:,.2f} {currency}")
    if cap:
        left = cap - grand - reserve
        print(f"السقف: {cap:,.2f} · " + (f"الباقي: {left:,.2f}" if left >= 0 else f"تجاوز السقف بمقدار {-left:,.2f}"))
    for name, value, with_reserve in scenarios:
        print(f"النسخة {name}: {value:,.2f} · مع الاحتياطي {with_reserve:,.2f}")
    for category, value in shares:
        print(f"  {category}: {value:,.2f}")
    for label, value in zip(labels, by_month):
        print(f"  {label}: {value:,.2f}")


if __name__ == "__main__":
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8")
    if len(sys.argv) != 3:
        sys.exit("الاستعمال: python build_budget.py budget.json marketing-budget.xlsx")
    build(load(sys.argv[1]), sys.argv[2])
