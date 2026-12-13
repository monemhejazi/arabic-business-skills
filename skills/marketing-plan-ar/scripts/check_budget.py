"""Check the arithmetic of an existing .xlsx budget. Reads only, never edits.

Usage: python check_budget.py file.xlsx
Reports amounts that no total includes, lines without a price, typed-in numbers among
formulas and broken formulas, then the sum of what the totals leave out.
Every finding needs a human look: the script knows cells, not meaning.
"""
import re
import sys
from collections import defaultdict

try:
    import openpyxl
except ImportError:
    sys.exit("openpyxl is missing. Install it with: pip install openpyxl")

REF = re.compile(r"('[^']+'|[^\W\d][\w.]*)?(!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?")
TOTAL_WORDS = re.compile(r"اجمال|إجمال|مجموع|total|sum", re.I)


def references(formula, sheet):
    """Yield (sheet, column, row) for every cell a formula points at."""
    formula = re.sub(r'"[^"]*"', "", formula)
    for name, bang, col1, row1, col2, row2 in REF.findall(formula):
        if name and not bang:
            continue
        target = name.strip("'") if bang else sheet
        first = openpyxl.utils.column_index_from_string(col1)
        last = openpyxl.utils.column_index_from_string(col2) if col2 else first
        for col in range(min(first, last), max(first, last) + 1):
            for row in range(min(int(row1), int(row2 or row1)), max(int(row1), int(row2 or row1)) + 1):
                yield target, col, row


def check(path):
    book, values = openpyxl.load_workbook(path), openpyxl.load_workbook(path, data_only=True)
    uses, formulas, findings, left_out = {}, set(), [], 0
    for sheet in book.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    key = (sheet.title, cell.column, cell.row)
                    formulas.add(key)
                    uses[key] = set(references(cell.value, sheet.title))
    used = set().union(*uses.values()) if uses else set()

    def amount(key):
        sheet, col, row = key
        value = values[sheet].cell(row, col).value
        return value if isinstance(value, (int, float)) and not isinstance(value, bool) else None

    def describe(key):
        sheet, col, row = key
        label = next((str(book[sheet].cell(row, c).value).strip() for c in range(col - 1, 0, -1)
                      if isinstance(book[sheet].cell(row, c).value, str)
                      and not book[sheet].cell(row, c).value.startswith("=")), "")
        first = book[sheet].cell(row, 2 if col > 2 else 1).value
        if isinstance(first, str) and not first.startswith("=") and first.strip() != label:
            label = f"{first.strip()} / {label}" if label else first.strip()
        value = amount(key)
        raw = book[sheet].cell(row, col).value
        shown = f"{value:,.2f}" if value is not None else (
            "القيمة غير محفوظة في الملف" if key in formulas else f"مكتوب فيها «{raw}»")
        return f"{sheet}!{openpyxl.utils.get_column_letter(col)}{row} ({label[:70] or 'بلا عنوان'}): {shown}"

    def is_total(key):
        sheet, col, row = key
        same_column = [k for k in uses.get(key, ()) if k[0] == sheet and k[1] == col]
        words = any(isinstance(c.value, str) and TOTAL_WORDS.search(c.value) for c in book[sheet][row][:col])
        return len(same_column) > 1 or words

    for sheet in book.worksheets:
        columns = defaultdict(list)
        for key in formulas:
            if key[0] == sheet.title and is_total(key):
                columns[key[1]].append(key)
        for col, totals in sorted(columns.items()):
            end = max(key[2] for key in totals)
            start = min((k[2] for t in totals for k in uses[t] if k[:2] == (sheet.title, col)), default=end)
            column = [(sheet.title, col, row) for row in range(start, end + 1)]
            cells = [k for k in column
                     if k in formulas or isinstance(sheet.cell(k[2], col).value, (int, float))]
            for key in cells:
                if key not in used and not is_total(key) and amount(key) != 0:
                    findings.append(("لا يدخل في أي مجموع", describe(key)))
                    left_out += amount(key) or 0
            lines = [k for k in cells if not is_total(k)]
            for key in column:
                value = sheet.cell(key[2], col).value
                dash = isinstance(value, str) and value.strip() in {"-", "--", "—", "–", "_"}
                if is_total(key):
                    continue
                if dash:
                    findings.append(("بلا سعر", describe(key)))
                elif key in formulas and amount(key) == 0:
                    findings.append(("مبلغه صفر: مجاني أم بلا سعر؟", describe(key)))
            calculated = [k for k in lines if k in formulas]
            if len(calculated) >= 3 and len(calculated) * 2 >= len(lines):
                for key in lines:
                    if key not in formulas:
                        findings.append(("رقم مكتوب باليد بين معادلات", describe(key)))
            for key in cells:
                if key not in formulas and is_total(key):
                    findings.append(("مجموع مكتوب باليد", describe(key)))

        for row in values[sheet.title].iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("#") and cell.value.endswith(("!", "?", "A")):
                    findings.append(("معادلة فيها خطأ", f"{sheet.title}!{cell.coordinate}: {cell.value}"))

    if not formulas:
        print("لا توجد معادلات في هذا الملف. المجاميع كلها مكتوبة باليد: أعد جمعها من البنود.")
    for kind, detail in findings:
        print(f"[{kind}] {detail}")
    if left_out:
        print(f"جملة ما سقط من المجاميع: {left_out:,.2f}")
    print(f"المعادلات: {len(formulas)} · الملاحظات: {len(findings)}. افتح كل خانة وتحقق منها قبل الحكم.")


if __name__ == "__main__":
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8")
    if len(sys.argv) != 2:
        sys.exit("الاستعمال: python check_budget.py file.xlsx")
    if not sys.argv[1].lower().endswith((".xlsx", ".xlsm")):
        sys.exit("يقرأ السكربت ملفات .xlsx فقط. احفظ الملف القديم بهذه الصيغة أولًا.")
    check(sys.argv[1])
