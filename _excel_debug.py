import json
from pathlib import Path
import re
import sys
import zipfile

import openpyxl
from openpyxl.styles import Color, Font


def cell_to_json(cell):
    return {
        "addr": cell.coordinate,
        "value": cell.value,
        "data_type": cell.data_type,
        "number_format": cell.number_format,
    }


def dump_range(ws, min_row, max_row, min_col, max_col):
    rows = []
    for r in range(min_row, max_row + 1):
        row = []
        for c in range(min_col, max_col + 1):
            row.append(cell_to_json(ws.cell(row=r, column=c)))
        rows.append(row)
    return rows


def main():
    default_path = Path(
        r"c:\Users\diqie\Desktop\Misi EXC-Mini Bootcamp 10-Nama\Misi EXC-Mini Bootcamp 10-Muhammad Muharram Ash shiddiqie.xlsx"
    )
    template_path = Path(r"c:\Users\diqie\Desktop\Misi EXC-Mini Bootcamp 10-Nama\Template Misi.xlsx")

    xlsx_path = default_path
    if len(sys.argv) >= 2 and sys.argv[1].lower().endswith(".xlsx"):
        xlsx_path = Path(sys.argv[1])

    wb = openpyxl.load_workbook(xlsx_path, data_only=False)

    prefix_to_category = {
        "AKS": "Aksesoris",
        "ATS": "Atasan",
        "BWH": "Bawahan",
        "GUN": "Gaun",
        "OLR": "Pakaian Olahraga",
    }

    def normalize_code(raw):
        if raw is None:
            return None
        s = str(raw).strip().upper().replace(" ", "")
        if not s:
            return None
        m = re.match(r"^([A-Z]{3})-?(\d+)$", s)
        if not m:
            m = re.match(r"^([A-Z]{3})[^\d]*(\d+)$", s)
        if not m:
            return None
        prefix, digits = m.group(1), m.group(2)
        try:
            n = int(digits)
        except ValueError:
            return None
        return f"{prefix}-{n:04d}"

    def normalize_spaces(s):
        return re.sub(r"\s+", " ", s).strip()

    def titleize_word(word):
        if not word:
            return word
        parts = word.split("-")
        out = []
        for part in parts:
            if not part:
                out.append(part)
                continue
            out.append(part[:1].upper() + part[1:].lower())
        return "-".join(out)

    def normalize_name(raw):
        if raw is None:
            return None
        s = normalize_spaces(str(raw))
        if not s:
            return None
        s = s.lower()
        words = [titleize_word(w) for w in s.split(" ")]
        result = " ".join(words)
        return result

    def normalize_price(raw):
        if raw is None:
            return None
        if isinstance(raw, (int, float)):
            value = int(raw)
        else:
            digits = re.sub(r"[^\d]", "", str(raw))
            if not digits:
                return None
            value = int(digits)

        while value > 1_000_000 and value % 10 == 0:
            value //= 10
        while 0 < value < 50_000 and value * 10 <= 1_000_000:
            value *= 10

        if value < 50_000 or value > 1_000_000:
            return None
        return value

    def strict_code(raw):
        if raw is None:
            return None
        s = str(raw).strip().upper()
        if not s:
            return None
        if re.fullmatch(r"[A-Z]{3}-\d{4}", s):
            return s
        return None

    if "--template-stats" in sys.argv:
        raw_wb = openpyxl.load_workbook(template_path, data_only=False)
        raw_ws = raw_wb["Misi"] if "Misi" in raw_wb.sheetnames else raw_wb.active
        total_rows = 0
        code_present = 0
        code_ok = 0
        unique_codes = set()
        name_present = 0
        price_present = 0
        price_ok = 0
        for r in range(4, 44):
            total_rows += 1
            code_raw = raw_ws.cell(row=r, column=2).value
            name_raw = raw_ws.cell(row=r, column=4).value
            price_raw = raw_ws.cell(row=r, column=5).value
            if code_raw is not None and str(code_raw).strip():
                code_present += 1
            if normalize_code(code_raw) is not None:
                code_ok += 1
                unique_codes.add(normalize_code(code_raw))
            if name_raw is not None and str(name_raw).strip():
                name_present += 1
            if price_raw is not None and str(price_raw).strip():
                price_present += 1
            if normalize_price(price_raw) is not None:
                price_ok += 1
        print(
            json.dumps(
                {
                    "total_rows_4_43": total_rows,
                    "code_present": code_present,
                    "code_normalizable": code_ok,
                    "unique_normalized_codes": len(unique_codes),
                    "name_present": name_present,
                    "price_present": price_present,
                    "price_normalizable_in_range": price_ok,
                },
                ensure_ascii=False,
                indent=2,
            )
        )
        return

    if "--final-dqlab" in sys.argv:
        raw_wb = openpyxl.load_workbook(template_path, data_only=False)
        if "Misi" not in raw_wb.sheetnames:
            raise SystemExit("Sheet 'Misi' tidak ditemukan di Template Misi.xlsx.")
        if "Misi" not in wb.sheetnames:
            raise SystemExit("Sheet 'Misi' tidak ditemukan di file jawaban.")

        raw_ws = raw_wb["Misi"]
        ws = wb["Misi"]

        for r in range(1, 4):
            for c in range(1, 6):
                ws.cell(row=r, column=c).value = raw_ws.cell(row=r, column=c).value

        for r in range(4, 44):
            for c in range(1, 6):
                ws.cell(row=r, column=c).value = None

        cleaned = []
        seen = set()
        for r in range(4, 44):
            code_raw = raw_ws.cell(row=r, column=2).value
            code = strict_code(code_raw)
            if code is None:
                continue
            prefix = code.split("-", 1)[0]
            category = prefix_to_category.get(prefix)
            name = normalize_name(raw_ws.cell(row=r, column=4).value)
            price = normalize_price(raw_ws.cell(row=r, column=5).value)
            if category is None or name is None or price is None:
                continue
            key = (code, category, name, price)
            if key in seen:
                continue
            seen.add(key)
            cleaned.append((code, category, name, price))

        def sort_key(item):
            code, category, name, price = item
            try:
                n = int(code.split("-", 1)[1])
            except Exception:
                n = 10**9
            return (n, code)

        cleaned.sort(key=sort_key)
        cleaned = cleaned[:25]

        price_format = ws["E4"].number_format
        start_row = 4
        for i, (code, category, name, price) in enumerate(cleaned, start=1):
            row_idx = start_row + i - 1
            ws.cell(row=row_idx, column=1).value = i
            ws.cell(row=row_idx, column=2).value = code
            ws.cell(row=row_idx, column=3).value = category
            ws.cell(row=row_idx, column=4).value = name
            price_cell = ws.cell(row=row_idx, column=5)
            price_cell.value = price
            price_cell.number_format = price_format

        norm_font = Font(name="Calibri", size=11, bold=False, italic=False, underline=None, color=Color(rgb="FF000000"))
        for row in ws.iter_rows(min_row=3, max_row=start_row + len(cleaned) - 1, min_col=1, max_col=5):
            for cell in row:
                cell.font = norm_font

        wb.save(xlsx_path)
        return

    if "--template-codes" in sys.argv:
        raw_wb = openpyxl.load_workbook(template_path, data_only=False)
        raw_ws = raw_wb["Misi"] if "Misi" in raw_wb.sheetnames else raw_wb.active
        codes = []
        for r in range(4, 44):
            code = normalize_code(raw_ws.cell(row=r, column=2).value)
            if code is None:
                continue
            codes.append(code)
        print(json.dumps({"codes": codes}, ensure_ascii=False, indent=2))
        return

    if "--find-template-code" in sys.argv:
        idx = sys.argv.index("--find-template-code")
        if idx + 1 >= len(sys.argv):
            raise SystemExit("Usage: --find-template-code <CODE>")
        wanted = normalize_code(sys.argv[idx + 1]) or sys.argv[idx + 1].strip().upper()
        raw_wb = openpyxl.load_workbook(template_path, data_only=False)
        raw_ws = raw_wb["Misi"] if "Misi" in raw_wb.sheetnames else raw_wb.active
        hits = []
        for r in range(4, 44):
            raw_code = raw_ws.cell(row=r, column=2).value
            norm = normalize_code(raw_code)
            if norm != wanted:
                continue
            hits.append(
                {
                    "row": r,
                    "raw": {
                        "code": raw_code,
                        "category": raw_ws.cell(row=r, column=3).value,
                        "name": raw_ws.cell(row=r, column=4).value,
                        "price": raw_ws.cell(row=r, column=5).value,
                    },
                    "normalized": {
                        "code": norm,
                        "category": prefix_to_category.get(norm.split("-", 1)[0]),
                        "name": normalize_name(raw_ws.cell(row=r, column=4).value),
                        "price": normalize_price(raw_ws.cell(row=r, column=5).value),
                    },
                }
            )
        print(json.dumps({"wanted": wanted, "hits": hits}, ensure_ascii=False, indent=2))
        return

    if "--template-duplicate-rows" in sys.argv:
        raw_wb = openpyxl.load_workbook(template_path, data_only=False)
        raw_ws = raw_wb["Misi"] if "Misi" in raw_wb.sheetnames else raw_wb.active
        normalized_rows = []
        for r in range(4, 44):
            code = normalize_code(raw_ws.cell(row=r, column=2).value)
            if code is None:
                continue
            prefix = code.split("-", 1)[0]
            category = prefix_to_category.get(prefix) or normalize_name(raw_ws.cell(row=r, column=3).value)
            name = normalize_name(raw_ws.cell(row=r, column=4).value)
            price = normalize_price(raw_ws.cell(row=r, column=5).value)
            normalized_rows.append({"row": r, "code": code, "category": category, "name": name, "price": price})

        from collections import defaultdict

        by_key = defaultdict(list)
        for item in normalized_rows:
            key = (item["code"], item["category"], item["name"], item["price"])
            by_key[key].append(item["row"])

        dups = []
        for (code, category, name, price), rows_ in by_key.items():
            if len(rows_) <= 1:
                continue
            dups.append({"key": {"code": code, "category": category, "name": name, "price": price}, "rows": rows_})
        dups.sort(key=lambda x: (x["key"]["code"], x["rows"]))
        print(json.dumps({"duplicate_normalized_rows": dups}, ensure_ascii=False, indent=2))
        return

    if "--template-multi-code" in sys.argv:
        raw_wb = openpyxl.load_workbook(template_path, data_only=False)
        raw_ws = raw_wb["Misi"] if "Misi" in raw_wb.sheetnames else raw_wb.active
        from collections import defaultdict

        by_code = defaultdict(list)
        for r in range(4, 44):
            code = normalize_code(raw_ws.cell(row=r, column=2).value)
            if code is None:
                continue
            prefix = code.split("-", 1)[0]
            category = prefix_to_category.get(prefix) or normalize_name(raw_ws.cell(row=r, column=3).value)
            name = normalize_name(raw_ws.cell(row=r, column=4).value)
            price = normalize_price(raw_ws.cell(row=r, column=5).value)
            by_code[code].append({"row": r, "category": category, "name": name, "price": price})

        multi = []
        for code, items in by_code.items():
            if len(items) <= 1:
                continue
            multi.append({"code": code, "items": items})
        multi.sort(key=lambda x: x["code"])
        print(json.dumps({"multi_code": multi}, ensure_ascii=False, indent=2))
        return

    if "--template-clean-preview" in sys.argv:
        raw_wb = openpyxl.load_workbook(template_path, data_only=False)
        raw_ws = raw_wb["Misi"] if "Misi" in raw_wb.sheetnames else raw_wb.active
        kept = []
        dropped = []
        seen = set()
        for r in range(4, 44):
            raw_code = raw_ws.cell(row=r, column=2).value
            code = normalize_code(raw_code)
            prefix = code.split("-", 1)[0] if code else None
            category = prefix_to_category.get(prefix) if prefix else None
            name = normalize_name(raw_ws.cell(row=r, column=4).value)
            price = normalize_price(raw_ws.cell(row=r, column=5).value)

            reasons = []
            if code is None:
                reasons.append("bad_code")
            if category is None:
                reasons.append("bad_category")
            if name is None:
                reasons.append("blank_name")
            if price is None:
                reasons.append("bad_or_blank_price")
            if reasons:
                dropped.append({"row": r, "code_raw": raw_code, "reasons": reasons})
                continue
            key = (code, category, name, price)
            if key in seen:
                dropped.append({"row": r, "code_raw": raw_code, "reasons": ["duplicate_row_after_normalize"]})
                continue
            seen.add(key)
            kept.append({"row": r, "code": code, "category": category, "name": name, "price": price})

        print(json.dumps({"kept_count": len(kept), "dropped": dropped, "kept": kept}, ensure_ascii=False, indent=2))
        return

    if "--jawaban-codes" in sys.argv:
        if "Misi" not in wb.sheetnames:
            raise SystemExit("Sheet 'Misi' tidak ditemukan di file jawaban.")
        ws = wb["Misi"]
        codes = []
        for r in range(4, 44):
            code = ws.cell(row=r, column=2).value
            if code is None or not str(code).strip():
                continue
            codes.append(str(code).strip())
        print(json.dumps({"codes": codes}, ensure_ascii=False, indent=2))
        return

    if "--clean-from-template" in sys.argv:
        raw_wb = openpyxl.load_workbook(template_path, data_only=False)
        if "Misi" not in raw_wb.sheetnames:
            raise SystemExit("Sheet 'Misi' tidak ditemukan di Template Misi.xlsx.")
        if "Misi" not in wb.sheetnames:
            raise SystemExit("Sheet 'Misi' tidak ditemukan di file jawaban.")

        raw_ws = raw_wb["Misi"]
        ws = wb["Misi"]

        final_rows = []
        seen = set()
        for r in range(4, 44):
            code = normalize_code(raw_ws.cell(row=r, column=2).value)
            if code is None:
                continue
            prefix = code.split("-", 1)[0]
            category = prefix_to_category.get(prefix) or normalize_name(raw_ws.cell(row=r, column=3).value)
            name = normalize_name(raw_ws.cell(row=r, column=4).value)
            price = normalize_price(raw_ws.cell(row=r, column=5).value)
            if not code or not category or not name or price is None:
                continue
            key = (code, category, name, price)
            if key in seen:
                continue
            seen.add(key)
            final_rows.append((code, category, name, price))

        price_format = ws["E4"].number_format

        start_row = 4
        for i, (code, category, name, price) in enumerate(final_rows, start=1):
            row_idx = start_row + i - 1
            ws.cell(row=row_idx, column=1).value = i
            ws.cell(row=row_idx, column=2).value = code
            ws.cell(row=row_idx, column=3).value = category
            ws.cell(row=row_idx, column=4).value = name
            price_cell = ws.cell(row=row_idx, column=5)
            price_cell.value = price
            price_cell.number_format = price_format

        for r in range(start_row + len(final_rows), ws.max_row + 1):
            for c in range(1, 6):
                ws.cell(row=r, column=c).value = None

        wb.save(xlsx_path)
        return

    if "--clean-from-template-unique-code-latest" in sys.argv:
        raw_wb = openpyxl.load_workbook(template_path, data_only=False)
        if "Misi" not in raw_wb.sheetnames:
            raise SystemExit("Sheet 'Misi' tidak ditemukan di Template Misi.xlsx.")
        if "Misi" not in wb.sheetnames:
            raise SystemExit("Sheet 'Misi' tidak ditemukan di file jawaban.")

        raw_ws = raw_wb["Misi"]
        ws = wb["Misi"]

        by_code = {}
        for r in range(4, 44):
            code = normalize_code(raw_ws.cell(row=r, column=2).value)
            if code is None:
                continue
            prefix = code.split("-", 1)[0]
            category = prefix_to_category.get(prefix) or normalize_name(raw_ws.cell(row=r, column=3).value)
            name = normalize_name(raw_ws.cell(row=r, column=4).value)
            price = normalize_price(raw_ws.cell(row=r, column=5).value)
            if not code or not category or not name or price is None:
                continue
            by_code[code] = {"row": r, "code": code, "category": category, "name": name, "price": price}

        final_rows = [
            (item["code"], item["category"], item["name"], item["price"])
            for _, item in sorted(by_code.items(), key=lambda kv: kv[1]["row"])
        ]

        price_format = ws["E4"].number_format
        start_row = 4
        for i, (code, category, name, price) in enumerate(final_rows, start=1):
            row_idx = start_row + i - 1
            ws.cell(row=row_idx, column=1).value = i
            ws.cell(row=row_idx, column=2).value = code
            ws.cell(row=row_idx, column=3).value = category
            ws.cell(row=row_idx, column=4).value = name
            price_cell = ws.cell(row=row_idx, column=5)
            price_cell.value = price
            price_cell.number_format = price_format

        for r in range(start_row + len(final_rows), ws.max_row + 1):
            for c in range(1, 6):
                ws.cell(row=r, column=c).value = None

        wb.save(xlsx_path)
        return

    if "--clean-v2-sorted" in sys.argv:
        raw_wb = openpyxl.load_workbook(template_path, data_only=False)
        if "Misi" not in raw_wb.sheetnames:
            raise SystemExit("Sheet 'Misi' tidak ditemukan di Template Misi.xlsx.")
        if "Misi" not in wb.sheetnames:
            raise SystemExit("Sheet 'Misi' tidak ditemukan di file jawaban.")

        raw_ws = raw_wb["Misi"]
        ws = wb["Misi"]

        by_code = {}
        for r in range(4, 44):
            code = normalize_code(raw_ws.cell(row=r, column=2).value)
            if code is None or len(code) != 8:
                continue
            prefix = code.split("-", 1)[0]
            category = prefix_to_category.get(prefix)
            name = normalize_name(raw_ws.cell(row=r, column=4).value)
            price = normalize_price(raw_ws.cell(row=r, column=5).value)
            if not category or not name or price is None:
                continue
            if code in by_code:
                continue
            by_code[code] = {"code": code, "category": category, "name": name, "price": price}

        final_rows = [by_code[k] for k in sorted(by_code.keys())]

        price_format = ws["E4"].number_format
        start_row = 4
        for i, item in enumerate(final_rows, start=1):
            row_idx = start_row + i - 1
            ws.cell(row=row_idx, column=1).value = i
            ws.cell(row=row_idx, column=2).value = item["code"]
            ws.cell(row=row_idx, column=3).value = item["category"]
            ws.cell(row=row_idx, column=4).value = item["name"]
            price_cell = ws.cell(row=row_idx, column=5)
            price_cell.value = item["price"]
            price_cell.number_format = price_format

        for r in range(start_row + len(final_rows), ws.max_row + 1):
            for c in range(1, 6):
                ws.cell(row=r, column=c).value = None

        wb.save(xlsx_path)
        return

    if "--clean-v3-template-order" in sys.argv:
        raw_wb = openpyxl.load_workbook(template_path, data_only=False)
        if "Misi" not in raw_wb.sheetnames:
            raise SystemExit("Sheet 'Misi' tidak ditemukan di Template Misi.xlsx.")
        if "Misi" not in wb.sheetnames:
            raise SystemExit("Sheet 'Misi' tidak ditemukan di file jawaban.")

        raw_ws = raw_wb["Misi"]
        ws = wb["Misi"]

        final_rows = []
        seen = set()
        for r in range(4, 44):
            code = normalize_code(raw_ws.cell(row=r, column=2).value)
            if code is None:
                continue
            prefix = code.split("-", 1)[0]
            category = prefix_to_category.get(prefix) or normalize_name(raw_ws.cell(row=r, column=3).value)
            name = normalize_name(raw_ws.cell(row=r, column=4).value)
            price = normalize_price(raw_ws.cell(row=r, column=5).value)
            if not code or not category or not name or price is None:
                continue
            key = (code, category, name, price)
            if key in seen:
                continue
            seen.add(key)
            final_rows.append((code, category, name, price))

        price_format = ws["E4"].number_format
        start_row = 4
        for i, (code, category, name, price) in enumerate(final_rows, start=1):
            row_idx = start_row + i - 1
            ws.cell(row=row_idx, column=1).value = i
            ws.cell(row=row_idx, column=2).value = code
            ws.cell(row=row_idx, column=3).value = category
            ws.cell(row=row_idx, column=4).value = name
            price_cell = ws.cell(row=row_idx, column=5)
            price_cell.value = price
            price_cell.number_format = price_format

        for r in range(start_row + len(final_rows), ws.max_row + 1):
            for c in range(1, 6):
                ws.cell(row=r, column=c).value = None

        wb.save(xlsx_path)
        return

    if "--clean-v4-header-row4" in sys.argv:
        raw_wb = openpyxl.load_workbook(template_path, data_only=False)
        if "Misi" not in raw_wb.sheetnames:
            raise SystemExit("Sheet 'Misi' tidak ditemukan di Template Misi.xlsx.")
        if "Misi" not in wb.sheetnames:
            raise SystemExit("Sheet 'Misi' tidak ditemukan di file jawaban.")

        raw_ws = raw_wb["Misi"]
        ws = wb["Misi"]

        final_rows = []
        seen = set()
        for r in range(4, 44):
            code = normalize_code(raw_ws.cell(row=r, column=2).value)
            if code is None:
                continue
            prefix = code.split("-", 1)[0]
            category = prefix_to_category.get(prefix) or normalize_name(raw_ws.cell(row=r, column=3).value)
            name = normalize_name(raw_ws.cell(row=r, column=4).value)
            price = normalize_price(raw_ws.cell(row=r, column=5).value)
            if not code or not category or not name or price is None:
                continue
            key = (code, category, name, price)
            if key in seen:
                continue
            seen.add(key)
            final_rows.append((code, category, name, price))

        for r in range(3, ws.max_row + 1):
            for c in range(1, 6):
                ws.cell(row=r, column=c).value = None

        ws.cell(row=4, column=1).value = "No."
        ws.cell(row=4, column=2).value = "Kode Produk Final"
        ws.cell(row=4, column=3).value = "Kategori"
        ws.cell(row=4, column=4).value = "Nama Produk"
        ws.cell(row=4, column=5).value = "Harga Awal"

        price_format = ws["E5"].number_format or ws["E4"].number_format
        start_row = 5
        for i, (code, category, name, price) in enumerate(final_rows, start=1):
            row_idx = start_row + i - 1
            ws.cell(row=row_idx, column=1).value = i
            ws.cell(row=row_idx, column=2).value = code
            ws.cell(row=row_idx, column=3).value = category
            ws.cell(row=row_idx, column=4).value = name
            price_cell = ws.cell(row=row_idx, column=5)
            price_cell.value = price
            price_cell.number_format = price_format

        wb.save(xlsx_path)
        return

    if "--restore-header-from-template" in sys.argv:
        raw_wb = openpyxl.load_workbook(template_path, data_only=False)
        if "Misi" not in raw_wb.sheetnames:
            raise SystemExit("Sheet 'Misi' tidak ditemukan di Template Misi.xlsx.")
        if "Misi" not in wb.sheetnames:
            raise SystemExit("Sheet 'Misi' tidak ditemukan di file jawaban.")

        raw_ws = raw_wb["Misi"]
        ws = wb["Misi"]

        for r in range(1, 4):
            for c in range(1, 6):
                ws.cell(row=r, column=c).value = raw_ws.cell(row=r, column=c).value

        wb.save(xlsx_path)
        return

    if "--clean-v6-unique-codes-first" in sys.argv:
        raw_wb = openpyxl.load_workbook(template_path, data_only=False)
        if "Misi" not in raw_wb.sheetnames:
            raise SystemExit("Sheet 'Misi' tidak ditemukan di Template Misi.xlsx.")
        if "Misi" not in wb.sheetnames:
            raise SystemExit("Sheet 'Misi' tidak ditemukan di file jawaban.")

        raw_ws = raw_wb["Misi"]
        ws = wb["Misi"]

        final_rows = []
        seen_codes = set()
        for r in range(4, 44):
            code = normalize_code(raw_ws.cell(row=r, column=2).value)
            if code is None:
                continue
            if code in seen_codes:
                continue
            prefix = code.split("-", 1)[0]
            category = prefix_to_category.get(prefix) or normalize_name(raw_ws.cell(row=r, column=3).value)
            name = normalize_name(raw_ws.cell(row=r, column=4).value)
            price = normalize_price(raw_ws.cell(row=r, column=5).value)
            if not code or not category or not name or price is None:
                continue
            seen_codes.add(code)
            final_rows.append((code, category, name, price))

        price_format = ws["E4"].number_format
        start_row = 4
        for i, (code, category, name, price) in enumerate(final_rows, start=1):
            row_idx = start_row + i - 1
            ws.cell(row=row_idx, column=1).value = i
            ws.cell(row=row_idx, column=2).value = code
            ws.cell(row=row_idx, column=3).value = category
            ws.cell(row=row_idx, column=4).value = name
            price_cell = ws.cell(row=row_idx, column=5)
            price_cell.value = price
            price_cell.number_format = price_format

        for r in range(start_row + len(final_rows), ws.max_row + 1):
            for c in range(1, 6):
                ws.cell(row=r, column=c).value = None

        wb.save(xlsx_path)
        return

    if "--clean-v7-sorted-dedup-rows" in sys.argv:
        raw_wb = openpyxl.load_workbook(template_path, data_only=False)
        if "Misi" not in raw_wb.sheetnames:
            raise SystemExit("Sheet 'Misi' tidak ditemukan di Template Misi.xlsx.")
        if "Misi" not in wb.sheetnames:
            raise SystemExit("Sheet 'Misi' tidak ditemukan di file jawaban.")

        raw_ws = raw_wb["Misi"]
        ws = wb["Misi"]

        final_rows = []
        seen = set()
        for r in range(4, 44):
            code = normalize_code(raw_ws.cell(row=r, column=2).value)
            if code is None:
                continue
            prefix = code.split("-", 1)[0]
            category = prefix_to_category.get(prefix) or normalize_name(raw_ws.cell(row=r, column=3).value)
            name = normalize_name(raw_ws.cell(row=r, column=4).value)
            price = normalize_price(raw_ws.cell(row=r, column=5).value)
            if not code or not category or not name or price is None:
                continue
            key = (code, category, name, price)
            if key in seen:
                continue
            seen.add(key)
            final_rows.append((code, category, name, price))

        final_rows.sort(key=lambda x: (x[0], x[1], x[2], x[3]))

        price_format = ws["E4"].number_format
        start_row = 4
        for i, (code, category, name, price) in enumerate(final_rows, start=1):
            row_idx = start_row + i - 1
            ws.cell(row=row_idx, column=1).value = i
            ws.cell(row=row_idx, column=2).value = code
            ws.cell(row=row_idx, column=3).value = category
            ws.cell(row=row_idx, column=4).value = name
            price_cell = ws.cell(row=row_idx, column=5)
            price_cell.value = price
            price_cell.number_format = price_format

        for r in range(start_row + len(final_rows), ws.max_row + 1):
            for c in range(1, 6):
                ws.cell(row=r, column=c).value = None

        wb.save(xlsx_path)
        return

    if "--clean-v8-sorted-unique-codes" in sys.argv:
        raw_wb = openpyxl.load_workbook(template_path, data_only=False)
        if "Misi" not in raw_wb.sheetnames:
            raise SystemExit("Sheet 'Misi' tidak ditemukan di Template Misi.xlsx.")
        if "Misi" not in wb.sheetnames:
            raise SystemExit("Sheet 'Misi' tidak ditemukan di file jawaban.")

        raw_ws = raw_wb["Misi"]
        ws = wb["Misi"]

        by_code = {}
        for r in range(4, 44):
            code = normalize_code(raw_ws.cell(row=r, column=2).value)
            if code is None:
                continue
            if code in by_code:
                continue
            prefix = code.split("-", 1)[0]
            category = prefix_to_category.get(prefix) or normalize_name(raw_ws.cell(row=r, column=3).value)
            name = normalize_name(raw_ws.cell(row=r, column=4).value)
            price = normalize_price(raw_ws.cell(row=r, column=5).value)
            if not code or not category or not name or price is None:
                continue
            by_code[code] = (code, category, name, price)

        final_rows = [by_code[k] for k in sorted(by_code.keys())]

        price_format = ws["E4"].number_format
        start_row = 4
        for i, (code, category, name, price) in enumerate(final_rows, start=1):
            row_idx = start_row + i - 1
            ws.cell(row=row_idx, column=1).value = i
            ws.cell(row=row_idx, column=2).value = code
            ws.cell(row=row_idx, column=3).value = category
            ws.cell(row=row_idx, column=4).value = name
            price_cell = ws.cell(row=row_idx, column=5)
            price_cell.value = price
            price_cell.number_format = price_format

        for r in range(start_row + len(final_rows), ws.max_row + 1):
            for c in range(1, 6):
                ws.cell(row=r, column=c).value = None

        wb.save(xlsx_path)
        return

    if "--sort-by-code" in sys.argv:
        if "Misi" not in wb.sheetnames:
            raise SystemExit("Sheet 'Misi' tidak ditemukan.")

        ws = wb["Misi"]
        header_row = 3
        start_row = header_row + 1

        last_row = ws.max_row
        while last_row >= start_row:
            values = [ws.cell(row=last_row, column=c).value for c in range(1, 6)]
            if any(v is not None for v in values):
                break
            last_row -= 1

        data = []
        for r in range(start_row, last_row + 1):
            row_values = [ws.cell(row=r, column=c).value for c in range(1, 6)]
            if all(v is None for v in row_values):
                continue
            code = row_values[1]
            code = "" if code is None else str(code).strip()
            category = row_values[2]
            category = "" if category is None else str(category).strip()
            name = row_values[3]
            name = "" if name is None else str(name).strip()
            price = row_values[4]
            data.append({"code": code, "category": category, "name": name, "price": price})

        data.sort(key=lambda x: x["code"])
        deduped = []
        seen = set()
        for item in data:
            if not item["code"]:
                continue
            if item["code"] in seen:
                continue
            seen.add(item["code"])
            deduped.append(item)

        target_row = start_row
        for i, item in enumerate(deduped, start=1):
            ws.cell(row=target_row, column=1).value = i
            ws.cell(row=target_row, column=2).value = item["code"]
            ws.cell(row=target_row, column=3).value = item["category"]
            ws.cell(row=target_row, column=4).value = item["name"]
            ws.cell(row=target_row, column=5).value = item["price"]
            target_row += 1

        for r in range(target_row, last_row + 1):
            for c in range(1, 6):
                ws.cell(row=r, column=c).value = None

        wb.save(xlsx_path)
        return

    if "--analyze-both" in sys.argv:
        def analyze_one(path: Path):
            w = openpyxl.load_workbook(path, data_only=False)
            res = {
                "path": str(path),
                "sheets": [
                    {"title": ws.title, "state": ws.sheet_state, "max_row": ws.max_row, "max_col": ws.max_column}
                    for ws in w.worksheets
                ],
            }
            if "Misi" in w.sheetnames:
                wsx = w["Misi"]
                res["misi_preview_A1_H40"] = dump_range(wsx, 1, 40, 1, 8)
                res["misi_table_A3_E43_values"] = [
                    [wsx.cell(row=r, column=c).value for c in range(1, 6)] for r in range(3, 44)
                ]
            return res

        out = {"template": analyze_one(template_path), "jawaban": analyze_one(xlsx_path)}
        print(json.dumps(out, ensure_ascii=False, indent=2))
        return

    meta = {
        "path": str(xlsx_path),
        "sheets": [
            {"title": ws.title, "state": ws.sheet_state, "max_row": ws.max_row, "max_col": ws.max_column}
            for ws in wb.worksheets
        ],
        "defined_names": sorted(list(wb.defined_names.keys())),
    }

    out = {"meta": meta, "misi": {}}
    keywords = [
        "urut",
        "sort",
        "hapus",
        "duplikat",
        "duplicate",
        "clean",
        "cleaning",
        "trim",
        "format",
        "uppercase",
        "lowercase",
        "kapital",
        "spasi",
        "harga",
        "kode",
        "kategori",
        "nama",
    ]
    keyword_re = re.compile("|".join(re.escape(k) for k in keywords), re.IGNORECASE)

    if "Misi" in wb.sheetnames:
        ws = wb["Misi"]
        out["misi"]["preview_A1_H40"] = dump_range(ws, 1, 40, 1, 8)
        out["misi"]["b4_e6"] = [cell_to_json(ws[a]) for a in ["B4", "C4", "D4", "E4", "B5", "C5", "D5", "E5", "B6", "C6", "D6", "E6"]]
        out["misi"]["table_A3_E43_values"] = [
            [ws.cell(row=r, column=c).value for c in range(1, 6)] for r in range(3, 44)
        ]
        out["misi"]["merged_cells"] = [str(rng) for rng in ws.merged_cells.ranges]
        comments = []
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                if cell.comment is None:
                    continue
                comments.append({"addr": cell.coordinate, "text": cell.comment.text})
        out["misi"]["comments"] = comments
        rows = []
        for r in range(4, ws.max_row + 1):
            values = [ws.cell(row=r, column=c).value for c in range(1, 6)]
            if all(v is None for v in values):
                continue
            rows.append(
                {
                    "row": r,
                    "no": values[0],
                    "code": "" if values[1] is None else str(values[1]).strip(),
                    "category": "" if values[2] is None else str(values[2]).strip(),
                    "name": "" if values[3] is None else str(values[3]).strip(),
                    "price": values[4],
                }
            )

        mismatched = []
        for item in rows:
            prefix = item["code"].split("-", 1)[0] if "-" in item["code"] else ""
            expected = prefix_to_category.get(prefix)
            if expected is not None and item["category"] != expected:
                mismatched.append(
                    {
                        "row": item["row"],
                        "code": item["code"],
                        "category": item["category"],
                        "expected": expected,
                    }
                )

        from collections import Counter

        code_counts = Counter(r["code"] for r in rows if r["code"])
        dup_codes = sorted([c for c, n in code_counts.items() if n > 1])
        name_counts = Counter((r["category"], r["name"]) for r in rows if r["name"])
        dup_names = sorted(
            [{"category": k[0], "name": k[1], "count": n} for k, n in name_counts.items() if n > 1],
            key=lambda x: (-x["count"], x["category"], x["name"]),
        )

        out["misi"]["quality"] = {
            "row_count": len(rows),
            "mismatched_prefix_category": mismatched,
            "duplicate_codes": dup_codes,
            "duplicate_category_names": dup_names[:50],
            "blank_field_rows": [r["row"] for r in rows if (not r["code"] or not r["category"] or not r["name"] or r["price"] is None)],
            "bad_price_rows": [r["row"] for r in rows if (isinstance(r["price"], (int, float)) and (r["price"] < 50000 or r["price"] > 1000000))],
            "bad_code_length_rows": [r["row"] for r in rows if r["code"] and len(r["code"]) != 8],
        }
        non_empty = []
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                if cell.value is None:
                    continue
                non_empty.append(cell_to_json(cell))
        out["misi"]["non_empty_cells"] = non_empty

    zip_hits = []
    with zipfile.ZipFile(xlsx_path) as zf:
        for name in zf.namelist():
            if not name.lower().endswith(".xml"):
                continue
            try:
                raw = zf.read(name)
            except Exception:
                continue
            text = raw.decode("utf-8", errors="ignore")
            if not keyword_re.search(text):
                continue
            hits = sorted(set(m.group(0) for m in keyword_re.finditer(text)))
            zip_hits.append({"file": name, "hits": hits})
    out["zip_keyword_hits"] = zip_hits

    print(json.dumps(out, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
