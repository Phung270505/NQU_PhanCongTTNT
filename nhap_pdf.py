"""Đọc bảng phân công PDF có ô kẻ và lớp văn bản."""

from collections import Counter
from decimal import Decimal
from io import BytesIO
import re

import pdfplumber
from pdfminer.pdfdocument import PDFPasswordIncorrect
from pdfminer.pdfparser import PDFSyntaxError

from nhap_bang_tuan import class_names, normalized, number


PDF_HEADERS = (
    "t t", "ho va ten", "day mon hoat dong", "day cac lop ten lop",
    "so lop day", "so tiet day", "", "kiem nhiem", "",
    "tong so tiet thuc hien cong tac tuan", "ghi chu",
)


def lines(cell):
    return [line.strip() for line in (cell or "").splitlines() if line.strip()]


def class_list(text):
    # Có tài liệu in thiếu dấu phẩy giữa hai số lớp rút gọn, chẳng hạn 12/8, 9 10.
    return class_names(re.sub(r"(?<=\d)\s+(?=\d{1,2}(?:[,;]|$))", ", ", text))


def schedule_row(name, subject, names, count, rate, total, source):
    return {"teacher": name, "subject": subject, "classes": names,
            "class_count": count, "per_class_week": float(rate) if rate is not None else None,
            "periods_week": float(total) if total is not None else None, "source": source}


def teaching_rows(entry, name, source):
    subjects, class_lines = lines(entry[2]), lines(entry[3])
    counts, rates, totals = ([number(item, "Số lớp / tiết") for item in lines(cell)] for cell in entry[4:7])
    if not (subjects or class_lines or counts or rates or totals):
        return [], []
    names = class_list("\n".join(class_lines))
    subject = " ".join(subjects) or None
    if len(rates) <= 1 and len(counts) <= 1 and len(totals) <= 1:
        count = int(counts[0]) if counts else len(names) or None
        rate = rates[0] if rates else None
        total = totals[0] if totals else None
        if total is None and rate is not None and names and count == len(names):
            total = count * rate
        return [schedule_row(name, subject, names, count, rate, total, source)], []

    individual_classes = [class_list(line) for line in class_lines]
    expected = [len(items) * rate for items, rate in zip(individual_classes, rates)]
    # Chỉ tách các dòng khi có thể ghép môn, lớp và số tiết với nhau.
    size = len(rates)
    if len(subjects) != size:
        subjects = list(dict.fromkeys(subjects))
        if len(subjects) == 1:
            subjects *= size
    if size == len(subjects) == len(individual_classes) and all(individual_classes):
        if len(totals) == size:
            return [schedule_row(name, subject, items, int(counts[index]) if len(counts) == size else len(items),
                                 rate, total, source)
                    for index, (subject, items, rate, total) in enumerate(zip(subjects, individual_classes, rates, totals))], []
        if len(totals) == 1 and sum(expected) == totals[0]:
            return [schedule_row(name, subject, items, len(items), rate, total, source)
                    for subject, items, rate, total in zip(subjects, individual_classes, rates, expected)], []

    subject = " / ".join(dict.fromkeys(lines(entry[2]))) or None
    total = sum(totals) if totals else None
    return [schedule_row(name, subject, names, None, None, total, source)], [
        f"{source} có số tiết dùng chung. Cần đối chiếu nếu muốn tách theo từng môn hoặc lớp."
    ]


def read_school_pdf(data):
    """Trả bảng chuẩn hóa, hoặc None khi bố cục không khớp mẫu PDF hỗ trợ."""
    if b"%PDF-" not in data[:1024]:
        raise ValueError("Nội dung tệp không đúng định dạng PDF.")
    rows, warnings = [], []
    name, serial, bounds = None, 0, None
    expected_loads, read_loads, references = {}, Counter(), {}
    try:
        with pdfplumber.open(BytesIO(data)) as document:
            for page in document.pages:
                tables = [table for table in page.find_tables() if len(table.columns) == len(PDF_HEADERS)]
                if len(tables) != 1:
                    return None
                table = tables[0]
                columns = tuple(column.bbox[0] for column in table.columns)
                entries = table.extract()
                if bounds is None:
                    if (len(entries) < 3 or tuple(map(normalized, entries[0])) != PDF_HEADERS
                            or tuple(map(normalized, entries[1][5:7])) != ("lop tuan", "so tiet tuan")):
                        return None
                    bounds = columns
                    entries = entries[2:]
                if any(abs(left - right) > 2 for left, right in zip(bounds, columns)):
                    return None
                for entry in entries:
                    no, name_cell = (cell or "" for cell in entry[:2])
                    if no.strip():
                        if not no.strip().isdecimal() or int(no) != serial + 1 or not name_cell.strip():
                            return None
                        serial += 1
                        name = " ".join(name_cell.split())
                    elif name is None or name_cell.strip():
                        return None
                    source = f"Trang {page.page_number}, mục {serial}"
                    extracted, issues = teaching_rows(entry, name, source)
                    warnings.extend(issues)
                    duty_loads = lines(entry[8])
                    if duty_loads:
                        duty = " / ".join(lines(entry[7])) or "Kiêm nhiệm"
                        readable = []
                        for item in duty_loads:
                            try:
                                readable.append(number(item, "Số tiết kiêm nhiệm"))
                            except ValueError:
                                pass
                        if readable:
                            extracted.append(schedule_row(name, duty, [], None, None, sum(readable), source))
                        if len(readable) != len(duty_loads):
                            extracted.append(schedule_row(name, duty, [], None, None, None, source))
                    rows.extend(extracted)
                    read_loads[serial] += sum(Decimal(str(row["periods_week"])) for row in extracted
                                              if row["periods_week"] is not None)
                    if total := lines(entry[9]):
                        expected_loads[serial] = number(total[0], "Tổng số tiết công tác")
                        references[serial] = source
                page.close()
    except (PDFSyntaxError, PDFPasswordIncorrect, ValueError):
        return None
    if not rows or not any(row["classes"] for row in rows):
        return None
    for serial, expected in expected_loads.items():
        if abs(expected - read_loads[serial]) > Decimal("0.05"):
            warnings.append(f'{references[serial]} có tổng tiết công tác khác số tiết cộng từ bảng chi tiết.')
    return rows, warnings
