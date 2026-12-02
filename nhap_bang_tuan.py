"""Đọc bảng phân công theo tuần với tiêu đề một hoặc hai dòng."""

from collections import Counter, defaultdict
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation, ROUND_FLOOR
from io import BytesIO
from itertools import combinations
import re
import unicodedata

from openpyxl import load_workbook

from phan_cong_ttnt import GROUPS, School, integer, read_confirmations, read_school


HEADERS = {
    "subject": {"day mon hoat dong", "day mon", "mon hoc hoat dong", "mon hoat dong", "mon hoc", "mon day"},
    "classes": {"day cac lop ten lop", "day cac lop", "cac lop day", "cac lop", "lop day", "ten lop"},
    "count": {"so lop day", "so lop"},
    "per_class": {"lop tuan", "so tiet lop tuan", "tiet lop tuan"},
    "weekly": {"so tiet tuan", "so tiet day tuan", "so tiet day so tiet tuan", "tong so tiet tuan", "tiet tuan"},
    "teacher": {"ho va ten", "ho va ten giao vien", "ho va ten gv", "ho ten", "ho ten giao vien", "giao vien", "ten giao vien", "ma gv", "ma giao vien"},
}

SUBJECT_GROUPS = {
    "Tin": {"tin", "tin hoc", "cong nghe thong tin"},
    "KHTN": {"toan", "toan hoc", "ly", "li", "vat ly", "vat li", "hoa", "hoa hoc", "sinh", "sinh hoc", "khtn", "khoa hoc tu nhien", "cong nghe", "cong nghe cong nghiep", "cong nghe nong nghiep"},
    "KHXH": {"van", "ngu van", "su", "lich su", "dia", "dia ly", "dia li", "gdcd", "giao duc cong dan", "gdktpl", "gdkt pl", "gd kt pl", "giao duc kinh te va phap luat", "gd kinh te va phap luat", "kinh te va phap luat", "ngoai ngu", "ngoai ngu 1", "tieng anh", "tieng phap", "tieng nhat", "tieng trung", "tieng duc", "tieng han", "tieng nga", "am nhac", "mi thuat", "my thuat"},
}
GROUP_BY_SUBJECT = {subject: group for group, subjects in SUBJECT_GROUPS.items() for subject in subjects}
CLASS_CODE = re.compile(r"(?<!\w)(10|11|12)\s*([a-z]+(?:\s*\d+)?|[/.-]\s*\d+)(?!\w)", re.IGNORECASE)
NUMBERED_CLASS = re.compile(r"(.+?)(\d+)$")
SUMMARY_ROWS = {"tong", "tong cong", "tong so tiet", "tong so tiet day", "tong tiet", "cong", "cong tiet", "cong so tiet"}
NORMALIZED_SHEET = "Phan_cong_chuan"


def normalized(value):
    if not isinstance(value, str):
        return ""
    value = unicodedata.normalize("NFD", value.casefold().replace("đ", "d"))
    value = "".join(char for char in value if not unicodedata.combining(char))
    return " ".join(re.findall(r"[a-z0-9]+", value))


def subject_groups(value):
    if not isinstance(value, str):
        return set()
    labels = [value] if normalized(value) in GROUP_BY_SUBJECT else re.split(r"[,/;+\n]+", value)
    return {GROUP_BY_SUBJECT[name] for label in labels if (name := normalized(label)) in GROUP_BY_SUBJECT}


def number(value, label):
    try:
        result = Decimal(str(value).strip().replace(",", "."))
        if result.is_finite() and 0 <= result <= 1_000_000:
            return result
    except InvalidOperation:
        pass
    raise ValueError(f"{label} cần là số không âm.")


def class_names(cell):
    if not isinstance(cell, str):
        return []
    names = []
    previous = None
    for token in re.split(r"[,;\n\r]+", cell):
        token = token.strip()
        matches = [re.sub(r"\s+", "", match[0]).upper() for match in CLASS_CODE.finditer(token)]
        if len(matches) == 2 and re.fullmatch(r"[-–—]", CLASS_CODE.sub("", token).strip()):
            first, last = map(NUMBERED_CLASS.fullmatch, matches)
            if first and last and first[1] == last[1] and 1 <= int(last[2]) - int(first[2]) <= 40:
                padding = len(first[2]) if first[2].startswith("0") else 0
                matches = [first[1] + str(i).zfill(padding) for i in range(int(first[2]), int(last[2]) + 1)]
        if not matches and previous and re.fullmatch(r"\d{1,2}", token):
            prefix = NUMBERED_CLASS.fullmatch(previous)
            if prefix:
                matches = [prefix[1] + token.zfill(len(prefix[2]) if prefix[2].startswith("0") else 0)]
        if not matches and previous and re.fullmatch(r"[A-Z]+\d+", token, re.IGNORECASE):
            matches = [previous[:2] + token.upper()]
        names.extend(matches)
        if matches:
            previous = matches[-1]
    return list(dict.fromkeys(names))


def find_headers(sheet):
    previous = ()
    for index, values in enumerate(sheet.iter_rows(max_row=60, max_col=50, values_only=True), 1):
        labels = tuple(map(normalized, values))
        found = {}
        for column, label in enumerate(labels):
            candidates = (label, previous[column] if previous else "")
            for field, aliases in HEADERS.items():
                if any(candidate in aliases for candidate in candidates):
                    found.setdefault(field, column)
        if {"subject", "classes"} <= found.keys() and ({"weekly", "per_class"} & found.keys()):
            if "weekly" in found or "so tiet day" not in labels:
                return index, found
        previous = labels
    return None


@dataclass(frozen=True)
class TeacherLoad:
    group_shares: dict[str, Decimal]
    periods_read: Decimal
    complete: bool


@dataclass(frozen=True)
class WeeklySheet:
    name: str
    classrooms: dict[int, list[str]]
    teachers: list[TeacherLoad]
    has_teacher_column: bool
    unknown_teachers: int
    missing_weekly: bool
    confirmed: dict[tuple[str, str], bool]
    unnamed_rows: int = 0

    @property
    def can_calculate(self):
        return bool(self.teachers) and not self.missing_weekly

    def teaching_totals(self):
        totals = {group: {"teachers": 0, "effort": Decimal(0), "periods": Decimal(0), "complete": 0,
                          "complete_effort": Decimal(0), "complete_periods": Decimal(0)}
                  for group in GROUPS}
        for teacher in self.teachers:
            for group, share in teacher.group_shares.items():
                row = totals[group]
                row["teachers"] += 1
                row["effort"] += share
                row["periods"] += teacher.periods_read * share
                if teacher.complete:
                    row["complete"] += 1
                    row["complete_effort"] += share
                    row["complete_periods"] += teacher.periods_read * share
        return totals

    def suggested_parameters(self, confirmations=None):
        demand = 12 * sum(len(names) for names in self.classrooms.values())
        if not self.teachers:
            # Draft by subject fit when the document identifies classes only.
            return self.to_school(quotas=dict.fromkeys(GROUPS, demand), confirmations=confirmations), None
        totals = self.teaching_totals()
        complete_count = sum(teacher.complete for teacher in self.teachers)
        reference = sum((teacher.periods_read for teacher in self.teachers if teacher.complete), Decimal(0)) / max(1, complete_count)
        weights = {}
        for group, row in totals.items():
            average = row["complete_periods"] / row["complete_effort"] if row["complete_effort"] else reference
            weights[group] = row["effort"] / (1 + average / max(1, reference))
        weight_sum = sum(weights.values())
        shares = {group: float(weight / weight_sum) for group, weight in weights.items()}

        # The planned demand is a technical bound for suggestions. The school
        # can supply actual capacity via the weekly-limit or group-quota mode.
        quotas = {group: demand if row["teachers"] else 0 for group, row in totals.items()}
        return self.to_school(quotas=quotas, confirmations=confirmations), shares

    def to_school(self, quotas=None, weeks=None, weekly_limit=None, confirmations=None):
        shared_limits = None
        if quotas is None:
            if not self.can_calculate:
                raise ValueError("Bảng chưa đủ tên giáo viên và số tiết/tuần để tính quỹ tự động. Hãy nhập quỹ theo nhóm.")
            weeks = integer(weeks, "Quỹ TTNT", "Số tuần tính quỹ", 1, 52)
            weekly_limit = number(weekly_limit, "Mức tối đa mỗi giáo viên (tiết/tuần)")
            quotas = Counter()
            teacher_capacity = []
            for teacher in self.teachers:
                available = max(Decimal(0), weekly_limit - teacher.periods_read) * weeks
                periods = int(available.to_integral_value(rounding=ROUND_FLOOR))
                groups = set(teacher.group_shares)
                teacher_capacity.append((groups, periods))
                for group in groups:
                    quotas[group] += periods
            # A teacher working across groups has one shared capacity. Every
            # subset of groups can use only the teachers available to that subset.
            if any(len(groups) > 1 for groups, _ in teacher_capacity):
                shared_limits = {
                    subset: sum(periods for groups, periods in teacher_capacity if groups.intersection(subset))
                    for length in range(2, len(GROUPS) + 1) for subset in combinations(GROUPS, length)
                }
        confirmed = {**self.confirmed, **(confirmations or {})}
        return School({}, Counter(), self.classrooms, confirmed, quotas, shared_limits)


def read_weekly(sheet, row_start, columns, confirmed):
    classes, loads, groups_by_teacher = defaultdict(set), Counter(), defaultdict(set)
    subject_loads = defaultdict(Counter)
    incomplete_teachers = set()
    teacher = None
    prior_subject = None
    unnamed_rows = 0
    for values in sheet.iter_rows(min_row=row_start + 1, values_only=True):
        def field(key):
            index = columns.get(key, len(values))
            return values[index] if index < len(values) else None

        subject = normalized(field("subject"))
        if subject in HEADERS["subject"] or subject in SUMMARY_ROWS:
            continue
        row_names = class_names(field("classes"))
        for name in row_names:
            classes[int(name[:2])].add(name)

        name = field("teacher")
        if sheet.title == NORMALIZED_SHEET:
            teacher = None
        if name is not None:
            label = normalized(str(name))
            if label and label not in HEADERS["teacher"] and label not in SUMMARY_ROWS:
                current_teacher = re.sub(r"\s+", " ", str(name)).strip().casefold()
                if current_teacher != teacher:
                    prior_subject = None
                teacher = current_teacher
        if not subject and not row_names:
            continue
        if subject:
            prior_subject = field("subject")
        if not teacher:
            if "teacher" in columns and (row_names or sheet.title == NORMALIZED_SHEET):
                unnamed_rows += 1
            continue
        row_groups = subject_groups(prior_subject)
        groups_by_teacher[teacher].update(row_groups)
        try:
            total, per_class, count = field("weekly"), field("per_class"), field("count")
            if total is not None and total != "":
                load = number(total, "Số tiết/tuần")
            elif per_class is not None and per_class != "":
                classes_read = field("classes")
                declared_count = number(count, "Số lớp dạy")
                if (sheet.title == NORMALIZED_SHEET and row_names and isinstance(classes_read, str)
                        and len(row_names) == len(classes_read.split(", ")) and len(row_names) != declared_count):
                    incomplete_teachers.add(teacher)
                    continue
                load = number(per_class, "Lớp/tuần") * declared_count
            else:
                incomplete_teachers.add(teacher)
                continue
            loads[teacher] += load
            if len(row_groups) == 1:
                subject_loads[teacher][next(iter(row_groups))] += load
        except ValueError:
            incomplete_teachers.add(teacher)
    if not classes:
        raise ValueError("Không tìm thấy tên lớp khối 10–12 trong cột Dạy các lớp. Ví dụ tên lớp hợp lệ là 10A1, 10A2.")
    teachers = []
    for teacher, groups in groups_by_teacher.items():
        if not groups:
            continue
        subject_hours = subject_loads[teacher]
        total = sum(subject_hours[group] for group in groups)
        if all(subject_hours[group] > 0 for group in groups):
            shares = {group: subject_hours[group] / total for group in GROUPS if group in groups}
        else:
            shares = {group: Decimal(1) / len(groups) for group in GROUPS if group in groups}
        teachers.append(TeacherLoad(shares, loads[teacher], teacher not in incomplete_teachers))
    return WeeklySheet(sheet.title, {grade: sorted(names) for grade, names in sorted(classes.items())},
                       teachers, "teacher" in columns, len(groups_by_teacher) - len(teachers),
                       bool(unnamed_rows or incomplete_teachers), confirmed, unnamed_rows)


def read_input(source, periods):
    book = load_workbook(source, read_only=True, data_only=True)
    try:
        if {"Giao_vien", "Phan_cong"} <= set(book.sheetnames):
            legacy = True
        else:
            sheets = [book.active] + [sheet for sheet in book.worksheets if sheet != book.active]
            for sheet in sheets:
                if sheet is not None and sheet.sheet_state == "visible" and (header := find_headers(sheet)):
                    return read_weekly(sheet, *header, read_confirmations(book, periods))
            legacy = False
    finally:
        book.close()
    if legacy:
        source.seek(0)
        return read_school(source, periods)
    raise ValueError("Không tìm thấy bảng có cột Dạy môn/Hoạt động, Dạy các lớp và Số tiết/tuần.")


def weekly_template():
    rows = [
        (teacher, subject, "10A1, 11A1, 12A1", 3, weekly, 3 * weekly)
        for teacher, subject, weekly in (
            ("GV01", "Tin học", 2), ("GV02", "Vật lí", 3), ("GV03", "Toán", 4), ("GV04", "Ngữ văn", 4),
        )
    ]
    return weekly_workbook(rows)


def weekly_workbook(rows, normalized_data=False):
    from xlsxwriter import Workbook

    output = BytesIO()
    options = {"in_memory": True, "strings_to_formulas": False, "strings_to_urls": False}
    with Workbook(output, options) as book:
        sheet = book.add_worksheet(NORMALIZED_SHEET if normalized_data else "Phan_cong_tuan")
        heading = book.add_format({"bold": True, "border": 1, "align": "center", "valign": "vcenter", "text_wrap": True})
        cell = book.add_format({"border": 1, "valign": "vcenter"})
        for column, (name, width) in enumerate((
            ("Họ và tên giáo viên", 23), ("Dạy môn/Hoạt động", 24), ("Dạy các lớp\n(tên lớp)", 34), ("Số lớp dạy", 12),
        )):
            sheet.set_column(column, column, width)
            sheet.merge_range(0, column, 1, column, name, heading)
        sheet.set_column(4, 5, 16)
        sheet.merge_range(0, 4, 0, 5, "Số tiết dạy", heading)
        sheet.write_row(1, 4, ("Lớp/tuần", "Số tiết/tuần"), heading)
        if normalized_data:
            sheet.set_column(6, 6, 23)
            sheet.merge_range(0, 6, 1, 6, "Vị trí trong tài liệu", heading)
        for row, values in enumerate(rows, 2):
            sheet.write_row(row, 0, values, cell)
        sheet.freeze_panes(2, 0)
    return output.getvalue()
