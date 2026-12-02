"""Lập khung phân công TTNT theo lớp, bài và nhóm chuyên môn."""

import argparse
from collections import Counter, defaultdict
from dataclasses import dataclass
from pathlib import Path
import re
import sys
from tempfile import NamedTemporaryFile, TemporaryDirectory
from textwrap import wrap
from zipfile import BadZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.worksheet.datavalidation import DataValidation


RULEBASE = Path(__file__).with_name("rulebase_chuyen_de_ai.md")
GROUPS = {"Tin": "Tin", "KHTN": "Khoa học tự nhiên", "KHXH": "Khoa học xã hội"}
GROUP_CODES = {label: code for code, label in GROUPS.items()}
TEACHER_HEADERS = ("Mã GV", "Nhóm", "Mức tối đa (tiết/năm)")
ASSIGNMENT_HEADERS = ("Mã GV", "Môn đang dạy", "Lớp", "Khối", "Số tiết đã giao/năm")
ELIGIBILITY_HEADERS = ("Mã tiết", "Nhóm", "Xác nhận", "Căn cứ xác nhận")
OVERVIEW_HEADERS = ("Khối", "Bài", "Nhóm giáo viên phụ trách", "Ghi chú/yêu cầu")
SCHEDULE_HEADERS = ("Bài", "Mã YCCĐ cốt lõi", "Nhóm giáo viên phụ trách", "Mạch nội dung & Ghi chú")


@dataclass(frozen=True)
class Period:
    code: str
    grade: int
    title: str
    outcomes: str
    strand: str
    primary: str
    focus: str
    alternatives: dict[str, str]


@dataclass(frozen=True)
class Lesson:
    grade: int
    title: str
    periods: tuple[Period, ...]


@dataclass(frozen=True)
class Teacher:
    group: str
    limit: int


@dataclass(frozen=True)
class School:
    teachers: dict[str, Teacher]
    existing: Counter
    classrooms: dict[int, list[str]]
    confirmed: dict[tuple[str, str], bool]
    quota_override: dict[str, int] | None = None
    shared_limits: dict[tuple[str, ...], int] | None = None

    def capacity(self):
        if self.quota_override is not None:
            return Counter(self.quota_override)
        available = Counter()
        for code, teacher in self.teachers.items():
            available[teacher.group] += max(0, teacher.limit - self.existing[code])
        return available


def read_alternatives(value, code, primary):
    alternatives = {}
    if value != "—":
        for entry in value.split("<br>"):
            match = re.fullmatch(r"\*\*(Tin|KHTN|KHXH)\*\* nếu (.+)", entry.strip())
            if match is None or match[1] == primary or match[1] in alternatives:
                raise ValueError(f"Rulebase có nhóm thay thế hoặc điều kiện không hợp lệ ({code}).")
            alternatives[match[1]] = match[2].strip()
    return alternatives


def read_rulebase():
    periods = {}
    for line in RULEBASE.read_text(encoding="utf-8-sig").splitlines():
        match = re.match(r"^\| (\d+)-T(\d+) \|", line)
        if not match:
            continue
        grade, number = map(int, match.groups())
        columns = [value.strip() for value in line.strip("|").split("|")]
        if len(columns) != 7:
            raise ValueError(f"Rulebase có dòng sai số cột ({grade}-T{number:02}).")
        code, title, outcomes, focus, priority, backup, topic = columns
        primary = priority.split(" · ", 1)[0]
        strands = dict.fromkeys(re.findall(rf"\b{grade}\.([A-Z])\d+\.", outcomes))
        if (primary not in GROUPS or code in periods or not re.match(r"Bài \d+ · ", title)
                or not strands or not focus or not topic):
            raise ValueError(f"Rulebase có quy tắc không hợp lệ ({code}).")
        strand = f"Mạch {' & '.join(strands)}: {topic}"
        alternatives = read_alternatives(backup, code, primary)
        periods[code] = Period(code, grade, title, outcomes, strand, primary, focus,
                               alternatives)
    expected = {f"{grade}-T{number:02}" for grade in (10, 11, 12) for number in range(1, 13)}
    if periods.keys() != expected:
        raise ValueError("Rulebase cần có đủ mã tiết 01–12 cho từng khối 10, 11 và 12.")
    return dict(sorted(periods.items()))


def group_lessons(periods):
    lessons = defaultdict(list)
    for period in periods.values():
        book_number = re.match(r"Bài (\d+)", period.title)[1]
        lessons[period.grade, book_number].append(period)
    return [Lesson(grade, rows[0].title, tuple(rows)) for (grade, _), rows in lessons.items()]


def lesson_positions(periods):
    return {period.code: (index, len(lesson.periods)) for lesson in group_lessons(periods)
            for index, period in enumerate(lesson.periods, 1)}


def read_rows(book, name, headers, optional=False):
    if name not in book.sheetnames:
        if optional:
            return
        raise ValueError(f"Thiếu trang {name} trong tệp đầu vào.")
    rows = book[name].values
    columns = tuple(value.strip() if isinstance(value, str) else value for value in next(rows, ()))
    if any(columns.count(header) != 1 for header in headers):
        raise ValueError(f"Trang {name} cần có đủ các cột {', '.join(headers)} ở dòng đầu.")
    positions = [columns.index(header) for header in headers]
    for row_number, row in enumerate(rows, 2):
        values = tuple(row[position] for position in positions)
        if any(value is not None and value != "" for value in values):
            yield f"{name}, dòng {row_number}", values


def text_value(value, position, field):
    if isinstance(value, str) and value.strip():
        return value.strip()
    raise ValueError(f"{position} cần nhập {field} dưới dạng văn bản.")


def integer(value, position, field, minimum=0, maximum=1_000_000):
    if isinstance(value, str) and value.strip().isdecimal():
        value = int(value.strip())
    if type(value) is not int or not minimum <= value <= maximum:
        raise ValueError(f"{position}, {field} phải là số nguyên từ {minimum} đến {maximum}.")
    return value


def read_confirmations(book, periods):
    confirmed = {}
    for position, (code, group, option) in read_rows(book, "Dieu_kien", ELIGIBILITY_HEADERS[:3], optional=True):
        code = text_value(code, position, "Mã tiết").upper()
        if code not in periods or group not in (periods[code].primary, *periods[code].alternatives):
            raise ValueError(f"{position} có cặp mã tiết và nhóm ngoài rulebase.")
        if option is None or (isinstance(option, str) and not option.strip()):
            continue
        if (code, group) in confirmed or not isinstance(option, str) or option.strip().casefold() not in ("có", "không"):
            raise ValueError(f"{position} cần một xác nhận Có hoặc Không cho mỗi cặp mã tiết và nhóm.")
        confirmed[code, group] = option.strip().casefold() == "có"
    return confirmed


def read_school(path, periods):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        teachers, grades = {}, {}
        existing = Counter()
        for position, (code, group, limit) in read_rows(book, "Giao_vien", TEACHER_HEADERS):
            code = text_value(code, position, "Mã GV").casefold()
            if code in teachers:
                raise ValueError(f"{position} có mã giáo viên trùng.")
            if group not in GROUPS:
                raise ValueError(f"{position} phải dùng một trong ba nhóm Tin, KHTN, KHXH.")
            teachers[code] = Teacher(group, integer(limit, position, TEACHER_HEADERS[2]))
        for position, (code, subject, classroom, grade, count) in read_rows(book, "Phan_cong", ASSIGNMENT_HEADERS):
            code = text_value(code, position, "Mã GV").casefold()
            if code not in teachers:
                raise ValueError(f"{position} có mã giáo viên chưa khai báo ở trang Giao_vien ({code}).")
            text_value(subject, position, "Môn đang dạy")
            classroom = text_value(classroom, position, "Lớp")
            grade = integer(grade, position, "Khối", 1, 12)
            previous = grades.setdefault(classroom.casefold(), (classroom, grade))
            if previous[1] != grade:
                raise ValueError(f"{position} có khối khác với dòng trước của lớp {classroom}.")
            existing[code] += integer(count, position, ASSIGNMENT_HEADERS[4])

        confirmed = read_confirmations(book, periods)
    finally:
        book.close()
    classrooms = defaultdict(list)
    for classroom, grade in sorted(grades.values(), key=lambda pair: pair[0].casefold()):
        if 10 <= grade <= 12:
            classrooms[grade].append(classroom)
    if not classrooms:
        raise ValueError("Trang Phan_cong cần có ít nhất một lớp thuộc khối 10, 11 hoặc 12.")
    return School(teachers, existing, dict(classrooms), confirmed)


def candidate_groups(lesson, confirmed, propose_alternatives=False):
    eligible = set(GROUPS)
    for period in lesson.periods:
        options = {period.primary} if confirmed.get((period.code, period.primary), True) else set()
        options.update(group for group in period.alternatives
                       if confirmed.get((period.code, group), propose_alternatives))
        eligible &= options
    return {group: sum(1 if confirmed.get((period.code, group), False) else 2
                       for period in lesson.periods if group != period.primary)
            for group in GROUPS if group in eligible}


def optimize(demand, capacities, candidates, target_shares=None, shared_limits=None, split_indices=(), prioritize_ratio=False):
    """Solve for counts per lesson and group, then expand those counts to classes."""
    import numpy as np
    from scipy.optimize import Bounds, LinearConstraint, milp
    from scipy.sparse import coo_matrix

    options = [(index, group, penalty) for index, (lesson, _) in enumerate(demand)
               for group, penalty in candidates[index].items() if capacities[group] >= len(lesson.periods)]
    if not options:
        return {}

    count = len(options)
    period_weights = [len(demand[index][0].periods) for index, _, _ in options]
    columns_by_period, columns_by_group, period_demand = defaultdict(list), defaultdict(list), {}
    for column, (index, group, _) in enumerate(options):
        lesson, requested = demand[index]
        for period in lesson.periods:
            columns_by_period[period.code].append(column)
            period_demand[period.code] = requested
        columns_by_group[group].append(column)

    rows, columns, values, lower, upper = [], [], [], [], []

    def add(terms, minimum=-np.inf, maximum=np.inf):
        for column, value in terms:
            rows.append(len(lower))
            columns.append(column)
            values.append(value)
        lower.append(minimum)
        upper.append(maximum)

    for code, choices in columns_by_period.items():
        add(((column, 1) for column in choices), maximum=period_demand[code])
    for group, choices in columns_by_group.items():
        add(((column, period_weights[column]) for column in choices), maximum=capacities[group])
    for groups, limit in (shared_limits or {}).items():
        add(((column, period_weights[column]) for group in groups for column in columns_by_group.get(group, ())), maximum=limit)

    limits = [demand[index][1] for index, _, _ in options]
    integrality = [1] * count

    def solve(cost):
        matrix = coo_matrix((values, (rows, columns)), shape=(len(lower), len(cost))).tocsc()
        solution = milp(cost, integrality=integrality, bounds=Bounds(0, limits),
                        constraints=LinearConstraint(matrix, lower, upper),
                        options={"mip_rel_gap": 0.0, "time_limit": 30})
        if solution.status == 1:
            raise RuntimeError("Bộ tối ưu chưa tìm được phương án tối ưu trong thời gian cho phép.")
        if not solution.success:
            raise RuntimeError(f"Bộ tối ưu chưa tạo được phương án ({solution.message}).")
        return [round(value) for value in solution.x[:count]]

    first = solve([-weight for weight in period_weights])
    coverage = sum(weight * value for weight, value in zip(period_weights, first))
    add(enumerate(period_weights), coverage, coverage)

    def preserve_lessons():
        if not split_indices:
            return
        split_cost = [int(index in split_indices) for index, _, _ in options]
        fewest_splits = solve(split_cost + [0] * (len(limits) - count))
        split_total = sum(cost * count for cost, count in zip(split_cost, fewest_splits))
        add(((column, cost) for column, cost in enumerate(split_cost) if cost), split_total, split_total)

    if not prioritize_ratio:
        preserve_lessons()

    penalties = [penalty for _, _, penalty in options]
    if not prioritize_ratio or target_shares is None:
        preferred = solve(penalties)
        substitutions = sum(penalty * value for penalty, value in zip(penalties, preferred))
        add(((column, penalty) for column, penalty in enumerate(penalties) if penalty), substitutions, substitutions)

    if target_shares is not None:
        # Convert fractional targets into a whole-period goal for each group.
        exact = {group: coverage * target_shares[group] for group in GROUPS}
        target_counts = {group: int(amount) for group, amount in exact.items()}
        remaining = coverage - sum(target_counts.values())
        remainder_order = sorted(GROUPS, key=lambda group: exact[group] - target_counts[group], reverse=True)
        for group in remainder_order[:remaining]:
            target_counts[group] += 1
        deviation_cost = [0] * count
        for group, choices in columns_by_group.items():
            target = target_counts[group]
            delta = len(limits)
            terms = [(column, period_weights[column]) for column in choices]
            add(terms + [(delta, -1)], maximum=target)
            add(terms + [(delta, 1)], minimum=target)
            limits.append(np.inf)
            integrality.append(1)
            deviation_cost.append(1)
        closest = solve(deviation_cost)
        if prioritize_ratio:
            deviation = sum(
                abs(sum(period_weights[column] * closest[column] for column in choices)
                    - target_counts[group])
                for group, choices in columns_by_group.items()
            )
            add(((column, 1) for column in range(count, len(limits))), maximum=deviation)
            preserve_lessons()
            closest = solve(penalties + [0] * (len(limits) - count))
        final = closest
        return {(index, group): value for (index, group, _), value in zip(options, final) if value}

    # At integer extra loads, the envelope represents load² / capacity.
    # Marginal cost increases as the group's remaining quota is used up.
    balance = [0] * len(limits)
    for group, choices in columns_by_group.items():
        capacity = capacities[group]
        possible = min(capacity, sum(limits[column] * period_weights[column] for column in choices))
        load = len(balance)
        cost = load + 1
        balance.extend([0, 1])
        integrality.extend([0, 0])
        limits.extend([possible, np.inf])
        add([(column, period_weights[column]) for column in choices] + [(load, -1)], 0, 0)
        for amount in range(1, possible + 1):
            add([(cost, 1), (load, -2 * amount / capacity)], -(amount * amount) / capacity)

    final = solve(balance)
    return {(index, group): value for (index, group, _), value in zip(options, final) if value}


def plan_assignments(school, periods, target_shares=None, *, propose_alternatives=False, prioritize_ratio=False):
    lessons = [lesson for lesson in group_lessons(periods) if lesson.grade in school.classrooms]
    demand = [(lesson, len(school.classrooms[lesson.grade])) for lesson in lessons]
    caps = school.capacity()
    candidates = [candidate_groups(lesson, school.confirmed, propose_alternatives) for lesson in lessons]
    split_for_ratio = prioritize_ratio and target_shares is not None
    if split_for_ratio:
        counts = {}
    else:
        counts = optimize(demand, caps, candidates, target_shares, school.shared_limits)
    covered = sum(len(lessons[index].periods) * count for (index, _), count in counts.items())
    total = sum(len(lesson.periods) * classes for lesson, classes in demand)
    parts = {}
    if covered < total:
        for index, lesson in enumerate(lessons):
            if len(lesson.periods) > 1:
                parts[index] = []
                for period in lesson.periods:
                    separate = Lesson(lesson.grade, lesson.title, (period,))
                    parts[index].append(len(demand))
                    demand.append((separate, len(school.classrooms[lesson.grade])))
                    candidates.append(candidate_groups(separate, school.confirmed, propose_alternatives))
        split_indices = {part for indices in parts.values() for part in indices}
        if split_indices or split_for_ratio:
            counts = optimize(demand, caps, candidates, target_shares, school.shared_limits, split_indices, prioritize_ratio)

    assigned_by_class, assigned_by_group = Counter(), Counter()
    records = []

    def groups_for(index):
        return [group for group in GROUPS for _ in range(counts.get((index, group), 0))]

    def record(classroom, index, group):
        lesson = demand[index][0]
        size = len(lesson.periods)
        if group is not None:
            assigned_by_class[classroom] += size
            assigned_by_group[group] += size
            alternatives = [period.code for period in lesson.periods if period.primary != group]
            pending = [code for code in alternatives if not school.confirmed.get((code, group), False)]
            if pending:
                status = "Cần xác nhận nhóm dạy thay ở " + ", ".join(pending)
            else:
                status = "Thay thế đã xác nhận ở " + ", ".join(alternatives) if alternatives else "Nhóm ưu tiên"
        elif not candidates[index]:
            status = "Chưa có nhóm đủ điều kiện cho tiết này. Kiểm tra lựa chọn nhóm dạy thay."
        elif all(caps[item] < size for item in candidates[index]):
            names = ", ".join(GROUPS[item] for item in candidates[index])
            status = f"Quỹ của nhóm đủ điều kiện ({names}) chưa đủ cho tiết này."
        else:
            status = "Quỹ còn lại của các nhóm đủ điều kiện đã được dùng cho các tiết khác."
        records.append((classroom, lesson.grade, lesson.title, ", ".join(period.code for period in lesson.periods),
                        size, GROUPS[group] if group else "Chưa phân công", status))

    for index, lesson in enumerate(lessons):
        names = sorted(school.classrooms[lesson.grade], key=lambda classroom: (assigned_by_class[classroom], classroom.casefold()))
        groups = groups_for(index)
        for classroom, group in zip(names, groups):
            record(classroom, index, group)
        for part in parts.get(index, [index]):
            available = sorted(names[len(groups):], key=lambda classroom: (assigned_by_class[classroom], classroom.casefold()))
            separate_groups = groups_for(part) if part != index else []
            for offset, classroom in enumerate(available):
                group = separate_groups[offset] if offset < len(separate_groups) else None
                record(classroom, part, group)
    records.sort(key=lambda row: (row[1], row[0].casefold(), row[3]))
    return records, caps, assigned_by_group


def write_table(book, name, headers, rows, widths, filters=True):
    sheet = book.create_sheet(name)
    sheet.append(headers)
    sheet.sheet_view.showGridLines = False
    sheet.freeze_panes = "A2"
    sheet.row_dimensions[1].height = 27
    for column, width in enumerate(widths, 1):
        sheet.column_dimensions[get_column_letter(column)].width = width
    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor="18444A")
        cell.font = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
        cell.alignment = Alignment(vertical="center", wrap_text=True)

    for index, values in enumerate(rows, 2):
        sheet.append(values)
        lines = max((len(str(value)) // max(1, int(width * .85)) + 1
                     for value, width in zip(values, widths) if value is not None), default=1)
        sheet.row_dimensions[index].height = max(20, 15 * lines + 5)
        for cell in sheet[index]:
            if cell.data_type == "f":
                cell.data_type = "s"
            cell.fill = PatternFill("solid", fgColor="F1F6F6" if index % 2 == 0 else "FFFFFF")
            cell.font = Font(name="Calibri", color="17373A", size=11)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if isinstance(cell.value, int):
                cell.number_format = "#,##0"
            if cell.value == "Chưa phân công":
                cell.fill = PatternFill("solid", fgColor="FCE8E5")
                cell.font = Font(name="Calibri", bold=True, color="8C2424", size=11)
    if filters:
        sheet.auto_filter.ref = sheet.dimensions
    return sheet


def dropdown(sheet, cells, values):
    validation = DataValidation(type="list", formula1='"' + ",".join(values) + '"', allow_blank=True)
    validation.showErrorMessage = True
    validation.error = "Hãy chọn một giá trị trong danh sách."
    sheet.add_data_validation(validation)
    validation.add(cells)


def save_workbook(book, path):
    path.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(suffix=".xlsx", dir=path.parent, delete=False) as stream:
        temporary = Path(stream.name)
    try:
        book.save(temporary)
        temporary.replace(path)
    finally:
        temporary.unlink(missing_ok=True)
        book.close()


def alternative_note(period, group, pending):
    status = "Cần xác nhận" if pending else "Đã xác nhận"
    return f"{status} nhóm {GROUPS[group]} {period.alternatives[group]}"


def summarize_plan(records, periods, confirmed=None, targets=None, quotas=None):
    approved = confirmed or {}
    positions = lesson_positions(periods)
    counts_by_period = defaultdict(Counter)
    reasons_by_period = defaultdict(set)
    for _, _, _, codes, _, label, reason in records:
        for code in codes.split(", "):
            counts_by_period[code][label] += 1
            if label == "Chưa phân công":
                reasons_by_period[code].add(reason)

    rows = []
    loads, alternative_loads, pending_loads = Counter(), Counter(), Counter()
    for code, counts in sorted(counts_by_period.items()):
        period = periods[code]
        index, lesson_size = positions[code]
        title = f"Tiết {code[-2:]} · {period.title}"
        if lesson_size > 1:
            title += f" (tiết {index}/{lesson_size})"
        notes = []
        labels = []
        for label in (*GROUPS.values(), "Chưa phân công"):
            count = counts[label]
            if not count:
                continue
            labels.append(f"{label} ({count} lớp)")
            group = GROUP_CODES.get(label)
            if group is None:
                notes.extend(sorted(reasons_by_period[code]))
                continue
            loads[group] += count
            if group == period.primary:
                continue
            alternative_loads[group] += count
            requires_confirmation = confirmed is not None and not approved.get((code, group), False)
            if requires_confirmation:
                pending_loads[group] += count
            notes.append(alternative_note(period, group, requires_confirmation))
        rows.append({"grade": period.grade, "title": title, "group": "\n".join(labels),
                     "note": "\n".join(notes), "outcomes": period.outcomes, "strand": period.strand})

    assigned = loads.total()
    total = sum(row[4] for row in records)
    pending = pending_loads.total()
    groups = {code: {"periods": loads[code], "pending": pending_loads[code],
                     "alternative_periods": alternative_loads[code],
                     "actual": loads[code] / assigned if assigned else None,
                     "target": targets[code] if targets is not None else None} for code in GROUPS}
    advice = []
    if assigned < total:
        advice.append(f"Xem ghi chú của {total - assigned} tiết chưa phân công trong lịch dạy tổng quát.")
    if pending:
        advice.append(f"Trường cần xác nhận điều kiện chuyên môn cho {pending} tiết dùng nhóm thay thế.")
    if targets is not None and assigned:
        gaps = {code: targets[code] - groups[code]["actual"] for code in GROUPS}
        code = max(gaps, key=gaps.get)
        shortage = max(0, round(gaps[code] * assigned))
        if shortage:
            if quotas is not None and quotas[code] <= loads[code]:
                advice.append(f"{GROUPS[code]} cần thêm khoảng {shortage} tiết để gần mục tiêu. Quỹ nhập cho nhóm đã được sử dụng hết.")
            else:
                advice.append(f"{GROUPS[code]} thấp hơn mục tiêu khoảng {shortage} tiết. Tỷ lệ chịu giới hạn bởi các tiết nhóm có thể đảm nhiệm.")
    if not advice:
        advice.append("Phương án đã xếp đủ tiết theo các điều kiện hiện tại.")
    return {"rows": rows, "groups": groups,
            "classes": len({record[0] for record in records}), "assigned": assigned, "total": total,
            "pending": pending, "advice": advice}


def make_template(path, periods):
    book = Workbook()
    book.remove(book.active)
    write_table(book, "Huong_dan", ("Nội dung", "Cách nhập dữ liệu"), [
        ("Dữ liệu minh họa", "Dữ liệu mẫu giả định cho 10A1, 11A1, 12A1. Thay các dòng ở Giao_vien và Phan_cong, rồi xóa hoặc cập nhật các ô đã xác nhận ở Dieu_kien trước khi dùng cho trường."),
        ("Đơn vị", "Dùng số tiết/năm cho cả mức tối đa và số tiết đã giao. Quy đổi tiết/tuần theo số tuần của chính phân công đó trước khi nhập."),
        ("Giao_vien", "Mỗi mã xuất hiện một lần. Chọn một nhóm Tin, KHTN, KHXH cho mỗi giáo viên. Mức tối đa do trường xác định."),
        ("Phan_cong", "Dán mỗi dòng phân công hiện có một lần. Chương trình cộng số tiết theo mã giáo viên và lấy danh sách lớp khối 10–12 từ bảng này."),
        ("Dieu_kien", "Mỗi dòng là một cặp mã tiết và nhóm. Nhập Có khi trường đã xác nhận nhóm đáp ứng điều kiện. Nhập Không để loại nhóm. Ô trống cho phép giao diện đề xuất nhóm thay thế kèm điều kiện để trường xác nhận."),
        ("Nguồn", "rulebase_chuyen_de_ai.md, đối chiếu với GoiY-NoiDung- ChuyenDe-AI-12tiet_removed.pdf, trang 1–4."),
    ], (24, 103), filters=False)

    teachers = [("GV01", "Tin", 130), ("GV02", "KHTN", 135), ("GV03", "KHTN", 123), ("GV04", "KHXH", 158)]
    sheet = write_table(book, "Giao_vien", TEACHER_HEADERS, teachers, (16, 16, 28))
    dropdown(sheet, "B2:B1048576", GROUPS)

    offerings = [("GV01", "Tin học", 35), ("GV02", "Vật lí", 47), ("GV03", "Toán", 35), ("GV04", "Ngữ văn", 46)]
    assignments = [(code, subject, f"{grade}A1", grade, count)
                   for grade in (10, 11, 12) for code, subject, count in offerings]
    write_table(book, "Phan_cong", ASSIGNMENT_HEADERS, assignments, (16, 28, 15, 11, 24))

    example_confirmations = {("10-T04", "KHTN"), ("10-T05", "KHXH"), ("10-T06", "KHXH"),
                             ("11-T06", "KHTN"), ("11-T07", "Tin"), ("12-T06", "KHTN")}
    conditions = []
    for period in periods.values():
        conditions.append((period.code, period.primary, None, "Nhóm ưu tiên. " + period.focus))
        for group, condition in period.alternatives.items():
            confirmed = "Có" if (period.code, group) in example_confirmations else None
            conditions.append((period.code, group, confirmed, "Nhóm thay thế nếu " + condition))
    sheet = write_table(book, "Dieu_kien", ELIGIBILITY_HEADERS, conditions, (14, 14, 14, 105))
    dropdown(sheet, "C2:C1048576", ("Có", "Không"))
    book.active = 1
    save_workbook(book, path)


def write_schedule(book, name, headers, widths, rows):
    sheet = book.add_worksheet(name)
    sheet.hide_gridlines(2)
    sheet.set_zoom(85)
    head = book.add_format({"bold": True, "bg_color": "#173E36", "font_color": "#FFFFFF", "text_wrap": True, "valign": "vcenter"})
    body = book.add_format({"text_wrap": True, "valign": "vcenter", "bottom": 1, "bottom_color": "#D4E1DA"})
    for column, width in enumerate(widths):
        sheet.set_column(column, column, width)
    sheet.write_row(0, 0, headers, head)
    sheet.set_row(0, 27)
    for index, values in enumerate(rows, 1):
        sheet.write_row(index, 0, values, body)
        lines = max(sum(len(wrap(part, int(width * .84))) for part in value.splitlines())
                    for value, width in zip(values, widths))
        sheet.set_row(index, min(400, max(25, 15 * lines + 6)))
    sheet.freeze_panes(1, 0)
    sheet.autofilter(0, 0, len(rows), len(headers) - 1)
    sheet.repeat_rows(0)
    sheet.set_landscape()
    sheet.set_paper(9)
    sheet.fit_to_pages(1, 0)


def make_report(path, records, periods, report=None):
    missing = sum(size for _, _, _, _, size, group, _ in records if group == "Chưa phân công")
    if missing:
        raise ValueError(f"Còn {missing} tiết TTNT chưa được phân công. Kiểm tra nhóm đủ điều kiện và quỹ tiết trước khi xuất Excel.")
    try:
        from xlsxwriter import Workbook as ReportWorkbook
        from xlsxwriter.exceptions import XlsxWriterException
    except ImportError as error:
        raise RuntimeError("Cần cài XlsxWriter bằng lệnh python -m pip install -r requirements.txt") from error

    summary = report if report is not None else summarize_plan(records, periods)
    overview, by_grade = [], defaultdict(list)
    for row in summary["rows"]:
        overview.append((str(row["grade"]), row["title"], row["group"], row["note"]))
        note = "\n".join(filter(None, (row["strand"], row["note"])))
        by_grade[row["grade"]].append((row["title"], row["outcomes"], row["group"], note))

    path.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=path.parent) as staging:
        temporary = Path(staging) / path.name
        try:
            with ReportWorkbook(temporary, {"strings_to_formulas": False, "strings_to_urls": False}) as book:
                book.set_properties({"title": "Bảng phân công chuyên đề TTNT",
                                     "comments": "Nguồn chuyên đề và YCCĐ: rulebase_chuyen_de_ai.md."})
                write_schedule(book, "Tổng quát", OVERVIEW_HEADERS, (10, 48, 36, 64), overview)
                for grade, rows in sorted(by_grade.items()):
                    write_schedule(book, f"Khối {grade}", SCHEDULE_HEADERS, (48, 21, 36, 64), rows)
        except XlsxWriterException as error:
            raise RuntimeError(f"Không thể tạo bảng phân công Excel ({error}).") from error
        temporary.replace(path)


def main():
    # A redirected Windows console can default to an encoding without Vietnamese.
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="backslashreplace")

    parser = argparse.ArgumentParser(description="Lập khung phân công TTNT theo lớp, bài và nhóm.")
    commands = parser.add_subparsers(dest="command", required=True)
    template = commands.add_parser("mau", help="Tạo tệp Excel mẫu có dữ liệu minh họa.")
    template.add_argument("output", type=Path)
    run = commands.add_parser("chay", help="Đọc phân công giáo viên và xuất khung TTNT.")
    run.add_argument("input", type=Path)
    run.add_argument("output", type=Path)
    args = parser.parse_args()

    try:
        if args.output.suffix.lower() != ".xlsx":
            raise ValueError("Đường dẫn xuất cần có phần mở rộng .xlsx.")
        periods = read_rulebase()
        if args.command == "mau":
            make_template(args.output, periods)
            print(f"Đã tạo tệp mẫu {args.output}")
        else:
            if args.input.resolve() == args.output.resolve():
                raise ValueError("Hãy chọn tệp xuất khác tệp đầu vào.")
            school = read_school(args.input, periods)
            records, _, assigned = plan_assignments(school, periods)
            make_report(args.output, records, periods)
            print(f"Đã phân công {assigned.total()}/{sum(row[4] for row in records)} tiết. Kết quả ở {args.output}")
    except (OSError, ValueError, RuntimeError, BadZipFile, InvalidFileException) as error:
        parser.exit(1, f"Lỗi: {error}\n")


if __name__ == "__main__":
    main()
