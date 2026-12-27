"""Local attendance reconciliation. Source files are never modified."""
from collections import Counter, defaultdict
from datetime import date, datetime, time, timedelta, timezone
from decimal import Decimal, InvalidOperation
from io import BytesIO
import calendar
import re
import warnings
import zipfile

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel


class AuditError(ValueError):
    pass


EMPLOYEE_ID_HEADERS = ("工号", "员工编号")
EMPLOYEE_NAME_HEADERS = ("姓名", "员工名字", "员工姓名")
COMPANY_HEADERS = ("属性", "劳务公司", "劳务公司名称")
DIRECTORY_COMPANY_HEADERS = ("劳务",) + COMPANY_HEADERS
GROUPED_COMPANY_SHEETS = ("PVC", "电泳")
ENCRYPTED_OFFICE_HEADER = bytes.fromhex("D0CF11E0A1B11AE1")


def clean(value):
    return re.sub(r"\s+", "", str(value)) if value is not None else ""


def header_index(labels, accepted):
    """Return the leftmost accepted header; aliases share one internal field."""
    return next((i for i, value in enumerate(labels) if value in accepted), None)


def employee_id(value):
    if isinstance(value, bool) or value is None:
        return ""
    if isinstance(value, (int, float)) and float(value).is_integer():
        return str(int(value))
    value = clean(value)
    if value.startswith(("#", "=")):
        return ""
    return re.sub(r"\.0+$", "", value)


def employee_name(value):
    # A transition note attached to the same name is not another employee.
    return re.sub(r"[（(][^()（）]*转正[^()（）]*[）)]$", "", clean(value))


def hours(value):
    if isinstance(value, bool) or value is None or clean(value) == "":
        raise AuditError("工时为空")
    if isinstance(value, timedelta):
        value = value.total_seconds() / 3600
    elif isinstance(value, time):
        value = value.hour + value.minute / 60 + value.second / 3600
    try:
        result = Decimal(str(value).strip())
    except InvalidOperation:
        raise AuditError(f"工时不是数字：{value}") from None
    if not result.is_finite() or result < 0:
        raise AuditError(f"工时无效：{value}")
    return result


def read_date(value, epoch):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and 20000 < value < 100000:
        return from_excel(value, epoch).date()
    text = str(value).strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y年%m月%d日", "%Y.%m.%d", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    raise AuditError(f"日期无法识别：{value}")


def decrypt_final(data, password):
    from msoffcrypto.exceptions import InvalidKeyError
    from msoffcrypto.format.ooxml import OOXMLFile

    with BytesIO(data) as encrypted, BytesIO() as plain:
        try:
            workbook = OOXMLFile(encrypted)
        except Exception:
            raise AuditError("无法识别总表的加密格式，请在 Excel 中另存为 .xlsx 后重试") from None
        if not password:
            raise AuditError("总表需要打开密码，请在「总表打开密码」处输入")
        try:
            workbook.load_key(password=password, verify_password=True)
        except InvalidKeyError:
            raise AuditError("总表打开密码不正确，请重新输入") from None
        except Exception:
            raise AuditError("无法验证总表打开密码，请在 Excel 中打开并重新保存后重试") from None
        try:
            workbook.decrypt(plain, verify_integrity=True)
        except Exception:
            raise AuditError("无法解密总表，请确认文件能在 Excel 中打开并重新保存后重试") from None
        return plain.getvalue()


def load(data, read_only=True, *, password=None):
    if password is not None and data.startswith(ENCRYPTED_OFFICE_HEADER):
        data = decrypt_final(data, password)
    try:
        with zipfile.ZipFile(BytesIO(data)) as archive:
            if sum(item.file_size for item in archive.infolist()) > 150_000_000:
                raise AuditError("解压后的表格过大，请删除无用格式后重试")
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", UserWarning)
            return openpyxl.load_workbook(BytesIO(data), data_only=True, read_only=read_only)
    except AuditError:
        raise
    except Exception as exc:
        raise AuditError("无法读取文件，请上传未加密的 .xlsx 文件") from exc


def source(sheet, row, cell, value):
    return {"sheet": sheet, "row": row, "cell": cell, "hours": float(value) if value is not None else None}


def employee_catalog(workbook):
    catalog = defaultdict(set)
    locations = defaultdict(list)
    if "员工信息" not in workbook.sheetnames:
        raise AuditError("初稿缺少「员工信息」，无法可靠判断重名员工")
    if workbook["员工信息"].sheet_state != "visible":
        raise AuditError("初稿的「员工信息」已隐藏，请取消隐藏后再核对")
    for title in ("员工信息", "员工信息2"):
        if title not in workbook.sheetnames:
            continue
        ws = workbook[title]
        if ws.sheet_state != "visible":
            continue
        rows = ws.iter_rows(max_col=32, values_only=True)
        labels = [clean(v) for v in next(rows, ())]
        nc = header_index(labels, EMPLOYEE_NAME_HEADERS)
        ic = header_index(labels, EMPLOYEE_ID_HEADERS)
        cc = header_index(labels, DIRECTORY_COMPANY_HEADERS)
        if nc is None or ic is None:
            raise AuditError(f"「{title}」找不到姓名和工号（或员工编号）表头")
        for row, values in enumerate(rows, 2):
            name, num = employee_name(values[nc]), employee_id(values[ic])
            if not name or name.startswith("#"):
                continue
            catalog[name]  # Preserve names even where the directory ID is blank.
            if num:
                catalog[name].add(num)
            company = company_name(values[cc]) if cc is not None else ""
            locations[name].append({"sheet": title, "row": row, "id": num, "id_header": labels[ic],
                                    "company": company,
                                    "company_cell": f"{get_column_letter(cc + 1)}{row}" if cc is not None else ""})
    duplicates = {n: ids for n, ids in catalog.items() if len(ids) > 1}
    return catalog, duplicates, locations


def identity(name, num, duplicates, company=""):
    return (name, num if name in duplicates else "", company)


def company_name(value):
    text = clean(value)
    if not text or text.startswith(("#", "=")) or text in ("/", "／"):
        return ""
    return text[2:] if text.startswith("总装") and len(text) > 2 else text


def final_company_name(value):
    name = company_name(value)
    return "正式" if name == "内部" else name


def parse_draft(workbook, sheet_count=16):
    records, issues, sheet_stats = [], [], []
    for position, ws in enumerate(workbook.worksheets[:sheet_count], 1):
        if ws.sheet_state != "visible":
            continue
        rows = ws.iter_rows(max_col=min(ws.max_column, 128))
        header = None
        for header_row, cells in enumerate(rows, 1):
            labels = [clean(c.value) for c in cells]
            dc = header_index(labels, ("日期", "单据日期"))
            ic = header_index(labels, EMPLOYEE_ID_HEADERS)
            nc = header_index(labels, EMPLOYEE_NAME_HEADERS)
            hc = [i for i, v in enumerate(labels) if v == "出勤时间"]
            cc = [i for i, v in enumerate(labels) if v in COMPANY_HEADERS]
            ac = [i for i, v in enumerate(labels) if v == "学徒"]
            # Some exported sheets replace A1「单据日期」with the month number,
            # while the remaining headers and the dates below stay valid.
            if dc is None and header_row == 1 and labels and re.fullmatch(r"(?:[1-9]|1[0-2])月?", labels[0]) and ic is not None and nc is not None and hc:
                dc = 0
            if dc is not None and ic is not None and nc is not None and hc:
                header = (dc, ic, nc, hc, cc, ac)
                break
            if header_row >= 20:
                break
        if header is None:
            raise AuditError(f"初稿「{ws.title}」前 20 行找不到完整表头；需要日期、工号（或员工编号）、员工名字、出勤时间")
        count = skipped = 0
        for row, cells in enumerate(rows, header_row + 1):
            dc, ic, nc, hc, cc, ac = header
            values = [c.value for c in cells]
            name = employee_name(values[nc])
            # Empty production templates and subtotal rows do not represent attendance.
            if not name and all(values[c] is None for c in hc):
                skipped += 1
                continue
            if clean(values[dc]) in ("日期", "单据日期"):
                continue
            emp = employee_id(values[ic])
            companies = {company_name(values[i]) for i in cc} - {""}
            company = next(iter(companies)) if len(companies) == 1 else ""
            apprentices = []
            for i in ac:
                mark = str(values[i]).strip() if values[i] is not None else ""
                if mark and mark not in apprentices:
                    apprentices.append(mark)
            apprentice = "、".join(apprentices)
            day = None
            try:
                day = read_date(values[dc], workbook.epoch)
                if not name or name.startswith("#"):
                    raise AuditError("员工名字缺失／错误")
                try:
                    nums = [hours(values[i]) for i in hc]
                    if len(set(nums)) != 1:
                        raise AuditError("同一行的两列出勤时间不一致，请先核实")
                    amount = nums[0]
                except AuditError:
                    if not apprentice:
                        raise
                    amount = None
                location = source(ws.title, row, f"{get_column_letter(hc[0] + 1)}{row}", amount)
                location["name"] = clean(values[nc])
                location["id"] = emp
                location["id_header"] = labels[ic]
                location["company"] = company
                location["company_cells"] = [f"{get_column_letter(i + 1)}{row}" for i in cc]
                location["company_issue"] = "多个劳务公司列的值不一致" if len(companies) > 1 else ("劳务公司缺失或无效" if not company else "")
                location["apprentice"] = apprentice
                location["apprentice_cells"] = [f"{get_column_letter(i + 1)}{row}" for i in ac]
                location["counted"] = not apprentice
                if apprentice:
                    location["excluded_reason"] = f"学徒列标记为“{apprentice}”，未计入汇总"
                records.append({"id": emp, "name": name, "company": company, "date": day, "hours": amount, "source": location})
                count += 1
            except AuditError as exc:
                issues.append({"id": emp, "name": name, "company": company, "date": day.isoformat() if day else "",
                               "message": str(exc), "sheet": ws.title, "row": row})
        sheet_stats.append({"sheet": ws.title, "position": position, "records": count, "skipped": skipped})
    return records, issues, sheet_stats


def compare(final_data, draft_data, options=None, second_draft_data=None, *, final_password=""):
    options = options or {}
    sheet_count = options.get("sheet_count", 16)
    if type(sheet_count) is not int or not 1 <= sheet_count <= 30:
        raise AuditError("初稿工作表数量必须是 1–30 的整数")
    second_sheet_count = options.get("second_sheet_count", 16)
    if second_draft_data is not None and (type(second_sheet_count) is not int or not 1 <= second_sheet_count <= 30):
        raise AuditError("第二份初稿工作表数量必须是 1–30 的整数")
    final_sheet_start = options.get("final_sheet_start", 1)
    final_sheet_end = options.get("final_sheet_end")
    if type(final_sheet_start) is not int or not 1 <= final_sheet_start <= 100:
        raise AuditError("总表起始工作表必须是 1–100 的整数")
    if final_sheet_end is not None and (type(final_sheet_end) is not int or not 1 <= final_sheet_end <= 100):
        raise AuditError("总表结束工作表必须留空或填写 1–100 的整数")
    if final_sheet_end is not None and final_sheet_start > final_sheet_end:
        raise AuditError("总表起始工作表不能大于结束工作表")
    draft_inputs = [(draft_data, sheet_count, str(options.get("draft_name") or "初稿1").strip()[:200])]
    if second_draft_data is not None:
        draft_inputs.append((second_draft_data, second_sheet_count, str(options.get("second_draft_name") or "初稿2").strip()[:200]))
    catalog = defaultdict(set)
    catalog_locations = defaultdict(list)
    records, issues, sheet_stats, draft_workbooks = [], [], [], []
    notes = []
    ignored_draft_sheets = 0
    for draft_index, (data, count, label) in enumerate(draft_inputs, 1):
        label = label or f"初稿{draft_index}"
        draft_wb = load(data)
        try:
            total_sheets = len(draft_wb.worksheets)
            if count > total_sheets:
                raise AuditError(f"{label}只有 {total_sheets} 个工作表，无法读取前 {count} 个，请减少所选数量")
            part_catalog, _, part_locations = employee_catalog(draft_wb)
            part_records, part_issues, part_stats = parse_draft(draft_wb, count)
            if not part_stats:
                raise AuditError(f"{label}前 {count} 个工作表均已隐藏，请调整读取范围或取消隐藏要核对的工作表")
            hidden_count = count - len(part_stats)
            if hidden_count:
                notes.append(f"初稿「{label}」已跳过所选范围内的 {hidden_count} 张隐藏工作表。")
            for name, ids in part_catalog.items():
                catalog[name].update(ids)
            for name, locations in part_locations.items():
                catalog_locations[name].extend({**location, "workbook": label} for location in locations)
            for record in part_records:
                record["source"]["workbook"] = label
            for issue in part_issues:
                issue["workbook"] = label
            records.extend(part_records)
            issues.extend(part_issues)
            sheet_stats.extend({**stat, "workbook": label, "workbook_index": draft_index} for stat in part_stats)
            ignored_draft_sheets += total_sheets - len(part_stats)
            draft_workbooks.append({"name": label, "sheet_count": count, "total_sheets": total_sheets})
        finally:
            draft_wb.close()
    duplicates = {name: ids for name, ids in catalog.items() if len(ids) > 1}
    months = Counter(r["date"].strftime("%Y-%m") for r in records)
    today = datetime.now(timezone(timedelta(hours=8))).date()
    previous_month = (today.replace(day=1) - timedelta(days=1)).strftime("%Y-%m")
    month = options.get("month") or previous_month
    if not re.fullmatch(r"\d{4}-\d{2}", month):
        raise AuditError("核对月份格式应为 YYYY-MM")
    try:
        year, mon = map(int, month.split("-"))
        days = calendar.monthrange(year, mon)[1]
        date(year, mon, 1)
    except ValueError:
        raise AuditError("核对月份无效") from None
    scope = options.get("scope", "all")
    blank_policy = options.get("blank_policy", "zero")
    coverage = options.get("coverage", "month")
    if scope not in ("all", "welding", "title") or blank_policy not in ("zero", "slash", "missing") or coverage not in ("month", "recorded"):
        raise AuditError("核对选项无效")
    draft_companies_by_person = defaultdict(set)
    for record in records:
        if record["date"].strftime("%Y-%m") == month and record["id"] and record["company"]:
            draft_companies_by_person[(record["name"], record["id"])].add(record["company"])
    for name, locations in catalog_locations.items():
        for location in locations:
            if location["id"] and location.get("company"):
                draft_companies_by_person[(name, location["id"])].add(location["company"])
    missing_catalog_ids = sum(not s["id"] for rows in catalog_locations.values() for s in rows)
    if missing_catalog_ids:
        notes.append(f"员工信息表中有 {missing_catalog_ids} 行未填有效工号；这些行保留姓名，但不凭空白工号推断为另一名员工。重名名单以同名的不同有效工号识别。")
    outside = sum(n for m, n in months.items() if m != month)
    if outside:
        notes.append(f"初稿有 {outside} 条其他月份记录，未纳入 {month} 核对。")
    grouped = {}
    names = defaultdict(set)
    observed_ids = defaultdict(set)
    ambiguous = set()
    unknown_company_days = set()
    excluded_marked_rows = 0
    for r in records:
        if r["date"].strftime("%Y-%m") != month:
            continue
        emp = identity(r["name"], r["id"], duplicates, r["company"])
        if not r["company"]:
            unknown_company_days.add((emp[:2], r["date"].day))
        names[emp].add(r["name"])
        observed_ids[emp].add(r["id"])
        if r["name"] in duplicates and r["id"] not in duplicates[r["name"]]:
            ambiguous.add(emp)
        key = (emp, r["date"].day)
        item = grouped.setdefault(key, {"hours": Decimal(0), "sources": []})
        src = r["source"]
        item["sources"].append(src)
        if src["counted"]:
            item["hours"] += r["hours"]
        else:
            excluded_marked_rows += 1
    if excluded_marked_rows:
        notes.append(f"初稿有 {excluded_marked_rows} 条记录的“学徒”列有内容，工时未计入汇总。原记录仍保留在初稿明细中。")
    relevant_issues = [i for i in issues if not i["date"] or i["date"].startswith(month)]
    invalid_keys, invalid_employees = set(), set()
    for issue in relevant_issues:
        if issue["name"]:
            emp = identity(issue["name"], issue["id"], duplicates, issue["company"])
            if not issue["company"] and issue["date"]:
                unknown_company_days.add((emp[:2], int(issue["date"][-2:])))
            observed_ids[emp].add(issue["id"])
            if issue["name"]:
                names[emp].add(issue["name"])
            if issue["date"]:
                invalid_keys.add((emp, int(issue["date"][-2:])))
            else:
                invalid_employees.add(emp)
    if not names and coverage == "recorded":
        raise AuditError(f"初稿中没有 {month} 的员工记录")

    final = defaultdict(list)
    employee_rows = defaultdict(list)
    final_sheets = []
    final_ambiguous = set()
    inferred_company_rows = 0
    draft_names = {emp[0] for emp in names}
    catalog_names = set(catalog)
    known_names = catalog_names | draft_names
    draft_people = {emp[:2] for emp in names}
    final_wb = load(final_data, read_only=False, password=final_password)
    try:
        final_sheet_total = len(final_wb.worksheets)
        resolved_final_end = final_sheet_end if final_sheet_end is not None else final_sheet_total
        if final_sheet_start > final_sheet_total:
            raise AuditError(f"总表只有 {final_sheet_total} 个工作表，无法从第 {final_sheet_start} 个开始读取")
        if resolved_final_end > final_sheet_total:
            raise AuditError(f"总表只有 {final_sheet_total} 个工作表，无法读取到第 {resolved_final_end} 个，请减少结束序号")
        selected = final_wb.worksheets[final_sheet_start - 1:resolved_final_end]
        visible = [(index, ws) for index, ws in enumerate(selected, final_sheet_start)
                   if ws.sheet_state == "visible"]
        if not visible:
            raise AuditError("总表所选范围的工作表均已隐藏，请调整读取范围或取消隐藏要核对的工作表")
        hidden_count = len(selected) - len(visible)
        if hidden_count:
            notes.append(f"总表已跳过所选范围内的 {hidden_count} 张隐藏工作表。")
        selected_final_sheets = [{"index": index, "sheet": ws.title} for index, ws in visible]
        for _, ws in visible:
            if scope == "welding" and not ("焊接" in ws.title or "返修" in ws.title):
                continue
            rows = ws.iter_rows(max_col=min(ws.max_column, 128))
            top = []
            for _ in range(4):
                top.append(next(rows, ()))
            if not top[3]:
                continue
            title = " ".join(str(c.value or "") for r in top[:3] for c in r)
            match = re.search(r"(\d{4})年\s*(\d{1,2})月", title)
            title_month = f"{int(match[1]):04d}-{int(match[2]):02d}" if match else ""
            if scope == "title" and title_month != month:
                continue
            labels = [clean(c.value) for c in top[3]]
            ic = header_index(labels, EMPLOYEE_ID_HEADERS)
            nc = header_index(labels, EMPLOYEE_NAME_HEADERS)
            # Some attendance sheets (for example 叉车) merge A4:B5 and put
            # 日期、姓名、工号 in the single A4 label; data still uses A=工号,
            # B=姓名.
            if labels and "工号" in labels[0] and "姓名" in labels[0]:
                ic, nc = 0, 1
            title_text = clean(ws.title)
            # PVC and electrophoresis attendance sheets group employees by
            # vertically merged company cells in column A.
            cc = 0 if title_text in GROUPED_COMPANY_SHEETS else header_index(labels, COMPANY_HEADERS)
            header_companies = {final_company_name(ws.cell(2, c).value) for c in (35, 36, 37)} - {""}
            title_company = final_company_name(title_text) if title_text.startswith("总装") else ""
            sheet_company = title_company or (next(iter(header_companies)) if len(header_companies) == 1 else "")
            sheet_company_cell = f"工作表名称「{ws.title}」" if title_company else next(
                (f"{get_column_letter(c)}2" for c in (35, 36, 37) if sheet_company and final_company_name(ws.cell(2, c).value) == sheet_company), "")
            merged_company = {}
            if cc is not None:
                for region in ws.merged_cells.ranges:
                    if region.min_col == region.max_col == cc + 1 and region.min_row >= 6:
                        anchor = ws.cell(region.min_row, cc + 1)
                        group = (final_company_name(anchor.value), anchor.coordinate)
                        for row_number in range(region.min_row, region.max_row + 1):
                            merged_company[row_number] = group
            day_cols = {}
            for i, c in enumerate(top[3]):
                value = c.value
                if isinstance(value, (datetime, date)):
                    d = value.day
                elif re.fullmatch(r"\d{1,2}(?:日)?", clean(value)):
                    d = int(clean(value).rstrip("日"))
                else:
                    continue
                if 1 <= d <= days:
                    if d in day_cols.values():
                        raise AuditError(f"总表「{ws.title}」日期 {d} 重复")
                    day_cols[i] = d
            if ic is None or nc is None or not day_cols:
                notes.append(f"总表「{ws.title}」未识别到工号、姓名或日期列，未参与核对。")
                continue
            if title_month and title_month != month:
                notes.append(f"总表「{ws.title}」标题为 {title_month}，按所选月份 {month} 核对。")
            candidate_cols = {nc} | {i for i, v in enumerate(labels[:min(day_cols)]) if v == "岗位"}
            count = 0
            next(rows, None)  # weekday row 5
            for row, cells in enumerate(rows, 6):
                values = [c.value for c in cells]
                num = employee_id(values[ic])
                # Match names even where the supplied 姓名/岗位 headers are swapped.
                candidates = {employee_name(values[i]) for i in candidate_cols} & known_names
                if len(candidates) > 1:
                    raise AuditError(f"总表「{ws.title}」第 {row} 行姓名列不明确")
                name = next(iter(candidates), employee_name(values[nc]))
                if not candidates and (
                    not any(char.isalpha() for char in name)
                    or name.startswith(("#", "="))
                    or name.rstrip("：:") in ("姓名", "员工姓名", "员工名字", "合计", "小计", "总计", "汇总", "累计")
                ):
                    continue
                if cc is not None:
                    company, company_cell = merged_company.get(row, (final_company_name(values[cc]), f"{get_column_letter(cc + 1)}{row}"))
                else:
                    company = sheet_company
                    company_cell = sheet_company_cell
                company_inferred = False
                if not company and num:
                    inferred_companies = draft_companies_by_person.get((name, num), set())
                    if len(inferred_companies) == 1:
                        company = next(iter(inferred_companies))
                        company_cell = "初稿姓名＋工号唯一匹配"
                        company_inferred = True
                        inferred_company_rows += 1
                emp = identity(name, num, duplicates, company)
                if name in duplicates and num not in duplicates[name]:
                    matched_existing = False
                    for col, day in day_cols.items():
                        if values[col] is not None and clean(values[col]) not in ("", "/", "／"):
                            matching_keys = [key for key in names if key[0] == name and (not company or key[2] == company)]
                            final_ambiguous.update((key, day) for key in matching_keys)
                            matched_existing = matched_existing or bool(matching_keys)
                            if not matching_keys and coverage == "month":
                                final_ambiguous.add((emp, day))
                    if not matched_existing and coverage == "month":
                        names[emp].add(name)
                        observed_ids[emp].add(num)
                    notes.append(f"总表「{ws.title}」第 {row} 行：重名员工 {name} 的工号 {num or '为空'} 不在员工信息表中，相关日期需核实。")
                    continue
                names[emp].add(name)
                observed_ids[emp].add(num)
                employee_rows[emp].append({"sheet": ws.title, "row": row, "name": name})
                count += 1
                for col, day in day_cols.items():
                    v = values[col]
                    is_blank = v is None or clean(v) == ""
                    is_slash = clean(v) in ("/", "／")
                    error = None
                    if is_blank or is_slash:
                        value = Decimal(0)
                        if blank_policy == "missing" or (is_slash and blank_policy == "slash"):
                            error = "总表工时为空" if is_blank else "总表工时为 /，需核实"
                    else:
                        try:
                            value = hours(v)
                        except AuditError as exc:
                            value, error = None, str(exc)
                    if not company and not is_blank and not is_slash:
                        unknown_company_days.add((emp[:2], day))
                    final[(emp, day)].append({"hours": value, "blank": is_blank or (is_slash and blank_policy == "zero"), "error": error,
                                             "source": {**source(ws.title, row, f"{get_column_letter(col + 1)}{row}", value), "id": num, "id_header": labels[ic], "name": name, "company": company, "company_cells": [company_cell] if company_cell else [], "company_inferred": company_inferred}})
            final_sheets.append({"sheet": ws.title, "employees": count, "title_month": title_month})
    finally:
        final_wb.close()
    if not final_sheets:
        raise AuditError("总表没有符合范围的考勤工作表，请检查文件和核对范围")
    if inferred_company_rows:
        notes.append(f"总表有 {inferred_company_rows} 行未填写劳务公司，已按姓名＋工号从所选初稿唯一匹配；对应来源明细标为“初稿姓名＋工号唯一匹配”。")

    results = []
    keys = set(grouped) | invalid_keys | final_ambiguous
    active_final_keys = {key for key, vals in final.items()
                         if any(v["hours"] or (v["error"] and not v["blank"]) for v in vals)}
    if coverage == "month":
        keys |= active_final_keys
        final_only_people = {emp[:2] for emp, _ in active_final_keys if emp[:2] not in draft_people}
        if final_only_people:
            notes.append(f"总表中有 {len(final_only_people)} 名员工在所选月份有工时，但初稿没有任何记录，已纳入核对。")
    for emp, day in sorted(keys, key=lambda k: (k[1], k[0])):
        draft = grouped.get((emp, day))
        vals = final.get((emp, day), [])
        nonblank = [v for v in vals if not v["blank"]]
        effective = nonblank or vals[:1]
        final_value = effective[0]["hours"] if effective else None
        draft_value = draft["hours"] if draft else None
        status, explanation = "一致", ""
        if (emp, day) in invalid_keys or emp in invalid_employees:
            status, explanation = "数据待核实", "初稿存在无效记录，不能将剩余记录的和视作完整工时"
            draft_value = None
        elif not emp[2] or (emp[:2], day) in unknown_company_days:
            status, explanation = "劳务公司待核实", "该员工当天存在劳务公司缺失、无效或相互冲突的记录，未自动归类，当前工时仅供核实"
        elif emp in ambiguous or (emp, day) in final_ambiguous:
            status, explanation = "重名待核实", "员工信息表中存在同名员工，但记录工号缺失或不在该姓名的工号名单内，未自动匹配"
            final_value = None
        elif len(nonblank) > 1:
            status, explanation = "总表重复", "总表同一员工同一天有多条非空工时，需先确认，未自动相加"
            final_value = None
        elif any(v["error"] for v in effective):
            status = "数据待核实"
            explanation = "；".join(v["error"] for v in effective if v["error"])
            final_value = None
        elif emp not in employee_rows:
            status, explanation = "总表未找到员工", "总表未找到相同姓名和劳务公司" + ("及工号（重名员工）" if emp[0] in duplicates else "")
        elif not vals:
            status, explanation = "总表缺少日期", "总表未找到该日期列"
        elif draft is not None and not any(s["counted"] for s in draft["sources"]) and final_value != 0:
            status, explanation = "初稿缺记录", "总表当天有工时，但当天所有初稿记录的“学徒”列都有内容，没有可计入的工时"
        elif draft is None and final_value != 0:
            status, explanation = "初稿缺记录", "总表当天有工时，初稿所选范围内的可见工作表未找到记录"
        elif draft is not None and abs(draft_value - final_value) > Decimal("0.000001"):
            status, explanation = "工时不一致", "初稿按姓名、劳务公司和日期跨工作表累加后，与总表不同（重名员工另按工号区分，“学徒”列有内容的行不计入工时）"
        delta = draft_value - final_value if draft_value is not None and final_value is not None else None
        if status == "劳务公司待核实":
            delta = None
        if emp[0] not in catalog_names and (emp, day) in active_final_keys:
            roster_explanation = "总表有该员工的工时记录，但所选初稿的员工名单中未找到这个姓名"
            explanation = f"{roster_explanation}。{explanation}" if explanation else roster_explanation
            status = "员工名单缺失"
        day_names = {employee_name(s["name"]) for s in draft["sources"]} if draft else names[emp]
        apprentice_values = list(dict.fromkeys(s["apprentice"] for s in draft["sources"] if s.get("apprentice"))) if draft else []
        results.append({"id": " / ".join(sorted(observed_ids[emp] - {""})), "identity": list(emp), "company": emp[2], "apprentice": "、".join(apprentice_values), "match_by": "姓名＋劳务公司＋工号" if emp[0] in duplicates else "姓名＋劳务公司", "name": " / ".join(sorted(day_names)), "date": f"{month}-{day:02d}",
                        "draft_hours": float(draft_value) if draft_value is not None else None,
                        "final_hours": float(final_value) if final_value is not None else None,
                        "delta": round(float(delta), 6) if delta is not None else None,
                        "status": status, "explanation": explanation,
                        "draft_sources": draft["sources"] if draft else [],
                        "final_sources": [v["source"] for v in effective]})
    problems = [r for r in results if r["status"] != "一致"]
    return {"month": month, "options": {"scope": scope, "blank_policy": blank_policy, "coverage": coverage, "sheet_count": sheet_count,
                                           "second_sheet_count": second_sheet_count if second_draft_data is not None else None,
                                           "final_sheet_start": final_sheet_start, "final_sheet_end": resolved_final_end},
            "summary": {"employees": len({emp[:2] for emp, _ in keys}), "records": sum(len(g["sources"]) for g in grouped.values()),
                        "checked": len(results), "problem_days": len(problems), "excluded_marked_rows": excluded_marked_rows,
                        "problem_employees": len({tuple(r["identity"][:2]) for r in problems}), "data_issues": len(relevant_issues)},
            "duplicate_names": [{"name": n, "ids": sorted(ids), "sources": catalog_locations[n], "in_draft": n in draft_names} for n, ids in sorted(duplicates.items())],
            "catalog_names": len(catalog),
            "results": results, "issues": relevant_issues, "notes": notes,
            "draft_sheets": sheet_stats, "draft_workbooks": draft_workbooks, "final_sheets": final_sheets,
            "selected_final_sheets": selected_final_sheets, "ignored_draft_sheets": ignored_draft_sheets}

