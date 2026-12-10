"""业务逻辑：导入、检索、缺勤登记、统计、导出、管理员密码。"""
import hashlib
import hmac
import io
import json
import os
import re
import sqlite3
from datetime import date, datetime

from openpyxl import Workbook, load_workbook

PERIODS = ["1-2", "3-4", "5-6", "7-8", "9-10", "11-12"]
# 晚班会：额外的可登记项，按 1 个节次对计 2 学时，且只支持旷课
MEETING_PERIOD = "晚班会"
ALL_PERIODS = PERIODS + [MEETING_PERIOD]
PERIOD_ORDER = {p: i for i, p in enumerate(ALL_PERIODS)}
WEEKDAYS = ["星期一", "星期二", "星期三", "星期四", "星期五", "星期六", "星期日"]
WEEKDAY_ORDER = {w: i for i, w in enumerate(WEEKDAYS)}
REQUIRED_HEADERS = ["姓名", "学号", "专业", "班级", "年级"]
HEADER_FIELD = {"姓名": "name", "学号": "student_id", "专业": "major",
                "班级": "class_name", "年级": "grade"}
VALID_TYPES = ("absent", "leave")
TYPE_LABEL = {"absent": "旷课", "leave": "请假"}


class ImportError_(Exception):
    """信息表导入失败（用户可读的原因）。"""


# ---------- 管理员账号 ----------

PASSWORD_ITERATIONS = 200_000
MIN_PASSWORD_LENGTH = 8


def hash_password(password: str) -> str:
    """PBKDF2-SHA256 加盐哈希，格式：pbkdf2_sha256$迭代次数$盐$摘要。"""
    salt = os.urandom(16)
    digest = hashlib.pbkdf2_hmac(
        "sha256", password.encode("utf-8"), salt, PASSWORD_ITERATIONS)
    return (f"pbkdf2_sha256${PASSWORD_ITERATIONS}$"
            f"{salt.hex()}${digest.hex()}")


def verify_password(password: str, stored: str) -> bool:
    """校验明文密码与存储的哈希是否匹配。"""
    try:
        algo, iterations, salt_hex, digest_hex = stored.split("$")
        if algo != "pbkdf2_sha256":
            return False
        digest = hashlib.pbkdf2_hmac(
            "sha256", password.encode("utf-8"), bytes.fromhex(salt_hex),
            int(iterations))
        return hmac.compare_digest(digest.hex(), digest_hex)
    except (AttributeError, TypeError, ValueError):
        return False


def ensure_admin(conn: sqlite3.Connection, username: str,
                 initial_password: str) -> None:
    """首次启动时写入初始账号；已存在则保持不变（部署后初始密码不会被代码覆盖）。"""
    row = conn.execute("SELECT id FROM admin_auth WHERE id = 1").fetchone()
    if row is not None:
        return
    now = datetime.now().isoformat(timespec="seconds")
    password_hash = hash_password(initial_password)
    conn.execute(
        "INSERT INTO admin_auth"
        " (id, username, password_hash, initial_password_hash, updated_at)"
        " VALUES (1, ?, ?, ?, ?)",
        (username, password_hash, password_hash, now))
    conn.commit()


def get_admin(conn: sqlite3.Connection):
    return conn.execute("SELECT * FROM admin_auth WHERE id = 1").fetchone()


def verify_admin(conn: sqlite3.Connection, username: str, password: str) -> bool:
    admin = get_admin(conn)
    if admin is None:
        return False
    return (hmac.compare_digest(username.encode("utf-8"),
                                admin["username"].encode("utf-8"))
            and verify_password(password, admin["password_hash"]))


def change_admin_password(conn: sqlite3.Connection, current_password: str,
                          new_password: str, confirm_password: str) -> str:
    """修改管理员密码，返回新的密码哈希。

    初始密码在部署时写入数据库并永久保留哈希：改密后不能再改回初始密码。
    """
    admin = get_admin(conn)
    if admin is None:
        raise ValueError("管理员账号未初始化")
    if not verify_password(current_password, admin["password_hash"]):
        raise ValueError("当前密码不正确")
    if new_password != confirm_password:
        raise ValueError("两次输入的新密码不一致")
    if len(new_password) < MIN_PASSWORD_LENGTH:
        raise ValueError(f"新密码至少需要 {MIN_PASSWORD_LENGTH} 位")
    if new_password == current_password:
        raise ValueError("新密码不能与当前密码相同")
    if verify_password(new_password, admin["initial_password_hash"]):
        raise ValueError("新密码不能与初始密码相同")
    new_hash = hash_password(new_password)
    now = datetime.now().isoformat(timespec="seconds")
    conn.execute("UPDATE admin_auth SET password_hash = ?, updated_at = ?"
                 " WHERE id = 1", (new_hash, now))
    conn.commit()
    return new_hash


# ---------- 系统设置与教学周 ----------

SEMESTER_START_KEY = "semester_start"


def get_setting(conn: sqlite3.Connection, key: str, default=None):
    row = conn.execute("SELECT value FROM app_settings WHERE key = ?",
                       (key,)).fetchone()
    return row["value"] if row is not None else default


def set_setting(conn: sqlite3.Connection, key: str, value: str) -> None:
    conn.execute(
        "INSERT INTO app_settings (key, value) VALUES (?, ?)"
        " ON CONFLICT(key) DO UPDATE SET value = excluded.value",
        (key, value))
    conn.commit()


def get_semester_start(conn: sqlite3.Connection):
    """读取学期开始日期；未设置或格式非法时返回 None。"""
    raw = get_setting(conn, SEMESTER_START_KEY)
    if not raw:
        return None
    try:
        return date.fromisoformat(raw)
    except ValueError:
        return None


def set_semester_start(conn: sqlite3.Connection, value: str):
    value = str(value or "").strip()
    try:
        start = date.fromisoformat(value)
    except ValueError:
        raise ValueError("请选择有效的学期开始日期")
    set_setting(conn, SEMESTER_START_KEY, start.isoformat())
    return start


def current_week_number(conn: sqlite3.Connection, today=None):
    """当前教学周：1 起；未开学返回 0；未设置学期开始日期返回 None。"""
    start = get_semester_start(conn)
    if start is None:
        return None
    today = today or date.today()
    days = (today - start).days
    if days < 0:
        return 0
    return days // 7 + 1


def default_week_number(conn: sqlite3.Connection, today=None):
    """学生详情页默认周次：上一周；第 1 周或未开学时取第 1 周。"""
    current = current_week_number(conn, today)
    if current is None:
        return None
    return max(1, current - 1)


# ---------- 导入 ----------

def import_students(conn: sqlite3.Connection, data: bytes) -> dict:
    """解析 xlsx 并整体覆盖学生名单。返回 {'total': n} 或抛出 ImportError_。"""
    try:
        wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    except Exception:
        raise ImportError_("文件无法解析，请确认是有效的 xlsx 表格")
    try:
        ws = wb.active
        rows = ws.iter_rows(values_only=True)
        header_row = next(rows, None)
        if header_row is None:
            raise ImportError_("表格为空")
        headers = [str(h).strip() if h is not None else "" for h in header_row]
        missing = [h for h in REQUIRED_HEADERS if h not in headers]
        if missing:
            raise ImportError_("缺少必需表头：" + "、".join(missing))
        idx = {h: i for i, h in enumerate(headers) if h}
        students = []
        seen = set()
        for row in rows:
            if row is None:
                continue
            sid = row[idx["学号"]]
            name = row[idx["姓名"]]
            if sid is None and name is None:
                continue
            sid = str(sid).strip() if sid is not None else ""
            name = str(name).strip() if name is not None else ""
            if not sid or not name:
                raise ImportError_("存在学号或姓名为空的数据行，请检查表格")
            if sid in seen:
                raise ImportError_(f"学号重复：{sid}")
            seen.add(sid)
            record = {"student_id": sid, "name": name}
            for header, field in HEADER_FIELD.items():
                if field in ("student_id", "name"):
                    continue
                value = row[idx[header]]
                record[field] = str(value).strip() if value is not None else ""
            extra = {h: row[i] for h, i in idx.items()
                     if h not in HEADER_FIELD and i < len(row) and row[i] is not None}
            record["extra_json"] = json.dumps(extra, ensure_ascii=False, default=str)
            students.append(record)
    finally:
        wb.close()

    if not students:
        raise ImportError_("表格中没有数据行")

    # 单表覆盖：清空旧名单；学号仍在新表中的学生保留缺勤记录，其余记录一并删除
    conn.execute("DELETE FROM students")
    conn.executemany(
        "INSERT INTO students (student_id, name, major, class_name, grade, extra_json)"
        " VALUES (:student_id, :name, :major, :class_name, :grade, :extra_json)",
        students)
    conn.execute(
        "DELETE FROM absence_records WHERE student_id NOT IN (SELECT student_id FROM students)")
    conn.commit()
    return {"total": len(students)}


def count_students(conn: sqlite3.Connection) -> int:
    return conn.execute("SELECT COUNT(*) FROM students").fetchone()[0]


def list_students(conn: sqlite3.Connection) -> list:
    return conn.execute("SELECT * FROM students ORDER BY student_id").fetchall()


# ---------- 检索 ----------

def search_students(conn: sqlite3.Connection, query: str) -> list:
    q = query.strip()
    if not q:
        return []
    rows = conn.execute(
        "SELECT * FROM students WHERE student_id = ? OR name LIKE ? OR student_id LIKE ?"
        " ORDER BY student_id", (q, f"%{q}%", f"%{q}%")).fetchall()
    # 精确学号、精确姓名排前
    exact = [r for r in rows if r["student_id"] == q or r["name"] == q]
    rest = [r for r in rows if r not in exact]
    return exact + rest


def get_student(conn: sqlite3.Connection, student_id: str):
    return conn.execute("SELECT * FROM students WHERE student_id = ?",
                        (student_id,)).fetchone()


def update_student(conn: sqlite3.Connection, student_id: str, name, new_student_id,
                   major, class_name, grade) -> str:
    """修改学生个人信息，返回新学号。

    - 姓名、学号必填且去首尾空白；
    - 学号变更时同步迁移该生的缺勤记录（避免记录变成孤儿）；
    - 其他列（extra_json）保持不变。
    """
    name = str(name or "").strip()
    new_student_id = str(new_student_id or "").strip()
    if not name:
        raise ValueError("姓名不能为空")
    if not new_student_id:
        raise ValueError("学号不能为空")
    if get_student(conn, student_id) is None:
        raise ValueError("该学生不存在")
    if new_student_id != student_id:
        if get_student(conn, new_student_id) is not None:
            raise ValueError(f"学号已存在：{new_student_id}")
    conn.execute(
        "UPDATE students SET student_id = ?, name = ?, major = ?, class_name = ?,"
        " grade = ? WHERE student_id = ?",
        (new_student_id, name, str(major or "").strip(),
         str(class_name or "").strip(), str(grade or "").strip(), student_id))
    if new_student_id != student_id:
        conn.execute(
            "UPDATE absence_records SET student_id = ? WHERE student_id = ?",
            (new_student_id, student_id))
    conn.commit()
    return new_student_id


# ---------- 缺勤登记 ----------

def validate_input(week, weekday, periods, rtype):
    try:
        week = int(week)
    except (TypeError, ValueError):
        raise ValueError("周次必须是正整数")
    if week < 1:
        raise ValueError("周次必须是正整数")
    if weekday not in WEEKDAYS:
        raise ValueError("星期必须是星期一至星期日")
    if not periods:
        raise ValueError("请至少选择一个节次")
    bad = [p for p in periods if p not in ALL_PERIODS]
    if bad:
        raise ValueError("非法节次：" + "、".join(bad))
    if rtype not in VALID_TYPES:
        raise ValueError("缺勤类型必须是旷课或请假")
    periods = list(dict.fromkeys(periods))
    if MEETING_PERIOD in periods:
        if len(periods) > 1:
            raise ValueError("晚班会不能与其他节次同时登记")
        if rtype == "leave":
            raise ValueError("晚班会只能登记旷课，不支持请假")
    return week, weekday, periods, rtype


def add_records(conn: sqlite3.Connection, student_id: str, week, weekday, periods,
                rtype: str, note: str = "") -> dict:
    """登记缺勤，返回 {'created': n, 'skipped': m}（同周同星期同节次已存在则跳过）。"""
    week, weekday, periods, rtype = validate_input(week, weekday, periods, rtype)
    now = datetime.now().isoformat(timespec="seconds")
    created = skipped = 0
    for p in periods:
        cur = conn.execute(
            "INSERT OR IGNORE INTO absence_records"
            " (student_id, week, weekday, period, type, note, created_at)"
            " VALUES (?, ?, ?, ?, ?, ?, ?)",
            (student_id, week, weekday, p, rtype, note.strip(), now))
        if cur.rowcount:
            created += 1
        else:
            skipped += 1
    conn.commit()
    return {"created": created, "skipped": skipped}


def list_records(conn: sqlite3.Connection, student_id: str) -> list:
    rows = conn.execute(
        "SELECT * FROM absence_records WHERE student_id = ?",
        (student_id,)).fetchall()
    return sorted(rows, key=lambda r: (-r["week"],
                                       WEEKDAY_ORDER.get(r["weekday"], 99),
                                       PERIOD_ORDER.get(r["period"], 99)))


def update_record_type(conn: sqlite3.Connection, record_id: int, rtype: str) -> bool:
    if rtype not in VALID_TYPES:
        raise ValueError("缺勤类型必须是旷课或请假")
    row = conn.execute("SELECT period FROM absence_records WHERE id = ?",
                       (record_id,)).fetchone()
    if row is not None and row["period"] == MEETING_PERIOD and rtype == "leave":
        raise ValueError("晚班会只能是旷课，不支持请假")
    cur = conn.execute("UPDATE absence_records SET type = ? WHERE id = ?",
                       (rtype, record_id))
    conn.commit()
    return cur.rowcount > 0


def delete_record(conn: sqlite3.Connection, record_id: int) -> bool:
    cur = conn.execute("DELETE FROM absence_records WHERE id = ?", (record_id,))
    conn.commit()
    return cur.rowcount > 0


# ---------- 统计 ----------

def weekly_summary(conn: sqlite3.Connection, student_id: str) -> dict:
    """{week: {'leave': 学时, 'absent': 学时}}，每个节次对 = 2 学时。"""
    rows = conn.execute(
        "SELECT week, type, COUNT(*) AS n FROM absence_records"
        " WHERE student_id = ? GROUP BY week, type", (student_id,)).fetchall()
    summary: dict = {}
    for r in rows:
        summary.setdefault(r["week"], {"leave": 0, "absent": 0})
        summary[r["week"]][r["type"]] = r["n"] * 2
    return summary


# ---------- 导出 ----------

def all_weeks(conn: sqlite3.Connection) -> list:
    """所有存在缺勤记录的周次（升序）。"""
    return [r[0] for r in conn.execute(
        "SELECT DISTINCT week FROM absence_records ORDER BY week").fetchall()]


def _class_label(student) -> str:
    """班级列：专业 + 年级后两位 + 班级号，如 计算机科学与技术262。
    若班级列本身已含年级前缀（如“262”已含“26”），则直接用班级列编号，避免重复拼接。"""
    major = student["major"] or ""
    grade_digits = re.sub(r"\D", "", student["grade"] or "")
    grade_part = grade_digits[-2:] if grade_digits else ""
    cls = student["class_name"] or ""
    m = re.search(r"\d+", cls)
    cls_no = m.group() if m else cls
    if grade_part and cls_no.startswith(grade_part):
        return f"{major}{cls_no}"
    return f"{major}{grade_part}{cls_no}"


def _major_rank(major: str) -> int:
    """专业排序：计科-软工-网工-智科-中外，其余排最后。"""
    if "中外" in major:
        return 4
    if "计算机" in major or "计科" in major:
        return 0
    if "软件" in major:
        return 1
    if "网络" in major:
        return 2
    if "智能" in major:
        return 3
    return 5


def _export_sort_key(student):
    """年级升序（2024→2026）→ 专业顺序 → 班号 → 学号。"""
    grade_digits = re.sub(r"\D", "", student["grade"] or "")
    if grade_digits:
        g = int(grade_digits)
        grade = 2000 + g if g < 100 else g
    else:
        grade = 0
    grade_part = grade_digits[-2:] if grade_digits else ""
    cls_digits = re.sub(r"\D", "", student["class_name"] or "")
    # 班号可能含年级前缀（如“262”），先剥离再比较
    if grade_part and cls_digits.startswith(grade_part) \
            and len(cls_digits) > len(grade_part):
        cls_digits = cls_digits[len(grade_part):]
    cls_no = int(cls_digits) if cls_digits.isdigit() else 0
    return (grade, _major_rank(student["major"] or ""), cls_no,
            student["student_id"])


def _detail_and_remark(conn: sqlite3.Connection, weeks: list,
                       with_week_prefix: bool) -> tuple:
    """返回 (缺勤明细, 晚班会备注) 两个 {学号: 文字} 字典。

    缺勤明细不含晚班会：同星期节次用“，”连接，星期之间两个空格分隔；
    导出多周时每段前加“第N周 ”前缀。
    晚班会只写入备注：全部周次导出时带周次，如“晚班会未到（第5、7周）”；
    指定周次导出时写作“晚班会未到”。
    """
    marks = {"leave": "假", "absent": "旷"}
    grouped: dict = {}
    meeting_weeks: dict = {}
    placeholders = ",".join("?" * len(weeks))
    rows = conn.execute(
        "SELECT student_id, week, weekday, period, type FROM absence_records"
        f" WHERE week IN ({placeholders}) ORDER BY week", list(weeks)).fetchall()
    for r in rows:
        if r["period"] == MEETING_PERIOD:
            meeting_weeks.setdefault(r["student_id"], set()).add(r["week"])
            continue
        grouped.setdefault(r["student_id"], {}).setdefault(r["week"], {}).setdefault(
            r["weekday"], []).append(
            (PERIOD_ORDER.get(r["period"], 99), f"{r['period']}（{marks[r['type']]}）"))

    details: dict = {}
    for sid, by_week in grouped.items():
        week_parts = []
        for w in sorted(by_week):
            day_parts = []
            for wd, entries in sorted(by_week[w].items(),
                                      key=lambda kv: WEEKDAY_ORDER.get(kv[0], 99)):
                text = "，".join(e for _, e in sorted(entries))
                day_parts.append(f"{wd}：{text}" if wd else text)
            week_text = "  ".join(day_parts)
            if with_week_prefix:
                week_text = f"第{w}周 {week_text}"
            week_parts.append(week_text)
        details[sid] = "  ".join(week_parts)

    remarks: dict = {}
    for sid, ws in meeting_weeks.items():
        ws = sorted(ws)
        if with_week_prefix:
            week_label = "、".join(str(w) for w in ws)
            remarks[sid] = f"晚班会未到（第{week_label}周）"
        else:
            remarks[sid] = "晚班会未到"
    return details, remarks


def export_report(conn: sqlite3.Connection, week=None) -> bytes:
    """统计报表：表头固定，只导出有缺勤记录的学生；
    week 为空统计全学期并汇总明细，否则仅统计该周。"""
    if week is None:
        weeks = all_weeks(conn)
        week_filter, params = "", []
        with_week_prefix = True
    else:
        weeks = [int(week)]
        week_filter = " WHERE week = ?"
        params = [int(week)]
        with_week_prefix = False
    if not weeks:
        weeks = [0]  # 全无记录时仅用于占位，保证输出表头
    stats: dict = {}
    for r in conn.execute(
            "SELECT student_id, week, type, COUNT(*) AS n FROM absence_records"
            + week_filter + " GROUP BY student_id, week, type", params).fetchall():
        stats.setdefault(r["student_id"], {}).setdefault(
            r["week"], {"leave": 0, "absent": 0})[r["type"]] = r["n"] * 2
    # 只保留有缺勤记录的学生，按 年级 → 专业（计科-软工-网工-智科-中外）→ 班号 排序
    students = sorted((s for s in list_students(conn) if s["student_id"] in stats),
                      key=_export_sort_key)
    details, remarks = (_detail_and_remark(conn, weeks, with_week_prefix)
                        if stats else ({}, {}))

    wb = Workbook()
    ws = wb.active
    ws.title = "缺勤统计"
    ws.append(["序号", "学号", "姓名", "班级", "旷课（合计）", "请假（合计）",
               "课时（缺勤记录）", "备注"])

    for i, s in enumerate(students, start=1):
        absent_total = leave_total = 0
        for w in weeks:
            cell = stats.get(s["student_id"], {}).get(w, {"leave": 0, "absent": 0})
            absent_total += cell["absent"]
            leave_total += cell["leave"]
        # 合计为 0 的单元格留空，只显示大于 0 的数字；晚班会只写入备注列
        ws.append([i, s["student_id"], s["name"], _class_label(s),
                   absent_total or None, leave_total or None,
                   details.get(s["student_id"], ""),
                   remarks.get(s["student_id"], "")])

    out = io.BytesIO()
    wb.save(out)
    wb.close()
    return out.getvalue()


def export_students(conn: sqlite3.Connection) -> bytes:
    """导出学生信息表：核心字段 + 导入时保留的额外列。"""
    students = sorted(list_students(conn), key=_export_sort_key)
    extra_keys: list = []
    extras: dict = {}
    for s in students:
        try:
            extra = json.loads(s["extra_json"] or "{}")
        except (TypeError, ValueError):
            extra = {}
        if not isinstance(extra, dict):
            extra = {}
        extras[s["student_id"]] = extra
        for key in extra:
            if key not in extra_keys:
                extra_keys.append(key)

    wb = Workbook()
    ws = wb.active
    ws.title = "学生名单"
    ws.append(["学号", "姓名", "专业", "班级", "年级"] + extra_keys)
    for s in students:
        extra = extras.get(s["student_id"], {})
        ws.append([s["student_id"], s["name"], s["major"] or "",
                   s["class_name"] or "", s["grade"] or ""]
                  + [extra.get(k, "") for k in extra_keys])

    out = io.BytesIO()
    wb.save(out)
    wb.close()
    return out.getvalue()
