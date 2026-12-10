"""接口测试：导入、检索、登记、统计、导出。数据库位于 pytest 临时目录。"""
import io
from datetime import date, timedelta
from urllib.parse import unquote_plus

from fastapi.testclient import TestClient
from openpyxl import Workbook, load_workbook

from app.main import PASSWORD, USERNAME, create_app


def loc(resp) -> str:
    """重定向地址（已解码，便于断言中文提示）。"""
    return unquote_plus(resp.headers["location"])

HEADER = ["姓名", "学号", "专业", "班级", "年级"]
ROSTER = [
    HEADER,
    ["张三", "2023010101", "计算机", "2班", "2023"],
    ["李四", "2023010102", "计算机", "2班", "2023"],
    ["张三", "2023010201", "软件", "1班", "2023"],  # 与第一名重名
]


def make_xlsx(rows) -> bytes:
    wb = Workbook()
    ws = wb.active
    for row in rows:
        ws.append(row)
    out = io.BytesIO()
    wb.save(out)
    wb.close()
    return out.getvalue()


def make_client(tmp_path, login=True):
    """构造已登录的测试客户端（业务测试均在登录态下进行）。"""
    app = create_app(tmp_path / "test.db")
    client = TestClient(app)
    if login:
        resp = client.post("/login", data={"username": USERNAME, "password": PASSWORD},
                           follow_redirects=False)
        assert resp.status_code == 303, resp.text
    return client


# ---------- 登录 ----------

def test_protected_pages_redirect_to_login(tmp_path):
    client = make_client(tmp_path, login=False)
    resp = client.get("/", follow_redirects=False)
    assert resp.status_code == 303
    assert resp.headers["location"] == "/login"
    # POST 也受保护
    resp = client.post("/import", files={"file": ("x.xlsx", b"fake")},
                       follow_redirects=False)
    assert resp.status_code == 303
    assert resp.headers["location"] == "/login"
    # 未登录时导出同样被拦截
    resp = client.get("/export", follow_redirects=False)
    assert resp.headers["location"] == "/login"
    resp = client.get("/students/export", follow_redirects=False)
    assert resp.headers["location"] == "/login"


def test_login_page_accessible_without_cookie(tmp_path):
    client = make_client(tmp_path, login=False)
    resp = client.get("/login")
    assert resp.status_code == 200
    assert "登录" in resp.text and 'name="password"' in resp.text


def test_login_wrong_password(tmp_path):
    client = make_client(tmp_path, login=False)
    resp = client.post("/login", data={"username": USERNAME, "password": "wrong"},
                       follow_redirects=False)
    assert resp.status_code == 200          # 停留在登录页
    assert "账号或密码错误" in resp.text
    assert "session" not in resp.cookies     # 不下发凭据


def test_login_non_ascii_username_rejected(tmp_path):
    """非 ASCII 用户名不应导致 500，而是正常提示账号或密码错误。"""
    client = make_client(tmp_path, login=False)
    resp = client.post("/login", data={"username": "张三", "password": PASSWORD},
                       follow_redirects=False)
    assert resp.status_code == 200
    assert "账号或密码错误" in resp.text


def test_login_success_and_access(tmp_path):
    client = make_client(tmp_path, login=False)
    resp = client.post("/login",
                       data={"username": USERNAME, "password": PASSWORD},
                       follow_redirects=False)
    assert resp.status_code == 303
    assert loc(resp) == "/"
    assert "session" in resp.cookies
    home = client.get("/")
    assert home.status_code == 200
    assert "退出登录" in home.text


def test_logout_clears_session(tmp_path):
    client = make_client(tmp_path, login=False)
    client.post("/login", data={"username": USERNAME, "password": PASSWORD},
                follow_redirects=False)
    resp = client.get("/logout", follow_redirects=False)
    assert resp.status_code == 303
    assert loc(resp) == "/login"
    after = client.get("/", follow_redirects=False)
    assert after.status_code == 303
    assert after.headers["location"] == "/login"


def import_roster(client, rows=ROSTER):
    resp = client.post("/import", files={"file": ("roster.xlsx", make_xlsx(rows))},
                       follow_redirects=False)
    assert resp.status_code == 303, resp.text
    return resp


# ---------- 管理员改密 ----------

NEW_PASSWORD = "NewPass2026"


def change_password(client, current, new, confirm=None):
    return client.post(
        "/settings/password",
        data={"current_password": current,
              "new_password": new,
              "confirm_password": new if confirm is None else confirm},
        follow_redirects=False)


def test_settings_page_requires_login(tmp_path):
    client = make_client(tmp_path, login=False)
    resp = client.get("/settings", follow_redirects=False)
    assert resp.status_code == 303
    assert resp.headers["location"] == "/login"
    resp = change_password(client, PASSWORD, NEW_PASSWORD)
    assert resp.status_code == 303
    assert resp.headers["location"] == "/login"


def test_settings_page_shows_change_form_and_nav_link(tmp_path):
    client = make_client(tmp_path)
    page = client.get("/settings")
    assert page.status_code == 200
    assert 'action="/settings/password"' in page.text
    assert "当前密码" in page.text
    assert "确认新密码" in page.text
    assert "初始密码" in page.text
    assert "data-dirty-guard" in page.text
    home = client.get("/")
    assert 'href="/settings"' in home.text          # 页头有系统设置入口


def test_password_is_hashed_in_database(tmp_path):
    client = make_client(tmp_path)
    row = client.app.state.conn.execute(
        "SELECT * FROM admin_auth WHERE id = 1").fetchone()
    assert row["password_hash"].startswith("pbkdf2_sha256$")
    assert row["initial_password_hash"].startswith("pbkdf2_sha256$")
    assert PASSWORD not in row["password_hash"]
    assert PASSWORD not in row["initial_password_hash"]


def test_change_password_success_and_initial_password_invalid(tmp_path):
    client = make_client(tmp_path)
    resp = change_password(client, PASSWORD, NEW_PASSWORD)
    assert loc(resp).split("?")[0] == "/settings"
    assert "密码已修改" in loc(resp)
    # 当前会话通过新 Cookie 保持登录
    assert client.get("/settings").status_code == 200

    client.get("/logout", follow_redirects=False)
    old = client.post("/login",
                      data={"username": USERNAME, "password": PASSWORD},
                      follow_redirects=False)
    assert old.status_code == 200
    assert "账号或密码错误" in old.text
    new = client.post("/login",
                      data={"username": USERNAME, "password": NEW_PASSWORD},
                      follow_redirects=False)
    assert new.status_code == 303
    assert "session" in new.cookies


def test_changed_password_persists_across_app_restarts(tmp_path):
    """已部署数据库中的密码不会被代码里的初始密码重置。"""
    db_path = tmp_path / "persist.db"
    app1 = create_app(db_path)
    client1 = TestClient(app1)
    client1.post("/login", data={"username": USERNAME, "password": PASSWORD},
                 follow_redirects=False)
    assert "密码已修改" in loc(change_password(client1, PASSWORD, NEW_PASSWORD))
    initial_hash = client1.app.state.conn.execute(
        "SELECT initial_password_hash FROM admin_auth WHERE id = 1"
    ).fetchone()[0]

    app2 = create_app(db_path)          # 模拟重启/重新部署
    client2 = TestClient(app2)
    old = client2.post("/login",
                       data={"username": USERNAME, "password": PASSWORD},
                       follow_redirects=False)
    assert old.status_code == 200
    new = client2.post("/login",
                       data={"username": USERNAME, "password": NEW_PASSWORD},
                       follow_redirects=False)
    assert new.status_code == 303
    # 初始密码哈希保持不变
    assert client2.app.state.conn.execute(
        "SELECT initial_password_hash FROM admin_auth WHERE id = 1"
    ).fetchone()[0] == initial_hash


def test_cannot_set_password_back_to_initial(tmp_path):
    client = make_client(tmp_path)
    assert "密码已修改" in loc(change_password(client, PASSWORD, NEW_PASSWORD))
    resp = change_password(client, NEW_PASSWORD, PASSWORD)
    assert "新密码不能与初始密码相同" in loc(resp)
    # 新密码仍然有效
    client.get("/logout", follow_redirects=False)
    resp = client.post("/login",
                       data={"username": USERNAME, "password": NEW_PASSWORD},
                       follow_redirects=False)
    assert resp.status_code == 303


def test_change_password_wrong_current(tmp_path):
    client = make_client(tmp_path)
    resp = change_password(client, "wrong-current", NEW_PASSWORD)
    assert "当前密码不正确" in loc(resp)
    # 密码未被修改
    client.get("/logout", follow_redirects=False)
    resp = client.post("/login",
                       data={"username": USERNAME, "password": PASSWORD},
                       follow_redirects=False)
    assert resp.status_code == 303


def test_change_password_validation(tmp_path):
    client = make_client(tmp_path)
    resp = change_password(client, PASSWORD, NEW_PASSWORD, confirm="Different123")
    assert "两次输入的新密码不一致" in loc(resp)
    resp = change_password(client, PASSWORD, "short")
    assert "新密码至少需要 8 位" in loc(resp)
    resp = change_password(client, PASSWORD, PASSWORD)
    assert "新密码不能与当前密码相同" in loc(resp)
    # 校验失败时原密码仍有效
    client.get("/logout", follow_redirects=False)
    resp = client.post("/login",
                       data={"username": USERNAME, "password": PASSWORD},
                       follow_redirects=False)
    assert resp.status_code == 303


def test_password_change_invalidates_old_session_cookie(tmp_path):
    client = make_client(tmp_path)
    old_cookie = client.cookies.get("session")
    assert old_cookie
    assert "密码已修改" in loc(change_password(client, PASSWORD, NEW_PASSWORD))
    assert client.cookies.get("session") != old_cookie
    assert client.get("/").status_code == 200

    other = TestClient(client.app)
    resp = other.get("/", headers={"Cookie": f"session={old_cookie}"},
                     follow_redirects=False)
    assert resp.status_code == 303
    assert resp.headers["location"] == "/login"


# ---------- 教学周识别 ----------

def set_semester(client, start):
    return client.post("/settings/semester",
                       data={"semester_start": str(start)},
                       follow_redirects=False)


def test_semester_setting_saves_and_shows_current_week(tmp_path):
    client = make_client(tmp_path)
    today = date.today()
    start = today - timedelta(days=14)          # 当前为第 3 周
    resp = set_semester(client, start)
    assert loc(resp).split("?")[0] == "/settings"
    assert "学期开始日期已保存" in loc(resp)

    home = client.get("/")
    assert "当前教学周" in home.text
    assert "第 3 周" in home.text

    settings = client.get("/settings")
    assert 'action="/settings/semester"' in settings.text
    assert "学期开始日期" in settings.text
    assert "第 3 周" in settings.text
    assert f'value="{start.isoformat()}"' in settings.text


def test_student_defaults_to_previous_week(tmp_path):
    client = make_client(tmp_path)
    start = date.today() - timedelta(days=14)   # 当前第 3 周
    assert "学期开始日期已保存" in loc(set_semester(client, start))
    import_roster(client)

    page = client.get("/student/2023010101")    # 不带 week 参数
    assert "第 3 周" in page.text                 # 当前教学周
    assert "第 2 周" in page.text                 # 默认上周
    assert 'name="week" min="1" value="2"' in page.text
    assert "（上周）" in page.text


def test_student_week_query_overrides_default(tmp_path):
    client = make_client(tmp_path)
    set_semester(client, date.today() - timedelta(days=14))
    import_roster(client)

    page = client.get("/student/2023010101", params={"week": 7})
    assert "第 7 周合计" in page.text
    assert 'name="week" min="1" value="7"' in page.text
    assert 'value="7" selected' in page.text


def test_no_semester_start_prompts_and_falls_back(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)

    page = client.get("/student/2023010101")
    assert "尚未设置学期开始日期" in page.text
    assert 'href="/settings#semester"' in page.text
    assert 'name="week" min="1" value="1"' in page.text

    home = client.get("/")
    assert "未设置" in home.text
    assert 'href="/settings#semester"' in home.text


def test_semester_start_invalid(tmp_path):
    client = make_client(tmp_path)
    resp = set_semester(client, "not-a-date")
    assert "请选择有效的学期开始日期" in loc(resp)


def test_week_calculation_with_fixed_dates(tmp_path):
    from app import services

    client = make_client(tmp_path)
    conn = client.app.state.conn
    services.set_setting(conn, "semester_start", "2026-09-07")

    assert services.current_week_number(conn, date(2026, 9, 7)) == 1
    assert services.current_week_number(conn, date(2026, 9, 13)) == 1
    assert services.current_week_number(conn, date(2026, 9, 14)) == 2
    assert services.current_week_number(conn, date(2026, 9, 1)) == 0
    assert services.default_week_number(conn, date(2026, 9, 14)) == 1
    assert services.default_week_number(conn, date(2026, 9, 21)) == 2


def test_record_actions_preserve_selected_week(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)

    resp = add(client, "2023010101", 7, ["1-2"], "absent")
    assert "week=7" in loc(resp)

    page = client.get("/student/2023010101", params={"week": 7})
    import re
    m = re.search(r"/records/(\d+)/type", page.text)
    assert m
    rid = m.group(1)

    resp = client.post(f"/records/{rid}/type",
                       data={"student_id": "2023010101", "rtype": "leave",
                             "week": 7},
                       follow_redirects=False)
    assert "week=7" in loc(resp)

    resp = client.post(f"/records/{rid}/delete",
                       data={"student_id": "2023010101", "week": 7},
                       follow_redirects=False)
    assert "week=7" in loc(resp)


# ---------- 品牌标识 ----------

def test_brand_assets_served(tmp_path):
    """院徽、校园背景与站点图标可通过 /static 访问。"""
    client = make_client(tmp_path, login=False)
    logo = client.get("/static/brand/college_logo.png")
    assert logo.status_code == 200
    assert logo.headers["content-type"] == "image/png"
    assert logo.content[:8] == b"\x89PNG\r\n\x1a\n"
    campus = client.get("/static/brand/campus.jpg")
    assert campus.status_code == 200
    assert "image/jpeg" in campus.headers["content-type"]
    assert client.get("/static/brand/favicon.png").status_code == 200


def test_every_page_shows_college_branding(tmp_path):
    """首页、候选页、学生详情页与登录页均显示院徽与学院名称。"""
    client = make_client(tmp_path)
    import_roster(client)
    pages = [client.get("/"), client.get("/student/2023010101"),
             client.get("/student/2023010101", params={"week": 5}),
             client.get("/search", params={"q": "张三"})]
    for page in pages:
        assert page.status_code == 200
        assert "/static/brand/emblem.png" in page.text
        assert "北方民族大学计算机科学与工程学院" in page.text
    login = make_client(tmp_path, login=False).get("/login")
    assert "/static/brand/college_logo.png" in login.text
    assert "北方民族大学计算机科学与工程学院" in login.text


def test_login_page_uses_campus_background(tmp_path):
    """登录页使用北民大校园图像作为背景，并标注图片来源。"""
    client = make_client(tmp_path, login=False)
    page = client.get("/login")
    assert "url('/static/brand/campus.jpg')" in page.text
    assert "北方民族大学东门" in page.text


# ---------- 返回与未保存提醒 ----------

def test_back_button_and_unsaved_guard_on_student_page(tmp_path):
    """学生详情页有返回按钮，两个编辑表单都纳入未保存提醒。"""
    client = make_client(tmp_path)
    import_roster(client)
    page = client.get("/student/2023010101")
    assert 'onclick="goBack()"' in page.text
    assert "返回上一页" in page.text
    assert ('action="/student/2023010101/update" method="post" data-dirty-guard'
            in page.text)                       # 个人信息表单
    assert ('action="/student/2023010101/records" method="post" data-dirty-guard'
            in page.text)                       # 缺勤登记表单
    assert "beforeunload" in page.text
    assert "当前页面有未保存的修改" in page.text


def test_home_import_form_is_dirty_guarded(tmp_path):
    """首页导入表单有改动时同样会提醒未保存。"""
    client = make_client(tmp_path)
    page = client.get("/")
    assert 'onclick="goBack()"' in page.text
    assert ('action="/import" method="post" enctype="multipart/form-data" data-dirty-guard'
            in page.text)


def test_logout_asks_for_confirmation(tmp_path):
    """退出登录链接先确认，有未保存修改时提示会丢失。"""
    client = make_client(tmp_path)
    page = client.get("/")
    assert 'onclick="return confirmLogout(event)"' in page.text
    assert "确定退出登录吗" in page.text
    assert "未保存的内容将丢失" in page.text


# ---------- 教务系统式界面 ----------

def test_academic_system_layout(tmp_path):
    """登录后页面采用顶栏 + 左侧菜单 + 面包屑 + 工作台统计卡布局。"""
    client = make_client(tmp_path)
    home = client.get("/")
    assert 'class="sidebar"' in home.text
    assert "教务管理" in home.text
    assert "当前位置：" in home.text
    assert 'class="stat-grid"' in home.text
    assert "工作台" in home.text

    import_roster(client)
    student = client.get("/student/2023010101")
    assert "当前位置：" in student.text
    assert "学生详情" in student.text
    assert "登记规则" in student.text
    assert 'class="stack"' in student.text


def test_login_portal_layout(tmp_path):
    """登录页为学院门户式左右分栏：左侧系统介绍，右侧登录卡片。"""
    client = make_client(tmp_path, login=False)
    page = client.get("/login")
    assert 'class="login-shell"' in page.text
    assert 'class="login-intro"' in page.text
    assert "用户登录" in page.text
    assert "管理员入口" in page.text


# ---------- 导入 ----------

def test_index_empty(tmp_path):
    client = make_client(tmp_path)
    resp = client.get("/")
    assert resp.status_code == 200
    assert "尚未导入信息表" in resp.text


def test_import_success_and_list(tmp_path):
    client = make_client(tmp_path)
    resp = import_roster(client)
    assert "导入成功，共 3 名学生" in loc(resp)
    home = client.get("/")
    assert "2023010101" in home.text and "张三" in home.text


def test_import_missing_header(tmp_path):
    client = make_client(tmp_path)
    resp = client.post("/import",
                       files={"file": ("bad.xlsx", make_xlsx([["姓名", "学号"], ["张三", "1"]]))},
                       follow_redirects=False)
    assert "缺少必需表头" in loc(resp)


def test_import_duplicate_student_id(tmp_path):
    client = make_client(tmp_path)
    rows = [HEADER, ["张三", "1"], ["李四", "1"]]
    resp = client.post("/import", files={"file": ("dup.xlsx", make_xlsx(rows))},
                       follow_redirects=False)
    assert "学号重复" in loc(resp)


def test_import_invalid_file(tmp_path):
    client = make_client(tmp_path)
    resp = client.post("/import", files={"file": ("x.xlsx", b"not an excel")},
                       follow_redirects=False)
    assert "无法解析" in loc(resp)


def test_reimport_replaces_roster(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    new_roster = [HEADER, ["王五", "2023010101", "计算机", "2班", "2023"]]  # 沿用学号
    import_roster(client, new_roster)
    home = client.get("/")
    assert "王五" in home.text and "李四" not in home.text


# ---------- 检索 ----------

def test_search_by_name_redirects(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    resp = client.get("/search", params={"q": "李四"}, follow_redirects=False)
    assert resp.status_code == 303
    assert loc(resp).startswith("/student/2023010102")


def test_search_by_student_id_redirects(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    resp = client.get("/search", params={"q": "2023010102"}, follow_redirects=False)
    assert loc(resp) == "/student/2023010102"


def test_search_duplicate_name_lists_candidates(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    resp = client.get("/search", params={"q": "张三"})
    assert resp.status_code == 200
    assert "找到 2 名匹配" in resp.text
    assert "2023010101" in resp.text and "2023010201" in resp.text


def test_search_no_match(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    resp = client.get("/search", params={"q": "不存在"}, follow_redirects=False)
    assert "未找到" in loc(resp)


def test_student_detail_not_found(tmp_path):
    client = make_client(tmp_path)
    resp = client.get("/student/999", follow_redirects=False)
    assert resp.status_code == 303
    assert "该学生不存在" in loc(resp)


# ---------- 登记与统计 ----------

def add(client, sid, week, periods, rtype, note="", weekday="星期一"):
    return client.post(f"/student/{sid}/records",
                       data={"week": week, "weekday": weekday, "rtype": rtype,
                             "note": note, "period": periods},
                       follow_redirects=False)


def test_add_records_and_weekly_totals(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    resp = add(client, "2023010101", 5, ["1-2", "3-4"], "leave", "病假")
    assert "登记成功 2 条" in loc(resp)
    add(client, "2023010101", 5, ["5-6"], "absent")
    page = client.get("/student/2023010101", params={"week": 5})
    # 每节次对 = 2 学时
    assert "请假 <b class=\"leave\">4 学时</b>" in page.text
    assert "旷课 <b class=\"absent\">2 学时</b>" in page.text
    assert page.text.count("第 5 周") >= 2  # 顶部合计 + 记录分组


def test_duplicate_period_skipped(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    add(client, "2023010101", 5, ["1-2"], "leave")
    resp = add(client, "2023010101", 5, ["1-2"], "absent")
    assert "跳过已存在的 1 条" in loc(resp)
    # 类型不被覆盖，仍为请假
    page = client.get("/student/2023010101")
    assert page.text.count("请假") >= 1


def test_weeks_are_independent(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    add(client, "2023010101", 3, ["1-2"], "absent")
    add(client, "2023010101", 4, ["1-2"], "leave")
    page3 = client.get("/student/2023010101", params={"week": 3})
    assert "请假 <b class=\"leave\">0 学时</b>" in page3.text
    assert "旷课 <b class=\"absent\">2 学时</b>" in page3.text


def test_invalid_period_rejected(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    resp = add(client, "2023010101", 5, ["2-3"], "leave")
    assert "非法节次" in loc(resp)


def test_invalid_week_rejected(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    resp = add(client, "2023010101", "abc", ["1-2"], "leave")
    assert "周次必须是正整数" in loc(resp)
    resp = add(client, "2023010101", 0, ["1-2"], "leave")
    assert "周次必须是正整数" in loc(resp)


def test_no_period_rejected(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    resp = add(client, "2023010101", 5, [], "leave")
    assert "请至少选择一个节次" in loc(resp)


# ---------- 晚班会 ----------

def test_meeting_offered_as_period_option(tmp_path):
    """登记表单提供“晚班会”节次选项，并带有置灰互斥的前端钩子。"""
    client = make_client(tmp_path)
    import_roster(client)
    page = client.get("/student/2023010101")
    assert 'id="meeting-period"' in page.text
    assert 'class="normal-period"' in page.text
    assert "晚班会仅支持旷课" in page.text
    assert "不能与其他节次同时选择" in page.text
    assert "meeting.disabled" in page.text      # 双向互斥脚本


def test_meeting_and_normal_periods_mutually_exclusive(tmp_path):
    """晚班会与普通节次双向互斥：服务端拒绝同时提交，不产生任何记录。"""
    client = make_client(tmp_path)
    import_roster(client)
    resp = add(client, "2023010101", 5, ["1-2", "晚班会"], "absent")
    assert "晚班会不能与其他节次同时登记" in loc(resp)
    page = client.get("/student/2023010101")
    assert "暂无缺勤记录" in page.text


def test_meeting_absent_counts_two_periods(tmp_path):
    """晚班会缺勤按 1 个节次对计 2 学时，计入旷课。"""
    client = make_client(tmp_path)
    import_roster(client)
    resp = add(client, "2023010101", 5, ["晚班会"], "absent", weekday="星期日")
    assert "登记成功 1 条" in loc(resp)
    page = client.get("/student/2023010101", params={"week": 5})
    assert "旷课 <b class=\"absent\">2 学时</b>" in page.text
    assert "请假 <b class=\"leave\">0 学时</b>" in page.text
    assert "<td>晚班会</td>" in page.text
    # 晚班会记录不提供改类型操作，只保留删除
    assert "改为请假" not in page.text
    assert "改为旷课" not in page.text
    assert "/records/" in page.text


def test_meeting_leave_rejected(tmp_path):
    """晚班会只支持旷课：勾选晚班会 + 请假时整单拒绝，不产生任何记录。"""
    client = make_client(tmp_path)
    import_roster(client)
    resp = add(client, "2023010101", 5, ["晚班会"], "leave")
    assert "晚班会只能登记旷课" in loc(resp)
    # 与普通节次混合提交同样整单拒绝（互斥校验先于请假校验）
    resp = add(client, "2023010101", 5, ["1-2", "晚班会"], "leave")
    assert "晚班会不能与其他节次同时登记" in loc(resp)
    page = client.get("/student/2023010101")
    assert "暂无缺勤记录" in page.text


def test_meeting_record_cannot_change_to_leave(tmp_path):
    """服务端同样拒绝把晚班会记录改为请假。"""
    import re

    client = make_client(tmp_path)
    import_roster(client)
    add(client, "2023010101", 5, ["晚班会"], "absent")
    page = client.get("/student/2023010101")
    assert re.search(r"/records/\d+/type", page.text) is None  # 页面无改类型按钮
    rid = client.app.state.conn.execute(
        "SELECT id FROM absence_records").fetchone()["id"]
    resp = client.post(f"/records/{rid}/type",
                       data={"student_id": "2023010101", "rtype": "leave"},
                       follow_redirects=False)
    assert "晚班会只能是旷课" in loc(resp)
    page2 = client.get("/student/2023010101", params={"week": 5})
    assert "旷课 <b class=\"absent\">2 学时</b>" in page2.text
    assert "请假 <b class=\"leave\">0 学时</b>" in page2.text


def test_export_meeting_only_in_remark(tmp_path):
    """导出报表：晚班会计入旷课合计，但明细列不显示，只在备注写“晚班会未到”。"""
    client = make_client(tmp_path)
    import_roster(client)
    add(client, "2023010101", 5, ["1-2"], "absent", weekday="星期一")
    add(client, "2023010101", 5, ["晚班会"], "absent", weekday="星期日")
    resp = client.get("/export", params={"week": 5})
    assert resp.status_code == 200
    wb = load_workbook(io.BytesIO(resp.content))
    rows = list(wb.active.iter_rows(values_only=True))
    row = {r[1]: r for r in rows[1:]}["2023010101"]
    assert row[4] == 4                          # 晚班会仍计入旷课合计
    assert row[5] is None                       # 请假为 0 → 留空
    assert row[6] == "星期一：1-2（旷）"          # 明细列不含晚班会
    assert row[7] == "晚班会未到"                 # 晚班会只出现在备注列
    wb.close()


def test_export_meeting_only_student(tmp_path):
    """只有晚班会缺勤的学生也出现在报表中，明细留空、备注有说明。"""
    client = make_client(tmp_path)
    import_roster(client)
    add(client, "2023010102", 5, ["晚班会"], "absent", weekday="星期日")
    resp = client.get("/export", params={"week": 5})
    wb = load_workbook(io.BytesIO(resp.content))
    rows = list(wb.active.iter_rows(values_only=True))
    row = {r[1]: r for r in rows[1:]}["2023010102"]
    assert row[4] == 2                          # 晚班会计 2 学时旷课
    assert row[5] is None
    assert row[6] in ("", None)                 # 课时明细不含晚班会
    assert row[7] == "晚班会未到"
    wb.close()


def test_export_meeting_remark_with_weeks(tmp_path):
    """全学期导出时备注带周次，晚班会不出现在明细列。"""
    client = make_client(tmp_path)
    import_roster(client)
    add(client, "2023010101", 5, ["1-2"], "absent", weekday="星期一")
    add(client, "2023010101", 5, ["晚班会"], "absent", weekday="星期日")
    add(client, "2023010101", 7, ["晚班会"], "absent", weekday="星期日")
    resp = client.get("/export")
    wb = load_workbook(io.BytesIO(resp.content))
    rows = list(wb.active.iter_rows(values_only=True))
    row = {r[1]: r for r in rows[1:]}["2023010101"]
    assert row[4] == 6                          # 2 + 2 + 2
    assert row[6] == "第5周 星期一：1-2（旷）"    # 晚班会不在明细
    assert row[7] == "晚班会未到（第5、7周）"
    wb.close()


def test_update_record_type(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    add(client, "2023010101", 5, ["1-2"], "leave")
    page = client.get("/student/2023010101")
    # 找到记录 id：通过再次登记前先解析
    import re
    m = re.search(r"/records/(\d+)/type", page.text)
    assert m, "未找到类型修改按钮"
    rid = m.group(1)
    resp = client.post(f"/records/{rid}/type",
                       data={"student_id": "2023010101", "rtype": "absent"},
                       follow_redirects=False)
    assert "类型已更新" in loc(resp)
    page2 = client.get("/student/2023010101", params={"week": 5})
    assert "请假 <b class=\"leave\">0 学时</b>" in page2.text
    assert "旷课 <b class=\"absent\">2 学时</b>" in page2.text


def test_delete_record(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    add(client, "2023010101", 5, ["1-2"], "leave")
    page = client.get("/student/2023010101")
    import re
    m = re.search(r"/records/(\d+)/delete", page.text)
    assert m
    resp = client.post(f"/records/{m.group(1)}/delete",
                       data={"student_id": "2023010101"}, follow_redirects=False)
    assert "记录已删除" in loc(resp)
    page2 = client.get("/student/2023010101")
    assert "暂无缺勤记录" in page2.text


# ---------- 个人信息修改 ----------

def edit_student(client, sid, name=None, new_sid=None, major=None,
                 cls=None, grade=None):
    """以默认值提交信息表单，字段为 None 时取原值附近的安全默认。"""
    data = {"name": name if name is not None else "张三",
            "student_id": new_sid if new_sid is not None else sid,
            "major": major if major is not None else "计算机",
            "class_name": cls if cls is not None else "2班",
            "grade": grade if grade is not None else "2023"}
    return client.post(f"/student/{sid}/update", data=data, follow_redirects=False)


def test_update_student_profile(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    resp = edit_student(client, "2023010101", name="张三丰",
                        major="软件工程", cls="3班", grade="2024")
    assert resp.status_code == 303
    assert loc(resp).split("?")[0] == "/student/2023010101"
    assert "个人信息已更新" in loc(resp)
    page = client.get("/student/2023010101")
    assert 'value="张三丰"' in page.text          # 表单回显新值
    assert 'value="软件工程"' in page.text
    assert "张三丰" in page.text
    home = client.get("/")                        # 首页名单同步更新
    assert "张三丰" in home.text and "软件工程" in home.text


def test_update_student_id_migrates_records(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    add(client, "2023010101", 5, ["1-2"], "absent")
    resp = edit_student(client, "2023010101", new_sid="2023010999")
    assert loc(resp).split("?")[0] == "/student/2023010999"
    assert "个人信息已更新" in loc(resp)
    # 旧学号已不可访问
    old = client.get("/student/2023010101", follow_redirects=False)
    assert "该学生不存在" in loc(old)
    # 缺勤记录随学号迁移，统计不丢
    page = client.get("/student/2023010999", params={"week": 5})
    assert "旷课 <b class=\"absent\">2 学时</b>" in page.text
    assert "<td>1-2</td>" in page.text
    # 新学号可被检索到
    resp = client.get("/search", params={"q": "2023010999"}, follow_redirects=False)
    assert loc(resp) == "/student/2023010999"


def test_update_student_duplicate_id_rejected(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    resp = edit_student(client, "2023010102", new_sid="2023010101")
    assert "学号已存在：2023010101" in loc(resp)
    # 两人均保持原样
    assert client.get("/student/2023010102").status_code == 200
    page = client.get("/student/2023010101")
    assert 'value="张三"' in page.text


def test_update_student_empty_required_fields_rejected(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    resp = edit_student(client, "2023010101", name="   ")
    assert "姓名不能为空" in loc(resp)
    resp = edit_student(client, "2023010101", new_sid="  ")
    assert "学号不能为空" in loc(resp)
    page = client.get("/student/2023010101")      # 数据未被破坏
    assert 'value="张三"' in page.text


def test_update_student_not_found(tmp_path):
    client = make_client(tmp_path)
    resp = edit_student(client, "999")
    assert "该学生不存在" in loc(resp)


def test_update_requires_login(tmp_path):
    client = make_client(tmp_path, login=False)
    resp = client.post("/student/2023010101/update",
                       data={"name": "张三", "student_id": "2023010101"},
                       follow_redirects=False)
    assert resp.status_code == 303
    assert resp.headers["location"] == "/login"


# ---------- 导出 ----------

def test_export_report(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    add(client, "2023010101", 5, ["1-2", "3-4"], "leave")
    add(client, "2023010101", 5, ["5-6"], "absent")
    add(client, "2023010102", 5, ["11-12"], "absent")
    resp = client.get("/export")
    assert resp.status_code == 200
    assert "spreadsheetml" in resp.headers["content-type"]
    assert "attachment" in resp.headers["content-disposition"]

    wb = load_workbook(io.BytesIO(resp.content))
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    header = rows[0]
    assert list(header) == ["序号", "学号", "姓名", "班级", "旷课（合计）",
                            "请假（合计）", "课时（缺勤记录）", "备注"]

    by_sid = {r[1]: r for r in rows[1:]}
    zhang = by_sid["2023010101"]
    assert zhang[0] == 1
    assert zhang[3] == "计算机232"          # 专业+年级后两位+班级号
    assert zhang[4] == 2 and zhang[5] == 4  # 旷课 2 学时、请假 4 学时
    # 全学期导出时明细带“第N周 ”前缀
    assert zhang[6] == "第5周 星期一：1-2（假），3-4（假），5-6（旷）"
    assert zhang[7] in ("", None)           # 备注留空
    li = by_sid["2023010102"]
    assert li[4] == 2                      # 旷课 2 学时
    assert li[5] is None                   # 请假合计为 0 → 单元格留空
    assert li[6] == "第5周 星期一：11-12（旷）"
    # 无缺勤记录的学生不出现在报表中
    assert "2023010201" not in by_sid
    wb.close()


def test_export_specific_week(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    add(client, "2023010101", 5, ["1-2"], "leave", weekday="星期五")
    add(client, "2023010101", 5, ["5-6"], "absent", weekday="星期三")
    add(client, "2023010101", 7, ["3-4"], "absent")    # 同一人第7周也有
    add(client, "2023010102", 7, ["1-2"], "absent")    # 另一人只有第7周
    resp = client.get("/export", params={"week": 5})
    assert resp.status_code == 200
    wb = load_workbook(io.BytesIO(resp.content))
    rows = list(wb.active.iter_rows(values_only=True))
    header = rows[0]
    assert list(header) == ["序号", "学号", "姓名", "班级", "旷课（合计）",
                            "请假（合计）", "课时（缺勤记录）", "备注"]
    by_sid = {r[1]: r for r in rows[1:]}
    assert list(by_sid.keys()) == ["2023010101"]       # 只含该周有记录的学生
    row = by_sid["2023010101"]
    assert row[4] == 2 and row[5] == 2                 # 旷课 2 学时、请假 2 学时
    # 指定周次时明细不带周次前缀，星期之间两个空格分隔
    assert row[6] == "星期三：5-6（旷）  星期五：1-2（假）"
    wb.close()


def test_export_detail_same_day_multiple(tmp_path):
    """同一天内多次缺勤用“，”连接节次。"""
    client = make_client(tmp_path)
    import_roster(client)
    add(client, "2023010101", 5, ["5-6"], "leave", weekday="星期一")
    add(client, "2023010101", 5, ["9-10"], "absent", weekday="星期一")
    add(client, "2023010101", 5, ["1-2"], "absent", weekday="星期二")
    resp = client.get("/export", params={"week": 5})
    wb = load_workbook(io.BytesIO(resp.content))
    rows = list(wb.active.iter_rows(values_only=True))
    detail = {r[1]: r for r in rows[1:]}["2023010101"][6]
    assert detail == "星期一：5-6（假），9-10（旷）  星期二：1-2（旷）"
    wb.close()


def test_export_class_label_format(tmp_path):
    """班级列 = 专业 + 年级后两位 + 班级号，如 软件工程（中外合作办学）241。"""
    client = make_client(tmp_path)
    import_roster(client, [HEADER,
                           ["王五", "2024010101", "软件工程（中外合作办学）", "1班", "2024"]])
    add(client, "2024010101", 5, ["1-2"], "absent")
    resp = client.get("/export", params={"week": 5})
    wb = load_workbook(io.BytesIO(resp.content))
    rows = list(wb.active.iter_rows(values_only=True))
    assert rows[1][3] == "软件工程（中外合作办学）241"
    wb.close()


def test_export_class_label_no_duplicate_grade(tmp_path):
    """班级列本身已含年级（如262）时不再重复拼接，输出 计算机科学与技术262。"""
    client = make_client(tmp_path)
    import_roster(client, [HEADER,
                           ["赵六", "2026010101", "计算机科学与技术", "262", "2026"]])
    add(client, "2026010101", 5, ["1-2"], "absent")
    resp = client.get("/export", params={"week": 5})
    wb = load_workbook(io.BytesIO(resp.content))
    rows = list(wb.active.iter_rows(values_only=True))
    assert rows[1][3] == "计算机科学与技术262"
    wb.close()


def test_export_sort_order(tmp_path):
    """年级升序（2024→2026），年级内专业顺序：计科-软工-网工-智科-中外，专业内按班号。"""
    client = make_client(tmp_path)
    roster = [HEADER,
              ["张三", "2026010101", "网络工程", "262", "2026"],
              ["李四", "2024010101", "软件工程", "241", "2024"],
              ["王五", "2026010102", "计算机科学与技术", "261", "2026"],
              ["赵六", "2025010101", "智能科学与技术", "251", "2025"],
              ["钱七", "2026010103", "软件工程（中外合作办学）", "263", "2026"],
              ["孙八", "2026010104", "计算机科学与技术", "262", "2026"],
              ["周九", "2024010102", "计算机科学与技术", "241", "2024"]]
    import_roster(client, roster)
    for sid in [r[1] for r in roster[1:]]:
        add(client, sid, 5, ["1-2"], "absent")
    resp = client.get("/export", params={"week": 5})
    wb = load_workbook(io.BytesIO(resp.content))
    rows = list(wb.active.iter_rows(values_only=True))
    order = [r[1] for r in rows[1:]]
    assert order == ["2024010102",   # 2024 计科
                     "2024010101",   # 2024 软工
                     "2025010101",   # 2025 智科
                     "2026010102",   # 2026 计科261
                     "2026010104",   # 2026 计科262
                     "2026010101",   # 2026 网工
                     "2026010103"]   # 2026 中外
    # 序号列按排序结果1..7
    assert [r[0] for r in rows[1:]] == list(range(1, 8))
    wb.close()


def test_same_period_different_weekday_allowed(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    r1 = add(client, "2023010101", 5, ["1-2"], "leave", weekday="星期一")
    r2 = add(client, "2023010101", 5, ["1-2"], "absent", weekday="星期五")
    assert "登记成功 1 条" in loc(r1)
    assert "登记成功 1 条" in loc(r2)   # 不同星期的同节次可分别登记
    page = client.get("/student/2023010101", params={"week": 5})
    assert "请假 <b class=\"leave\">2 学时</b>" in page.text
    assert "旷课 <b class=\"absent\">2 学时</b>" in page.text


def test_invalid_weekday_rejected(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    resp = add(client, "2023010101", 5, ["1-2"], "leave", weekday="星期八")
    assert "星期必须是星期一至星期日" in loc(resp)


def test_student_page_shows_weekday(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    add(client, "2023010101", 5, ["1-2"], "leave", weekday="星期五")
    page = client.get("/student/2023010101")
    assert 'name="weekday"' in page.text          # 登记表单有星期选择
    assert "<td>星期五</td>" in page.text         # 记录列表展示星期


def test_db_migration_adds_weekday(tmp_path):
    """旧版数据库（无 weekday 列）升级后历史记录保留。"""
    import sqlite3

    from app import db as dbmod
    path = tmp_path / "old.db"
    conn = sqlite3.connect(str(path))
    conn.executescript(
        "CREATE TABLE absence_records ("
        " id INTEGER PRIMARY KEY AUTOINCREMENT, student_id TEXT NOT NULL,"
        " week INTEGER NOT NULL, period TEXT NOT NULL,"
        " type TEXT NOT NULL CHECK (type IN ('absent','leave')),"
        " note TEXT, created_at TEXT NOT NULL,"
        " UNIQUE (student_id, week, period));"
        " INSERT INTO absence_records (student_id, week, period, type, note, created_at)"
        " VALUES ('2023010101', 3, '1-2', 'leave', '', '2026-01-01 00:00:00');")
    conn.commit()
    conn.close()

    conn2 = dbmod.connect(path)
    dbmod.init(conn2)
    rows = conn2.execute("SELECT * FROM absence_records").fetchall()
    assert len(rows) == 1
    assert rows[0]["weekday"] == ""
    assert rows[0]["period"] == "1-2"
    conn2.close()


def test_export_week_without_records(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    add(client, "2023010101", 5, ["1-2"], "leave")
    resp = client.get("/export", params={"week": 9})
    assert resp.status_code == 200
    wb = load_workbook(io.BytesIO(resp.content))
    rows = list(wb.active.iter_rows(values_only=True))
    assert len(rows) == 1          # 只有表头，无学生
    wb.close()


def test_index_shows_export_weeks(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    add(client, "2023010101", 5, ["1-2"], "leave")
    home = client.get("/")
    assert 'value="5">第 5 周' in home.text
    assert "仅导出有缺勤记录的学生" in home.text


def test_export_empty_roster(tmp_path):
    client = make_client(tmp_path)
    resp = client.get("/export")
    assert resp.status_code == 200


# ---------- 学生名单弹窗与信息表导出 ----------

def test_roster_is_shown_in_modal(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    home = client.get("/")

    # 名单放在默认隐藏的 dialog 中，由“学生名单”菜单触发
    assert '<dialog id="roster-dialog"' in home.text
    assert 'href="/#roster"' in home.text
    assert "data-open-roster" in home.text
    assert "张三" in home.text              # 弹窗内容已渲染，但默认不显示

    # 弹窗内有导出学生信息表入口
    assert 'href="/students/export"' in home.text
    assert "导出学生信息表" in home.text


def test_roster_modal_has_search(tmp_path):
    client = make_client(tmp_path)
    import_roster(client)
    home = client.get("/")

    assert 'id="roster-search"' in home.text
    assert 'id="roster-search-hint"' in home.text
    assert 'id="roster-table"' in home.text
    assert 'id="roster-empty"' in home.text
    assert "输入姓名、学号、专业或班级筛选" in home.text
    assert 'data-search="2023010101 张三 计算机 2班 2023"' in home.text


def test_students_export_with_extra_columns(tmp_path):
    client = make_client(tmp_path)
    header = HEADER + ["联系电话"]
    roster = [
        header,
        ["张三", "2023010101", "计算机", "2班", "2023", "13800000001"],
        ["李四", "2023010102", "软件", "1班", "2023", ""],
        ["王五", "2024010101", "网络", "2班", "2024", "13800000003"],
    ]
    import_roster(client, roster)

    resp = client.get("/students/export")
    assert resp.status_code == 200
    assert "spreadsheetml" in resp.headers["content-type"]
    assert "attachment" in resp.headers["content-disposition"]

    wb = load_workbook(io.BytesIO(resp.content))
    ws = wb.active
    assert ws.title == "学生名单"
    rows = list(ws.iter_rows(values_only=True))
    assert list(rows[0]) == ["学号", "姓名", "专业", "班级", "年级", "联系电话"]

    by_sid = {r[0]: r for r in rows[1:]}
    assert by_sid["2023010101"][1] == "张三"
    assert by_sid["2023010101"][5] == "13800000001"
    assert by_sid["2023010102"][5] in ("", None)
    assert by_sid["2024010101"][5] == "13800000003"
    wb.close()


def test_students_export_empty_roster(tmp_path):
    client = make_client(tmp_path)
    resp = client.get("/students/export")
    assert resp.status_code == 200
    wb = load_workbook(io.BytesIO(resp.content))
    rows = list(wb.active.iter_rows(values_only=True))
    assert list(rows[0]) == ["学号", "姓名", "专业", "班级", "年级"]
    assert len(rows) == 1
    wb.close()
