# -*- coding: utf-8 -*-
"""本地自测：不起平台、不连数据库，验证插件是否合格。

用法：
    python 自测.py

做的事：
  · 用假 auth / 假数据库顶替平台，把 views.py 挂到一个临时 Flask 上；
  · 现造一份「研发费月分摊表」（2 个月 × 2 个项目 × 2 个人），走完整链路：
    页面渲染 → 保存设置 → 上传解析 → 项目列表导入 → 生成辅助账 → 校验 xlsx；
  · 顺带验证「A 保存的设置 B 看不到」。

任何 FAIL 都会让退出码非 0。
"""
from __future__ import annotations

import io
import os
import sys
import types
from datetime import datetime

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

FAIL = []


# ---------------------------------------------------------------------------
# 假数据库
# ---------------------------------------------------------------------------
class FakeDB:
    def __init__(self):
        self.rows = {}

    def cursor(self):
        return FakeCursor(self)

    def commit(self):
        pass

    def rollback(self):
        pass

    def close(self):
        pass


class FakeCursor:
    def __init__(self, db):
        self.db = db
        self._one = None

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        return False

    def execute(self, sql, args=None):
        s = " ".join(str(sql).split())
        low = s.lower()
        self._one = None
        if low.startswith("create table"):
            return
        if low.startswith("select cfg_json"):
            uid = int(args[0])
            if uid in self.db.rows:
                self._one = {"cfg_json": self.db.rows[uid]["json"]}
            return
        if low.startswith("select updated_at"):
            uid = int(args[0])
            if uid in self.db.rows:
                self._one = {"updated_at": self.db.rows[uid]["updated_at"]}
            return
        if low.startswith("insert into"):
            self.db.rows[int(args[0])] = {"json": args[1], "updated_at": args[2] or datetime.now()}
            return
        if low.startswith("delete from"):
            self.db.rows.pop(int(args[0]), None)
            return
        raise AssertionError("假数据库不认这条 SQL：%s" % s[:80])

    def fetchone(self):
        return self._one

    def fetchall(self):
        return []

    def close(self):
        pass


FAKE_DB = FakeDB()
CURRENT = {"u": {"id": 1001, "name": "测试甲"}}


def _make_auth():
    from functools import wraps
    from flask import jsonify, session

    mod = types.ModuleType("auth")
    mod.get_db = lambda: FAKE_DB
    mod.current_user = lambda: CURRENT["u"]

    def login_required(f):
        @wraps(f)
        def wrapped(*a, **kw):
            if not session.get("uid"):
                return jsonify({"ok": False, "msg": "请先登录"}), 401
            return f(*a, **kw)
        return wraps(f)(wrapped)

    mod.login_required = login_required
    mod.admin_required = login_required
    mod._core = lambda: sys.modules["__main__"]
    return mod


sys.modules["auth"] = _make_auth()


def release_db():
    """真平台是 app.release_db()；自测里什么都不做。"""


setattr(sys.modules["__main__"], "release_db", release_db)


def check(name, cond, extra=""):
    print(("  [OK]   " if cond else "  [FAIL] ") + name + ("" if cond else "  -> %s" % (extra,)))
    if not cond:
        FAIL.append(name)


# ---------------------------------------------------------------------------
# 造一份分摊表（结构与「总表.xlsx」一致：表头在第 2~4 行，数据从第 5 行）
# ---------------------------------------------------------------------------
COLS = {
    "month": 1, "no": 2, "name": 3, "dept": 4,
    "wage": 5, "pension": 6, "unemp": 7, "injury": 8, "medical": 9,
    "housing": 10, "annuity": 11, "supp": 12,
    "days": 13, "hpd": 14, "std": 15, "total": 16,
}
# 项目代号 → (工时列, 占比列, 工资列, 养老列, 公积金列, 年金列)
PROJ = {"RD06": (17, 19, 21, 24, 30, 33), "RD07": (18, 20, 22, 25, 31, 34)}


def make_allocation() -> io.BytesIO:
    from openpyxl import Workbook

    wb = Workbook()
    wb.remove(wb.active)
    for month in (1, 2):
        ws = wb.create_sheet("%d月分摊" % month)
        ws["A1"] = "研发费用分摊表结构"
        h1 = {"A": "研发月份", "B": "工号", "C": "姓名", "D": "部门", "E": "应发工资",
              "F": "公司部分保险费", "J": "公积金", "K": "企业年金", "L": "补充医疗保险",
              "M": "标准工时", "P": "参与研发工时合计", "Q": "研发工时", "S": "研发占比",
              "U": "工资研发金额", "W": "保险研发金额", "AD": "公积金研发金额", "AF": "其他费用"}
        for col, val in h1.items():
            ws["%s2" % col] = val
        h2 = {"F": "基本养老", "G": "失业", "H": "工伤", "I": "基本医疗",
              "M": "标准工作天数", "N": "每天工作小时", "O": "标准工时总额",
              "Q": "RD06", "R": "RD07", "S": "RD06", "T": "RD07",
              "U": "RD06", "V": "RD07", "W": "养老", "Y": "失业", "AA": "工伤",
              "AC": "基本医疗", "AD": "RD06", "AE": "RD07",
              "AF": "企业年金", "AH": "补充医疗保险"}
        for col, val in h2.items():
            ws["%s3" % col] = val
        h3 = {"W": "RD06", "X": "RD07", "Y": "RD06", "Z": "RD07", "AA": "RD06", "AB": "RD07",
              "AC": "RD06", "AD": "RD07", "AF_": "", "AH": "RD06", "AI": "RD07"}
        for col, val in h3.items():
            if col.endswith("_"):
                continue
            ws["%s4" % col] = val
        ws["AF4"] = "RD06"
        ws["AG4"] = "RD07"

        # 两个项目 × 企业年金：AF/AG 是 RD06/RD07，补充医疗 AH/AI
        rows = [("张三", 9000, 48, 24), ("李四", 6000, 32, 16)]
        for i, (nm, wage, h6, h7) in enumerate(rows):
            r = 5 + i
            ws.cell(r, 1, "2023-%02d" % month)
            ws.cell(r, 2, i + 1)
            ws.cell(r, 3, nm)
            ws.cell(r, 4, "技术研发部")
            ws.cell(r, 5, wage)
            ws.cell(r, 6, 700)
            ws.cell(r, 7, 22)
            ws.cell(r, 8, 9)
            ws.cell(r, 9, 450)
            ws.cell(r, 10, 200)
            ws.cell(r, 11, 0)
            ws.cell(r, 12, 0)
            ws.cell(r, 13, 20)
            ws.cell(r, 14, 8)
            ws.cell(r, 15, 160)
            ws.cell(r, 16, h6 + h7)
            ws.cell(r, 17, h6)
            ws.cell(r, 18, h7)
            r6, r7 = h6 / 160.0, h7 / 160.0
            ws.cell(r, 19, r6)
            ws.cell(r, 20, r7)
            ws.cell(r, 21, round(wage * r6, 2))
            ws.cell(r, 22, round(wage * r7, 2))
            for k, (c6, c7) in enumerate([(24, 25), (26, 27), (28, 29), (30, 31)]):
                base = [700, 22, 9, 450][k]
                ws.cell(r, c6, round(base * r6, 2))
                ws.cell(r, c7, round(base * r7, 2))
            ws.cell(r, 33, round(200 * r6, 2))
            ws.cell(r, 34, round(200 * r7, 2))

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    bio.name = "测试分摊表.xlsx"
    return bio


def make_equipment() -> io.BytesIO:
    """造一份设备表（表头 1~2 行、数据从第 4 行、合计行），两个项目各分摊折旧。"""
    from openpyxl import Workbook

    wb = Workbook()
    wb.remove(wb.active)
    for month in (1, 2):
        ws = wb.create_sheet("%d月分摊" % month)
        h1 = {"A": "研发使用月份", "B": "设备编号", "C": "设备名称", "D": "部门", "E": "月折旧",
              "M": "标准工时", "P": "研发工时合计", "Q": "研发工时", "T": "研发占比",
              "W": "折旧分摊研发金额"}
        for col, val in h1.items():
            ws["%s1" % col] = val
        h2 = {"M": "标准工作天数", "N": "每天工作小时", "O": "月标准工时总额",
              "Q": "RD06", "R": "RD07", "T": "RD06", "U": "RD07", "W": "RD06", "X": "RD07"}
        for col, val in h2.items():
            ws["%s2" % col] = val
        ws["A4"] = "2023-%02d" % month
        ws["B4"] = "001100000001"
        ws["C4"] = "国产重型G50燃机"
        ws["D4"] = "固定资产-设备"
        ws["E4"] = 10000
        ws["M4"] = 365
        ws["N4"] = 24
        ws["O4"] = 200
        ws["P4"] = 100
        ws["Q4"] = 60
        ws["R4"] = 40
        ws["T4"] = 0.3
        ws["U4"] = 0.2
        ws["W4"] = 3000
        ws["X4"] = 2000
        ws["A5"] = "合计"
        ws["E5"] = 10000
        ws["W5"] = 3000
        ws["X5"] = 2000

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    bio.name = "测试设备表.xlsx"
    return bio


def make_project_list() -> io.BytesIO:
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.append(["研发项目管理列表"])
    ws.append(["纳税人识别号", "项目编号", "项目名称", "立项日期"])
    ws.append(["91150000XXX", "RD06", "装配式建筑节能环保绿色外墙保温板", "2023-01-01"])
    ws.append(["91150000XXX", "RD07", "泡沫混凝土保温板成型模具", "2023-01-01"])
    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    bio.name = "项目管理列表.xlsx"
    return bio


_MIN_BASE = """<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8">
<title>{% block title %}小工具{% endblock %}</title></head><body>
<div class="pl-wrap">{% block body %}{% endblock %}</div>
{% block script %}{% endblock %}</body></html>"""


def _template_loader():
    import tempfile

    from jinja2 import ChoiceLoader, FileSystemLoader

    dirs = [os.path.join(HERE, "templates")]
    platform_tpl = os.path.join(os.path.dirname(os.path.dirname(HERE)), "templates")
    if os.path.isfile(os.path.join(platform_tpl, "plugin_base.html")):
        dirs.append(platform_tpl)
    else:
        tmp = tempfile.mkdtemp(prefix="plugin_base_")
        with open(os.path.join(tmp, "plugin_base.html"), "w", encoding="utf-8") as f:
            f.write(_MIN_BASE)
        dirs.append(tmp)
        print("（没找到平台的 plugin_base.html，用最小模板代替）")
    return ChoiceLoader([FileSystemLoader(d) for d in dirs])


def main() -> int:
    try:
        from flask import Flask
        import views
    except Exception as e:  # noqa: BLE001
        print("导入失败：%s: %s" % (type(e).__name__, e))
        print("先确认依赖：pip install flask openpyxl")
        return 2

    app = Flask(__name__, template_folder=os.path.join(HERE, "templates"))
    app.secret_key = "selftest"
    app.jinja_loader = _template_loader()
    app.register_blueprint(views.bp)
    P = views.URL_PREFIX
    c = app.test_client()

    A = {"id": 1001, "name": "测试甲"}
    B = {"id": 1002, "name": "测试乙"}
    with c.session_transaction() as s:
        s["uid"] = A["id"]
    CURRENT["u"] = A

    print("\n[1] 页面渲染")
    r = c.get(P + "/")
    html = r.data.decode("utf-8", "replace")
    check("首页 200", r.status_code == 200, r.status_code)
    check("用了本插件的页面", "rdl-app" in html and "rdlProjTable" in html, html[:200])
    check("显示当前账号", "测试甲" in html)
    check("费用项来自 core.ledger.COST_ITEMS", "养老保险" in html and "补充医疗保险" in html)
    check("没有 Jinja 残留", "{%" not in html and "{{" not in html)

    print("\n[2] 设置按账号保存")
    d = c.get(P + "/api/config").get_json()
    check("首次进入没有记录", d.get("_saved") is False, d.get("_saved"))
    check("默认医疗保险归人员人工费用", (d.get("ledger_map") or {}).get("medical") == "人员人工费用",
          d.get("ledger_map"))
    check("默认补充医疗归其他相关费用",
          (d.get("ledger_map") or {}).get("supp_medical") == "其他相关费用", d.get("ledger_map"))
    r = c.post(P + "/api/config", json={"cfg": {"schema": 4, "voucher_kind": "记-",
                                                "keep_empty": False,
                                                "ledger_map": {"medical": "其他相关费用"}}})
    d = r.get_json()
    check("保存成功", d.get("ok") is True, d)
    d = c.get(P + "/api/config").get_json()
    check("本人读回设置", d.get("voucher_kind") == "记-" and d.get("keep_empty") is False, d.get("voucher_kind"))
    check("归集列可改（医疗改成其他相关费用）",
          (d.get("ledger_map") or {}).get("medical") == "其他相关费用", d.get("ledger_map"))

    with c.session_transaction() as s:
        s["uid"] = B["id"]
    CURRENT["u"] = B
    d = c.get(P + "/api/config").get_json()
    check("别人看不到 A 的设置", d.get("_saved") is False and d.get("voucher_kind") == "记字", d.get("voucher_kind"))

    with c.session_transaction() as s:
        s["uid"] = A["id"]
    CURRENT["u"] = A

    print("\n[2b] 旧配置迁移")
    # 旧配置（无 schema）里故意存成「单表 + 要核对页」，应被忽略，回到默认（每项目一个表 + 无核对页）
    c.post(P + "/api/config", json={"cfg": {"split_sheets": False, "include_check_sheet": True}})
    eff = views._effective_cfg(A["id"])
    check("旧配置里的分表/核对页不再生效",
          eff.get("split_sheets") is True and eff.get("include_check_sheet") is False, eff)
    c.post(P + "/api/config", json={"cfg": {"split_sheets": True, "include_check_sheet": True,
                                            "ledger_map": {"medical": "其他相关费用"},
                                            "schema": 4}})
    eff = views._effective_cfg(A["id"])
    check("新配置（schema>=4）里的开关与归集照常生效",
          eff.get("split_sheets") is True and eff.get("include_check_sheet") is True and
          (eff.get("ledger_map") or {}).get("medical") == "其他相关费用", eff)
    c.post(P + "/api/config/reset", json={})

    print("\n[3] 上传解析")
    r = c.post(P + "/api/preview",
               data={"labor": (make_allocation(), "分摊表-人工.xlsx"),
                     "equip": (make_equipment(), "分摊表-设备.xlsx")},
               content_type="multipart/form-data")
    d = r.get_json()
    check("解析 200", r.status_code == 200, d)
    check("识别 2 个项目", d.get("codes") == ["RD06", "RD07"], d.get("codes"))
    check("识别 2 个月", d.get("months") == ["2023-01", "2023-02"], d.get("months"))
    check("返回预览矩阵", len(d.get("matrix") or []) == 2, d.get("matrix"))
    check("有合计金额", (d.get("grand_total") or 0) > 0, d.get("grand_total"))
    check("折旧金额已并入", round(d.get("dep_grand") or 0, 2) == 10000.0, d.get("dep_grand"))
    check("人工金额单独统计", (d.get("labor_grand") or 0) > 0, d.get("labor_grand"))
    check("设备记录数 2", d.get("devices") == 2, d.get("devices"))
    sid = d.get("sid")
    check("返回会话标识", bool(sid))

    r = c.post(P + "/api/preview", data={"file": (make_project_list(), "p.xlsx")},
               content_type="application/json")
    check("非 Excel 请求体被拒", r.status_code in (400, 415), r.status_code)

    r2 = c.post(P + "/api/preview", data={"labor": (make_allocation(), "分摊表-人工.xlsx")},
                content_type="multipart/form-data")
    d2 = r2.get_json()
    check("不传设备表时折旧为 0 且提示", (d2.get("dep_grand") or 0) == 0 and
          any("设备表" in w for w in (d2.get("warnings") or [])), d2.get("warnings"))

    r = c.post(P + "/api/projects", data={"file": (make_project_list(), "项目管理列表.xlsx")},
               content_type="multipart/form-data")
    d = r.get_json()
    check("项目列表读取", d.get("ok") and d.get("count") == 2, d)

    print("\n[4] 生成辅助账")
    cfg = {"schema": 4, "voucher_kind": "记字", "ratio_mode": "auto", "include_check_sheet": True,
           "split_sheets": True, "keep_empty": True,
           "ledger_map": {"medical": "其他相关费用", "annuity": "其他相关费用",
                          "supp_medical": "其他相关费用"},
           "projects": [{"rd": "RD06", "code": "RD06", "name": "项目甲", "status": "进行中", "etype": "费用化"},
                        {"rd": "RD07", "code": "RD07", "name": "项目乙", "status": "进行中", "etype": "费用化"}]}
    r = c.post(P + "/api/generate", json={"sid": sid, "cfg": cfg})
    check("生成 200", r.status_code == 200, r.data[:200])
    ok_xlsx, ok_dep, detail = False, False, ""
    try:
        from openpyxl import load_workbook
        wb = load_workbook(io.BytesIO(r.data), data_only=True)
        ok_xlsx = (wb.sheetnames[:2] == ["RD06", "RD07"] and "核对" in wb.sheetnames)
        ws = wb["RD06"]
        detail = (wb.sheetnames, ws["B2"].value, ws["E2"].value, ws.cell(6, 4).value)
        ok_xlsx = ok_xlsx and ws["B2"].value == "RD06" and ws["E2"].value == "项目甲"
        wage_row = next((r for r in range(1, ws.max_row + 1)
                         if str(ws.cell(r, 4).value or "").endswith("计提工资")), None)
        ok_xlsx = ok_xlsx and wage_row is not None and (ws.cell(wage_row, 7).value or 0) > 0
        ok_xlsx = ok_xlsx and any("合计金额" == str(ws.cell(r, 1).value)
                                  for r in range(1, ws.max_row + 1))
        # 折旧行：1月15日、摘要在工资之前、金额进 I 列（第 9 列）
        first_summary = ws.cell(6, 4).value
        dep_cell = ws.cell(6, 9).value
        ok_dep = (first_summary == "1月设备折旧费" and abs((dep_cell or 0) - 3000) < 0.01
                  and ws.cell(6, 1).value.day == 15)
        detail = (detail, first_summary, dep_cell)
    except Exception as e:  # noqa: BLE001
        detail = "%s: %s" % (type(e).__name__, e)
    check("xlsx 结构正确（分表 + 合计行 + 人员人工费用）", ok_xlsx, detail)
    check("折旧行写在最前且进「折旧费用」列", ok_dep, detail)
    check("响应头带工作表数", r.headers.get("X-Sheets") == "2", r.headers.get("X-Sheets"))

    print("\n[4b] 模板行位置不同（合计/签字下移 + 带示例数据）也不抄错")
    try:
        import datetime as _dt
        import shutil
        from openpyxl import load_workbook as _lw
        src_tpl = os.path.join(HERE, "rd_ledger_core", "assets", "template_2021.xlsx")
        shifted = os.path.join(HERE, "_tpl_shift_test.xlsx")
        shutil.copy(src_tpl, shifted)
        _wb = _lw(shifted)
        _ws = _wb.worksheets[0]
        _ws.insert_rows(6, 2)          # 合计/签字整体下移
        for _r in (6, 7):              # 塞两行 2025 年的示例数据
            _ws.cell(_r, 1, _dt.datetime(2025, 7, 15))
            _ws.cell(_r, 2, "记字")
            _ws.cell(_r, 3, 9664)
            _ws.cell(_r, 4, "7月计提工资")
            for _c in (5, 6, 7):
                _ws.cell(_r, _c, 27717.67)
        _wb.save(shifted)
        out2 = os.path.join(HERE, "_selftest_shift.xlsx")
        _res2 = views.ledger.parse_allocation(make_allocation(), views.ledger.Settings())
        views.ledger.write_ledger(_res2, views.cfgmod.to_settings(cfg), shifted, out2)
        _w2 = _lw(out2, data_only=True).worksheets[0]
        # 样表里的示例行特征：2025-07-15 / 号数 9664 / 摘要“7月计提工资”
        bad = [r for r in range(1, _w2.max_row + 1)
               if (getattr(_w2.cell(r, 1).value, "year", None) == 2025
                   or _w2.cell(r, 3).value == 9664
                   or str(_w2.cell(r, 4).value or "") == "7月计提工资")]
        tail_ok = (_w2.cell(_w2.max_row - 1, 1).value == "合计金额"
                   and str(_w2.cell(_w2.max_row, 1).value or "").startswith("会计主管"))
        check("不抄样表里的示例数据行", not bad, bad)
        check("合计行/签字行仍落在末尾", tail_ok,
              (_w2.cell(_w2.max_row - 1, 1).value, _w2.cell(_w2.max_row, 1).value))
        for _f in (shifted, out2):
            try:
                os.remove(_f)
            except OSError:
                pass
    except Exception as ex:  # noqa: BLE001
        check("模板行位置不同时不抄错行", False, "%s: %s" % (type(ex).__name__, ex))

    print("\n[5] 边界")
    r = c.post(P + "/api/generate", json={"sid": "not-exist", "cfg": cfg})
    check("会话失效返回 404", r.status_code == 404, r.status_code)
    r = c.post(P + "/api/preview", data={}, content_type="multipart/form-data")
    check("没传文件返回 400", r.status_code == 400, r.status_code)
    bad = io.BytesIO(b"not an excel")
    bad.name = "a.xls"
    r = c.post(P + "/api/preview", data={"file": (bad, "a.xls")}, content_type="multipart/form-data")
    check("旧版 .xls 被拒", r.status_code == 400, r.status_code)

    print("\n[6] 清除设置")
    r = c.post(P + "/api/config/reset", json={})
    check("清除成功", r.get_json().get("ok") is True)
    d = c.get(P + "/api/config").get_json()
    check("A 已回到默认", d.get("_saved") is False and d.get("voucher_kind") == "记字", d.get("voucher_kind"))

    print("\n结果：%d 项失败" % len(FAIL))
    if FAIL:
        for f in FAIL:
            print("   - " + f)
        return 1
    print("全部通过，可以打包了：python 打包.py")
    return 0


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:  # noqa: BLE001
        pass
    raise SystemExit(main())
