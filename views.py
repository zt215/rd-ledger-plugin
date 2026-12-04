# -*- coding: utf-8 -*-
"""插件蓝图：分摊表 → 研发支出辅助账（自定义页面形态）。

接口一览（前端一律用相对路径 fetch("api/xxx")）：
    GET  /                      页面
    GET  /api/config            读取本人保存的选项/对应关系
    POST /api/config            保存
    POST /api/config/reset      清除本人保存
    POST /api/preview           上传分摊表（可选：辅助账模板、项目列表）→ 解析预览
    POST /api/projects          单独上传「研发项目管理列表」→ {项目编号: 名称}
    POST /api/generate          按预览结果 + 当前设置生成辅助账 → 下载 xlsx

平台铁律：同进程、不开端口、不 import app、不写插件目录、
长任务拆请求（本插件一次生成即完成，无需拆分）。
"""
from __future__ import annotations

import io
import json
import os
import traceback
import threading
import time
from datetime import datetime
from typing import Any, Dict

from flask import Blueprint, jsonify, make_response, render_template, request, send_file

import rd_ledger_store as store
from auth import current_user, login_required

from rd_ledger_core import config as cfgmod
from rd_ledger_core import ledger

KEY = "rd_ledger"
URL_PREFIX = "/p/rd_ledger"

bp = Blueprint(KEY, __name__, url_prefix=URL_PREFIX, template_folder="templates")

MAX_SESSIONS = 30               # 内存里最多留几份解析结果
MAX_UPLOAD_MB = 40
ALLOWED_EXT = (".xlsx", ".xlsm")
DEFAULT_TPL = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "rd_ledger_core", "assets", "template_2021.xlsx")

@bp.errorhandler(Exception)
def _on_error(ex):  # pragma: no cover - 只在真平台出错时走到
    """本插件的异常：接口回 JSON、页面回可读的错误页，不再是一句 Internal Server Error。"""
    detail = traceback.format_exc()
    if request.path.startswith(URL_PREFIX + "/api/"):
        return jsonify({"error": "%s: %s" % (type(ex).__name__, ex),
                        "detail": detail[-1500:]}), 500
    return (
        "<!DOCTYPE html><meta charset='utf-8'>"
        "<div style='font:13px/1.7 Microsoft YaHei;padding:16px;color:#1f2328'>"
        "<h3 style='margin:0 0 8px;color:#c0392b'>插件出错：%s</h3>"
        "<p>%s</p>"
        "<pre style='background:#fafbfc;border:1px solid #dfe2e6;padding:10px;"
        "white-space:pre-wrap;font-size:12px'>%s</pre></div>"
    ) % (type(ex).__name__, str(ex).replace("<", "&lt;"),
         detail.replace("<", "&lt;")[-2500:]), 500


_CACHE_LOCK = threading.Lock()
_CACHE: Dict[str, Dict[str, Any]] = {}
_META: Dict[str, Any] = {}


def _meta() -> Dict[str, Any]:
    global _META
    if not _META:
        try:
            with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "plugin.json"),
                      "r", encoding="utf-8-sig") as f:
                _META = json.load(f) or {}
        except (OSError, ValueError):
            _META = {}
    return _META


def _uid() -> int:
    try:
        u = current_user() or {}
        return int(u.get("id") or 0)
    except Exception:  # noqa: BLE001
        return 0


def _mine(uid: int) -> Dict[str, Any]:
    return store.load(uid) or {}


def _effective_cfg(uid: int, data: Any = None) -> Dict[str, Any]:
    cfg = cfgmod.apply_overrides(cfgmod.server_defaults(), _mine(uid))
    cfg = cfgmod.apply_overrides(cfg, data)
    return cfg


def _public_cfg(uid: int) -> Dict[str, Any]:
    cfg = _effective_cfg(uid)
    cfg["_saved"] = bool(_mine(uid))
    cfg["_saved_at"] = store.load_meta(uid).get("saved_at", "")
    return cfg


def _release_db() -> None:
    try:
        import auth
        auth._core().release_db()
    except Exception:  # noqa: BLE001
        pass


# ---------------------------------------------------------------- 会话缓存
def _touch(sid: str, uid: int, **kwargs) -> Dict[str, Any]:
    with _CACHE_LOCK:
        e = _CACHE.get(sid)
        if e is None:
            e = {"user": uid, "ts": time.time(), "tpl": None, "name": ""}
            _CACHE[sid] = e
        e.update(kwargs)
        e["ts"] = time.time()
        if len(_CACHE) > MAX_SESSIONS:
            for old, _ in sorted(_CACHE.items(), key=lambda kv: kv[1]["ts"])[:-MAX_SESSIONS]:
                _CACHE.pop(old, None)
        return e


def _get(sid: str, uid: int):
    with _CACHE_LOCK:
        e = _CACHE.get(sid)
        if not e or e.get("user") != uid:
            return None
        e["ts"] = time.time()
        return e


def _read_upload(field: str) -> Any:
    """把上传文件读成 BytesIO；没有该字段返回 None。"""
    f = request.files.get(field)
    if not f or not f.filename:
        return None
    ext = os.path.splitext(f.filename)[1].lower()
    if ext not in ALLOWED_EXT:
        raise ValueError("只支持 .xlsx / .xlsm，请把 .xls 另存为 .xlsx 再上传")
    data = f.read()
    if not data:
        raise ValueError("文件是空的：%s" % f.filename)
    if len(data) > MAX_UPLOAD_MB * 1024 * 1024:
        raise ValueError("文件超过 %d MB" % MAX_UPLOAD_MB)
    bio = io.BytesIO(data)
    bio.name = f.filename
    return bio


# ---------------------------------------------------------------- 页面
@bp.route("/")
@login_required
def index():
    uid = _uid()
    try:
        cfg = _public_cfg(uid)
        costs = [{"key": c.key, "name": c.name, "default_ledger": c.default_ledger}
                 for c in ledger.COST_ITEMS]
        html = render_template(
            "%s_index.html" % KEY, user=current_user(), cfg=cfg,
            columns=list(ledger.COST_ITEMS), ledger_cols=ledger.LEDGER_COL_ORDER,
            costs_json=json.dumps(costs, ensure_ascii=False),
            ledger_cols_json=json.dumps(ledger.LEDGER_COL_ORDER, ensure_ascii=False),
            title=_meta().get("name") or KEY)
        return html
    except Exception as ex:  # noqa: BLE001  页面挂了也要能看到原因，而不是一句 500
        import traceback
        detail = traceback.format_exc()
        return (
            "<!DOCTYPE html><meta charset='utf-8'>"
            "<div style='font:13px/1.7 Microsoft YaHei;padding:16px;color:#1f2328'>"
            "<h3 style='margin:0 0 8px;color:#c0392b'>插件页面渲染失败</h3>"
            "<p>把下面这段发给开发者即可定位（%s: %s）</p>"
            "<pre style='background:#fafbfc;border:1px solid #dfe2e6;padding:10px;"
            "white-space:pre-wrap;font-size:12px'>%s</pre></div>"
        ) % (type(ex).__name__, ex, detail.replace("<", "&lt;")), 500


# ---------------------------------------------------------------- 配置
@bp.get("/api/config")
@login_required
def api_config():
    resp = make_response(jsonify(_public_cfg(_uid())))
    resp.headers["Cache-Control"] = "no-store"
    return resp


@bp.post("/api/config")
@login_required
def api_config_save():
    uid = _uid()
    if uid <= 0:
        return jsonify({"ok": False, "error": "未识别到登录用户"}), 401
    data = request.get_json(force=True, silent=True) or {}
    payload = data.get("cfg") if isinstance(data.get("cfg"), dict) else data
    new = dict(_mine(uid))
    cfgmod.apply_overrides(new, payload)
    ok = store.save(uid, new)
    out = _public_cfg(uid)
    out["ok"] = ok
    if not ok:
        out["error"] = "保存失败：数据库暂时不可用，请稍后重试"
    return jsonify(out)


@bp.post("/api/config/reset")
@login_required
def api_config_reset():
    uid = _uid()
    ok = store.clear(uid)
    out = _public_cfg(uid)
    out["ok"] = ok
    if not ok:
        out["error"] = "清除失败：数据库暂时不可用，请稍后重试"
    return jsonify(out)


@bp.get("/api/debug")
@login_required
def api_debug():
    """环境自检：页面打不开时先看这里，能看到版本与关键资源是否就位。"""
    import platform
    import sys

    info = {
        "plugin": _meta().get("version"),
        "python": sys.version.split()[0],
        "platform": platform.platform(),
        "flask": getattr(__import__("flask"), "__version__", "?"),
        "openpyxl": getattr(__import__("openpyxl"), "__version__", "?"),
        "template": os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                 "templates", "%s_index.html" % KEY),
    }
    info["template_ok"] = os.path.isfile(info["template"])
    info["tpl_asset_ok"] = os.path.isfile(DEFAULT_TPL)
    info["sessions"] = len(_CACHE)
    try:
        from flask import render_template as _rt
        _rt("%s_index.html" % KEY, user=current_user(), cfg=cfgmod.server_defaults(),
            columns=list(ledger.COST_ITEMS), ledger_cols=ledger.LEDGER_COL_ORDER,
            costs_json="[]", ledger_cols_json="[]", title="t")
        info["render_ok"] = True
    except Exception as ex:  # noqa: BLE001
        info["render_ok"] = False
        info["render_error"] = "%s: %s" % (type(ex).__name__, ex)
        info["render_detail"] = traceback.format_exc()[-1200:]
    return jsonify(info)


# ---------------------------------------------------------------- 解析
def _projects_for(cfg: Dict[str, Any], codes, names=None) -> list:
    """分摊表里识别到的项目 → 项目对应表数据（优先用账号里保存的名称）。"""
    saved = {p["rd"]: p for p in cfg.get("projects") or [] if p.get("rd")}
    names = names or {}
    out = []
    for code in codes:
        s = saved.get(code) or {}
        nm = s.get("name") or (names.get(code, ("", ""))[0] if names.get(code) else "")
        et = s.get("etype") or (names.get(code, ("", "费用化"))[1] if names.get(code) else "费用化")
        out.append({
            "rd": code,
            "code": s.get("code") or code,
            "name": nm,
            "status": s.get("status") or "",
            "etype": et or "费用化",
        })
    # 只列当前文件里有的项目：换一份分摊表不会把上一份的项目带进来
    return out


@bp.post("/api/preview")
@login_required
def api_preview():
    uid = _uid()
    try:
        src = _read_upload("labor") or _read_upload("file")
        equip = _read_upload("equip")
        tpl = _read_upload("tpl")
        proj = _read_upload("projects")
    except ValueError as e:
        return jsonify({"error": str(e)}), 400
    if src is None:
        return jsonify({"error": "请选择人工表（研发费月分摊表-人工）"}), 400

    names = {}
    if proj is not None:
        try:
            names = ledger.load_project_list(proj)
        except Exception as e:  # noqa: BLE001
            names = {}
            note = "项目列表读取失败：%s" % e
        else:
            note = "已从项目列表读取 %d 个名称" % len(names)
    else:
        note = ""

    cfg = _effective_cfg(uid)
    try:
        st = cfgmod.to_settings(cfg)
        st.projects = []          # 解析阶段不需要项目映射
        res = ledger.parse_allocation(src, st)
        if equip is not None:
            ledger.merge_equipment(res, ledger.parse_equipment(equip))
        elif any((res.project_amounts or {}).values()):
            res.warnings.append("没上传设备表：辅助账里的「折旧费用」列会是空的")
    except ValueError as e:
        return jsonify({"error": str(e)}), 400
    except Exception as e:  # noqa: BLE001
        return jsonify({"error": "解析失败：%s: %s" % (type(e).__name__, e)}), 400

    sid = "s%d%s" % (int(time.time() * 1000), os.urandom(4).hex())
    tpl_bytes = tpl.getvalue() if tpl is not None else None
    _touch(sid, uid, res=res, tpl=tpl_bytes,
           name=getattr(src, "name", "") or "分摊表.xlsx")

    data = ledger.build_summary(res)
    data.update({
        "ok": True,
        "sid": sid,
        "file": getattr(src, "name", ""),
        "equip": getattr(equip, "name", "") if equip is not None else "",
        "projects": _projects_for(cfg, res.codes, names),
        "note": note,
        "tpl": "upload" if tpl_bytes else "builtin",
    })
    return jsonify(data)


@bp.post("/api/projects")
@login_required
def api_projects():
    try:
        proj = _read_upload("file")
    except ValueError as e:
        return jsonify({"error": str(e)}), 400
    if proj is None:
        return jsonify({"error": "请选择项目列表文件"}), 400
    try:
        mapping = ledger.load_project_list(proj)
    except Exception as e:  # noqa: BLE001
        return jsonify({"error": "读取失败：%s" % e}), 400
    if not mapping:
        return jsonify({"error": "没找到「项目编号 / 项目名称」两列"}), 400
    return jsonify({"ok": True, "count": len(mapping),
                    "projects": {k: {"name": v[0], "etype": v[1]} for k, v in mapping.items()}})


# ---------------------------------------------------------------- 生成
@bp.post("/api/generate")
@login_required
def api_generate():
    uid = _uid()
    data = request.get_json(force=True, silent=True) or {}
    sid = str(data.get("sid") or "").strip()
    e = _get(sid, uid)
    if not e:
        return jsonify({"error": "预览结果已失效（服务重启或超时），请重新上传分摊表"}), 404
    _release_db()

    cfg = _effective_cfg(uid, data.get("cfg"))
    st = cfgmod.to_settings(cfg)
    if not st.projects:
        if not e["res"].codes:
            return jsonify({"error": "没有可生成的项目"}), 400
        st.projects = [ledger.ProjectMap(rd_code=c, code=c) for c in e["res"].codes]

    tpl_src = io.BytesIO(e["tpl"]) if e.get("tpl") else DEFAULT_TPL
    try:
        bio = io.BytesIO()
        info = ledger.write_ledger(e["res"], st, tpl_src, bio)
    except ValueError as ex:
        return jsonify({"error": str(ex)}), 400
    except Exception as ex:  # noqa: BLE001
        return jsonify({"error": "生成失败：%s: %s" % (type(ex).__name__, ex)}), 400

    bio.seek(0)
    # 生成成功后顺手把这次的对应关系记到账号里，下次同名项目自动带出
    try:
        new = dict(_mine(uid))
        cfgmod.apply_overrides(new, {"projects": [{"rd": p.rd_code, "code": p.code,
                                                   "name": p.name, "status": p.status,
                                                   "etype": p.expense_type}
                                                  for p in st.projects]})
        new["_ok"] = True
        new.pop("_ok", None)
        store.save(uid, new)
    except Exception:  # noqa: BLE001
        pass

    base = os.path.splitext(os.path.basename(e.get("name") or "分摊表"))[0]
    ts = datetime.now().strftime("%Y%m%d_%H%M")
    fname = "研发支出辅助账_%s_%s.xlsx" % (base, ts)
    resp = send_file(
        bio, as_attachment=True, download_name=fname,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    resp.headers["X-Sheets"] = str(info.get("blocks", 0))
    resp.headers["X-Rows"] = str(info.get("rows", 0))
    return resp
