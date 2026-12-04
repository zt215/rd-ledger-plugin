# -*- coding: utf-8 -*-
"""默认配置 + 把前端传上来的值收敛到安全范围。

本插件没有密钥，配置只有「生成辅助账时的选项」和「项目/费用对应关系」。
配置按登录账号存（见 store.py），所以换电脑登录同一账号不用重填。
"""
from __future__ import annotations

from typing import Any, Dict, List

from . import ledger

# 允许前端写入的键（白名单，其它一律忽略）
OPTION_KEYS = ("ratio_mode", "voucher_kind", "include_check_sheet", "split_sheets",
               "keep_empty", "fit_print")
BOOL_KEYS = ("include_check_sheet", "split_sheets", "keep_empty", "fit_print")

RATIO_MODES = ("auto", "rd_hours", "std_hours")

MAX_PROJECTS = 40

SCHEMA = 3      # 配置版本：v2 起忽略旧的分表/核对页，v3 起忽略旧的费用归集映射

DEFAULTS: Dict[str, Any] = {
    "schema": SCHEMA,
    "ratio_mode": "auto",
    "voucher_kind": "记字",
    "include_check_sheet": False,
    "split_sheets": False,      # False = 原版样式（一个工作表按项目分块）
    "keep_empty": True,
    "fit_print": False,
    # 费用 → 辅助账费用明细列
    "ledger_map": {c.key: c.default_ledger for c in ledger.COST_ITEMS},
    # 项目对应（按分摊表代号保存，下次上传同名项目自动带出名称）
    "projects": [],
}


def server_defaults() -> Dict[str, Any]:
    cfg = dict(DEFAULTS)
    cfg["ledger_map"] = dict(DEFAULTS["ledger_map"])
    cfg["projects"] = []
    return cfg


def _clean_projects(value: Any) -> List[Dict[str, str]]:
    out: List[Dict[str, str]] = []
    if not isinstance(value, list):
        return out
    seen = set()
    for item in value[:MAX_PROJECTS]:
        if not isinstance(item, dict):
            continue
        rd = str(item.get("rd") or "").strip().upper()[:12]
        code = str(item.get("code") or "").strip()[:40]
        if not rd and not code:
            continue
        if rd in seen:
            continue
        seen.add(rd or code)
        etype = str(item.get("etype") or "费用化").strip()
        out.append({
            "rd": rd,
            "code": code or rd,
            "name": str(item.get("name") or "").strip()[:120],
            "status": str(item.get("status") or "").strip()[:40],
            "etype": "资本化" if "资本" in etype else "费用化",
        })
    return out


def _clean_ledger_map(value: Any, base: Dict[str, str]) -> Dict[str, str]:
    out = dict(base)
    if isinstance(value, dict):
        for c in ledger.COST_ITEMS:
            v = str(value.get(c.key) or "").strip()
            if v in ledger.LEDGER_COL_ORDER:
                out[c.key] = v
    return out


def apply_overrides(cfg: Dict[str, Any], data: Any) -> Dict[str, Any]:
    """把一份「用户保存的」或「前端传的」配置合并进 cfg（就地修改并返回）。"""
    if not isinstance(data, dict):
        return cfg

    legacy = int(data.get("schema") or 1) < SCHEMA
    for k in BOOL_KEYS:
        if k in data:
            if legacy and k in ("include_check_sheet", "split_sheets"):
                continue          # 旧版本的这两个开关不再生效，回到默认
            cfg[k] = bool(data[k])

    mode = str(data.get("ratio_mode") or "").strip()
    if mode in RATIO_MODES:
        cfg["ratio_mode"] = mode

    kind = str(data.get("voucher_kind") or "").strip()[:8]
    if kind:
        cfg["voucher_kind"] = kind

    if isinstance(data.get("ledger_map"), dict) and int(data.get("schema") or 1) >= SCHEMA:
        # 旧版本的归集映射不再沿用：医疗保险已改为默认进「人员人工费用」
        cfg["ledger_map"] = _clean_ledger_map(data["ledger_map"], cfg.get("ledger_map") or {})

    cfg["schema"] = SCHEMA
    if isinstance(data.get("projects"), list):
        cfg["projects"] = _clean_projects(data["projects"])

    return cfg


def to_settings(cfg: Dict[str, Any]) -> "ledger.Settings":
    """配置 dict → 生成用的 Settings。"""
    st = ledger.Settings()
    st.ratio_mode = cfg.get("ratio_mode") or "auto"
    st.voucher_kind = cfg.get("voucher_kind") or "记字"
    st.include_check_sheet = bool(cfg.get("include_check_sheet", True))
    st.split_sheets = bool(cfg.get("split_sheets", True))
    st.keep_empty = bool(cfg.get("keep_empty", True))
    st.fit_print = bool(cfg.get("fit_print", False))
    st.ledger_map = _clean_ledger_map(cfg.get("ledger_map"), st.ledger_map)
    st.projects = [
        ledger.ProjectMap(rd_code=p["rd"], code=p.get("code") or p["rd"],
                          name=p.get("name", ""), status=p.get("status", ""),
                          expense_type=p.get("etype", "费用化"), enabled=True)
        for p in _clean_projects(cfg.get("projects"))
    ]
    return st
