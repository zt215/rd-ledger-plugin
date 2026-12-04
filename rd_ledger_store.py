# -*- coding: utf-8 -*-
"""按登录账号保存插件设置（含密钥），存平台 MySQL —— 一人一行，互相看不到。

为什么不用文件 / localStorage：
  · 平台更新插件是**整目录替换**，写进插件目录的配置下次更新就没了（规范第 8 条）；
  · 多人共用一个服务时，文件只有一份 —— A 填的 Key 会盖掉 B 的，谁都能看见谁的；
  · localStorage 换台电脑就没了，还得重新填。

表名跟着插件 key 走（`plugin_<key>_cfg`），多个插件各存各的、互不干扰。
表在第一次访问时自动建（CREATE TABLE IF NOT EXISTS），不需要手工初始化。

用法：
    import store
    store.load(uid)            # -> dict（没存过 = {}）
    store.save(uid, cfg)       # 整体覆盖写
    store.clear(uid)           # 删掉这个人的记录
    store.load_meta(uid)       # -> {"saved_at": "2026-12-01 15:30"} 或 {}
"""
from __future__ import annotations

import json
import logging
import os
import re
from datetime import datetime
from typing import Any, Dict

log = logging.getLogger(__name__)

_TABLE = ""            # 懒加载：plugin_<key>_cfg
_ENSURED = False


def _table() -> str:
    """表名 = plugin_<key>_cfg，key 从同目录的 plugin.json 读（改 key 不用改这里）。"""
    global _TABLE
    if _TABLE:
        return _TABLE
    key = ""
    try:
        here = os.path.dirname(os.path.abspath(__file__))
        with open(os.path.join(here, "plugin.json"), "r", encoding="utf-8") as f:
            key = str(json.load(f).get("key") or "")
    except (OSError, ValueError):
        pass
    key = re.sub(r"[^A-Za-z0-9_]", "", key)[:24] or "generic"
    _TABLE = "plugin_%s_cfg" % key
    return _TABLE


def _get_db():
    """延迟导入：模块加载阶段不碰 app（见 auth.py 顶部说明）。"""
    from auth import get_db
    return get_db()


def _ensure_table(cur) -> None:
    """建表只做一次；DDL 在 MySQL 里隐式提交，不会污染请求事务。"""
    global _ENSURED
    if _ENSURED:
        return
    cur.execute(
        "CREATE TABLE IF NOT EXISTS `%s` (\n"
        "  user_id    INT        NOT NULL PRIMARY KEY,\n"
        "  cfg_json   MEDIUMTEXT,\n"
        "  updated_at DATETIME   NOT NULL\n"
        ") ENGINE=InnoDB DEFAULT CHARSET=utf8mb4" % _table()
    )
    _ENSURED = True


def _uid_of(user_id: Any) -> int:
    try:
        return int(user_id or 0)
    except (TypeError, ValueError):
        return 0


def load(user_id: Any) -> Dict[str, Any]:
    """读这个人的配置；没记录 / 数据库抽风都返回 {}，绝不让页面 500。"""
    uid = _uid_of(user_id)
    if uid <= 0:
        return {}
    try:
        db = _get_db()
        with db.cursor() as cur:
            _ensure_table(cur)
            cur.execute("SELECT cfg_json FROM `%s` WHERE user_id=%%s" % _table(), (uid,))
            row = cur.fetchone()
        db.commit()
        if not row:
            return {}
        raw = row.get("cfg_json") if isinstance(row, dict) else row[0]
        data = json.loads(raw or "{}")
        return data if isinstance(data, dict) else {}
    except Exception as e:  # noqa: BLE001  数据库不可用不该阻断主流程
        log.warning("读取用户配置失败 uid=%s: %s: %s", uid, type(e).__name__, e)
        return {}


def load_meta(user_id: Any) -> Dict[str, Any]:
    """只取「存过没有 / 什么时候存的」，用于页面提示。"""
    uid = _uid_of(user_id)
    if uid <= 0:
        return {}
    try:
        db = _get_db()
        with db.cursor() as cur:
            _ensure_table(cur)
            cur.execute("SELECT updated_at FROM `%s` WHERE user_id=%%s" % _table(), (uid,))
            row = cur.fetchone()
        db.commit()
        if not row:
            return {}
        ts = row.get("updated_at") if isinstance(row, dict) else row[0]
        return {"saved_at": ts.strftime("%Y-%m-%d %H:%M") if hasattr(ts, "strftime")
                else str(ts or "")}
    except Exception as e:  # noqa: BLE001
        log.warning("读取用户配置元信息失败 uid=%s: %s: %s", uid, type(e).__name__, e)
        return {}


def save(user_id: Any, cfg: Dict[str, Any]) -> bool:
    """整体覆盖写。失败返回 False，由接口提示「稍后重试」，不要抛异常给前端。"""
    uid = _uid_of(user_id)
    if uid <= 0 or not isinstance(cfg, dict):
        return False
    payload = json.dumps(cfg, ensure_ascii=False)
    now = datetime.now()
    try:
        db = _get_db()
        with db.cursor() as cur:
            _ensure_table(cur)
            cur.execute(
                "INSERT INTO `%s` (user_id, cfg_json, updated_at) VALUES (%%s, %%s, %%s)\n"
                "ON DUPLICATE KEY UPDATE cfg_json=%%s, updated_at=%%s" % _table(),
                (uid, payload, now, payload, now))
        db.commit()
        return True
    except Exception as e:  # noqa: BLE001
        log.warning("保存用户配置失败 uid=%s: %s: %s", uid, type(e).__name__, e)
        return False


def clear(user_id: Any) -> bool:
    """删掉这个人的整行（密钥一并清空），不影响别人。"""
    uid = _uid_of(user_id)
    if uid <= 0:
        return False
    try:
        db = _get_db()
        with db.cursor() as cur:
            _ensure_table(cur)
            cur.execute("DELETE FROM `%s` WHERE user_id=%%s" % _table(), (uid,))
        db.commit()
        return True
    except Exception as e:  # noqa: BLE001
        log.warning("清除用户配置失败 uid=%s: %s: %s", uid, type(e).__name__, e)
        return False
