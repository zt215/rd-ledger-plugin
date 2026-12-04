# -*- coding: utf-8 -*-
"""一键打包成平台能装的 zip。

用法：
    python 打包.py                # 输出到 dist/<key>-<version>.zip，并自动自检
    python 打包.py --out D:\\包    # 指定输出目录

做完两件事：
  1. 按白名单收集文件，以 `<key>/` 为前缀写进 zip（plugin.json 在包内第一层，
     平台两种都认，但套一层更干净，也不会把开发脚本带进去）；
  2. 自动调用平台的 tools-dev-kit/check_plugin_zip.py 自检，结尾必须是「0 失败」。

不进包的东西：.venv、__pycache__、dist、out、自测.py、打包.py 本身、
任何 cache / 日志 / 本地配置 —— 这些要么没用，要么会把包撑大或被平台拒。
"""
from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
import zipfile

ROOT = os.path.dirname(os.path.abspath(__file__))
# 随包分发的文件（相对路径）。要加自己的模块，往这里加就行
INCLUDE_FILES = ("plugin.json", "views.py", "rd_ledger_store.py", "requirements.txt", "README.md")
INCLUDE_DIRS = ("rd_ledger_core", "templates", "static")

# 这些永远不进包
EXCLUDE_NAMES = {"__pycache__", "__init__.cpython", ".venv", "venv", "dist", "build",
                 "out", ".git", ".idea", "node_modules"}
EXCLUDE_EXT = {".pyc", ".pyo", ".log", ".tmp", ".bak"}


def read_meta():
    with open(os.path.join(ROOT, "plugin.json"), "r", encoding="utf-8-sig") as f:
        meta = json.load(f)
    key = str(meta.get("key") or "").strip()
    if not key:
        raise SystemExit("plugin.json 里没写 key")
    return meta, key


def collect():
    """返回 [(zip 内相对路径, 磁盘绝对路径)]。"""
    items = []
    for rel in INCLUDE_FILES:
        p = os.path.join(ROOT, rel)
        if os.path.isfile(p):
            items.append((rel.replace("\\", "/"), p))
        elif rel in ("plugin.json", "views.py"):
            raise SystemExit("缺少必需文件：%s" % rel)
    for d in INCLUDE_DIRS:
        base = os.path.join(ROOT, d)
        if not os.path.isdir(base):
            continue
        for dirpath, dirnames, filenames in os.walk(base):
            dirnames[:] = [x for x in dirnames if x not in EXCLUDE_NAMES]
            for fn in sorted(filenames):
                if fn in EXCLUDE_NAMES or os.path.splitext(fn)[1].lower() in EXCLUDE_EXT:
                    continue
                full = os.path.join(dirpath, fn)
                rel = os.path.relpath(full, ROOT).replace("\\", "/")
                items.append((rel, full))
    return items


def find_checker() -> str:
    """找平台的 check_plugin_zip.py。

    模板可能在 tools-dev-kit/plugin-template（开发时），也可能已经复制到
    plugins/<key>/（装机后）—— 两种位置的「平台根」不一样，所以往上多找几层。
    """
    d = ROOT
    for _ in range(5):
        for cand in (os.path.join(d, "check_plugin_zip.py"),
                     os.path.join(d, "tools-dev-kit", "check_plugin_zip.py")):
            if os.path.isfile(cand):
                return cand
        d = os.path.dirname(d)
        if not d or d == os.path.dirname(d):
            break
    return ""


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=os.path.join(ROOT, "dist"),
                    help="输出目录（默认本目录下的 dist/）")
    ap.add_argument("--no-check", action="store_true", help="打完不跑平台自检")
    args = ap.parse_args()

    meta, key = read_meta()
    version = str(meta.get("version") or "0.0.0")
    items = collect()

    os.makedirs(args.out, exist_ok=True)
    out = os.path.join(args.out, "%s-%s.zip" % (key, version))
    if os.path.exists(out):
        os.remove(out)

    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for rel, full in items:
            z.write(full, "%s/%s" % (key, rel))

    print("已生成：%s（%.1f KB，%d 个文件）" % (out, os.path.getsize(out) / 1024.0, len(items)))
    for rel, _ in items:
        print("   ", "%s/%s" % (key, rel))

    kit = find_checker()
    if args.no_check or not kit:
        print("\n（跳过自检：没找到 check_plugin_zip.py）")
        return 0

    print("\n--- 平台自检（%s）---" % os.path.relpath(kit, ROOT))
    r = subprocess.run([sys.executable, kit, out, "--expect-key", key],
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    print(r.stdout or "")
    if r.stderr.strip():
        print(r.stderr)
    return r.returncode


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:  # noqa: BLE001
        pass
    raise SystemExit(main())
