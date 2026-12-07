# -*- coding: utf-8 -*-
"""
把最新的「排线明细合并_*.xlsx」转换成看板用的 data.js（AES-GCM 加密），并推送到 GitHub Pages 仓库。

口令来自环境变量 PAXIAN_PASSWORD，或 --password 参数。

用法：
  python publish.py                        # 转换 + git commit + push
  python publish.py --no-push              # 只转换 data.js，不提交
  python publish.py --xlsx <路径>          # 指定合并表
  python publish.py --password 1234        # 临时指定口令
"""
import argparse
import base64
import gzip
import json
import os
import re
import subprocess
import sys
from datetime import datetime
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

import openpyxl
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes

SITE_DIR = Path(__file__).resolve().parent
PIPE_DIR = Path(r"c:\Users\R00010454\CodeBuddy\20261015081713\edge-automation")

# 页面字段 ← 合并表列名
FIELD_MAP = [
    ("date", "预计生产时间"),
    ("line", "线体"),
    ("order", "订单号"),
    ("sku", "成品编码"),
    ("customer", "客户"),
    ("category", "品类"),
    ("spec", "规格"),
    ("style", "款号"),
    ("frame", "框条型号"),
    ("orderQty", "订单量"),
    ("planQty", "排产量"),
    ("doneQty", "完工量"),
    ("tailQty", "尾数"),
    ("hours", "线工时"),
    ("source", "数据来源"),
]
# 可选列：老表可能没有，缺了不报错
OPTIONAL_MAP = [
    ("loadingMark", "是否装柜/验货"),
]
NUM_FIELDS = {"orderQty", "planQty", "doneQty", "tailQty", "hours"}


def log(msg):
    print(f"[{datetime.now():%H:%M:%S}] {msg}", flush=True)


def latest(pattern):
    files = sorted(PIPE_DIR.glob(pattern), key=lambda p: p.stat().st_mtime)
    return files[-1] if files else None


def read_merged(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        raise SystemExit("合并表为空")
    header = [str(v).strip() if v is not None else "" for v in rows[0]]
    col = {}
    for key, name in FIELD_MAP:
        if name not in header:
            raise SystemExit(f"合并表缺少列：{name}（实际表头 {header}）")
        col[key] = header.index(name)
    opt = {key: header.index(name) for key, name in OPTIONAL_MAP if name in header}

    def cell(v):
        if v is None:
            return ""
        s = str(v).strip()
        return s

    def num(v):
        if v is None or v == "":
            return 0
        try:
            f = float(v)
        except (TypeError, ValueError):
            return 0
        return int(f) if f.is_integer() else round(f, 2)

    out = []
    for row in rows[1:]:
        if row is None or all(v in (None, "") for v in row):
            continue
        rec = {}
        for key, _ in FIELD_MAP:
            idx = col[key]
            raw = row[idx] if idx < len(row) else None
            rec[key] = num(raw) if key in NUM_FIELDS else cell(raw)
        # 装柜/验货：合并表里是「是」/空，页面用布尔字段 loaded
        rec["loaded"] = False
        if "loadingMark" in opt:
            idx = opt["loadingMark"]
            raw = row[idx] if idx < len(row) else None
            rec["loaded"] = str(raw or "").strip() in ("是", "已标记", "Y", "1", "true", "True")
        if not rec["order"] and not rec["sku"]:
            continue
        out.append(rec)
    return ws.title, out


def plan_range(path: Path):
    ds = sorted(set(re.findall(r"\d{4}-\d{2}-\d{2}", path.name)))
    if not ds:
        return [datetime.now().strftime("%Y-%m-%d")] * 2
    return [ds[0], ds[-1]]


def build_payload(xlsx: Path, generated_at=None, rev=None):
    sheet, rows = read_merged(xlsx)
    rng = plan_range(xlsx)
    tail_name = latest("input/产线尾数计划明细_*.xlsx")
    plan_name = latest("output/成品线计划_*.xls")
    tail_cnt = sum(1 for r in rows if r["source"] == "产线尾数计划明细")
    return {
        "title": "排线明细",
        "sourceFile": xlsx.name,
        "sheet": sheet,
        # generatedAt 是「批次标识」的一部分：沿用它，页面上已有的调整才不会被重置
        "generatedAt": generated_at or datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        # rev 每次发布都变：用于 data.js 缓存破坏 + 页面判断「同一批次但内容更新」
        "rev": rev or datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "planRange": rng,
        "sourceFiles": {
            "tail": tail_name.name if tail_name else "",
            "plan": plan_name.name if plan_name else "",
        },
        "rawCounts": {
            "tailSource": tail_cnt,
            "planSource": len(rows) - tail_cnt,
            "afterFilter": len(rows),
            "removed": 0,
            "linePrefix": "3",
        },
        "rows": rows,
    }


def git(*args, check=True):
    r = subprocess.run(["git", *args], cwd=str(SITE_DIR), capture_output=True,
                       text=True, encoding="utf-8", errors="replace")
    if check and r.returncode != 0:
        raise RuntimeError(f"git {' '.join(args)} 失败：{(r.stderr or r.stdout).strip()[:300]}")
    return r


def push(commit_msg, files):
    if not (SITE_DIR / ".git").exists():
        raise RuntimeError(f"{SITE_DIR} 尚未初始化 git 仓库")
    git("add", *files)
    if not git("status", "--porcelain").stdout.strip():
        log("文件无变化，跳过提交")
        return False
    git("commit", "-m", commit_msg)
    git("push", "origin", "HEAD")
    log("已推送到 GitHub，Pages 会自动重建")
    return True


def encrypt_payload(payload: dict, password: str):
    """先 gzip 再 AES-GCM 加密；输出与前端解密逻辑一致的结构。

    顺序很重要：加密后再压缩是无效的（密文是随机字节），
    所以必须「压缩 → 加密」。业务数据高度重复（订单号/客户/规格反复出现），
    压缩后体积通常只剩 1/4~1/5，国内访问 GitHub Pages 会快很多。
    """
    salt = os.urandom(16)
    iv = os.urandom(12)
    iterations = 200_000
    kdf = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=iterations)
    key = kdf.derive(password.encode("utf-8"))
    raw = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    packed = gzip.compress(raw, 9)
    ct = AESGCM(key).encrypt(iv, packed, None)
    b64 = lambda b: base64.b64encode(b).decode("ascii")
    # v=2 表示密文里是 gzip 压缩流，前端需先 gunzip 再解析
    return {"v": 2, "iter": iterations, "salt": b64(salt), "iv": b64(iv), "data": b64(ct)}


def resolve_password(cli_value):
    """口令来源优先级：命令行 > 环境变量 PAXIAN_PASSWORD > 流水线 config.json 的 site_password。"""
    if cli_value:
        return cli_value
    env = os.environ.get("PAXIAN_PASSWORD", "")
    if env:
        return env
    cfg = PIPE_DIR / "config.json"
    if cfg.exists():
        try:
            return json.loads(cfg.read_text(encoding="utf-8")).get("site_password", "")
        except Exception:
            pass
    return ""


def main():
    ap = argparse.ArgumentParser(description="生成看板 data.js 并推送到 GitHub Pages")
    ap.add_argument("--xlsx", default=None, help="合并表路径（默认取 output 下最新一份）")
    ap.add_argument("--no-push", action="store_true", help="只生成 data.js，不提交推送")
    ap.add_argument("--password", default=None, help="访问口令（默认读环境变量 PAXIAN_PASSWORD 或 config.json）")
    ap.add_argument("--keep-batch", action="store_true",
                    help="沿用线上现有批次标识（sourceFile + generatedAt），只更新内容；"
                         "用于装柜标记等增量更新，避免重置页面上已有的调整")
    args = ap.parse_args()

    password = resolve_password(args.password)
    if not password:
        raise SystemExit("缺少口令：请设置环境变量 PAXIAN_PASSWORD、--password，或在 config.json 写 site_password")

    xlsx = Path(args.xlsx) if args.xlsx else latest("output/排线明细合并_*.xlsx")
    if not xlsx or not xlsx.exists():
        raise SystemExit("未找到 排线明细合并_*.xlsx，请先运行 run_all.py")

    prev_ver = {}
    ver_file = SITE_DIR / "version.json"
    if args.keep_batch and ver_file.exists():
        try:
            prev_ver = json.loads(ver_file.read_text(encoding="utf-8"))
        except Exception:
            prev_ver = {}

    if args.keep_batch:
        if not prev_ver.get("generatedAt") or prev_ver.get("sourceFile") != xlsx.name:
            raise SystemExit(
                f"--keep-batch 要求线上批次与当前合并表一致：线上 {prev_ver.get('sourceFile')}，"
                f"当前 {xlsx.name}。请改用不带 --keep-batch 的全量发布。")
        log(f"沿用批次标识：{prev_ver['sourceFile']} | {prev_ver['generatedAt']}")

    log(f"读取合并表：{xlsx.name}")
    payload = build_payload(
        xlsx,
        generated_at=prev_ver.get("generatedAt") if args.keep_batch else None,
    )
    enc = encrypt_payload(payload, password)
    js = "window.ENC_DATA = " + json.dumps(enc, separators=(",", ":")) + ";\n"
    out = SITE_DIR / "data.js"
    out.write_text(js, encoding="utf-8")
    loaded_cnt = sum(1 for r in payload["rows"] if r.get("loaded"))
    log(f"已生成加密 data.js：{len(payload['rows'])} 条（装柜标记 {loaded_cnt} 条），"
        f"排产区间 {payload['planRange'][0]} ~ {payload['planRange'][1]}")

    # 明文版本标记：页面靠它判断线上数据是否已换新（不含任何业务数据）
    # rev 每次都变，用于 data.js 缓存破坏；同一批次内 rev 变化即「内容更新」
    ver = {
        "generatedAt": payload["generatedAt"],
        "rev": payload["rev"],
        "sourceFile": payload["sourceFile"],
        "planRange": payload["planRange"],
        "rows": len(payload["rows"]),
        "loaded": loaded_cnt,
    }
    ver_file.write_text(
        json.dumps(ver, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")

    if args.no_push:
        return 0
    tag = "（装柜标记更新）" if args.keep_batch else ""
    push(f"data: 更新排线明细 {payload['planRange'][0]} ~ {payload['planRange'][1]}{tag}",
         ["data.js", "version.json"])
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as e:
        log(f"发布失败：{e}")
        sys.exit(1)
