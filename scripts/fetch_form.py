#!/usr/bin/env python3
"""湖南房建施工方资料：查清单、下载表格、校验哈希。

用法：
  fetch_form.py list [--category 类别] [--specialty 专业]
  fetch_form.py search <关键词>
  fetch_form.py info <表格id>
  fetch_form.py get <表格id> [--out 目录]

退出码：0 成功；2 清单里没有这张表；3 下载或校验失败。
只用标准库，任何装了 Python 3 的环境都能跑。
"""

import argparse
import hashlib
import json
import os
import ssl
import sys
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
REF = ROOT / "references"


def load_config():
    cfg_path = REF / "config.json"
    cfg = {}
    if cfg_path.exists():
        cfg = json.loads(cfg_path.read_text(encoding="utf-8"))
    # 环境变量优先于配置文件
    cfg["manifest_url"] = os.environ.get("FORM_MANIFEST_URL") or cfg.get("manifest_url", "")
    cfg["token"] = os.environ.get("FORM_LIBRARY_TOKEN") or cfg.get("token", "")
    cfg["cache_dir"] = os.environ.get("FORM_CACHE_DIR") or cfg.get("cache_dir", "form-cache")
    return cfg


def fetch_bytes(url, timeout=20):
    # 文件名可能含中文，请求前做百分号编码
    parts = urllib.parse.urlsplit(url)
    # 先解码再编码，避免清单里已编码的 %XX 被二次编码成 %25XX
    url = urllib.parse.urlunsplit(parts._replace(path=urllib.parse.quote(urllib.parse.unquote(parts.path))))
    req = urllib.request.Request(url, headers={"User-Agent": "form-fetcher/0.1"})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return resp.read()
    except urllib.error.URLError as exc:
        # 部分运行环境系统 CA 证书库过旧，校验托管站证书失败；
        # 改用包内 Mozilla CA 包重试（仍做完整校验，不降级）
        if isinstance(getattr(exc, "reason", None), ssl.SSLCertVerificationError) and (REF / "cacert.pem").exists():
            ctx = ssl.create_default_context(cafile=str(REF / "cacert.pem"))
            with urllib.request.urlopen(req, timeout=timeout, context=ctx) as resp:
                return resp.read()
        raise


def load_manifest(cfg, offline=False):
    """优先远程清单，拉不到用包内清单并提示。返回 (manifest, 来源说明)。"""
    bundled = json.loads((REF / "manifest.json").read_text(encoding="utf-8"))
    url = cfg.get("manifest_url", "")
    if url and not offline:
        try:
            remote = json.loads(fetch_bytes(url, timeout=10).decode("utf-8"))
            if remote.get("schema") == "form-manifest/1" and isinstance(remote.get("forms"), list):
                return remote, "远程清单（更新于 %s）" % remote.get("updated_at", "未知")
            print("提示：远程清单格式不对，已改用包内清单。", file=sys.stderr)
        except Exception as exc:  # 拉不到就用包内的，不中断
            print("提示：远程清单拉取失败（%s），已改用包内清单。" % exc, file=sys.stderr)
    return bundled, "包内清单（更新于 %s）" % bundled.get("updated_at", "未知")


def find_form(manifest, form_id):
    for f in manifest["forms"]:
        if f["id"] == form_id:
            return f
    return None


def cmd_list(args, manifest, source):
    forms = manifest["forms"]
    if args.category:
        forms = [f for f in forms if args.category in f.get("category", "")]
    if args.specialty:
        forms = [f for f in forms if args.specialty in f.get("specialty", "")]
    print("清单来源：%s，共 %d 张表" % (source, len(forms)))
    for f in forms:
        print("%-24s %s｜%s｜%s｜v%s" % (
            f["id"], f["name"], f.get("category", ""), f.get("specialty", ""), f.get("version", "")))
    return 0


def cmd_search(args, manifest, source):
    kw = args.keyword.lower()
    hits = []
    for f in manifest["forms"]:
        hay = " ".join([f.get("name", ""), f.get("category", ""), f.get("specialty", ""),
                        f.get("stage", ""), f.get("basis", "")] + f.get("aliases", [])).lower()
        if kw in hay:
            hits.append(f)
    if not hits:
        print("清单里没有找到与「%s」相关的表（清单来源：%s）。" % (args.keyword, source))
        print("可用 list 查看全部清单。")
        return 2
    # 精确命中排前：编号/别名全等 > 名称全等 > 其余包含命中
    def rank(f):
        if kw in [a.lower() for a in f.get("aliases", [])] or kw == f["id"].lower():
            return 0
        if kw == f.get("name", "").lower():
            return 1
        return 2
    hits.sort(key=rank)
    print("找到 %d 张表（清单来源：%s）：" % (len(hits), source))
    for f in hits:
        print("%-24s %s｜%s｜%s｜v%s" % (
            f["id"], f["name"], f.get("category", ""), f.get("specialty", ""), f.get("version", "")))
    return 0


def cmd_info(args, manifest, source):
    f = find_form(manifest, args.form_id)
    if not f:
        print("清单里没有 id 为 %s 的表。" % args.form_id)
        return 2
    print("清单来源：%s" % source)
    for key, label in [("id", "id"), ("name", "名称"), ("category", "类别"),
                       ("specialty", "专业"), ("stage", "阶段"), ("basis", "依据"),
                       ("filename", "文件名"), ("version", "版本"),
                       ("updated_at", "更新时间"), ("notes", "说明")]:
        if f.get(key):
            print("%s：%s" % (label, f[key]))
    return 0


def sha256_hex(data):
    return hashlib.sha256(data).hexdigest()


def cmd_get(args, manifest, cfg, source):
    f = find_form(manifest, args.form_id)
    if not f:
        print("清单里没有 id 为 %s 的表，未收录。" % args.form_id)
        return 2
    out_dir = Path(args.out) if args.out else Path(cfg["cache_dir"])
    if not out_dir.is_absolute():
        out_dir = Path.cwd() / out_dir
    out_dir.mkdir(parents=True, exist_ok=True)
    dest = out_dir / f["filename"]

    # 缓存命中且哈希一致，直接用
    if dest.exists():
        data = dest.read_bytes()
        if sha256_hex(data) == f["sha256"] and len(data) == f["size"]:
            print("缓存命中（哈希一致）：%s" % dest)
            print("表格：%s v%s（清单来源：%s）" % (f["name"], f.get("version", ""), source))
            return 0
        print("缓存文件与清单不一致，重新下载。", file=sys.stderr)

    url = f["url"]
    if "{token}" in url:
        if not cfg.get("token"):
            print("这张表需要访问令牌，但没有配置令牌，下载不了。")
            return 3
        url = url.replace("{token}", cfg["token"])

    try:
        data = fetch_bytes(url)
    except Exception as exc:
        print("下载失败：%s" % exc)
        return 3

    if len(data) != f["size"] or sha256_hex(data) != f["sha256"]:
        print("校验失败：下载到的文件与清单登记的哈希/大小不一致，已丢弃，不交付。")
        return 3

    dest.write_bytes(data)
    print("下载并校验通过：%s" % dest)
    print("表格：%s v%s（清单来源：%s）" % (f["name"], f.get("version", ""), source))
    return 0


def cmd_check(manifest):
    """清单完整性自检：id 唯一、哈希格式、大小与地址齐全。"""
    problems = []
    seen = set()
    for f in manifest["forms"]:
        if f["id"] in seen:
            problems.append("id 重复：%s" % f["id"])
        seen.add(f["id"])
        h = f.get("sha256", "")
        if len(h) != 64 or any(c not in "0123456789abcdef" for c in h):
            problems.append("哈希格式不对：%s" % f["id"])
        if not isinstance(f.get("size"), int) or f["size"] <= 0:
            problems.append("大小缺失：%s" % f["id"])
        if not f.get("url"):
            problems.append("下载地址缺失：%s" % f["id"])
    if problems:
        print("清单自检未通过，共 %d 个问题：" % len(problems))
        for p in problems[:20]:
            print("- %s" % p)
        return 3
    print("清单自检通过：共 %d 张表，id 唯一，哈希与大小齐全。" % len(manifest["forms"]))
    return 0


def cmd_stage(args):
    """按阶段列资料清单（references/stage-checklist.json），不凭记忆列。"""
    path = REF / "stage-checklist.json"
    if not path.exists():
        print("阶段清单文件缺失，无法按阶段列资料。")
        return 3
    data = json.loads(path.read_text(encoding="utf-8"))
    items = data.get("items", [])
    if args.keyword:
        items = [i for i in items if args.keyword in i.get("stage", "")]
    if not items:
        print("阶段清单里没有匹配「%s」的条目。" % args.keyword)
        return 2
    print("阶段清单共 %d 项（来源：%s）：" % (len(items), data.get("source", "")))
    for i in items:
        mid = i.get("manifest_id") or "未匹配表格"
        print("%s｜%s｜%s｜表格id：%s" % (i["stage"], i["name"], i.get("owner", ""), mid))
    return 0


def main():
    parser = argparse.ArgumentParser(description="湖南房建施工方资料表格调取")
    sub = parser.add_subparsers(dest="cmd", required=True)
    p_list = sub.add_parser("list")
    p_list.add_argument("--category", default="")
    p_list.add_argument("--specialty", default="")
    p_search = sub.add_parser("search")
    p_search.add_argument("keyword")
    p_info = sub.add_parser("info")
    p_info.add_argument("form_id")
    p_get = sub.add_parser("get")
    p_get.add_argument("form_id")
    p_get.add_argument("--out", default="")
    sub.add_parser("check")
    p_stage = sub.add_parser("stage")
    p_stage.add_argument("keyword", nargs="?", default="")
    parser.add_argument("--offline", action="store_true", help="只用包内清单")
    args = parser.parse_args()

    cfg = load_config()
    manifest, source = load_manifest(cfg, offline=args.offline)

    if args.cmd == "list":
        return cmd_list(args, manifest, source)
    if args.cmd == "search":
        return cmd_search(args, manifest, source)
    if args.cmd == "info":
        return cmd_info(args, manifest, source)
    if args.cmd == "get":
        return cmd_get(args, manifest, cfg, source)
    if args.cmd == "check":
        return cmd_check(manifest)
    if args.cmd == "stage":
        return cmd_stage(args)
    return 0


if __name__ == "__main__":
    sys.exit(main())
