#!/usr/bin/env python3
"""湖南房建施工方资料：查清单、查规范划分、调表校验与全流程检索工具。

用法：
  fetch_form.py check                         # 全库与交叉引用完整性自检
  fetch_form.py list [--category 类别] [--specialty 专业]
  fetch_form.py search <关键词...>            # 支持多关键词、按编号/id/别名精确优先
  fetch_form.py info <表格id>                 # 查看单张表详细元信息
  fetch_form.py get <表格id> [--out 目录]     # 优先内置精修模板，远程下载并校验SHA256
  fetch_form.py stage [阶段关键词] [--owner 单位]
  fetch_form.py division [关键词或编号]       # 查 GB 50300 附录B 10大分部标准8位编码
  fetch_form.py floor                         # 查看主体结构楼层27项配套资料包
  fetch_form.py sampling [关键词]             # 查看见证取样送检项目、口径与依据
  fetch_form.py archive [关键词]              # 查看长沙市城建档案馆归档目录
  fetch_form.py templates                     # 查看支持一键填充国标条款的检验批预设

可选参数（子命令前后均可放置）：
  --offline                                   # 仅使用包内清单，不请求远程清单

退出码：0 成功；2 未收录/无匹配；3 下载、校验或自检失败。
核心查询与下载仅依赖 Python 3 标准库。
"""

import argparse
import hashlib
import json
import math
import os
import re
import ssl
import sys
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

# Windows 终端 UTF-8 安全输出
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

ROOT = Path(__file__).resolve().parent.parent
REF = ROOT / "references"


def load_config():
    cfg_path = REF / "config.json"
    cfg = {}
    if cfg_path.exists():
        cfg = json.loads(cfg_path.read_text(encoding="utf-8"))
    cfg["manifest_url"] = os.environ.get("FORM_MANIFEST_URL") or cfg.get("manifest_url", "")
    cfg["token"] = os.environ.get("FORM_LIBRARY_TOKEN") or cfg.get("token", "")
    cfg["cache_dir"] = os.environ.get("FORM_CACHE_DIR") or cfg.get("cache_dir", "form-cache")
    return cfg


def redact_secret(text, token=""):
    s = str(text)
    if token:
        s = s.replace(token, "***")
    return re.sub(r'(token|key|secret|sig)=[^&\s]+', r'\1=***', s, flags=re.I)


def fetch_bytes(url, timeout=20, token=""):
    parts = urllib.parse.urlsplit(url)
    url = urllib.parse.urlunsplit(parts._replace(path=urllib.parse.quote(urllib.parse.unquote(parts.path))))
    req = urllib.request.Request(url, headers={"User-Agent": "hunan-fangjian-docs/0.2"})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return resp.read()
    except urllib.error.URLError as exc:
        if isinstance(getattr(exc, "reason", None), ssl.SSLCertVerificationError) and (REF / "cacert.pem").exists():
            ctx = ssl.create_default_context(cafile=str(REF / "cacert.pem"))
            with urllib.request.urlopen(req, timeout=timeout, context=ctx) as resp:
                return resp.read()
        raise RuntimeError(redact_secret(exc, token)) from None
    except Exception as exc:
        raise RuntimeError(redact_secret(exc, token)) from None


def load_manifest(cfg, offline=False):
    """优先远程清单，但绝不让旧版远程清单降级新版包内清单。"""
    bundled = json.loads((REF / "manifest.json").read_text(encoding="utf-8"))
    bundled_ver = bundled.get("updated_at", "")
    url = cfg.get("manifest_url", "")
    if url and not offline:
        try:
            remote = json.loads(fetch_bytes(url, timeout=10, token=cfg.get("token", "")).decode("utf-8"))
            if remote.get("schema") == "form-manifest/1" and isinstance(remote.get("forms"), list):
                remote_ver = remote.get("updated_at", "")
                if remote_ver >= bundled_ver:
                    return remote, "远程清单（更新于 %s）" % (remote_ver or "未知")
                print(
                    "提示：远程清单版本（%s）早于包内清单（%s），已使用包内新版清单。" % (remote_ver or "未知", bundled_ver),
                    file=sys.stderr,
                )
            else:
                print("提示：远程清单格式不对，已改用包内清单。", file=sys.stderr)
        except Exception as exc:
            print("提示：远程清单拉取失败（%s），已改用包内清单。" % redact_secret(exc, cfg.get("token", "")), file=sys.stderr)
    return bundled, "包内清单（更新于 %s）" % (bundled_ver or "未知")


def find_form(manifest, form_id):
    for f in manifest["forms"]:
        if f["id"] == form_id:
            return f
    return None


def sha256_hex(data):
    return hashlib.sha256(data).hexdigest()


def _convert_xls_bytes_to_clean_xlsx(xls_bytes, dest_xlsx):
    """当远程尚未部署 .xlsx、回退拉取旧 .xls 时，本地自动转为无遮挡 .xlsx。"""
    try:
        import openpyxl
        import xlrd
        from openpyxl.styles import Alignment, Border, Font, Side
        from openpyxl.utils import get_column_letter
    except ImportError:
        return False

    rb = xlrd.open_workbook(file_contents=xls_bytes, formatting_info=True)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    h_map = {0: "general", 1: "left", 2: "center", 3: "right", 4: "fill", 5: "justify"}
    v_map = {0: "top", 1: "center", 2: "bottom", 3: "justify"}
    b_map = {0: None, 1: "thin", 2: "medium", 3: "dashed", 4: "dotted", 5: "thick", 6: "double"}

    for s_idx in range(rb.nsheets):
        rs = rb.sheet_by_index(s_idx)
        ws = wb.create_sheet(title=rs.name[:31] or f"Sheet{s_idx+1}")
        children = set()
        spans = {}
        for r1, r2, c1, c2 in rs.merged_cells:
            spans[(r1, c1)] = (r2 - r1, c2 - c1)
            for rr in range(r1, r2):
                for cc in range(c1, c2):
                    if (rr, cc) != (r1, c1):
                        children.add((rr, cc))
        col_w = {}
        for c in range(rs.ncols):
            ci = rs.colinfo_map.get(c)
            w = round(ci.width / 256.0, 2) if ci and ci.width > 0 else 8.43
            col_w[c] = w
            ws.column_dimensions[get_column_letter(c + 1)].width = w
        row_texts = {r: [] for r in range(rs.nrows)}
        for r in range(rs.nrows):
            for c in range(rs.ncols):
                val = rs.cell_value(r, c)
                xf = rb.xf_list[rs.cell_xf_index(r, c)]
                xfont = rb.font_list[xf.font_index]
                cell = ws.cell(r + 1, c + 1)
                if (r, c) not in children and val != "":
                    if isinstance(val, float) and val.is_integer():
                        val = int(val)
                    cell.value = val
                fs = max(8.0, round(xfont.height / 20.0, 1))
                cell.font = Font(name=xfont.name or "宋体", size=fs, bold=bool(xfont.bold))
                ha = h_map.get(xf.alignment.hor_align, "left")
                if ha == "general":
                    ha = "center" if isinstance(val, (int, float)) else "left"
                cell.alignment = Alignment(horizontal=ha, vertical=v_map.get(xf.alignment.vert_align, "center"), wrap_text=True)
                b = xf.border
                bs = {}
                for attr, bv in [("left", b.left_line_style), ("right", b.right_line_style),
                                 ("top", b.top_line_style), ("bottom", b.bottom_line_style)]:
                    if b_map.get(bv):
                        bs[attr] = Side(border_style=b_map[bv], color="000000")
                if bs:
                    cell.border = Border(**bs)
                if (r, c) not in children and cell.value is not None and str(cell.value) != "":
                    rspan, cspan = spans.get((r, c), (1, 1))
                    if rspan == 1:
                        sw = sum(col_w.get(cc, 8.43) for cc in range(c, c + cspan))
                        row_texts[r].append((str(cell.value), sw, fs))
        for r1, r2, c1, c2 in rs.merged_cells:
            if r2 > r1 and c2 > c1:
                ws.merge_cells(start_row=r1 + 1, start_column=c1 + 1, end_row=r2, end_column=c2)
        for r in range(rs.nrows):
            ri = rs.rowinfo_map.get(r)
            orig_h = round(ri.height / 20.0, 1) if ri and ri.height > 0 else 21.0
            max_lines, max_fs = 1, 10.0
            for txt, sw, fs in row_texts[r]:
                max_fs = max(max_fs, fs)
                eff_w = max(4.0, (sw - 1.2) * (10.0 / max(8.0, fs)))
                lines = 0
                for para in txt.split("\n"):
                    dw = sum(2.1 if ord(ch) > 127 else 1.05 for ch in para)
                    lines += max(1, math.ceil(dw / eff_w)) if para else 1
                max_lines = max(max_lines, lines)
            ws.row_dimensions[r + 1].height = round(max(orig_h, 21.0, max_lines * max(14.5, max_fs * 1.52) + 8.0), 1)
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if sum(col_w.values()) > 130 else ws.ORIENTATION_PORTRAIT
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.print_options.horizontalCentered = True
    wb.save(dest_xlsx)
    return True


def cmd_list(args, manifest, source):
    forms = manifest["forms"]
    if args.category:
        forms = [f for f in forms if args.category in f.get("category", "")]
    if args.specialty:
        forms = [f for f in forms if args.specialty in f.get("specialty", "")]
    print("清单来源：%s，共 %d 张表" % (source, len(forms)))
    for f in forms:
        tag = "[内置精修]" if f.get("bundled_template") else ""
        print("%-24s %s｜%s｜%s｜v%s %s" % (
            f["id"], f["name"], f.get("category", ""), f.get("specialty", ""), f.get("version", ""), tag))
    return 0


def cmd_search(args, manifest, source):
    raw_kw = " ".join(args.keywords).strip()
    tokens = [t.lower() for t in re.split(r"\s+", raw_kw) if t]
    kw = raw_kw.lower()
    hits = []
    for f in manifest["forms"]:
        hay = " ".join([
            f.get("id", ""), f.get("name", ""), f.get("filename", ""),
            f.get("category", ""), f.get("specialty", ""),
            f.get("stage", ""), f.get("basis", ""), f.get("notes", ""),
        ] + f.get("aliases", [])).lower()
        if all(t in hay for t in tokens):
            hits.append(f)
    if not hits:
        print("清单里没有找到与「%s」相关的表（清单来源：%s）。" % (raw_kw, source))
        print("可用 list 查看全部清单，或换更简短的关键词检索。")
        return 2

    def rank(f):
        if kw == f["id"].lower() or kw in [a.lower() for a in f.get("aliases", [])]:
            return (0, f["id"])
        if kw == f.get("name", "").lower():
            return (1, f["id"])
        if kw in f.get("name", "").lower():
            return (2, f["id"])
        return (3, f["id"])

    hits.sort(key=rank)
    print("找到 %d 张表（清单来源：%s）：" % (len(hits), source))
    for f in hits:
        tag = "[内置]" if f.get("bundled_template") else ""
        print("%-24s %s｜%s｜%s｜v%s %s" % (
            f["id"], f["name"], f.get("category", ""), f.get("specialty", ""), f.get("version", ""), tag))
    return 0


def cmd_info(args, manifest, source):
    f = find_form(manifest, args.form_id)
    if not f:
        print("清单里没有 id 为 %s 的表。" % args.form_id)
        return 2
    print("清单来源：%s" % source)
    for key, label in [("id", "id"), ("name", "名称"), ("category", "类别"),
                       ("specialty", "专业"), ("stage", "阶段"), ("basis", "依据"),
                       ("filename", "文件名"), ("format", "格式"), ("version", "版本"),
                       ("updated_at", "更新时间"), ("bundled_template", "内置模板"), ("notes", "说明")]:
        if f.get(key):
            print("%s：%s" % (label, f[key]))
    if f.get("aliases"):
        print("别名：%s" % "、".join(f["aliases"]))
    return 0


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

    # 1. 优先使用技能包内置精修模板（零延迟、离线可用、哈希强校验）
    bundled_rel = f.get("bundled_template")
    if bundled_rel:
        tpl_path = REF / bundled_rel
        if tpl_path.exists():
            data = tpl_path.read_bytes()
            if sha256_hex(data) == f["sha256"] and len(data) == f["size"]:
                dest.write_bytes(data)
                print("内置精修模板校验通过：%s" % dest)
                print("表格：%s v%s｜依据：%s（清单来源：%s）" % (f["name"], f.get("version", ""), f.get("basis", ""), source))
                return 0

    # 2. 本地缓存命中且哈希一致
    if dest.exists():
        data = dest.read_bytes()
        if sha256_hex(data) == f["sha256"] and len(data) == f["size"]:
            print("缓存命中（哈希一致）：%s" % dest)
            print("表格：%s v%s｜依据：%s（清单来源：%s）" % (f["name"], f.get("version", ""), f.get("basis", ""), source))
            return 0
        print("缓存文件与清单不一致，重新获取。", file=sys.stderr)

    # 3. 下载主地址（无遮挡 .xlsx）
    token = cfg.get("token", "")
    url = f["url"]
    if "{token}" in url:
        if not token:
            print("这张表需要访问令牌，但没有配置令牌，下载不了。")
            return 3
        url = url.replace("{token}", token)

    primary_err = None
    try:
        data = fetch_bytes(url, token=token)
        if len(data) == f["size"] and sha256_hex(data) == f["sha256"]:
            dest.write_bytes(data)
            print("下载并校验通过：%s" % dest)
            print("表格：%s v%s｜依据：%s（清单来源：%s）" % (f["name"], f.get("version", ""), f.get("basis", ""), source))
            return 0
        primary_err = "主文件哈希或大小与清单不一致"
    except Exception as exc:
        primary_err = str(exc)

    # 4. 兼容兜底：若远程站点尚未重新部署 .xlsx，则拉取已验证的 legacy .xls 并自动转为无遮挡 .xlsx
    if f.get("legacy_url") and f.get("legacy_sha256") and f.get("legacy_size"):
        lurl = f["legacy_url"]
        if "{token}" in lurl:
            if not token:
                print("下载失败：%s" % primary_err)
                return 3
            lurl = lurl.replace("{token}", token)
        try:
            ldata = fetch_bytes(lurl, token=token)
            if len(ldata) != f["legacy_size"] or sha256_hex(ldata) != f["legacy_sha256"]:
                print("校验失败：远程原件哈希/大小与清单不一致，已丢弃，不交付。")
                return 3
            if dest.suffix.lower() == ".xlsx" and _convert_xls_bytes_to_clean_xlsx(ldata, dest):
                print("已从远程原件校验下载并自动修复排版转为 .xlsx：%s" % dest)
                print("表格：%s v%s｜依据：%s（清单来源：%s）" % (f["name"], f.get("version", ""), f.get("basis", ""), source))
                return 0
            # 若环境缺 openpyxl/xlrd，则交付已校验的 .xls 原件
            legacy_dest = out_dir / f["legacy_filename"]
            legacy_dest.write_bytes(ldata)
            print("下载并校验通过（.xls 原件，当前环境未安装 openpyxl/xlrd 无法自动转修）：%s" % legacy_dest)
            print("表格：%s v%s｜依据：%s（清单来源：%s）" % (f["name"], f.get("version", ""), f.get("basis", ""), source))
            return 0
        except Exception as exc2:
            print("下载失败（主链：%s；回退链：%s）" % (primary_err, exc2))
            return 3

    print("下载或校验失败：%s（已拒绝交付未通过校验的文件）。" % primary_err)
    return 3


def cmd_check(manifest):
    """全库完整性与交叉引用自检。"""
    problems = []
    seen = set()
    m_ids = {}
    for f in manifest["forms"]:
        fid = f["id"]
        if fid in seen:
            problems.append("manifest id 重复：%s" % fid)
        seen.add(fid)
        m_ids[fid] = f
        h = f.get("sha256", "")
        if len(h) != 64 or any(c not in "0123456789abcdef" for c in h):
            problems.append("哈希格式不对：%s" % fid)
        if not isinstance(f.get("size"), int) or f["size"] <= 0:
            problems.append("大小缺失：%s" % fid)
        if not f.get("url"):
            problems.append("下载地址缺失：%s" % fid)
        if f.get("bundled_template"):
            tp = REF / f["bundled_template"]
            if not tp.exists():
                problems.append("内置模板文件缺失：%s -> %s" % (fid, f["bundled_template"]))
            else:
                b = tp.read_bytes()
                if sha256_hex(b) != h or len(b) != f["size"]:
                    problems.append("内置模板哈希与清单不一致：%s" % fid)

    # 校验 division-codes.json
    div_path = REF / "division-codes.json"
    div_codes = {}
    if not div_path.exists():
        problems.append("缺少 references/division-codes.json")
    else:
        div_data = json.loads(div_path.read_text(encoding="utf-8"))
        div_codes = div_data.get("codes", {})
        for k, v in div_codes.items():
            if not re.fullmatch(r"\d{8}", k):
                problems.append("division-codes 非标准8位编码：%s" % k)
            if not v.get("name"):
                problems.append("division-codes 缺名称：%s" % k)

    # 校验 floor-package.json 交叉引用
    fp_path = REF / "floor-package.json"
    if fp_path.exists():
        fp = json.loads(fp_path.read_text(encoding="utf-8"))
        for item in fp.get("条目", []):
            mids = item.get("manifest_ids") or [x.strip() for x in item.get("manifest_id", "").split("/") if x.strip()]
            for mid in mids:
                if mid not in m_ids:
                    problems.append("floor-package 序%s 引用了不存在的 manifest_id：%s" % (item.get("序"), mid))
            dc = item.get("division_code")
            if dc:
                if dc not in div_codes:
                    problems.append("floor-package 序%s 引用了不存在的 division_code：%s" % (item.get("序"), dc))
                elif div_codes[dc]["name"] != item.get("资料"):
                    problems.append("floor-package 序%s 名称与 division-codes 不一致：%s vs %s" % (
                        item.get("序"), item.get("资料"), div_codes[dc]["name"]))
            elif item.get("类别") == "检验批":
                problems.append("floor-package 序%s 检验批缺少 division_code" % item.get("序"))

    # 校验 stage-checklist.json 交叉引用
    sc_path = REF / "stage-checklist.json"
    if sc_path.exists():
        sc = json.loads(sc_path.read_text(encoding="utf-8"))
        for item in sc.get("items", []):
            mid = item.get("manifest_id")
            if mid and mid not in m_ids:
                problems.append("stage-checklist 引用了不存在的 manifest_id：%s（%s）" % (mid, item.get("name")))

    # 校验 sampling-plan.json 交叉引用
    sp_path = REF / "sampling-plan.json"
    if sp_path.exists():
        sp = json.loads(sp_path.read_text(encoding="utf-8"))
        for item in sp.get("条目", []):
            mid = item.get("manifest_id")
            if mid and mid not in m_ids:
                problems.append("sampling-plan 引用了不存在的 manifest_id：%s" % mid)

    # 校验 inspection-templates.json 交叉引用
    it_path = REF / "inspection-templates.json"
    it_presets = {}
    if it_path.exists():
        it = json.loads(it_path.read_text(encoding="utf-8"))
        it_presets = it.get("presets", {})
        for code in it_presets:
            if code not in div_codes:
                problems.append("inspection-templates 预设编号不在 division-codes 中：%s" % code)

    # 校验 forms-guide.json（318 张全覆盖）
    fg_path = REF / "forms-guide.json"
    if not fg_path.exists():
        problems.append("缺少 references/forms-guide.json")
    else:
        fg = json.loads(fg_path.read_text(encoding="utf-8")).get("guides", {})
        for mid in m_ids:
            if mid not in fg:
                problems.append("forms-guide 缺少表格实操指南：%s" % mid)

    # 校验 scenario-playbooks.json 交叉引用
    spb_path = REF / "scenario-playbooks.json"
    spb_count = 0
    if not spb_path.exists():
        problems.append("缺少 references/scenario-playbooks.json")
    else:
        spb = json.loads(spb_path.read_text(encoding="utf-8")).get("scenarios", [])
        spb_count = len(spb)
        for sc in spb:
            for item in sc.get("forms", []):
                if item.get("form_id") not in m_ids:
                    problems.append("scenario-playbooks[%s] 引用了不存在的 form_id：%s" % (sc.get("id"), item.get("form_id")))
            for pitem in sc.get("inspection_presets", []):
                if pitem.get("code") not in it_presets:
                    problems.append("scenario-playbooks[%s] 引用了不存在的 preset：%s" % (sc.get("id"), pitem.get("code")))

    if problems:
        print("清单自检未通过，共 %d 个问题：" % len(problems))
        for p in problems[:30]:
            print("- %s" % p)
        return 3
    print("清单自检通过：共 %d 张表（内置精修 %d 份），%d 条标准划分编码，%d 大场景剧本，全部交叉引用一致。" % (
        len(manifest["forms"]),
        sum(1 for f in manifest["forms"] if f.get("bundled_template")),
        len(div_codes),
        spb_count,
    ))
    return 0


def cmd_stage(args):
    path = REF / "stage-checklist.json"
    if not path.exists():
        print("阶段清单文件缺失，无法按阶段列资料。")
        return 3
    data = json.loads(path.read_text(encoding="utf-8"))
    items = data.get("items", [])
    if args.keyword:
        kw = args.keyword.lower()
        items = [i for i in items if kw in i.get("stage", "").lower() or kw in i.get("name", "").lower()]
    if args.owner:
        items = [i for i in items if args.owner in i.get("owner", "")]
    if not items:
        print("阶段清单里没有匹配「%s」的条目。" % (args.keyword or args.owner))
        return 2
    print("阶段清单共 %d 项（来源：%s）：" % (len(items), data.get("source", "")))
    for i in items:
        mid = i.get("manifest_id") or ("汇总/外单位文件" if i.get("note") else "未匹配空白表")
        note = ("｜备注：" + i["note"]) if i.get("note") else ""
        print("%s｜%s｜%s｜表格id：%s%s" % (i["stage"], i["name"], i.get("owner", ""), mid, note))
    return 0


def cmd_division(args):
    path = REF / "division-codes.json"
    if not path.exists():
        print("划分编码文件缺失。")
        return 3
    data = json.loads(path.read_text(encoding="utf-8"))
    codes = data.get("codes", {})
    raw_kw = " ".join(args.keywords).strip()
    tokens = [t.lower() for t in re.split(r"\s+", raw_kw) if t]
    hits = []
    for code, info in codes.items():
        hay = " ".join([
            code, info.get("name", ""), info.get("division", ""),
            info.get("subdivision", ""), info.get("subitem", ""), info.get("standard", ""),
        ]).lower()
        if not tokens or all(t in hay for t in tokens):
            hits.append((code, info))
    if not hits:
        print("划分编码库中没有找到与「%s」匹配的条目。" % raw_kw)
        return 2
    # 编号精确命中排前
    hits.sort(key=lambda x: (0 if x[0] == raw_kw else 1, x[0]))
    print("匹配到 %d 条 GB 50300 附录B 标准检验批编码：" % len(hits))
    limit = 60 if not tokens else 100
    for code, info in hits[:limit]:
        print("%s｜%s｜%s｜%s｜依据：%s" % (
            code, info.get("division", ""), info.get("subdivision", ""), info["name"], info.get("standard", "")))
    if len(hits) > limit:
        print("...（共 %d 条，请加关键词缩小范围，如：division 0201 或 division 钢筋）" % len(hits))
    return 0


def cmd_floor():
    path = REF / "floor-package.json"
    if not path.exists():
        print("楼层资料包文件缺失。")
        return 3
    data = json.loads(path.read_text(encoding="utf-8"))
    items = data.get("条目", [])
    print("%s（共 %d 项）：" % (data.get("包名", "楼层资料包"), len(items)))
    for i in items:
        dc = ("｜划分编号：" + i["division_code"]) if i.get("division_code") else ""
        print("%02d｜[%s] %s｜表格id：%s%s｜时机：%s" % (
            i["序"], i["类别"], i["资料"], i["manifest_id"], dc, i["时机"]))
    return 0


def cmd_sampling(args):
    path = REF / "sampling-plan.json"
    if not path.exists():
        print("送检项目库缺失。")
        return 3
    data = json.loads(path.read_text(encoding="utf-8"))
    items = data.get("条目", [])
    kw = (args.keyword or "").strip().lower()
    if kw:
        items = [i for i in items if kw in (i.get("送检项目", "") + i.get("类别", "") + i.get("依据", "")).lower()]
    if not items:
        print("送检项目库中没有匹配「%s」的条目。" % args.keyword)
        return 2
    print("见证取样送检清单（共 %d 项，见证比例不低于 30%%）：" % len(items))
    for idx, i in enumerate(items, 1):
        mid = i.get("manifest_id") or "第三方检测报告（委托可用 hn2020-shi2020-24a）"
        print("%02d｜[%s] %s｜口径：%s｜依据：%s｜表格id：%s" % (
            idx, i["类别"], i["送检项目"], i["取样口径"], i["依据"], mid))
    return 0


def cmd_archive(args):
    path = REF / "changsha-archive.json"
    if not path.exists():
        print("归档目录文件缺失。")
        return 3
    data = json.loads(path.read_text(encoding="utf-8"))
    cats = data.get("分类", [])
    kw = (args.keyword or "").strip().lower()
    shown = 0
    print("%s（%s）：" % (data.get("清单名", "归档目录"), data.get("updated_at", "")))
    for cat in cats:
        cname = cat.get("类别", "")
        contents = cat.get("内容", [])
        if kw and kw not in cname.lower() and not any(kw in c.lower() for c in contents):
            continue
        shown += 1
        print("\n【%s】" % cname)
        for c in contents:
            if not kw or kw in cname.lower() or kw in c.lower():
                print("  - %s" % c)
    if not shown:
        print("归档目录中没有匹配「%s」的条目。" % args.keyword)
        return 2
    return 0


def cmd_templates(manifest):
    it_path = REF / "inspection-templates.json"
    if it_path.exists():
        it = json.loads(it_path.read_text(encoding="utf-8"))
        presets = it.get("presets", {})
        print("支持 fill_form.py fill-lot --preset 一键灌入国标检查项的检验批预设（共 %d 个）：" % len(presets))
        for code, p in sorted(presets.items()):
            print("  %s｜%s（主控 %d 项 / 一般 %d 项）｜%s" % (
                code, p["title"], len(p["main_items"]), len(p["general_items"]), p["standard"]))
    bundled = [f for f in manifest["forms"] if f.get("bundled_template")]
    print("\n内置本地精修 .xlsx 模板（共 %d 份，离线秒出）：" % len(bundled))
    for f in bundled:
        print("  %-24s %s" % (f["id"], f["name"]))
    return 0


def main():
    common = argparse.ArgumentParser(add_help=False)
    common.add_argument("--offline", action="store_true", help="只用包内清单")

    parser = argparse.ArgumentParser(description="湖南房建施工方资料：查清单、查划分、调表与校验", parents=[common])
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_list = sub.add_parser("list", parents=[common])
    p_list.add_argument("--category", default="")
    p_list.add_argument("--specialty", default="")

    p_search = sub.add_parser("search", parents=[common])
    p_search.add_argument("keywords", nargs="+")

    p_info = sub.add_parser("info", parents=[common])
    p_info.add_argument("form_id")

    p_get = sub.add_parser("get", parents=[common])
    p_get.add_argument("form_id")
    p_get.add_argument("--out", default="")

    sub.add_parser("check", parents=[common])

    p_stage = sub.add_parser("stage", parents=[common])
    p_stage.add_argument("keyword", nargs="?", default="")
    p_stage.add_argument("--owner", default="")

    p_div = sub.add_parser("division", parents=[common])
    p_div.add_argument("keywords", nargs="*")

    sub.add_parser("floor", parents=[common])

    p_samp = sub.add_parser("sampling", parents=[common])
    p_samp.add_argument("keyword", nargs="?", default="")

    p_arch = sub.add_parser("archive", parents=[common])
    p_arch.add_argument("keyword", nargs="?", default="")

    sub.add_parser("templates", parents=[common])

    args = parser.parse_args()

    # 不依赖 manifest 的本地参考库命令直接执行
    if args.cmd == "stage":
        return cmd_stage(args)
    if args.cmd == "division":
        return cmd_division(args)
    if args.cmd == "floor":
        return cmd_floor()
    if args.cmd == "sampling":
        return cmd_sampling(args)
    if args.cmd == "archive":
        return cmd_archive(args)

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
    if args.cmd == "templates":
        return cmd_templates(manifest)
    return 0


if __name__ == "__main__":
    sys.exit(main())
