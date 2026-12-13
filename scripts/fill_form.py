#!/usr/bin/env python3
"""湖南房建施工方资料：确定性填表、自动行高防遮挡、六表台账生成与排版体检工具。

用法：
  # 1. 一键生成标准无遮挡检验批（施2020-08）及配套原始记录（施2020-09）
  fill_form.py fill-lot --preset 02010204 --project "XX小区1#楼" --contractor "XX建设集团" \
      --part "3层墙柱及梁板" --capacity "1层/85t" --out out/3层钢筋安装检验批.xlsx --with-raw

  # 2. 用完整 JSON 数据生成自定义检验批（支持任意条数主控/一般项目）
  fill_form.py fill-lot --data lot.json --out out/检验批.xlsx

  # 3. 通用填表（任意 manifest 表格，按标签名或坐标自动填值 + 重算行高防遮挡）
  fill_form.py fill-form --form-id hn2020-shi2020-56 --data form.json --out out/隐蔽验收.xlsx

  # 4. 生成六表《工程进度与资料台账》工作簿
  fill_form.py build-ledger --out out/工程进度台账.xlsx [--data ledger.json]

  # 5. 排版与防遮挡体检（交付前必跑，确保 0 遮挡、0 合并格写丢、A4 完整打印）
  fill_form.py audit-xlsx out/3层钢筋安装检验批.xlsx

退出码：0 成功/体检通过；1 体检不通过或参数错误；2 未找到模板/预设。
"""

import argparse
import json
import math
import re
import sys
from pathlib import Path

# Windows 终端 UTF-8 安全输出
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import column_index_from_string, get_column_letter
except ImportError:
    print("错误：需要安装 openpyxl 才能生成或校验 .xlsx 表格（请执行：pip install openpyxl）。", file=sys.stderr)
    sys.exit(3)

ROOT = Path(__file__).resolve().parent.parent
REF = ROOT / "references"
TPL_DIR = REF / "templates"

THIN = Side(border_style="thin", color="000000")
BORDER_ALL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BORDER_NONE = Border()

FONT_TITLE = Font(name="黑体", size=16, bold=True)
FONT_SUBTITLE = Font(name="宋体", size=10, bold=False)
FONT_BOLD = Font(name="宋体", size=10, bold=True)
FONT_BODY = Font(name="宋体", size=10, bold=False)
FONT_NOTE = Font(name="宋体", size=9, bold=False)

ALIGN_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_L = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_R = Alignment(horizontal="right", vertical="center", wrap_text=True)
ALIGN_LT = Alignment(horizontal="left", vertical="top", wrap_text=True)


def text_display_width(s: str) -> float:
    w = 0.0
    for ch in s:
        w += 2.1 if ord(ch) > 127 else 1.05
    return w


def estimate_text_height(text: str, col_w: float, font_size: float = 10.0, pad: float = 8.0) -> float:
    if not text:
        return 0.0
    fs = font_size or 10.0
    eff_w = max(4.0, (col_w - 1.2) * (10.0 / max(8.0, fs)))
    total_lines = 0
    for para in str(text).split("\n"):
        if not para:
            total_lines += 1
        else:
            total_lines += max(1, math.ceil(text_display_width(para) / eff_w))
    line_h = max(14.5, fs * 1.52)
    return round(total_lines * line_h + pad, 1)


def get_col_width(ws, col_idx: int) -> float:
    letter = get_column_letter(col_idx)
    dim = ws.column_dimensions.get(letter)
    if dim and dim.width:
        return float(dim.width)
    return 8.43


def get_merge_info(ws):
    """返回 (top_left_to_span, child_to_top_left)。"""
    spans = {}
    children = {}
    for rng in ws.merged_cells.ranges:
        r1, c1, r2, c2 = rng.min_row, rng.min_col, rng.max_row, rng.max_col
        spans[(r1, c1)] = (r2 - r1 + 1, c2 - c1 + 1)
        for rr in range(r1, r2 + 1):
            for cc in range(c1, c2 + 1):
                if (rr, cc) != (r1, c1):
                    children[(rr, cc)] = (r1, c1)
    return spans, children


def autofit_sheet_heights(ws, min_row_height: float = 22.0, pad: float = 8.0):
    """按全表内容与合并列宽自动重算安全行高，彻底消除文字遮挡。"""
    spans, children = get_merge_info(ws)
    row_h = {}
    for r in range(1, ws.max_row + 1):
        curr = ws.row_dimensions[r].height
        base_h = float(curr) if curr else min_row_height
        needed = base_h
        for c in range(1, ws.max_column + 1):
            if (r, c) in children:
                continue
            cell = ws.cell(r, c)
            val = cell.value
            if val is None or str(val) == "":
                continue
            # 公式不按公式文本估算行高
            if isinstance(val, str) and val.startswith("="):
                continue
            rspan, cspan = spans.get((r, c), (1, 1))
            if rspan == 1:
                span_w = sum(get_col_width(ws, cc) for cc in range(c, c + cspan))
                fs = float(cell.font.size) if cell.font and cell.font.size else 10.0
                h = estimate_text_height(str(val), span_w, font_size=fs, pad=pad)
                if h > needed:
                    needed = h
                # 强制开启自动换行，避免横向截断
                if cell.alignment:
                    al = cell.alignment
                    if not al.wrap_text:
                        cell.alignment = Alignment(
                            horizontal=al.horizontal, vertical=al.vertical,
                            wrap_text=True, shrink_to_fit=False,
                        )
                else:
                    cell.alignment = ALIGN_L
        row_h[r] = round(needed, 1)

    # 校验跨多行合并单元格的总高度
    for (r1, c1), (rspan, cspan) in spans.items():
        if rspan > 1:
            cell = ws.cell(r1, c1)
            val = cell.value
            if val is None or str(val) == "" or (isinstance(val, str) and val.startswith("=")):
                continue
            span_w = sum(get_col_width(ws, cc) for cc in range(c1, c1 + cspan))
            fs = float(cell.font.size) if cell.font and cell.font.size else 10.0
            need_total = estimate_text_height(str(val), span_w, font_size=fs, pad=pad)
            curr_total = sum(row_h.get(rr, min_row_height) for rr in range(r1, r1 + rspan))
            if need_total > curr_total:
                extra = (need_total - curr_total) / rspan
                for rr in range(r1, r1 + rspan):
                    row_h[rr] = round(row_h.get(rr, min_row_height) + extra, 1)

    for r, h in row_h.items():
        ws.row_dimensions[r].height = h


def apply_a4_print(ws, landscape=False, repeat_rows=None):
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if landscape else ws.ORIENTATION_PORTRAIT
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = 0.4
    ws.page_margins.right = 0.4
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5
    ws.page_margins.header = 0.2
    ws.page_margins.footer = 0.2
    if repeat_rows:
        ws.print_title_rows = repeat_rows


def style_range(ws, r1, r2, c1, c2, border=BORDER_ALL, font=None, align=None, fill=None):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(r, c)
            if border is not None:
                cell.border = border
            if font is not None:
                cell.font = font
            if align is not None:
                cell.alignment = align
            if fill is not None:
                cell.fill = fill


def merge_and_set(ws, r1, c1, r2, c2, value="", font=FONT_BODY, align=ALIGN_C, border=BORDER_ALL, fill=None):
    if r1 != r2 or c1 != c2:
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    style_range(ws, r1, r2, c1, c2, border=border, font=font, align=align, fill=fill)
    ws.cell(r1, c1, value)


def audit_workbook(path: Path):
    """全面体检 .xlsx 排版质量，返回问题列表（空列表表示 100% 通过）。"""
    wb = openpyxl.load_workbook(path, data_only=False)
    issues = []
    for sname in wb.sheetnames:
        ws = wb[sname]
        spans, children = get_merge_info(ws)

        # 1. 检查合并单元格非左上角隐藏脏数据
        for (r, c), tl in children.items():
            v = ws.cell(r, c).value
            if v is not None and str(v) != "":
                issues.append(f"[{sname}] 单元格 {get_column_letter(c)}{r} 位于合并区内部（主格 {get_column_letter(tl[1])}{tl[0]}）却含数据，打开后将被遮挡隐藏")

        # 2. 检查行高与文本高度是否发生垂直截断遮挡
        for r in range(1, ws.max_row + 1):
            rh = ws.row_dimensions[r].height
            actual_h = float(rh) if rh else 15.0
            for c in range(1, ws.max_column + 1):
                if (r, c) in children:
                    continue
                cell = ws.cell(r, c)
                v = cell.value
                if v is None or str(v) == "" or (isinstance(v, str) and v.startswith("=")):
                    continue
                s = str(v)
                rspan, cspan = spans.get((r, c), (1, 1))
                span_w = sum(get_col_width(ws, cc) for cc in range(c, c + cspan))
                fs = float(cell.font.size) if cell.font and cell.font.size else 10.0

                # 长文本未开 wrap_text
                if text_display_width(s) > span_w - 0.5 and (not cell.alignment or not cell.alignment.wrap_text):
                    issues.append(f"[{sname}] {cell.coordinate} 文本超宽且未开启自动换行（wrap_text），可能被相邻格遮挡")

                # 预估最小防遮挡高度（宽松检测阈值 pad=4）
                need_h = estimate_text_height(s, span_w, font_size=fs, pad=4.0)
                if rspan == 1:
                    if actual_h + 1.0 < need_h:
                        issues.append(f"[{sname}] 第{r}行 {cell.coordinate} 存在遮挡风险：当前行高 {actual_h:.1f}pt < 文本所需 {need_h:.1f}pt（文本：{s[:20]!r}）")
                else:
                    total_h = sum(float(ws.row_dimensions[rr].height or 15.0) for rr in range(r, r + rspan))
                    if total_h + 1.0 < need_h:
                        issues.append(f"[{sname}] 合并区 {cell.coordinate}（跨{rspan}行）总高 {total_h:.1f}pt < 所需 {need_h:.1f}pt")

        # 3. 检查打印设置
        if not ws.sheet_properties.pageSetUpPr.fitToPage or ws.page_setup.fitToWidth != 1:
            issues.append(f"[{sname}] 未开启 A4 宽度自适应一页打印（fitToPage=True, fitToWidth=1），打印时可能被拆列分页")
        if ws.page_setup.fitToHeight == 1 and ws.max_row > 32:
            issues.append(f"[{sname}] 行数较多（{ws.max_row}行）却强制缩放到 1 页高（fitToHeight=1），可能导致字体过小看不清")
    return issues


def resolve_preset(preset_key: str):
    it_path = REF / "inspection-templates.json"
    div_path = REF / "division-codes.json"
    presets = json.loads(it_path.read_text("utf-8")).get("presets", {}) if it_path.exists() else {}
    div_codes = json.loads(div_path.read_text("utf-8")).get("codes", {}) if div_path.exists() else {}

    key = preset_key.strip()
    if key in presets:
        return key, presets[key], div_codes.get(key, {})

    # 按关键词模糊匹配预设
    matches = []
    for code, p in presets.items():
        if key in p["title"] or key in code:
            matches.append((code, p))
    if len(matches) == 1:
        code, p = matches[0]
        return code, p, div_codes.get(code, {})
    if len(matches) > 1:
        print("预设关键词「%s」命中多项，请指定准确 8 位编码：" % key, file=sys.stderr)
        for c, p in matches:
            print("  %s｜%s" % (c, p["title"]), file=sys.stderr)
        return None, None, None

    # 若不在预设中但在 division-codes 中，返回基础元数据（空白条目框架）
    if key in div_codes:
        info = div_codes[key]
        return key, {
            "title": info["name"],
            "standard": info.get("standard", ""),
            "main_items": [],
            "general_items": [],
        }, info
    return None, None, None


def build_filled_inspection_lot(data: dict, out_path: Path):
    """基于湘质监统编 施2020-08 标准 10 列无遮挡版式生成检验批，支持任意条数动态行高。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "检验批质量验收记录"

    widths = [5.0, 5.0, 6.5, 20.0, 16.0, 10.0, 13.0, 12.0, 10.0, 11.0]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    form_code = data.get("form_code", "湘质监统编\n施2020-08")
    title = data.get("title", "检验批质量验收记录")
    lot_no = data.get("lot_no", "")

    merge_and_set(ws, 1, 9, 1, 10, form_code, font=FONT_SUBTITLE, align=ALIGN_R, border=BORDER_NONE)
    ws.row_dimensions[1].height = 30
    merge_and_set(ws, 2, 1, 2, 10, title, font=FONT_TITLE, align=ALIGN_C, border=BORDER_NONE)
    ws.row_dimensions[2].height = 34
    merge_and_set(ws, 3, 7, 3, 10, f"编号：{lot_no}", font=FONT_BODY, align=ALIGN_L, border=BORDER_NONE)
    ws.row_dimensions[3].height = 24

    # 表头 4 行
    merge_and_set(ws, 4, 1, 4, 3, "单位（子单位）\n工程名称", font=FONT_BODY, align=ALIGN_C)
    merge_and_set(ws, 4, 4, 4, 4, data.get("project_name", ""), font=FONT_BODY, align=ALIGN_L)
    merge_and_set(ws, 4, 5, 4, 5, "分部（子分部）\n工程名称", font=FONT_BODY, align=ALIGN_C)
    merge_and_set(ws, 4, 6, 4, 7, data.get("division_name", ""), font=FONT_BODY, align=ALIGN_L)
    merge_and_set(ws, 4, 8, 4, 8, "分项工程名称", font=FONT_BODY, align=ALIGN_C)
    merge_and_set(ws, 4, 9, 4, 10, data.get("subitem_name", ""), font=FONT_BODY, align=ALIGN_L)
    ws.row_dimensions[4].height = 34

    merge_and_set(ws, 5, 1, 5, 3, "施工单位", font=FONT_BODY, align=ALIGN_C)
    merge_and_set(ws, 5, 4, 5, 4, data.get("contractor", ""), font=FONT_BODY, align=ALIGN_L)
    merge_and_set(ws, 5, 5, 5, 5, "项目负责人", font=FONT_BODY, align=ALIGN_C)
    merge_and_set(ws, 5, 6, 5, 7, data.get("project_manager", ""), font=FONT_BODY, align=ALIGN_L)
    merge_and_set(ws, 5, 8, 5, 8, "检验批容量", font=FONT_BODY, align=ALIGN_C)
    merge_and_set(ws, 5, 9, 5, 10, data.get("capacity", ""), font=FONT_BODY, align=ALIGN_L)
    ws.row_dimensions[5].height = 28

    merge_and_set(ws, 6, 1, 6, 3, "分包单位", font=FONT_BODY, align=ALIGN_C)
    merge_and_set(ws, 6, 4, 6, 4, data.get("subcontractor", "/"), font=FONT_BODY, align=ALIGN_L)
    merge_and_set(ws, 6, 5, 6, 5, "分包单位项目\n负责人", font=FONT_BODY, align=ALIGN_C)
    merge_and_set(ws, 6, 6, 6, 7, data.get("sub_manager", "/"), font=FONT_BODY, align=ALIGN_L)
    merge_and_set(ws, 6, 8, 6, 8, "检验批部位", font=FONT_BODY, align=ALIGN_C)
    merge_and_set(ws, 6, 9, 6, 10, data.get("part", ""), font=FONT_BODY, align=ALIGN_L)
    ws.row_dimensions[6].height = 34

    merge_and_set(ws, 7, 1, 7, 3, "施工依据", font=FONT_BODY, align=ALIGN_C)
    merge_and_set(ws, 7, 4, 7, 5, data.get("construction_basis", ""), font=FONT_BODY, align=ALIGN_L)
    merge_and_set(ws, 7, 6, 7, 6, "验收依据", font=FONT_BODY, align=ALIGN_C)
    merge_and_set(ws, 7, 7, 7, 10, data.get("acceptance_basis", ""), font=FONT_BODY, align=ALIGN_L)
    ws.row_dimensions[7].height = 32

    # 验收项表头
    merge_and_set(ws, 8, 1, 8, 4, "验收项目", font=FONT_BOLD, align=ALIGN_C)
    merge_and_set(ws, 8, 5, 8, 6, "设计要求及\n规范规定", font=FONT_BOLD, align=ALIGN_C)
    merge_and_set(ws, 8, 7, 8, 7, "最小/实际\n抽样数量", font=FONT_BOLD, align=ALIGN_C)
    merge_and_set(ws, 8, 8, 8, 9, "检查记录", font=FONT_BOLD, align=ALIGN_C)
    merge_and_set(ws, 8, 10, 8, 10, "检查结果", font=FONT_BOLD, align=ALIGN_C)
    ws.row_dimensions[8].height = 34

    def normalize_items(raw_list, min_rows):
        rows = []
        for it in raw_list:
            if isinstance(it, dict):
                rows.append((
                    it.get("item", ""),
                    it.get("requirement", ""),
                    it.get("sampling", ""),
                    it.get("record", ""),
                    it.get("result", ""),
                ))
            elif isinstance(it, (list, tuple)):
                padded = list(it) + ["", "", "", "", ""]
                rows.append(tuple(padded[:5]))
        while len(rows) < min_rows:
            rows.append(("", "", "", "", ""))
        return rows

    main_items = normalize_items(data.get("main_items", []), min_rows=max(4, len(data.get("main_items", []))))
    gen_items = normalize_items(data.get("general_items", []), min_rows=max(4, len(data.get("general_items", []))))

    # 写入主控项目
    r_cur = 9
    r_main_start = r_cur
    for idx, (name, req, samp, rec, res) in enumerate(main_items, 1):
        merge_and_set(ws, r_cur, 2, r_cur, 2, idx, font=FONT_BODY, align=ALIGN_C)
        merge_and_set(ws, r_cur, 3, r_cur, 4, name, font=FONT_BODY, align=ALIGN_L)
        merge_and_set(ws, r_cur, 5, r_cur, 6, req, font=FONT_BODY, align=ALIGN_L)
        merge_and_set(ws, r_cur, 7, r_cur, 7, samp, font=FONT_BODY, align=ALIGN_C)
        merge_and_set(ws, r_cur, 8, r_cur, 9, rec, font=FONT_BODY, align=ALIGN_L)
        merge_and_set(ws, r_cur, 10, r_cur, 10, res, font=FONT_BODY, align=ALIGN_C)
        ws.row_dimensions[r_cur].height = 26
        r_cur += 1
    merge_and_set(ws, r_main_start, 1, r_cur - 1, 1, "主\n控\n项\n目", font=FONT_BOLD, align=ALIGN_C)

    # 写入一般项目
    r_gen_start = r_cur
    for idx, (name, req, samp, rec, res) in enumerate(gen_items, 1):
        merge_and_set(ws, r_cur, 2, r_cur, 2, idx, font=FONT_BODY, align=ALIGN_C)
        merge_and_set(ws, r_cur, 3, r_cur, 4, name, font=FONT_BODY, align=ALIGN_L)
        merge_and_set(ws, r_cur, 5, r_cur, 6, req, font=FONT_BODY, align=ALIGN_L)
        merge_and_set(ws, r_cur, 7, r_cur, 7, samp, font=FONT_BODY, align=ALIGN_C)
        merge_and_set(ws, r_cur, 8, r_cur, 9, rec, font=FONT_BODY, align=ALIGN_L)
        merge_and_set(ws, r_cur, 10, r_cur, 10, res, font=FONT_BODY, align=ALIGN_C)
        ws.row_dimensions[r_cur].height = 26
        r_cur += 1
    merge_and_set(ws, r_gen_start, 1, r_cur - 1, 1, "一\n般\n项\n目", font=FONT_BOLD, align=ALIGN_C)

    # 施工单位检查结果
    date_str = data.get("date", "")
    date_disp = date_str if date_str else "      年    月    日"
    merge_and_set(ws, r_cur, 1, r_cur + 2, 3, "施工单位\n检查结果", font=FONT_BODY, align=ALIGN_C)
    merge_and_set(ws, r_cur, 4, r_cur + 2, 6, data.get("contractor_conclusion", ""), font=FONT_BODY, align=ALIGN_LT)
    merge_and_set(ws, r_cur, 7, r_cur, 10, f"专业工长（施工员）：{data.get('foreman', '')}", font=FONT_BODY, align=ALIGN_L)
    merge_and_set(ws, r_cur + 1, 7, r_cur + 1, 10, f"项目专业质量检查员：{data.get('inspector', '')}", font=FONT_BODY, align=ALIGN_L)
    merge_and_set(ws, r_cur + 2, 7, r_cur + 2, 10, date_disp, font=FONT_BODY, align=ALIGN_R)
    ws.row_dimensions[r_cur].height = 28
    ws.row_dimensions[r_cur + 1].height = 28
    ws.row_dimensions[r_cur + 2].height = 26
    r_cur += 3

    # 监理（建设）单位验收结论
    merge_and_set(ws, r_cur, 1, r_cur + 1, 3, "监理（建设）单位\n验收结论", font=FONT_BODY, align=ALIGN_C)
    merge_and_set(ws, r_cur, 4, r_cur + 1, 6, data.get("supervisor_conclusion", ""), font=FONT_BODY, align=ALIGN_LT)
    merge_and_set(ws, r_cur, 7, r_cur, 10, f"专业监理工程师\n（建设单位项目专业负责人）：{data.get('supervisor', '')}", font=FONT_BODY, align=ALIGN_L)
    merge_and_set(ws, r_cur + 1, 7, r_cur + 1, 10, date_disp, font=FONT_BODY, align=ALIGN_R)
    ws.row_dimensions[r_cur].height = 38
    ws.row_dimensions[r_cur + 1].height = 26
    r_cur += 2

    # 底部官方注记
    merge_and_set(
        ws, r_cur, 1, r_cur, 10,
        "注：本表内容的填写需依据《现场验收检验批检查原始记录》。本检验批质量验收的规范依据见本页背面。",
        font=FONT_NOTE, align=ALIGN_L, border=BORDER_NONE,
    )
    ws.row_dimensions[r_cur].height = 24

    autofit_sheet_heights(ws, min_row_height=24.0, pad=8.0)
    apply_a4_print(ws, landscape=False, repeat_rows="8:8")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def _format_num(v: float, signed: bool = False) -> str:
    if abs(v - round(v)) < 1e-6:
        iv = int(round(v))
        return f"{iv:+d}" if (signed and iv != 0) else str(iv)
    return f"{v:+.1f}" if (signed and abs(v) > 1e-6) else f"{v:.1f}"


def _derive_qualified_item(name: str, req: str, samp: str, is_main: bool, seed_idx: int = 1):
    """按现行国标条款文本，确定性生成落在规范合格区间内的检查记录、原始测点记录、抽样数与结果。"""
    text = f"{name} {req}"
    # 1. 抽样数标准化为「最小/实际」格式
    samp_out = samp
    if samp:
        if samp in ("全数检查", "全数核查", "全数观察检查", "全数隐蔽检查", "全数核查资料", "全数核查证明"):
            samp_out = "全数 / 全数"
        elif re.search(r"≥\s*(\d+)\s*([处件间樘台条根点])", samp):
            m_s = re.search(r"≥\s*(\d+)\s*([处件间樘台条根点])", samp)
            n_min = int(m_s.group(1))
            u = m_s.group(2)
            n_act = max(5, n_min) if n_min <= 5 else n_min
            samp_out = f"≥{n_min}{u} / {n_act}{u}"
        elif "不少于5处" in samp:
            samp_out = "≥5处 / 5处"

    # 2. 若条款属于选做/不涉及可划/项
    if any(k in text for k in ("无成型钢筋时填/", "非大体积填/", "常温填/", "无时填/")):
        rec = "经核查符合规范要求（本批不涉及时划 /）"
        raw = "现场核查符合规范要求（若本批不涉及此项，现场划 /）"
        return samp_out, rec, "合格", raw

    # 3. 百分率下限（如砂浆饱满度 ≥80%、≥90%）
    m_pct = re.search(r"≥\s*(\d+)\s*%", req)
    if m_pct:
        base = int(m_pct.group(1))
        pts = [min(98, base + d) for d in (5, 7, 6, 8, 6)] if base <= 85 else [min(98, base + d) for d in (2, 4, 3, 5, 3)]
        avg = round(sum(pts) / len(pts))
        rec = f"实测平均 {avg}%（≥{base}%），符合规范要求"
        raw = "抽测5处：" + "、".join(f"{x}%" for x in pts) + f"（规范≥{base}%，合格）"
        return samp_out, rec, "合格", raw

    # 4. 区间范围（如 8～12mm、180～220mm、1.15～1.20）
    m_rng = re.search(r"(\d+(?:\.\d+)?)\s*[～~]\s*(\d+(?:\.\d+)?)\s*(mm|%|m)?", req)
    if m_rng and not any(k in req for k in ("1/1000", "2～3扣", "7d", "14d")):
        lo, hi = float(m_rng.group(1)), float(m_rng.group(2))
        unit = m_rng.group(3) or ""
        if hi > lo:
            if abs(lo - round(lo)) < 1e-6 and abs(hi - round(hi)) < 1e-6 and (hi - lo) >= 4:
                mid_i = int(round((lo + hi) / 2.0))
                d = max(1, int((hi - lo) * 0.25))
                pts = [mid_i - d, mid_i, mid_i + d, mid_i, mid_i + max(0, d - 1)]
            else:
                mid = (lo + hi) / 2.0
                span = (hi - lo) * 0.25
                pts = [round(mid - span, 1), round(mid, 1), round(mid + span, 1), round(mid, 1), round(mid + span * 0.5, 1)]
            p_lo, p_hi = min(pts), max(pts)
            rec = f"实测 {_format_num(p_lo)}～{_format_num(p_hi)}{unit}，符合规范要求"
            raw = "抽测5处：" + "、".join(f"{_format_num(x)}{unit}" for x in pts) + f"（规范{_format_num(lo)}～{_format_num(hi)}{unit}，合格）"
            return samp_out, rec, "合格", raw

    # 5. 非对称上下限允许偏差（如 +4mm，-5mm；+10mm，0；0，-5mm；+200mm，-50mm）
    m_asym = re.search(r"([+\-]?\d+(?:\.\d+)?)\s*(mm)?\s*[，,/]\s*([+\-]?\d+(?:\.\d+)?)\s*(mm)?", req)
    if m_asym and ("+" in m_asym.group(0) or "-" in m_asym.group(0)):
        a, b = float(m_asym.group(1)), float(m_asym.group(3))
        hi, lo = max(a, b), min(a, b)
        unit = m_asym.group(2) or m_asym.group(4) or "mm"
        use_int = (abs(a - round(a)) < 1e-6 and abs(b - round(b)) < 1e-6 and max(abs(a), abs(b)) >= 2.0)
        rnd = (lambda x: int(round(x))) if use_int else (lambda x: round(x, 1))
        if lo == 0 and hi > 0:
            ratios = [0.2, 0.4, 0.5, 0.3, 0.4]
            pts = [rnd(hi * r) for r in ratios]
        elif hi == 0 and lo < 0:
            ratios = [0.2, 0.4, 0.0, 0.3, 0.2]
            pts = [rnd(lo * r) for r in ratios]
        else:
            pts = [rnd(lo * 0.4), rnd(hi * 0.3), rnd(hi * 0.5), rnd(lo * 0.2), rnd(hi * 0.4)]
        rec = f"实测偏差 {_format_num(min(pts), True)}～{_format_num(max(pts), True)}{unit}，符合规范要求"
        raw = "抽测5处：" + "、".join(f"{_format_num(x, True)}{unit}" for x in pts) + f"（允许偏差{_format_num(hi, True)}/{_format_num(lo, True)}{unit}，合格）"
        return samp_out, rec, "合格", raw

    # 6. 双边对称允许偏差（如 ±10mm、±5mm、±3mm、±2.0mm）
    m_pm = re.search(r"±\s*(\d+(?:\.\d+)?)\s*(mm|%|′)?", req)
    if m_pm:
        val = float(m_pm.group(1))
        unit = m_pm.group(2) or "mm"
        if val < 2.0 or abs(val - round(val)) > 1e-6:
            pts = [round(-val * 0.5, 1), round(val * 0.25, 1), round(val * 0.5, 1), 0.0, round(-val * 0.25, 1)]
        else:
            pts = [int(round(-val * 0.4)), int(round(val * 0.2)), int(round(val * 0.5)), int(round(-val * 0.2)), int(round(val * 0.4))]
            if all(p == 0 for p in pts):
                pts = [-1, 1, 1, 0, -1]
        rec = f"实测偏差 {_format_num(min(pts), True)}～{_format_num(max(pts), True)}{unit}，符合规范要求"
        raw = "抽测5处：" + "、".join(f"{_format_num(x, True)}{unit}" for x in pts) + f"（允许偏差±{_format_num(val)}{unit}，合格）"
        return samp_out, rec, "合格", raw

    # 7. 单边负偏差（如 -20mm、-10mm、-50mm）
    m_neg = re.search(r"(?:允许偏差|表[\d.]+[^）]*?)\s*(-\d+(?:\.\d+)?)\s*(mm)", req)
    if m_neg:
        val = abs(float(m_neg.group(1)))
        unit = m_neg.group(2)
        pts = [round(-val * 0.2), 0, round(-val * 0.4), round(-val * 0.15), round(-val * 0.3)]
        rec = f"实测偏差 {_format_num(min(pts), True)}～{_format_num(max(pts), True)}{unit}，符合规范要求"
        raw = "抽测5处：" + "、".join(f"{_format_num(x, True)}{unit}" for x in pts) + f"（允许偏差-{_format_num(val)}{unit}，合格）"
        return samp_out, rec, "合格", raw

    # 8. 单边正允许偏差（如 允许偏差 5mm、允许偏差 8mm、≤5mm、表...（3mm））
    m_pos = re.search(r"(?:允许偏差\s*|≤\s*|表[\d.]+\s*[（(][^）)]*?)(\d+(?:\.\d+)?)\s*(mm|‰)", req)
    if m_pos and not any(k in req for k in ("层高≤", "全高≤", "≤1500", "≤2000", "≤300", "≤3m", "≤10m", "≤30m")):
        val = float(m_pos.group(1))
        unit = m_pos.group(2)
        if val < 2.0 or abs(val - round(val)) > 1e-6:
            pts = [round(val * 0.2, 1), round(val * 0.4, 1), round(val * 0.6, 1), round(val * 0.4, 1), round(val * 0.2, 1)]
        elif int(round(val)) == 2:
            pts = [1, 1, 0, 1, 1]
        elif int(round(val)) == 3:
            pts = [1, 2, 2, 1, 2]
        else:
            pts = [max(1, round(val * 0.25)), max(1, round(val * 0.5)), max(1, round(val * 0.6)), max(1, round(val * 0.35)), max(1, round(val * 0.5))]
        rec = f"实测偏差 {_format_num(min(pts))}～{_format_num(max(pts))}{unit}，符合规范要求"
        raw = "抽测5处：" + "、".join(f"{_format_num(x)}{unit}" for x in pts) + f"（允许偏差≤{_format_num(val)}{unit}，合格）"
        return samp_out, rec, "合格", raw

    # 9. 电阻/绝缘/试压/灌水/通球/淋水/蓄水/试运行等专项功能测试
    if any(k in text for k in ("电阻", "MΩ", "Ω", "水压试验", "灌水试验", "通球", "蓄水", "淋水", "通电试运行", "试运转", "漏风量", "严密性", "坍落度")):
        rec = "现场实测及功能试验结果满足设计及规范要求（见专项记录）"
        raw = "现场旁站实测及试验全数合格，具体数据详见专项试验/测试记录"
        return samp_out, rec, "合格", raw

    # 10. 质保资料 / 复试 / 检测报告 / 试块评定 / 3C / 持证上岗
    if (
        any(k in text for k in ("复试", "复验", "合格证", "质量证明", "试验报告", "检测报告", "试块", "强度等级", "评定", "3C", "认证", "无损检测", "拉拔", "地基承载力", "承载力检验", "配合比", "焊工"))
        and not any(k in name for k in ("后浇带", "浇筑", "施工缝", "留置", "养护", "拆模", "模板", "支架"))
    ):
        rec = "出厂质量证明及试验复验报告齐全有效，符合设计及规范要求"
        raw = "逐项核查质量证明文件、进场复验及检测报告，资料齐全且全部合格"
        return samp_out, rec, "合格", raw

    # 11. 通用现场构造与观感质量检查项
    if is_main:
        rec = "经现场全数检查，符合设计图纸及现行规范要求"
        raw = "现场全数检查，构造做法与施工质量均符合设计及规范要求，合格"
    else:
        rec = "经现场抽查检验，符合设计图纸及现行规范要求"
        raw = "现场随机抽查，外观及施工质量符合设计及规范要求，合格"
    return samp_out, rec, "合格", raw


def populate_qualified_records(data: dict):
    """为检验批及配套原始记录自动补全符合规范要求的合格检查记录、结果与验收结论（不覆盖用户已填内容）。"""
    for section_key, is_main in [("main_items", True), ("general_items", False)]:
        new_list = []
        for idx, it in enumerate(data.get(section_key, []), 1):
            if isinstance(it, dict):
                name = it.get("item", "")
                req = it.get("requirement", "")
                samp = it.get("sampling", "")
                rec = it.get("record", "")
                res = it.get("result", "")
                raw = it.get("raw_record", "")
                if name and (not rec or not res):
                    s_out, g_rec, g_res, g_raw = _derive_qualified_item(name, req, samp, is_main, idx)
                    it = dict(it)
                    it["sampling"] = it.get("sampling") or s_out
                    if not rec:
                        it["record"] = g_rec
                    if not res:
                        it["result"] = g_res
                    if not raw:
                        it["raw_record"] = g_raw
                new_list.append(it)
            elif isinstance(it, (list, tuple)):
                padded = list(it) + ["", "", "", "", ""]
                name, req, samp, rec, res = padded[:5]
                raw = padded[5] if len(padded) > 5 else ""
                if name and (not rec or not res):
                    s_out, g_rec, g_res, g_raw = _derive_qualified_item(name, req, samp, is_main, idx)
                    samp = s_out
                    rec = rec or g_rec
                    res = res or g_res
                    raw = raw or g_raw
                new_list.append({"item": name, "requirement": req, "sampling": samp, "record": rec, "result": res, "raw_record": raw})
        data[section_key] = new_list

    if not data.get("contractor_conclusion"):
        data["contractor_conclusion"] = "主控项目全部合格；一般项目抽查点全部符合设计及规范要求，合格率 100%。施工单位自检合格。"
    if not data.get("supervisor_conclusion"):
        data["supervisor_conclusion"] = "经核查质量控制资料及现场抽查，主控项目全部合格，一般项目符合规范规定，同意验收（合格）。"
    return data


def build_raw_record_for_lot(data: dict, out_path: Path):
    """同步生成与检验批配套的 施2020-09《现场验收检验批检查原始记录》。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "检验批检查原始记录"
    for i, w in enumerate([8.0, 22.0, 18.0, 14.0, 26.0, 14.0], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    merge_and_set(ws, 1, 5, 1, 6, "湘质监统编\n施2020-09", font=FONT_SUBTITLE, align=ALIGN_R, border=BORDER_NONE)
    ws.row_dimensions[1].height = 30
    merge_and_set(ws, 2, 1, 2, 6, "现场验收检验批检查原始记录", font=FONT_TITLE, align=ALIGN_C, border=BORDER_NONE)
    ws.row_dimensions[2].height = 34
    merge_and_set(ws, 3, 5, 3, 6, "共  1  页  第  1  页", font=FONT_BODY, align=ALIGN_R, border=BORDER_NONE)
    ws.row_dimensions[3].height = 24

    merge_and_set(ws, 4, 1, 4, 2, "单位（子单位）\n工程名称", font=FONT_BODY, align=ALIGN_C)
    merge_and_set(ws, 4, 3, 4, 3, data.get("project_name", ""), font=FONT_BODY, align=ALIGN_L)
    merge_and_set(ws, 4, 4, 4, 4, "检验批名称", font=FONT_BODY, align=ALIGN_C)
    merge_and_set(ws, 4, 5, 4, 6, data.get("title", ""), font=FONT_BODY, align=ALIGN_L)
    ws.row_dimensions[4].height = 34

    merge_and_set(ws, 5, 1, 5, 2, "检验批编号", font=FONT_BODY, align=ALIGN_C)
    merge_and_set(ws, 5, 3, 5, 3, data.get("lot_no", ""), font=FONT_BODY, align=ALIGN_L)
    merge_and_set(ws, 5, 4, 5, 4, "验收日期", font=FONT_BODY, align=ALIGN_C)
    merge_and_set(ws, 5, 5, 5, 6, data.get("date") or "      年    月    日", font=FONT_BODY, align=ALIGN_C)
    ws.row_dimensions[5].height = 28

    merge_and_set(ws, 6, 1, 6, 1, "编号", font=FONT_BOLD, align=ALIGN_C)
    merge_and_set(ws, 6, 2, 6, 2, "验收项目", font=FONT_BOLD, align=ALIGN_C)
    merge_and_set(ws, 6, 3, 6, 3, "验收部位", font=FONT_BOLD, align=ALIGN_C)
    merge_and_set(ws, 6, 4, 6, 5, "验收情况记录（实测点数据）", font=FONT_BOLD, align=ALIGN_C)
    merge_and_set(ws, 6, 6, 6, 6, "备注", font=FONT_BOLD, align=ALIGN_C)
    ws.row_dimensions[6].height = 30

    rows = []
    for idx, it in enumerate(data.get("main_items", []), 1):
        name = it.get("item", "") if isinstance(it, dict) else (it[0] if it else "")
        rec = (it.get("raw_record") or it.get("record", "")) if isinstance(it, dict) else (it[3] if len(it) > 3 else "")
        if name:
            rows.append((f"主{idx}", name, data.get("part", ""), rec, "主控项目"))
    for idx, it in enumerate(data.get("general_items", []), 1):
        name = it.get("item", "") if isinstance(it, dict) else (it[0] if it else "")
        rec = (it.get("raw_record") or it.get("record", "")) if isinstance(it, dict) else (it[3] if len(it) > 3 else "")
        if name:
            rows.append((f"一{idx}", name, data.get("part", ""), rec, "一般项目"))
    while len(rows) < 12:
        rows.append(("", "", "", "", ""))

    r_cur = 7
    for code, name, part, rec, note in rows:
        merge_and_set(ws, r_cur, 1, r_cur, 1, code, font=FONT_BODY, align=ALIGN_C)
        merge_and_set(ws, r_cur, 2, r_cur, 2, name, font=FONT_BODY, align=ALIGN_L)
        merge_and_set(ws, r_cur, 3, r_cur, 3, part, font=FONT_BODY, align=ALIGN_L)
        merge_and_set(ws, r_cur, 4, r_cur, 5, rec, font=FONT_BODY, align=ALIGN_L)
        merge_and_set(ws, r_cur, 6, r_cur, 6, note, font=FONT_BODY, align=ALIGN_C)
        ws.row_dimensions[r_cur].height = 28
        r_cur += 1

    merge_and_set(ws, r_cur, 1, r_cur, 2, f"质量员：{data.get('inspector', '')}", font=FONT_BODY, align=ALIGN_L)
    merge_and_set(ws, r_cur, 3, r_cur, 4, f"施工员：{data.get('foreman', '')}", font=FONT_BODY, align=ALIGN_L)
    merge_and_set(ws, r_cur, 5, r_cur, 6, f"监理旁站监督人：{data.get('supervisor', '')}", font=FONT_BODY, align=ALIGN_L)
    ws.row_dimensions[r_cur].height = 30
    r_cur += 1
    merge_and_set(ws, r_cur, 1, r_cur, 6, "注：本表格由质量员在验收现场记录填写。", font=FONT_NOTE, align=ALIGN_L, border=BORDER_NONE)
    ws.row_dimensions[r_cur].height = 24

    autofit_sheet_heights(ws, min_row_height=24.0, pad=8.0)
    apply_a4_print(ws, landscape=False, repeat_rows="6:6")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def cmd_fill_lot(args):
    data = {}
    if args.data:
        data = json.loads(Path(args.data).read_text("utf-8"))

    if args.preset:
        code, preset, div_info = resolve_preset(args.preset)
        if not preset:
            print("未找到匹配的检验批预设或编码：%s（可用 fetch_form.py templates 查看可用预设）" % args.preset, file=sys.stderr)
            return 2
        data.setdefault("title", preset["title"])
        data.setdefault("lot_no", f"{code}001")
        if div_info:
            div_clean = re.sub(r"^\d+\s+", "", div_info.get("division", ""))
            subdiv_clean = re.sub(r"^\d+\s+", "", div_info.get("subdivision", ""))
            subitem_clean = re.sub(r"^\d+\s+", "", div_info.get("subitem", ""))
            data.setdefault("division_name", f"{div_clean}（{subdiv_clean}）" if subdiv_clean else div_clean)
            data.setdefault("subitem_name", subitem_clean)
        std = preset.get("standard", "")
        data.setdefault("acceptance_basis", std)
        data.setdefault("construction_basis", f"施工图设计文件、施工组织设计及 {std}" if std else "施工图设计文件及专项施工方案")
        if not data.get("main_items"):
            data["main_items"] = [list(x) for x in preset.get("main_items", [])]
        if not data.get("general_items"):
            data["general_items"] = [list(x) for x in preset.get("general_items", [])]

    # 命令行参数覆盖 JSON 字段
    cli_map = {
        "project": "project_name",
        "division": "division_name",
        "subitem": "subitem_name",
        "contractor": "contractor",
        "manager": "project_manager",
        "subcontractor": "subcontractor",
        "sub_manager": "sub_manager",
        "capacity": "capacity",
        "part": "part",
        "lot_no": "lot_no",
        "construction_basis": "construction_basis",
        "acceptance_basis": "acceptance_basis",
        "foreman": "foreman",
        "inspector": "inspector",
        "supervisor": "supervisor",
        "date": "date",
        "title": "title",
    }
    for cli_attr, data_key in cli_map.items():
        val = getattr(args, cli_attr, None)
        if val:
            data[data_key] = val

    if not getattr(args, "blank_records", False):
        populate_qualified_records(data)

    out_path = Path(args.out)
    build_filled_inspection_lot(data, out_path)
    issues = audit_workbook(out_path)
    if issues:
        print("警告：生成后体检发现 %d 项问题：" % len(issues), file=sys.stderr)
        for i in issues[:10]:
            print("  - %s" % i, file=sys.stderr)
        return 1
    print("检验批生成并排版体检通过（0 遮挡）：%s" % out_path)

    if args.with_raw:
        raw_path = out_path.with_name(out_path.stem + "-现场检查原始记录.xlsx")
        build_raw_record_for_lot(data, raw_path)
        raw_issues = audit_workbook(raw_path)
        if raw_issues:
            print("警告：原始记录体检发现问题：", raw_issues[:5], file=sys.stderr)
            return 1
        print("配套原始记录生成并排版体检通过（0 遮挡）：%s" % raw_path)
    return 0


def _norm_label(s: str) -> str:
    return re.sub(r"[\s：:（）()／/、\n]+", "", str(s or "")).lower()


def apply_fields_to_workbook(wb, fields: dict = None, cells: dict = None, sheet_name: str = ""):
    """对任意湖南 2020 .xlsx 工作簿执行安全坐标/语义标签预填（绝不覆盖已有正文、自动重定向合并格左上角并重算安全行高）。"""
    ws = wb[sheet_name] if (sheet_name and sheet_name in wb.sheetnames) else wb.active
    spans, children = get_merge_info(ws)

    def safe_write(r, c, value):
        if (r, c) in children:
            r, c = children[(r, c)]
        ws.cell(r, c, value)

    # 1. 按精确坐标写入
    for coord, val in (cells or {}).items():
        if val is None or str(val) == "":
            continue
        m = re.fullmatch(r"([A-Za-z]+)(\d+)", coord.strip())
        if m:
            c = column_index_from_string(m.group(1).upper())
            r = int(m.group(2))
            safe_write(r, c, val)

    # 2. 按语义标签自动查找右侧紧邻空白合并格或冒号占位格写入
    label_aliases = {
        "工程名称": ["单位子单位工程名称", "单位工程名称", "工程名称", "项目名称"],
        "单位工程名称": ["单位子单位工程名称", "单位工程名称", "工程名称"],
        "施工单位": ["施工单位", "承包单位", "施工总承包单位"],
        "监理单位": ["监理单位", "项目监理机构"],
        "建设单位": ["建设单位"],
        "设计单位": ["设计单位"],
        "勘察单位": ["勘察单位"],
        "分包单位": ["分包单位"],
        "分部工程": ["分部子分部工程名称", "分部工程名称", "分部工程"],
        "分项工程": ["分项工程名称", "分项工程"],
        "部位": ["浇筑部位", "混凝土浇捣部位", "浇捣部位", "施工部位", "验收部位", "检查部位", "工程部位", "使用部位", "试验部位", "测试部位", "检验部位", "隐蔽部位", "楼层部位", "部位区段", "部位"],
        "隐蔽工程项目": ["隐蔽项目", "隐蔽工程项目"],
        "项目负责人": ["项目负责人", "项目经理", "施工单位项目负责人"],
        "技术负责人": ["项目技术负责人", "专业技术负责人", "技术负责人"],
        "强度等级": ["混凝土强度等级", "混凝土设计强度", "设计强度等级", "强度等级"],
        "编号": ["编号", "记录编号", "报审表编号", "表格编号"],
        "日期": ["检查日期", "验收日期", "浇筑日期", "施工日期", "测量日期", "交底日期", "报审日期", "测试日期", "试验日期", "隐蔽日期", "日期"],
    }
    unmatched_fields = []
    for label, val in (fields or {}).items():
        if val is None or str(val).strip() == "":
            continue
        target_norm = _norm_label(label)
        candidates = label_aliases.get(target_norm, [target_norm])
        best_target = None  # (priority, r, tr, tc, mode)

        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                if (r, c) in children:
                    continue
                cv = ws.cell(r, c).value
                if cv is None:
                    continue
                cv_str = str(cv)
                cn = _norm_label(cv_str)
                if not cn:
                    continue
                rspan, cspan = spans.get((r, c), (1, 1))
                # 跳过占满表宽 >60% 且不含冒号的通栏横幅标题
                if cspan > ws.max_column * 0.6 and ("：" not in cv_str and ":" not in cv_str):
                    continue

                prio = None
                for idx_a, alias in enumerate(candidates):
                    if cn == alias:
                        prio = idx_a
                        break
                    max_extra = 12 if target_norm in ("部位", "强度等级", "工程名称") else 5
                    if alias in cn and len(cn) <= len(alias) + max_extra:
                        prio = idx_a + 10
                        break
                if prio is None:
                    continue

                # 优先写入紧邻右侧空白格（拒绝极窄外框装饰边栏：宽<5且跨>=6行）
                next_c = c + cspan
                if next_c <= ws.max_column:
                    nr, nc = children.get((r, next_c), (r, next_c))
                    nrspan, ncspan = spans.get((nr, nc), (1, 1))
                    nw = sum(get_col_width(ws, cc) for cc in range(nc, nc + ncspan))
                    nv = ws.cell(nr, nc).value
                    nv_s = "" if nv is None else str(nv).strip()
                    is_empty_or_blank = (nv_s == "" or re.fullmatch(r"[_\s/]+", nv_s) is not None)
                    if not (nw < 5.0 and nrspan >= 6) and is_empty_or_blank:
                        cand = (prio, r, nr, nc, "next")
                        if best_target is None or cand[:2] < best_target[:2]:
                            best_target = cand
                        continue

                # 其次：本单元格以冒号结尾或冒号后仅有空格/下划线占位符（如 "工程名称：____"）
                if re.search(r"[：:]\s*[_\s]*$", cv_str):
                    cand = (prio + 5, r, r, c, "append")
                    if best_target is None or cand[:2] < best_target[:2]:
                        best_target = cand

        if best_target:
            _, _, tr, tc, mode = best_target
            if mode == "next":
                safe_write(tr, tc, val)
            else:
                orig = str(ws.cell(tr, tc).value)
                cleaned = re.sub(r"([：:])\s*[_\s]*$", r"\1", orig)
                ws.cell(tr, tc, cleaned + str(val))
        else:
            unmatched_fields.append(label)

    # 全表重算防遮挡行高与打印配置（遍历全部工作表保证0遮挡）
    for ws_all in wb.worksheets:
        autofit_sheet_heights(ws_all, min_row_height=22.0, pad=8.0)
        total_w = sum(get_col_width(ws_all, c) for c in range(1, ws_all.max_column + 1))
        apply_a4_print(ws_all, landscape=(total_w > 130))
    return unmatched_fields


def cmd_fill_form(args):
    """通用填表器：支持按字段标签自动寻址填值，或按精确坐标填值（自动重定向合并格左上角）+ 自动重算行高。"""
    src_path = None
    if args.input:
        src_path = Path(args.input)
    elif args.form_id:
        # 优先取内置模板，否则调 fetch_form.py 拉取到临时缓存
        manifest = json.loads((REF / "manifest.json").read_text("utf-8"))
        entry = next((f for f in manifest["forms"] if f["id"] == args.form_id), None)
        if not entry:
            print("清单中不存在表格 id：%s" % args.form_id, file=sys.stderr)
            return 2
        if entry.get("bundled_template") and (REF / entry["bundled_template"]).exists():
            src_path = REF / entry["bundled_template"]
        else:
            import subprocess
            cache_dir = Path(args.out).resolve().parent / ".form-cache"
            r = subprocess.run(
                [sys.executable, str(ROOT / "scripts" / "fetch_form.py"), "get", args.form_id, "--out", str(cache_dir)],
                capture_output=True, text=True,
            )
            if r.returncode != 0:
                print(r.stdout + r.stderr, file=sys.stderr)
                return r.returncode
            src_path = cache_dir / entry["filename"]

    if not src_path or not src_path.exists():
        print("找不到源模板文件：%s" % src_path, file=sys.stderr)
        return 2

    payload = json.loads(Path(args.data).read_text("utf-8")) if args.data else {}
    wb = openpyxl.load_workbook(src_path)
    unmatched_fields = apply_fields_to_workbook(
        wb,
        fields=payload.get("fields", {}),
        cells=payload.get("cells", {}),
        sheet_name=payload.get("sheet", ""),
    )

    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)

    issues = audit_workbook(out_path)
    if unmatched_fields:
        print("提示：以下字段未在表内找到匹配标签（可改用 cells 坐标写入）：%s" % "、".join(unmatched_fields), file=sys.stderr)
    if issues:
        print("警告：排版体检发现 %d 项问题：" % len(issues), file=sys.stderr)
        for i in issues[:10]:
            print("  - %s" % i, file=sys.stderr)
        return 1
    print("通用填表完成并排版体检通过（0 遮挡）：%s" % out_path)
    return 0


def cmd_build_ledger(args):
    tpl = TPL_DIR / "project-ledger-template.xlsx"
    if not tpl.exists():
        print("内置七表台账模板缺失：%s" % tpl, file=sys.stderr)
        return 2
    wb = openpyxl.load_workbook(tpl)
    proj_name = "XX工程项目"
    if args.data:
        data = json.loads(Path(args.data).read_text("utf-8"))
        # 填充项目基本信息
        info = data.get("project_info", {})
        if info.get("工程名称"):
            proj_name = str(info["工程名称"]).strip()
        if info and "项目基本信息" in wb.sheetnames:
            ws = wb["项目基本信息"]
            for r in range(2, ws.max_row + 1):
                for kc, vc in [(1, 2), (3, 4)]:
                    k = ws.cell(r, kc).value
                    if k and k in info:
                        ws.cell(r, vc, info[k])
            autofit_sheet_heights(ws, min_row_height=26.0)
        # 填充检验批划分（自动附带 AI 调表提示词）
        lots = data.get("lots", [])
        if lots and "检验批划分" in wb.sheetnames:
            ws = wb["检验批划分"]
            for r in range(3, ws.max_row + 1):
                for c in range(1, ws.max_column + 1):
                    ws.cell(r, c, None)
            for idx, row_obj in enumerate(lots, 1):
                r = 2 + idx
                code_s = row_obj.get("code", "")
                name_s = row_obj.get("name", "")
                part_s = row_obj.get("part", "")
                lot_prompt = f"帮我出【{proj_name}】{part_s}《{name_s}》（编号{code_s}，施2020-08）及配套原始记录（施2020-09），检查记录按规范自动填合格，并列出同工序配套的湖南2020表格与注意事项。"
                vals = [
                    idx, row_obj.get("division", ""), row_obj.get("subitem", ""),
                    code_s, name_s,
                    part_s, row_obj.get("basis", "GB 50300 附录B"),
                    row_obj.get("plan_date", ""), row_obj.get("actual_date", ""),
                    row_obj.get("status", "未报验"), lot_prompt,
                ]
                for c, v in enumerate(vals, 1):
                    merge_and_set(ws, r, c, r, c, v, font=FONT_BODY, align=ALIGN_L if c in (2, 3, 5, 6, 7, 11) else ALIGN_C)
            autofit_sheet_heights(ws, min_row_height=24.0)
        # 填充送检清单
        samples = data.get("sampling", [])
        if samples and "送检清单" in wb.sheetnames:
            ws = wb["送检清单"]
            for idx, s_obj in enumerate(samples, 1):
                r = 2 + idx
                if r >= 19:
                    break
                item_s = s_obj.get("item", "")
                vals = [
                    idx, item_s, s_obj.get("category", ""),
                    s_obj.get("rule", ""), s_obj.get("basis", ""), s_obj.get("part", ""),
                    s_obj.get("planned", 0), s_obj.get("sent", 0), s_obj.get("returned", 0),
                    f"=IFERROR(I{r}/G{r},0)", s_obj.get("status", "待送检"),
                ]
                for c, v in enumerate(vals, 1):
                    ws.cell(r, c, v)
            autofit_sheet_heights(ws, min_row_height=26.0)

        # 将全部工作表提示词中的占位工程名替换为真实项目名称
        if proj_name != "XX工程项目":
            for ws_all in wb.worksheets:
                for row_cells in ws_all.iter_rows():
                    for cell in row_cells:
                        if isinstance(cell.value, str) and "XX工程项目" in cell.value:
                            cell.value = cell.value.replace("XX工程项目", proj_name)

    for ws_all in wb.worksheets:
        autofit_sheet_heights(ws_all, min_row_height=24.0, pad=8.0)

    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    issues = audit_workbook(out_path)
    if issues:
        print("警告：台账体检发现问题：", issues[:10], file=sys.stderr)
        return 1
    print("七表《工程进度与资料台账》（含AI一键调表提示词）生成并体检通过：%s" % out_path)
    return 0


def cmd_inspect_form(args):
    """列出任意 .xlsx 表格的可填标签及坐标，便于 Agent 零猜测精准填表。"""
    src_path = Path(args.target)
    if not src_path.exists():
        manifest = json.loads((REF / "manifest.json").read_text("utf-8"))
        entry = next((f for f in manifest["forms"] if f["id"] == args.target), None)
        if entry and entry.get("bundled_template") and (REF / entry["bundled_template"]).exists():
            src_path = REF / entry["bundled_template"]
        else:
            print("找不到本地文件或内置模板：%s（可先 fetch_form.py get 下载后再 inspect-form）" % args.target, file=sys.stderr)
            return 2
    wb = openpyxl.load_workbook(src_path, data_only=False)
    for ws in wb.worksheets:
        spans, children = get_merge_info(ws)
        print("工作表：%s（%d行 x %d列）" % (ws.title, ws.max_row, ws.max_column))
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                if (r, c) in children:
                    continue
                v = ws.cell(r, c).value
                if v is None or str(v).strip() == "":
                    continue
                rspan, cspan = spans.get((r, c), (1, 1))
                next_c = c + cspan
                target_coord = ""
                if next_c <= ws.max_column:
                    nr, nc = children.get((r, next_c), (r, next_c))
                    nv = ws.cell(nr, nc).value
                    nrspan, ncspan = spans.get((nr, nc), (1, 1))
                    nw = sum(get_col_width(ws, cc) for cc in range(nc, nc + ncspan))
                    if not (nw < 5.0 and nrspan >= 6) and (nv is None or str(nv).strip() == ""):
                        target_coord = f" -> 可填格 {get_column_letter(nc)}{nr}"
                txt = str(v).replace("\n", " ")[:40]
                if target_coord or txt.endswith(("：", ":")):
                    print(f"  {get_column_letter(c)}{r}: {txt}{target_coord}")
    return 0


def cmd_audit(args):
    p = Path(args.xlsx_path)
    if not p.exists():
        print("文件不存在：%s" % p, file=sys.stderr)
        return 2
    issues = audit_workbook(p)
    if issues:
        print("排版体检未通过，共发现 %d 个问题：" % len(issues))
        for i in issues[:30]:
            print("- %s" % i)
        return 1
    print("排版体检通过（0 遮挡、0 合并格隐藏脏数据、A4 打印设置完整）：%s" % p)
    return 0


def main():
    parser = argparse.ArgumentParser(description="湖南房建施工方资料：确定性填表、防遮挡行高计算与排版体检")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_lot = sub.add_parser("fill-lot", help="生成/填写标准检验批（施2020-08）及配套原始记录")
    p_lot.add_argument("--preset", default="", help="8位检验批编码或关键词（如 02010204 或 钢筋安装）")
    p_lot.add_argument("--data", default="", help="JSON 数据文件路径")
    p_lot.add_argument("--out", required=True, help="输出 .xlsx 路径")
    p_lot.add_argument("--with-raw", action="store_true", help="同步生成配套 施2020-09 现场检查原始记录")
    p_lot.add_argument("--blank-records", action="store_true", help="保留检查记录与结论空白（默认自动按规范填入合格记录）")
    p_lot.add_argument("--title", default="")
    p_lot.add_argument("--project", default="")
    p_lot.add_argument("--division", default="")
    p_lot.add_argument("--subitem", default="")
    p_lot.add_argument("--contractor", default="")
    p_lot.add_argument("--manager", default="")
    p_lot.add_argument("--subcontractor", default="")
    p_lot.add_argument("--sub-manager", dest="sub_manager", default="")
    p_lot.add_argument("--capacity", default="")
    p_lot.add_argument("--part", default="")
    p_lot.add_argument("--lot-no", dest="lot_no", default="")
    p_lot.add_argument("--construction-basis", dest="construction_basis", default="")
    p_lot.add_argument("--acceptance-basis", dest="acceptance_basis", default="")
    p_lot.add_argument("--foreman", default="")
    p_lot.add_argument("--inspector", default="")
    p_lot.add_argument("--supervisor", default="")
    p_lot.add_argument("--date", default="")

    p_form = sub.add_parser("fill-form", help="通用填表并自动修复行高防遮挡")
    p_form.add_argument("--form-id", default="", help="清单表格 id（如 hn2020-shi2020-56）")
    p_form.add_argument("--input", default="", help="直接指定本地 .xlsx 路径")
    p_form.add_argument("--data", default="", help="JSON 填表数据路径（支持 fields 标签与 cells 坐标）")
    p_form.add_argument("--out", required=True, help="输出 .xlsx 路径")

    p_led = sub.add_parser("build-ledger", help="生成六表《工程进度与资料台账》")
    p_led.add_argument("--data", default="", help="可选项目 JSON 数据")
    p_led.add_argument("--out", required=True, help="输出 .xlsx 路径")

    p_aud = sub.add_parser("audit-xlsx", help="对任意 .xlsx 执行防遮挡与打印排版体检")
    p_aud.add_argument("xlsx_path")

    p_ins = sub.add_parser("inspect-form", help="查看任意表格的可填字段与目标坐标")
    p_ins.add_argument("target", help="本地 .xlsx 路径或内置表格 id")

    args = parser.parse_args()
    if args.cmd == "fill-lot":
        return cmd_fill_lot(args)
    if args.cmd == "fill-form":
        return cmd_fill_form(args)
    if args.cmd == "build-ledger":
        return cmd_build_ledger(args)
    if args.cmd == "audit-xlsx":
        return cmd_audit(args)
    if args.cmd == "inspect-form":
        return cmd_inspect_form(args)
    return 0


if __name__ == "__main__":
    sys.exit(main())
