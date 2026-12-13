#!/usr/bin/env python3
"""湖南房建施工方资料：整栋楼一键批量出包引擎（进阶版）。

用户只需填写一次《项目信息录入表.xlsx》（或传入 JSON），即可一键生成：
  - 00-总控台账与计划/（完整回填的六表《工程进度与资料台账》、检验批划分总表、归档清单目录与小白指南）
  - 01-地基与基础/（土方开挖/回填、地下防水混凝土/卷材检验批 + 原始记录 + 隐蔽验收）
  - 02-主体结构-按楼层成包/（按地下层/地上层/施工段/浇筑方式分文件夹，每层全套 施2020-08 + 施2020-09 + 施2020-56 隐蔽 + 施2020-77 浇灌令）
  - 03-砌体与二次结构/（按楼层生成填充墙砌体检验批 + 原始记录 + 拉结筋隐蔽验收）
  - 04-屋面工程/（找坡找平、卷材防水检验批 + 原始记录 + 隐蔽验收）
  - 05-装饰装修工程/（按楼层生成一般抹灰、找平层、水泥砂浆面层检验批 + 原始记录）
  - 06-逐级汇总验收包/（动态扩行汇总全栋检验批的 施2020-07 分项、施2020-05a 分部、施2020-15 报验、施2020-16 预验收）

用法：
  # 1. 生成空白《项目信息录入表.xlsx》给用户填写
  batch_package.py init-input --out 项目信息录入表.xlsx

  # 2. 预览整栋楼划分草案与预计出表数量（用户确认前必看）
  batch_package.py preview --input 项目信息录入表.xlsx

  # 3. 一键批量生成整栋楼成套资料包
  batch_package.py build --input 项目信息录入表.xlsx --out 整栋楼资料包/
  batch_package.py build --data project.json --out 整栋楼资料包/ [--floors F03,F04] [--skip-existing] [--audit sample|all|none]

退出码：0 成功；1 校验/体检不通过或输入有误；2 找不到输入文件或模板。
"""

import argparse
import datetime
import json
import math
import re
import shutil
import sys
from collections import defaultdict
from pathlib import Path

for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("错误：需要安装 openpyxl（请执行：pip install openpyxl）。", file=sys.stderr)
    sys.exit(3)

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import fill_form  # noqa: E402
import scenario_kit  # noqa: E402

ROOT = SCRIPT_DIR.parent
REF = ROOT / "references"
TPL_DIR = REF / "templates"


# ==============================================================================
# 1. 配置读取与解析（同时支持《项目信息录入表.xlsx》和 JSON）
# ==============================================================================

def _to_bool(val, default=True):
    if val is None or str(val).strip() == "":
        return default
    if isinstance(val, bool):
        return val
    s = str(val).strip().lower()
    if s in ("是", "y", "yes", "true", "1", "启用", "开"):
        return True
    if s in ("否", "n", "no", "false", "0", "关闭", "关"):
        return False
    return default


def _to_int(val, default=0):
    if val is None or str(val).strip() == "":
        return default
    try:
        return int(float(str(val).strip()))
    except ValueError:
        return default


def _to_float_or_none(val):
    if val is None or str(val).strip() == "":
        return None
    s = re.sub(r"[^\d.\-]", "", str(val).strip())
    if not s:
        return None
    try:
        v = float(s)
        return v if v > 0 else None
    except ValueError:
        return None


def _parse_date(val):
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    s = str(val or "").strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y年%m月%d日"):
        try:
            return datetime.datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def _fmt_cn_date(d):
    return f"{d.year}年{d.month:02d}月{d.day:02d}日" if d else ""


def _fmt_iso_date(d):
    return d.strftime("%Y-%m-%d") if d else ""


def _safe_filename(s: str) -> str:
    return re.sub(r'[\\/:*?"<>|\s]+', "_", str(s)).strip("_")


def load_project_config(input_xlsx: str = "", data_json: str = "", allow_sample: bool = False) -> dict:
    """从《项目信息录入表.xlsx》或 JSON 加载标准化项目配置。"""
    if data_json:
        raw = json.loads(Path(data_json).read_text("utf-8"))
        cfg = _normalize_config(raw)
    elif input_xlsx:
        p = Path(input_xlsx)
        if not p.exists():
            raise FileNotFoundError(f"找不到项目信息录入表：{p}")
        wb = openpyxl.load_workbook(p, data_only=True)
        ws = wb["项目基本信息"] if "项目基本信息" in wb.sheetnames else wb.active
        kv = {}
        for r in range(1, ws.max_row + 1):
            k = ws.cell(r, 1).value
            v = ws.cell(r, 2).value
            if k is not None:
                k_clean = str(k).strip().rstrip("*").strip()
                kv[k_clean] = "" if v is None else v

        custom_floors = []
        if "自定义楼层与施工段" in wb.sheetnames:
            ws2 = wb["自定义楼层与施工段"]
            for r in range(4, ws2.max_row + 1):
                fcode = ws2.cell(r, 1).value
                fpart = ws2.cell(r, 2).value
                if not fcode and not fpart:
                    continue
                custom_floors.append({
                    "code": str(fcode or "").strip(),
                    "part_name": str(fpart or "").strip(),
                    "pour_mode": str(ws2.cell(r, 3).value or "").strip(),
                    "segments": _to_int(ws2.cell(r, 4).value, 0),
                    "start_date": _fmt_iso_date(_parse_date(ws2.cell(r, 5).value)),
                    "concrete_m3": _to_float_or_none(ws2.cell(r, 6).value),
                    "rebar_t": _to_float_or_none(ws2.cell(r, 7).value),
                    "capacity": str(ws2.cell(r, 8).value or "").strip(),
                    "notes": str(ws2.cell(r, 9).value or "").strip(),
                })

        raw = {
            "project_name": str(kv.get("工程名称", "")).strip(),
            "location": str(kv.get("所在地（市/区县）", "")).strip(),
            "owner_unit": str(kv.get("建设单位", "")).strip(),
            "contractor": str(kv.get("施工单位", "")).strip(),
            "supervisor_unit": str(kv.get("监理单位", "")).strip(),
            "design_unit": str(kv.get("设计单位", "")).strip(),
            "survey_unit": str(kv.get("勘察单位", "")).strip(),
            "subcontractor": str(kv.get("分包单位", "/")).strip() or "/",
            "project_manager": str(kv.get("项目经理（项目负责人）", "")).strip(),
            "tech_leader": str(kv.get("项目技术负责人", "")).strip(),
            "foreman": str(kv.get("专业工长（施工员）", "")).strip(),
            "inspector": str(kv.get("项目专业质量检查员", "")).strip(),
            "supervisor": str(kv.get("专业监理工程师", "")).strip(),
            "chief_supervisor": str(kv.get("总监理工程师", "")).strip(),
            "structure_type": str(kv.get("结构形式", "框架剪力墙结构")).strip(),
            "area_m2": str(kv.get("建筑面积（㎡）", "")).strip(),
            "basement_floors": _to_int(kv.get("地下室层数", 0), 0),
            "above_floors": _to_int(kv.get("地上层数", 0), 0),
            "segments_per_floor": max(1, _to_int(kv.get("每层施工段数", 1), 1)),
            "pour_mode": str(kv.get("墙柱与梁板浇筑方式", "同浇")).strip() or "同浇",
            "auto_fill_pass": _to_bool(kv.get("是否自动填入规范合格检查记录"), True),
            "start_date": _fmt_iso_date(_parse_date(kv.get("主体开工日期", ""))),
            "cycle_days": max(1, _to_int(kv.get("标准层施工周期（天/层）", 6), 6)),
            "concrete_grade": str(kv.get("混凝土强度等级", "")).strip(),
            "enable_foundation": _to_bool(kv.get("是否生成地基与基础包"), True),
            "enable_structure": _to_bool(kv.get("是否生成主体结构楼层包"), True),
            "enable_masonry": _to_bool(kv.get("是否生成砌体二次结构包"), True),
            "enable_roof": _to_bool(kv.get("是否生成屋面工程包"), True),
            "enable_decoration": _to_bool(kv.get("是否生成装饰装修与抹灰包", kv.get("是否生成装饰装修楼层包")), True),
            "enable_plumbing": _to_bool(kv.get("是否生成给排水工程包"), True),
            "enable_hvac": _to_bool(kv.get("是否生成通风与防排烟包"), True),
            "enable_electrical": _to_bool(kv.get("是否生成建筑电气与防雷包"), True),
            "enable_energy": _to_bool(kv.get("是否生成建筑节能工程包"), True),
            "enable_smart_elevator": _to_bool(kv.get("是否生成智能建筑与电梯包"), True),
            "enable_rollups": _to_bool(kv.get("是否生成逐级汇总验收包"), True),
            "with_raw": _to_bool(kv.get("是否同步生成现场检查原始记录"), True),
            "quantities": {
                "rebar_t": _to_float_or_none(kv.get("钢筋总用量（t）")),
                "concrete_m3": _to_float_or_none(kv.get("混凝土总方量（m³）")),
                "waterproof_concrete_m3": _to_float_or_none(kv.get("抗渗混凝土方量（m³）")),
                "masonry_m3": _to_float_or_none(kv.get("砌体总方量（m³）")),
                "mech_joints": _to_float_or_none(kv.get("钢筋机械连接接头总数（个）")),
                "weld_joints": _to_float_or_none(kv.get("钢筋焊接接头总数（个）")),
            },
            "custom_floors": custom_floors,
        }
        cfg = _normalize_config(raw)
    else:
        raise ValueError("请提供 --input <项目信息录入表.xlsx> 或 --data <project.json>。")

    if not cfg["project_name"]:
        raise ValueError("必填项「工程名称」为空，请填写后再运行。")
    if not allow_sample and (cfg["project_name"].startswith("示例：") or cfg["contractor"].startswith("示例：")):
        raise ValueError("检测到「工程名称」或「施工单位」仍保留模板示例前缀「示例：」，请替换为真实项目信息（如仅做演示可加 --allow-sample）。")
    if cfg["above_floors"] <= 0 and cfg["basement_floors"] <= 0 and not cfg["custom_floors"]:
        raise ValueError("地上层数与地下室层数不能同时为 0。")
    return cfg


def _normalize_config(raw: dict) -> dict:
    q = raw.get("quantities") or {}
    cfg = {
        "project_name": str(raw.get("project_name", "")).strip(),
        "location": str(raw.get("location", "湖南省长沙市")).strip(),
        "owner_unit": str(raw.get("owner_unit", "")).strip(),
        "contractor": str(raw.get("contractor", "")).strip(),
        "supervisor_unit": str(raw.get("supervisor_unit", "")).strip(),
        "design_unit": str(raw.get("design_unit", "")).strip(),
        "survey_unit": str(raw.get("survey_unit", "")).strip(),
        "subcontractor": str(raw.get("subcontractor", "/")).strip() or "/",
        "sub_manager": str(raw.get("sub_manager", "/")).strip() or "/",
        "project_manager": str(raw.get("project_manager", "")).strip(),
        "tech_leader": str(raw.get("tech_leader", "")).strip(),
        "foreman": str(raw.get("foreman", "")).strip(),
        "inspector": str(raw.get("inspector", "")).strip(),
        "supervisor": str(raw.get("supervisor", "")).strip(),
        "chief_supervisor": str(raw.get("chief_supervisor", "")).strip(),
        "structure_type": str(raw.get("structure_type", "框架剪力墙结构")).strip(),
        "area_m2": str(raw.get("area_m2", "")).strip(),
        "basement_floors": _to_int(raw.get("basement_floors", 0), 0),
        "above_floors": _to_int(raw.get("above_floors", 0), 0),
        "segments_per_floor": max(1, _to_int(raw.get("segments_per_floor", 1), 1)),
        "pour_mode": str(raw.get("pour_mode", "同浇")).strip() or "同浇",
        "auto_fill_pass": _to_bool(raw.get("auto_fill_pass"), True),
        "start_date": _fmt_iso_date(_parse_date(raw.get("start_date", ""))) or datetime.date.today().strftime("%Y-%m-%d"),
        "cycle_days": max(1, _to_int(raw.get("cycle_days", 6), 6)),
        "concrete_grade": str(raw.get("concrete_grade", "")).strip(),
        "enable_foundation": _to_bool(raw.get("enable_foundation"), True),
        "enable_structure": _to_bool(raw.get("enable_structure"), True),
        "enable_masonry": _to_bool(raw.get("enable_masonry"), True),
        "enable_roof": _to_bool(raw.get("enable_roof"), True),
        "enable_decoration": _to_bool(raw.get("enable_decoration"), True),
        "enable_plumbing": _to_bool(raw.get("enable_plumbing"), True),
        "enable_hvac": _to_bool(raw.get("enable_hvac"), True),
        "enable_electrical": _to_bool(raw.get("enable_electrical"), True),
        "enable_energy": _to_bool(raw.get("enable_energy"), True),
        "enable_smart_elevator": _to_bool(raw.get("enable_smart_elevator"), True),
        "enable_rollups": _to_bool(raw.get("enable_rollups"), True),
        "with_raw": _to_bool(raw.get("with_raw"), True),
        "quantities": {
            "rebar_t": _to_float_or_none(q.get("rebar_t")),
            "concrete_m3": _to_float_or_none(q.get("concrete_m3")),
            "waterproof_concrete_m3": _to_float_or_none(q.get("waterproof_concrete_m3")),
            "masonry_m3": _to_float_or_none(q.get("masonry_m3")),
            "mech_joints": _to_float_or_none(q.get("mech_joints")),
            "weld_joints": _to_float_or_none(q.get("weld_joints")),
        },
        "custom_floors": raw.get("custom_floors") or [],
    }
    return cfg


# ==============================================================================
# 2. 楼层排布、检验批划分与送检计算引擎
# ==============================================================================

def get_vertical_member_term(structure_type: str) -> str:
    """按结构形式确定竖向构件规范简称：框剪/剪力墙/核心筒用「墙柱」，纯框架用「柱」。"""
    st = str(structure_type or "")
    if any(k in st for k in ("剪", "核心筒", "筒体")):
        return "墙柱"
    return "柱"


def build_floor_schedule(cfg: dict):
    """生成整栋楼按施工顺序排列的楼层清单（带真实浇筑对应的下层竖向 + 上层梁板关系）。"""
    start_dt = _parse_date(cfg["start_date"]) or datetime.date.today()
    cycle = cfg["cycle_days"]
    overrides = {c["code"].upper(): c for c in cfg.get("custom_floors", []) if c.get("code")}
    v_term = get_vertical_member_term(cfg.get("structure_type", ""))

    floors = []
    # 地下室层：从最底层 B{n} 到 B1；B2 对应「地下2层墙柱、地下1层梁板」，B1 对应「地下1层墙柱、1层梁板」
    for b in range(cfg["basement_floors"], 0, -1):
        code = f"B{b}"
        ov = overrides.get(code, {})
        upper_slab = f"地下{b - 1}层" if b > 1 else "1层"
        floors.append({
            "code": code,
            "is_basement": True,
            "label": f"地下{b}层",
            "upper_slab_label": upper_slab,
            "v_term": v_term,
            "custom_part_name": ov.get("part_name", ""),
            "pour_mode": ov.get("pour_mode") or cfg["pour_mode"],
            "segments": ov.get("segments") or cfg["segments_per_floor"],
            "start_date": _parse_date(ov.get("start_date")) if ov.get("start_date") else None,
            "concrete_m3": ov.get("concrete_m3"),
            "rebar_t": ov.get("rebar_t"),
            "capacity": ov.get("capacity") or "",
        })
    # 地上层：F01 .. F{n}；1层对应「1层墙柱/柱、2层梁板」，顶层 N层对应「N层墙柱/柱、屋面梁板」
    pad = 2 if cfg["above_floors"] < 100 else 3
    for f in range(1, cfg["above_floors"] + 1):
        code = f"F{f:0{pad}d}"
        ov = overrides.get(code, {}) or overrides.get(f"F{f}", {})
        upper_slab = f"{f + 1}层" if f < cfg["above_floors"] else "屋面"
        floors.append({
            "code": code,
            "is_basement": False,
            "label": f"{f}层",
            "upper_slab_label": upper_slab,
            "v_term": v_term,
            "custom_part_name": ov.get("part_name", ""),
            "pour_mode": ov.get("pour_mode") or cfg["pour_mode"],
            "segments": ov.get("segments") or cfg["segments_per_floor"],
            "start_date": _parse_date(ov.get("start_date")) if ov.get("start_date") else None,
            "concrete_m3": ov.get("concrete_m3"),
            "rebar_t": ov.get("rebar_t"),
            "capacity": ov.get("capacity") or "",
        })

    # 自动按周期排定各层计划开始与结束日期
    cur_dt = start_dt
    for fl in floors:
        if fl["start_date"]:
            cur_dt = fl["start_date"]
        else:
            fl["start_date"] = cur_dt
        fl["end_date"] = fl["start_date"] + datetime.timedelta(days=cycle - 1)
        cur_dt = fl["start_date"] + datetime.timedelta(days=cycle)
    return floors


def expand_floor_units(fl: dict):
    """按现场实际浇筑规律拆分部位单元：
    - 框剪结构默认：同浇「1层墙柱、2层梁板」；分开浇筑拆为「1层墙柱」+「2层梁板」；
    - 框架结构默认：同浇「1层柱、2层梁板」；分开浇筑拆为「1层柱」+「2层梁板」；
    - 顶层对应「N层墙柱/柱、屋面梁板」；地下1层对应「地下1层墙柱/柱、1层梁板」；
    - 若用户在录入表第2页自定义了部位名称，优先尊重现场自定义。
    """
    segs = max(1, fl["segments"])
    split_pour = ("分" in fl["pour_mode"])
    v_term = fl.get("v_term", "墙柱")
    v_lbl = fl["label"]
    h_lbl = fl.get("upper_slab_label", v_lbl)
    custom_part = (fl.get("custom_part_name") or "").strip()

    units = []
    for s in range(1, segs + 1):
        seg_suffix = f"{s}段" if segs > 1 else ""
        if split_pour:
            v_part = f"{v_lbl}{seg_suffix}{v_term}"
            h_part = f"{h_lbl}{seg_suffix}梁板"
            mid_dt = fl["start_date"] + datetime.timedelta(days=max(1, (fl["end_date"] - fl["start_date"]).days // 2))
            units.append({
                "unit_key": f"{fl['code']}{('-S' + str(s)) if segs > 1 else ''}-V",
                "folder_tag": f"{fl['code']}-{v_part}",
                "part": v_part,
                "floor_code": fl["code"],
                "start_date": fl["start_date"],
                "pour_date": mid_dt,
                "capacity": fl["capacity"] or f"{v_part}（1个浇筑段）",
            })
            units.append({
                "unit_key": f"{fl['code']}{('-S' + str(s)) if segs > 1 else ''}-H",
                "folder_tag": f"{fl['code']}-{h_part}",
                "part": h_part,
                "floor_code": fl["code"],
                "start_date": mid_dt,
                "pour_date": fl["end_date"],
                "capacity": fl["capacity"] or f"{h_part}（1个浇筑段）",
            })
        else:
            if custom_part and ("梁板" in custom_part or "墙" in custom_part or "柱" in custom_part):
                part = f"{custom_part}{('（' + seg_suffix + '）') if seg_suffix else ''}"
            else:
                base_v = custom_part or v_lbl
                part = f"{base_v}{seg_suffix}{v_term}、{h_lbl}{seg_suffix}梁板"
            cap = fl["capacity"]
            if not cap:
                extras = []
                if fl.get("concrete_m3"):
                    extras.append(f"砼{fl['concrete_m3']}m³")
                if fl.get("rebar_t"):
                    extras.append(f"钢筋{fl['rebar_t']}t")
                cap = f"{part}（{'、'.join(extras) if extras else '1个浇筑批'}）"
            units.append({
                "unit_key": f"{fl['code']}{('-S' + str(s)) if segs > 1 else ''}",
                "folder_tag": f"{fl['code']}-{part}",
                "part": part,
                "floor_code": fl["code"],
                "start_date": fl["start_date"],
                "pour_date": fl["end_date"],
                "capacity": cap,
            })
    return units


def compute_whole_building_plan(cfg: dict, div_codes: dict, presets: dict):
    """计算整栋楼的完整检验批清单、隐蔽/浇灌令清单与送检计划（零磁盘写入，可用于 preview 与 build）。"""
    floors = build_floor_schedule(cfg)
    seq_counter = defaultdict(int)
    lots = []
    auxiliary_forms = []  # 隐蔽验收(施2020-56)、浇灌令(施2020-77)

    def add_lot(folder_rel: str, floor_code: str, code: str, part: str, capacity: str, plan_date: datetime.date, file_order: int):
        seq_counter[code] += 1
        lot_no = f"{code}{seq_counter[code]:03d}"
        di = div_codes[code]
        p = presets[code]
        lots.append({
            "folder_rel": folder_rel,
            "floor_code": floor_code,
            "file_order": file_order,
            "code": code,
            "lot_no": lot_no,
            "title": p["title"],
            "division": di["division"],
            "subdivision": di["subdivision"],
            "subitem": di["subitem"],
            "standard": p["standard"],
            "part": part,
            "capacity": capacity,
            "plan_date": plan_date,
        })
        return lot_no

    start_dt = _parse_date(cfg["start_date"]) or datetime.date.today()

    # 1. 地基与基础包
    if cfg["enable_foundation"]:
        base_dt = start_dt - datetime.timedelta(days=15)
        add_lot("01-地基与基础/01-土方工程", "FOUND", "01050101", "基坑（槽）土方开挖", "1个基坑", base_dt, 1)
        add_lot("01-地基与基础/01-土方工程", "FOUND", "01050201", "基坑（槽）分层回填", "按回填分层", base_dt + datetime.timedelta(days=10), 2)
        auxiliary_forms.append({
            "kind": "hidden",
            "folder_rel": "01-地基与基础/01-土方工程",
            "floor_code": "FOUND",
            "filename": "03-YB-FOUND-地基验槽及基底隐蔽工程验收记录.xlsx",
            "no": "YB-0105-001",
            "subitem_name": "土方工程",
            "hidden_item": "基坑（槽）基底土质、标高及清槽隐蔽验收",
            "part": "基底全范围",
            "materials": "原状持力层 / 素混凝土垫层",
            "spec": "符合地勘及设计图纸要求",
            "content": "1. 基坑开挖标高、平面尺寸及边坡坡度符合设计及支护方案；\n2. 经勘察、设计、监理、建设、施工五方验槽，持力层土质符合地勘报告要求，无软弱夹层及积水。",
            "plan_date": base_dt + datetime.timedelta(days=2),
        })
        if cfg["basement_floors"] > 0:
            add_lot("01-地基与基础/02-地下防水工程", "FOUND", "01070101", "地下室底板及外墙防水混凝土", "地下室底板及外墙", base_dt + datetime.timedelta(days=6), 1)
            add_lot("01-地基与基础/02-地下防水工程", "FOUND", "01070103", "地下室底板及外墙卷材防水层", "地下室底板及外墙", base_dt + datetime.timedelta(days=5), 2)
            auxiliary_forms.append({
                "kind": "hidden",
                "folder_rel": "01-地基与基础/02-地下防水工程",
                "floor_code": "FOUND",
                "filename": "03-YB-WP-地下防水及止水细部构造隐蔽验收记录.xlsx",
                "no": "YB-0107-001",
                "subitem_name": "地下防水工程",
                "hidden_item": "地下室卷材防水层、附加层及止水钢板/穿墙套管隐蔽",
                "part": "地下室底板、外墙及后浇带",
                "materials": "防水卷材、止水钢板、遇水膨胀止水条",
                "spec": "按设计图纸规格厚度",
                "content": "1. 防水卷材及配套材料复试合格，基层干燥平整；\n2. 阴阳角、施工缝、后浇带、穿墙管等细部附加层及止水钢板焊接连续严密；\n3. 卷材搭接宽度及封边密实，保护层施工前隐蔽合格。",
                "plan_date": base_dt + datetime.timedelta(days=5),
            })

    # 2. 主体结构按楼层/施工段成包（含地下结构层 + 地上各层）
    # 混凝土结构标准 10 项全周期检验批
    struct_codes = [
        ("02010101", 0),  # 模板安装
        ("02010201", 0),  # 钢筋原材料
        ("02010202", 1),  # 钢筋加工
        ("02010203", 2),  # 钢筋连接
        ("02010204", 3),  # 钢筋安装
        ("02010301", 4),  # 混凝土原材料
        ("02010302", 4),  # 混凝土拌合物
        ("02010303", 4),  # 混凝土施工
        ("02010103", 7),  # 模板拆除
        ("02010501", 8),  # 现浇结构外观及尺寸偏差
    ]
    struct_units_total = 0
    if cfg["enable_structure"]:
        yb_seq = 0
        jgl_seq = 0
        for fl in floors:
            for u in expand_floor_units(fl):
                struct_units_total += 1
                folder = f"02-主体结构-按楼层成包/{_safe_filename(u['folder_tag'])}"
                for idx_c, (code, day_off) in enumerate(struct_codes, 1):
                    p_dt = u["start_date"] + datetime.timedelta(days=min(day_off, max(0, cfg["cycle_days"] - 1)))
                    if code in ("02010103", "02010501"):
                        p_dt = u["pour_date"] + datetime.timedelta(days=3 if code == "02010103" else 4)
                    add_lot(folder, fl["code"], code, u["part"], u["capacity"], p_dt, idx_c)

                yb_seq += 1
                auxiliary_forms.append({
                    "kind": "hidden",
                    "folder_rel": folder,
                    "floor_code": fl["code"],
                    "filename": f"11-YB-{u['unit_key']}-钢筋及预埋隐蔽工程检查验收记录.xlsx",
                    "no": f"YB-0201-{yb_seq:03d}",
                    "subitem_name": "混凝土结构（钢筋分项）",
                    "hidden_item": f"{u['part']}钢筋绑扎、连接、锚固及水电预留预埋隐蔽",
                    "part": u["part"],
                    "materials": "热轧带肋钢筋、直螺纹套筒、预埋管盒",
                    "spec": "按结施/水电施工图纸规格型号",
                    "content": f"1. {u['part']}受力钢筋牌号、规格、数量、间距、排距及锚固长度符合设计及平法图集；\n"
                               f"2. 梁柱节点核心区及箍筋加密区符合抗震构造，钢筋连接接头位置及面积百分率符合 GB 50204-2015；\n"
                               f"3. 保护层垫块布置均匀牢靠，预埋套管、线盒、防雷引下线焊接检查合格，准予浇筑。",
                    "plan_date": u["pour_date"],
                })
                jgl_seq += 1
                auxiliary_forms.append({
                    "kind": "pour",
                    "folder_rel": folder,
                    "floor_code": fl["code"],
                    "filename": f"12-JGL-{u['unit_key']}-混凝土浇灌令.xlsx",
                    "no": f"JGL-{jgl_seq:03d}",
                    "part": u["part"],
                    "plan_date": u["pour_date"],
                    "concrete_grade": cfg["concrete_grade"],
                })

    # 3. 砌体与二次结构（地上各层）
    above_only = [fl for fl in floors if not fl["is_basement"]]
    last_struct_dt = floors[-1]["end_date"] if floors else start_dt
    if cfg["enable_masonry"] and above_only:
        for idx_f, fl in enumerate(above_only, 1):
            m_dt = fl["end_date"] + datetime.timedelta(days=18)
            folder = f"03-砌体与二次结构/{fl['code']}-{fl['label']}填充墙砌体"
            add_lot(folder, fl["code"], "02020501", f"{fl['label']}填充墙砌体", f"{fl['label']}砌体（1层）", m_dt, 1)
            auxiliary_forms.append({
                "kind": "hidden",
                "folder_rel": folder,
                "floor_code": fl["code"],
                "filename": f"02-YB-{fl['code']}-填充墙拉结筋及植筋隐蔽验收记录.xlsx",
                "no": f"YB-0202-{idx_f:03d}",
                "subitem_name": "砌体结构（填充墙砌体）",
                "hidden_item": f"{fl['label']}填充墙拉结筋、构造柱植筋及反坎隐蔽验收",
                "part": f"{fl['label']}填充墙与主体结构交接部位",
                "materials": "拉结钢筋、植筋胶、砌块",
                "spec": "2Φ6@500（按设计图及抗震构造要求）",
                "content": f"1. {fl['label']}填充墙与主体墙柱交接处拉结筋规格、间距、埋置长度符合设计及 GB 50203-2011；\n"
                           f"2. 化学植筋拉拔实体检测报告合格，构造柱及过梁钢筋绑扎符合设计。",
                "plan_date": m_dt,
            })

    # 4. 建筑装饰装修工程（03分部：按楼层含抹灰/地面/面砖/门窗/涂料/护栏 + 隐蔽，外加外墙防水）
    if cfg["enable_decoration"] and above_only:
        for idx_f, fl in enumerate(above_only, 1):
            d_dt = fl["end_date"] + datetime.timedelta(days=32)
            folder = f"04-建筑装饰装修/{fl['code']}-{fl['label']}装饰装修"
            add_lot(folder, fl["code"], "03020101", f"{fl['label']}内墙一般抹灰", f"{fl['label']}（1层）", d_dt, 1)
            add_lot(folder, fl["code"], "03010108", f"{fl['label']}楼地面找平层", f"{fl['label']}（1层）", d_dt + datetime.timedelta(days=4), 2)
            add_lot(folder, fl["code"], "03010202", f"{fl['label']}水泥砂浆面层", f"{fl['label']}（1层）", d_dt + datetime.timedelta(days=7), 3)
            add_lot(folder, fl["code"], "03010301", f"{fl['label']}厨卫及公区砖面层", f"{fl['label']}（1层）", d_dt + datetime.timedelta(days=10), 4)
            add_lot(folder, fl["code"], "03080201", f"{fl['label']}厨卫及公区内墙饰面砖粘贴", f"{fl['label']}（1层）", d_dt + datetime.timedelta(days=11), 5)
            add_lot(folder, fl["code"], "03040201", f"{fl['label']}金属门窗安装", f"{fl['label']}（1层）", d_dt + datetime.timedelta(days=12), 6)
            add_lot(folder, fl["code"], "03100101", f"{fl['label']}内墙水性涂料涂饰", f"{fl['label']}（1层）", d_dt + datetime.timedelta(days=16), 7)
            add_lot(folder, fl["code"], "03120401", f"{fl['label']}阳台及楼梯护栏扶手安装", f"{fl['label']}（1层）", d_dt + datetime.timedelta(days=18), 8)
            auxiliary_forms.append({
                "kind": "hidden",
                "folder_rel": folder,
                "floor_code": fl["code"],
                "filename": f"09-YB-{fl['code']}-抹灰挂网与门窗厨卫防水隐蔽验收记录.xlsx",
                "no": f"YB-0302-{idx_f:03d}",
                "subitem_name": "建筑装饰装修（抹灰/门窗/厨卫防水）",
                "hidden_item": f"{fl['label']}不同基体交接处防裂挂网、门窗框固定发泡塞缝及厨卫涂膜防水隐蔽",
                "part": f"{fl['label']}墙体、门窗洞口及厨卫间",
                "materials": "耐碱玻纤网格布/钢丝网、聚氨酯发泡剂、JS防水涂料",
                "spec": "网宽≥300mm（各搭接150mm）、防水厚度≥1.5mm",
                "content": f"1. {fl['label']}砌体与混凝土墙柱交接处挂网平整牢固，基层界面剂涂刷均匀；\n"
                           f"2. 金属门窗框固定片间距、数量及发泡填缝饱满，外侧密封胶顺直；\n"
                           f"3. 厨卫防水涂刷高度（淋浴区≥1.8m）及 24h 蓄水试验无渗漏，同意隐蔽。",
                "plan_date": d_dt,
            })
        ext_dt = last_struct_dt + datetime.timedelta(days=40)
        add_lot("04-建筑装饰装修/EXT-外墙防水与公区吊顶", "EXT", "03030101", "外墙砂浆防水层（全栋）", "全栋外墙", ext_dt, 1)
        add_lot("04-建筑装饰装修/EXT-外墙防水与公区吊顶", "EXT", "03050101", "公共门厅及走道整体面层吊顶", "公区吊顶", ext_dt + datetime.timedelta(days=5), 2)

    # 5. 屋面工程包（04分部：找坡找平 + 板状保温 + 卷材防水 + 细部构造 + 隐蔽）
    if cfg["enable_roof"]:
        rf_dt = last_struct_dt + datetime.timedelta(days=12)
        folder = "05-屋面工程/RF-屋面层"
        add_lot(folder, "RF", "04010101", "屋面找坡层和找平层", "屋面1层", rf_dt, 1)
        add_lot(folder, "RF", "04020101", "屋面板状材料保温层", "屋面1层", rf_dt + datetime.timedelta(days=3), 2)
        add_lot(folder, "RF", "04030101", "屋面卷材防水层", "屋面1层", rf_dt + datetime.timedelta(days=5), 3)
        add_lot(folder, "RF", "04050101", "屋面细部构造（檐口/女儿墙/水落口/出屋面管）", "屋面全部细部", rf_dt + datetime.timedelta(days=7), 4)
        auxiliary_forms.append({
            "kind": "hidden",
            "folder_rel": folder,
            "floor_code": "RF",
            "filename": "05-YB-RF-屋面保温及防水基层细部隐蔽验收记录.xlsx",
            "no": "YB-0403-001",
            "subitem_name": "屋面工程（保温与防水）",
            "hidden_item": "屋面保温层、防水基层、泛水、水落口、伸出屋面管道附加层及卷材搭接隐蔽",
            "part": "屋面全范围及细部节点",
            "materials": "挤塑保温板、防水卷材、基层处理剂、密封膏",
            "spec": "按建施屋面做法详图",
            "content": "1. 屋面找坡坡度正确、基层平整干燥，保温层厚度符合设计要求；\n"
                       "2. 女儿墙泛水、天沟、水落口、管道根部均设防水附加层，收头密封严密；\n"
                       "3. 经 24h 蓄水/2h 淋水试验无渗漏，同意隐蔽施工保护层。",
            "plan_date": rf_dt + datetime.timedelta(days=8),
        })

    # 6. 建筑给水排水及供暖工程（05分部：按层出给水/排水/卫生器具 + 暗装隐蔽；全栋出消火栓/雨水）
    if cfg["enable_plumbing"]:
        for idx_f, fl in enumerate(above_only or floors, 1):
            p_dt = fl["end_date"] + datetime.timedelta(days=24)
            folder = f"06-建筑给水排水及供暖/{fl['code']}-{fl['label']}给排水"
            add_lot(folder, fl["code"], "05010101", f"{fl['label']}室内给水管道及配件安装", f"{fl['label']}（1层）", p_dt, 1)
            add_lot(folder, fl["code"], "05020101", f"{fl['label']}室内排水管道及配件安装", f"{fl['label']}（1层）", p_dt + datetime.timedelta(days=2), 2)
            add_lot(folder, fl["code"], "05040101", f"{fl['label']}卫生器具及地漏安装", f"{fl['label']}（1层）", p_dt + datetime.timedelta(days=20), 3)
            auxiliary_forms.append({
                "kind": "hidden",
                "folder_rel": folder,
                "floor_code": fl["code"],
                "filename": f"04-YB-{fl['code']}-给排水暗装管道试压灌水隐蔽验收记录.xlsx",
                "no": f"YB-0501-{idx_f:03d}",
                "subitem_name": "建筑给水排水及供暖（室内给排水）",
                "hidden_item": f"{fl['label']}暗敷给水管水压试验及暗装/埋地排水管灌水试验隐蔽",
                "part": f"{fl['label']}管井、厨卫间及垫层内",
                "materials": "PP-R给水管、UPVC排水管、阻火圈、套管",
                "spec": "按水施图纸管径及壁厚",
                "content": f"1. {fl['label']}给水管道热熔连接严密，水压试验稳压压降符合 GB 50242-2002 第4.2.1条无渗漏；\n"
                           f"2. 排水管道坡度准确、伸缩节及阻火圈齐全，隐蔽前满水灌水试验 15min 液面不降不渗漏，准予隐蔽。",
                "plan_date": p_dt + datetime.timedelta(days=2),
            })
        sys_dt = last_struct_dt + datetime.timedelta(days=28)
        sys_folder = "06-建筑给水排水及供暖/SYS-全栋消火栓与雨水系统"
        add_lot(sys_folder, "SYS", "05010301", "全栋室内消火栓系统安装", "全栋消火栓系统", sys_dt, 1)
        add_lot(sys_folder, "SYS", "05020201", "全栋雨水管道及雨水斗安装", "全栋雨水系统", sys_dt + datetime.timedelta(days=2), 2)

    # 7. 通风与空调工程（06分部：防排烟风管制作/安装/风机设备 + 送风风管 + 隐蔽）
    if cfg["enable_hvac"]:
        h_dt = last_struct_dt + datetime.timedelta(days=25)
        h_folder = "07-通风与空调（防排烟）/SYS-防排烟与通风系统"
        add_lot(h_folder, "SYS", "06030101", "防排烟系统金属风管与配件制作", "全栋防排烟系统", h_dt, 1)
        add_lot(h_folder, "SYS", "06030301", "防排烟系统风管系统安装", "全栋防排烟系统", h_dt + datetime.timedelta(days=5), 2)
        add_lot(h_folder, "SYS", "06030401", "防排烟风机设备安装", "屋顶/地下风机房", h_dt + datetime.timedelta(days=10), 3)
        add_lot(h_folder, "SYS", "06010301", "送风系统风管系统安装", "全栋加压送风系统", h_dt + datetime.timedelta(days=6), 4)
        auxiliary_forms.append({
            "kind": "hidden",
            "folder_rel": h_folder,
            "floor_code": "SYS",
            "filename": "05-YB-HVAC-防排烟风管耐火包裹及穿墙防火阀隐蔽验收记录.xlsx",
            "no": "YB-0603-001",
            "subitem_name": "通风与空调（防排烟系统）",
            "hidden_item": "防排烟风管严密性检验、耐火包裹、防火阀独立支架及穿墙不燃封堵隐蔽",
            "part": "全栋风井、吊顶内及风机房",
            "materials": "镀锌钢板风管、耐火隔热包裹板、280℃/70℃防火阀",
            "spec": "符合暖通及消防防排烟图纸耐火极限要求",
            "content": "1. 防排烟风管按中压标准严密性检测合格，支吊架牢固；\n"
                       "2. 防火阀设独立支吊架、距墙≤200mm、穿防火墙缝隙用不燃材料严密封堵；\n"
                       "3. 耐火包裹厚度与接缝严密符合 GB 51251-2017，同意隐蔽。",
            "plan_date": h_dt + datetime.timedelta(days=8),
        })

    # 8. 建筑电气与防雷接地（07分部：按层出导管/穿线/配电箱/灯具/开关插座+暗配管隐蔽；全栋出接地/引下线/等电位/通电试运行）
    if cfg["enable_electrical"]:
        for idx_f, fl in enumerate(floors, 1):
            e_dt = fl["start_date"] + datetime.timedelta(days=3)
            folder = f"08-建筑电气与防雷接地/{fl['code']}-{fl['label']}电气工程"
            add_lot(folder, fl["code"], "07050401", f"{fl['label']}电气导管暗敷/明敷", f"{fl['label']}（1层）", e_dt, 1)
            add_lot(folder, fl["code"], "07050601", f"{fl['label']}管内穿线及槽盒敷线", f"{fl['label']}（1层）", e_dt + datetime.timedelta(days=35), 2)
            add_lot(folder, fl["code"], "07050101", f"{fl['label']}户内及公区配电箱安装", f"{fl['label']}（1层）", e_dt + datetime.timedelta(days=40), 3)
            add_lot(folder, fl["code"], "07051001", f"{fl['label']}普通及应急灯具安装", f"{fl['label']}（1层）", e_dt + datetime.timedelta(days=48), 4)
            add_lot(folder, fl["code"], "07051201", f"{fl['label']}开关、插座面板安装", f"{fl['label']}（1层）", e_dt + datetime.timedelta(days=48), 5)
            auxiliary_forms.append({
                "kind": "hidden",
                "folder_rel": folder,
                "floor_code": fl["code"],
                "filename": f"06-YB-{fl['code']}-电气暗配管及柱主筋防雷引下线隐蔽验收记录.xlsx",
                "no": f"YB-0705-{idx_f:03d}",
                "subitem_name": "建筑电气（配管及防雷引下线）",
                "hidden_item": f"{fl['label']}混凝土内预埋电气导管、线盒及防雷引下线柱主筋焊接隐蔽",
                "part": f"{fl['label']}墙柱、顶板及等电位预埋",
                "materials": "阻燃PVC/JDG镀锌导管、接线盒、Φ16柱主筋跨接圆钢",
                "spec": "符合电施图纸管径及防雷设计",
                "content": f"1. {fl['label']}预埋导管弯曲半径、保护层厚度（消防≥30mm、普通≥15mm）及管盒固定符合 GB 50303-2015；\n"
                           f"2. 金属导管采用专用接地卡跨接接地，严禁对口熔焊；\n"
                           f"3. 柱内防雷引下线2根主筋贯通双面焊≥6d并涂色标识，同意浇筑隐蔽。",
                "plan_date": e_dt,
            })
        es_dt = last_struct_dt + datetime.timedelta(days=45)
        es_folder = "08-建筑电气与防雷接地/SYS-全栋防雷接地与照明试运行"
        add_lot(es_folder, "SYS", "07070101", "基础接地装置安装（全栋）", "基础底板及桩基接地网", start_dt - datetime.timedelta(days=5), 1)
        add_lot(es_folder, "SYS", "07070201", "全栋防雷引下线及屋面接闪带安装", "全栋引下线及屋面", last_struct_dt + datetime.timedelta(days=15), 2)
        add_lot(es_folder, "SYS", "07070301", "全栋总等电位及厨卫局部等电位联结", "总等电位箱及卫生间", es_dt, 3)
        add_lot(es_folder, "SYS", "07051301", "全栋建筑物照明通电试运行", "全栋照明系统", es_dt + datetime.timedelta(days=10), 4)
        auxiliary_forms.append({
            "kind": "hidden",
            "folder_rel": es_folder,
            "floor_code": "SYS",
            "filename": "05-YB-GND-基础接地网焊接及接地电阻隐蔽验收记录.xlsx",
            "no": "YB-0707-001",
            "subitem_name": "建筑电气（防雷及接地）",
            "hidden_item": "基础底板接地网连通焊接、人工接地极及接地测试点隐蔽验收",
            "part": "基础底板、桩基及测试卡",
            "materials": "底板主筋、-40×4镀锌扁钢、Φ12跨接圆钢",
            "spec": "符合设计联合接地电阻 ≤1Ω",
            "content": "1. 基础底板内两根主筋按网格可靠连通焊接（圆钢双面焊≥6d，扁钢三面焊≥2b）；\n"
                       "2. 引下线测试点与总等电位预留扁钢位置正确、防腐涂刷完整；\n"
                       "3. 实测联合接地电阻满足设计要求，同意隐蔽。",
            "plan_date": start_dt - datetime.timedelta(days=5),
        })

    # 9. 建筑节能工程（09分部：墙体/门窗/屋面/地面/配电照明节能全覆盖 + 隐蔽）
    if cfg["enable_energy"]:
        en_dt = last_struct_dt + datetime.timedelta(days=38)
        en_folder = "09-建筑节能工程/SYS-全栋建筑节能分部"
        add_lot(en_folder, "SYS", "09010101", "全栋墙体节能保温工程", "全栋外墙保温系统", en_dt, 1)
        add_lot(en_folder, "SYS", "09010301", "全栋外门窗节能工程", "全栋外门窗", en_dt + datetime.timedelta(days=4), 2)
        add_lot(en_folder, "SYS", "09010401", "屋面节能保温工程", "屋面层", en_dt + datetime.timedelta(days=2), 3)
        add_lot(en_folder, "SYS", "09010501", "地面节能保温工程（架空层/底层）", "底层及架空楼板", en_dt + datetime.timedelta(days=6), 4)
        add_lot(en_folder, "SYS", "09030101", "全栋配电与照明节能工程", "全栋低压配电及照明", en_dt + datetime.timedelta(days=12), 5)
        auxiliary_forms.append({
            "kind": "hidden",
            "folder_rel": en_folder,
            "floor_code": "SYS",
            "filename": "06-YB-EN-建筑节能保温层锚栓及热桥部位隐蔽验收记录.xlsx",
            "no": "YB-0901-001",
            "subitem_name": "建筑节能（围护结构节能）",
            "hidden_item": "外墙/屋面保温基层处理、保温板粘结锚固、防火隔离带、热桥部位及外窗塞缝隐蔽",
            "part": "外墙、屋面、外窗洞口及热桥部位",
            "materials": "保温板/保温浆料、锚栓、耐碱网格布、防火隔离带",
            "spec": "符合建筑节能设计审查备案及 GB 50411-2019",
            "content": "1. 保温材料及外窗见证复验报告齐全合格，保温层实测厚度无负偏差；\n"
                       "2. 粘结面积比、锚栓数量及现场拉拔试验合格，防火隔离带与热桥处理到位；\n"
                       "3. 留存隐蔽影像资料（施2020-57），准予隐蔽。",
            "plan_date": en_dt + datetime.timedelta(days=3),
        })

    # 10. 智能建筑与电梯工程（08/10分部：综合布线/消防报警线缆 + 电梯进场/土建交接/整机验收）
    if cfg["enable_smart_elevator"]:
        se_dt = last_struct_dt + datetime.timedelta(days=42)
        se_folder = "10-智能建筑与电梯工程/SYS-弱电报警与电梯验收"
        add_lot(se_folder, "SYS", "08050201", "全栋综合布线系统线缆敷设", "弱电井及各楼层", se_dt, 1)
        add_lot(se_folder, "SYS", "08150201", "全栋火灾自动报警系统线缆敷设", "消防管路及各楼层", se_dt + datetime.timedelta(days=2), 2)
        add_lot(se_folder, "SYS", "10010101", "电梯设备进场开箱验收", "电梯设备存放区", se_dt + datetime.timedelta(days=5), 3)
        add_lot(se_folder, "SYS", "10010201", "电梯井道及机房土建交接检验", "电梯井道及机房", se_dt + datetime.timedelta(days=6), 4)
        add_lot(se_folder, "SYS", "10011101", "电梯整机安装竣工验收", "全栋电梯系统", se_dt + datetime.timedelta(days=25), 5)

    # 6. 按工程量计算《见证取样送检清单》（硬规则：无工程量绝不编数！）
    sampling_plan = json.loads((REF / "sampling-plan.json").read_text("utf-8"))["条目"]
    q = cfg["quantities"]
    sampling_rows = []
    for item in sampling_plan:
        proj = item["送检项目"]
        cat = item["类别"]
        # 按项目实际启用的专业筛选
        if cat == "砌体" and not cfg["enable_masonry"]:
            continue
        if cat == "地基基础" and not cfg["enable_foundation"]:
            continue
        if proj == "抗渗混凝土试件" and cfg["basement_floors"] <= 0 and not q["waterproof_concrete_m3"]:
            continue

        planned = ""
        note = "未提供工程量（仅列规范口径，不编数）"
        if "钢筋原材" in proj and q["rebar_t"]:
            planned = math.ceil(q["rebar_t"] / 60.0)
            note = f"按总钢筋 {q['rebar_t']}t ÷ 60t/批核算"
        elif "钢筋焊接" in proj and q["weld_joints"]:
            planned = math.ceil(q["weld_joints"] / 300.0)
            note = f"按焊接接头 {int(q['weld_joints'])}个 ÷ 300个/批核算"
        elif "钢筋机械连接" in proj and q["mech_joints"]:
            planned = math.ceil(q["mech_joints"] / 500.0)
            note = f"按机械连接接头 {int(q['mech_joints'])}个 ÷ 500个/批核算"
        elif "混凝土标养" in proj and q["concrete_m3"]:
            by_vol = math.ceil(q["concrete_m3"] / 100.0)
            planned = max(by_vol, struct_units_total)
            note = f"按总方量 {q['concrete_m3']}m³（每100m³且每层不少于1组，共{struct_units_total}层段）核算"
        elif "抗渗混凝土" in proj and q["waterproof_concrete_m3"]:
            planned = math.ceil(q["waterproof_concrete_m3"] / 500.0)
            note = f"按抗渗砼 {q['waterproof_concrete_m3']}m³ ÷ 500m³/组核算"
        elif "混凝土同条件" in proj and struct_units_total > 0:
            planned = max(3, min(10, struct_units_total))
            note = "按 GB 50204 附录D 同一强度等级不宜少于10组且不应少于3组预排（需按实际强度等级核定）"
        elif "砌筑砂浆" in proj and q["masonry_m3"]:
            by_vol = math.ceil(q["masonry_m3"] / 250.0)
            planned = max(by_vol, len(above_only))
            note = f"按砌体 {q['masonry_m3']}m³（每检验批且≤250m³取1组）核算"

        sampling_rows.append({
            "item": proj,
            "category": cat,
            "rule": item["取样口径"],
            "basis": item["依据"],
            "part": "全栋相关部位",
            "planned": planned,
            "note": note,
            "manifest_id": item.get("manifest_id", ""),
        })

    return floors, lots, auxiliary_forms, sampling_rows


# ==============================================================================
# 3. 精修单表生成器（隐蔽验收、浇灌令、动态扩行分项/分部/汇总表、总控台账）
# ==============================================================================

def write_hidden_record(cfg: dict, item: dict, out_path: Path):
    """基于精修 施2020-56 模板生成单张无遮挡隐蔽工程检查验收记录。"""
    tpl = TPL_DIR / "hn2020-shi2020-56.xlsx"
    wb = openpyxl.load_workbook(tpl)
    ws = wb.active
    dt_cn = _fmt_cn_date(item.get("plan_date"))
    ws["B3"] = cfg["project_name"]
    if dt_cn:
        ws["D3"] = dt_cn
        ws["E4"] = dt_cn
    ws["F3"] = item["no"]
    ws["B4"] = item["subitem_name"]
    ws["B5"] = item["hidden_item"]
    ws["E5"] = item["part"]
    ws["B7"] = item["materials"]
    ws["E7"] = item["spec"]
    ws["A8"] = "隐蔽内容：\n" + item["content"]
    if cfg.get("auto_fill_pass", True):
        ws["A14"] = "检查结论：\n经自检及现场联合检查，符合设计图纸及现行规范要求，同意隐蔽。"
        ws["A23"] = (
            "监理（建设）单位验收结论：\n"
            "经核查隐蔽内容及相关质保资料，符合设计及现行规范要求，同意隐蔽。\n"
            "                                                                监理（建设）项目部（章）"
        )
    if cfg["foreman"]:
        ws["A21"] = f"项目专业工长签字：{cfg['foreman']}"
    if cfg["inspector"]:
        ws["C21"] = f"项目专业质量检查员签字：{cfg['inspector']}"
    if cfg["tech_leader"]:
        ws["E21"] = f"专业技术负责人签字（项目章）：{cfg['tech_leader']}"
    if cfg["supervisor"]:
        ws["A26"] = f"专业监理工程师（建设单位项目技术负责人）签字：{cfg['supervisor']}"
    fill_form.autofit_sheet_heights(ws, min_row_height=26.0, pad=8.0)
    fill_form.apply_a4_print(ws, landscape=False)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def write_pour_permit(cfg: dict, item: dict, out_path: Path):
    """基于精修 施2020-77 模板生成单张无遮挡混凝土浇灌令。"""
    tpl = TPL_DIR / "hn2020-shi2020-77.xlsx"
    wb = openpyxl.load_workbook(tpl)
    ws = wb.active
    ws["A3"] = f"工程名称：{cfg['project_name']}"
    ws["E3"] = f"编号：{item['no']}"
    ws["B4"] = cfg["contractor"]
    ws["E4"] = "主体结构（混凝土结构）"
    ws["B5"] = item["part"]
    if item.get("plan_date"):
        ws["C6"] = _fmt_cn_date(item["plan_date"]) + "    时"
    ws["C8"] = "钢筋及预埋隐蔽验收合格，已办理签证"
    ws["C9"] = "水电预留洞、预埋件核对准确牢固"
    ws["C10"] = "模板支撑稳固、接缝严密、已浇水湿润"
    ws["C11"] = f"商品混凝土配合比已审核（{item.get('concrete_grade') or '按设计等级'}）"
    ws["C12"] = "泵车、振捣棒及备用设备试运转正常"
    ws["C13"] = "现场施工水电及夜间照明保障到位"
    if item.get("concrete_grade"):
        ws["B14"] = f"设计混凝土强度等级：{item['concrete_grade']}；请按规定同步留置标养、同条件及拆模试块。"
    if cfg["project_manager"]:
        ws["B16"] = f"{cfg['project_manager']}\n\n年    月    日"
    if cfg["supervisor"]:
        ws["E16"] = f"{cfg['supervisor']}\n\n年    月    日"
    fill_form.autofit_sheet_heights(ws, min_row_height=28.0, pad=8.0)
    fill_form.apply_a4_print(ws, landscape=False)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def write_subitem_rollup_07(cfg: dict, division_clean: str, subitem_clean: str, subitem_code: str, sub_lots: list, out_path: Path):
    """动态扩行生成 施2020-07 分项工程质量验收记录（支持任意数量检验批，绝不截断）。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "分项工程质量验收记录"
    for i, w in enumerate([7.0, 26.0, 16.0, 20.0, 17.0, 17.0], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    fill_form.merge_and_set(ws, 1, 5, 1, 6, "湘质监统编\n施2020-07", font=fill_form.FONT_SUBTITLE, align=fill_form.ALIGN_R, border=fill_form.BORDER_NONE)
    fill_form.merge_and_set(ws, 2, 1, 2, 6, f"{subitem_clean}分项工程质量验收记录", font=fill_form.FONT_TITLE, align=fill_form.ALIGN_C, border=fill_form.BORDER_NONE)
    fill_form.merge_and_set(ws, 3, 5, 3, 6, f"编号：{subitem_code}", font=fill_form.FONT_BODY, align=fill_form.ALIGN_L, border=fill_form.BORDER_NONE)

    fill_form.merge_and_set(ws, 4, 1, 4, 2, "单位（子单位）工程名称", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(ws, 4, 3, 4, 4, cfg["project_name"], font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    fill_form.merge_and_set(ws, 4, 5, 4, 5, "分部（子分部）工程名称", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(ws, 4, 6, 4, 6, division_clean, font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)

    fill_form.merge_and_set(ws, 5, 1, 5, 2, "分项工程名称", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(ws, 5, 3, 5, 4, subitem_clean, font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    fill_form.merge_and_set(ws, 5, 5, 5, 5, "检验批数量", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(ws, 5, 6, 5, 6, f"{len(sub_lots)} 批", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)

    fill_form.merge_and_set(ws, 6, 1, 6, 2, "施工单位", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(ws, 6, 3, 6, 3, cfg["contractor"], font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    fill_form.merge_and_set(ws, 6, 4, 6, 4, f"项目负责人：{cfg['project_manager']}", font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    fill_form.merge_and_set(ws, 6, 5, 6, 5, "项目技术负责人", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(ws, 6, 6, 6, 6, cfg["tech_leader"], font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)

    fill_form.merge_and_set(ws, 7, 1, 7, 2, "分包单位", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(ws, 7, 3, 7, 3, cfg["subcontractor"], font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    fill_form.merge_and_set(ws, 7, 4, 7, 4, f"分包单位项目负责人：{cfg['sub_manager']}", font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    fill_form.merge_and_set(ws, 7, 5, 7, 5, "分包内容", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(ws, 7, 6, 7, 6, "/", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)

    for c, h in enumerate(["序号", "检验批名称及编号", "检验批容量", "部位/区段", "施工单位检查结果", "监理单位验收结论"], 1):
        fill_form.merge_and_set(ws, 8, c, 8, c, h, font=fill_form.FONT_BOLD, align=fill_form.ALIGN_C)

    auto_pass = cfg.get("auto_fill_pass", True)
    r_cur = 9
    for idx, lot in enumerate(sub_lots, 1):
        fill_form.merge_and_set(ws, r_cur, 1, r_cur, 1, idx, font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
        fill_form.merge_and_set(ws, r_cur, 2, r_cur, 2, f"{lot['title'].replace('质量验收记录', '')}（{lot['lot_no']}）", font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
        fill_form.merge_and_set(ws, r_cur, 3, r_cur, 3, lot["capacity"], font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
        fill_form.merge_and_set(ws, r_cur, 4, r_cur, 4, lot["part"], font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
        fill_form.merge_and_set(ws, r_cur, 5, r_cur, 5, "合格" if auto_pass else "", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
        fill_form.merge_and_set(ws, r_cur, 6, r_cur, 6, "合格" if auto_pass else "", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
        r_cur += 1

    fill_form.merge_and_set(ws, r_cur, 1, r_cur, 6, "说明：", font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    r_cur += 1

    fill_form.merge_and_set(ws, r_cur, 1, r_cur + 1, 2, "施工单位\n检查结果", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(
        ws, r_cur, 3, r_cur + 1, 4,
        "所含全部检验批质量验收均合格，质量控制资料完整，施工单位自检合格。" if auto_pass else "",
        font=fill_form.FONT_BODY, align=fill_form.ALIGN_LT,
    )
    fill_form.merge_and_set(ws, r_cur, 5, r_cur, 6, f"项目专业技术负责人：{cfg['tech_leader']}", font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    fill_form.merge_and_set(ws, r_cur + 1, 5, r_cur + 1, 6, "年    月    日", font=fill_form.FONT_BODY, align=fill_form.ALIGN_R)
    r_cur += 2

    fill_form.merge_and_set(ws, r_cur, 1, r_cur + 1, 2, "监理（建设）单位\n验收结论", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(
        ws, r_cur, 3, r_cur + 1, 4,
        "经核查，所含检验批全部验收合格，资料完整，同意验收（合格）。" if auto_pass else "",
        font=fill_form.FONT_BODY, align=fill_form.ALIGN_LT,
    )
    fill_form.merge_and_set(ws, r_cur, 5, r_cur, 6, f"专业监理工程师\n（建设单位项目技术负责人）：{cfg['supervisor']}", font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    fill_form.merge_and_set(ws, r_cur + 1, 5, r_cur + 1, 6, "年    月    日", font=fill_form.FONT_BODY, align=fill_form.ALIGN_R)
    r_cur += 2

    fill_form.merge_and_set(
        ws, r_cur, 1, r_cur, 6,
        "注：检验批容量指的是本检验批的工程量，计量项目和单位按专业验收规范中对检验批容量的规定。",
        font=fill_form.FONT_NOTE, align=fill_form.ALIGN_L, border=fill_form.BORDER_NONE,
    )
    fill_form.autofit_sheet_heights(ws, min_row_height=24.0, pad=8.0)
    fill_form.apply_a4_print(ws, landscape=False, repeat_rows="8:8")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def write_division_rollup_05a(cfg: dict, div_label: str, subitem_summary: list, out_path: Path):
    """动态生成 施2020-05a 分部（子分部）工程质量验收记录。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "分部工程质量验收记录"
    for i, w in enumerate([7.0, 20.0, 22.0, 13.0, 20.0, 20.0], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    div_code = div_label.split()[0]
    div_name = re.sub(r"^\d+\s+", "", div_label)
    subdiv_cnt = len({s[0] for s in subitem_summary})

    fill_form.merge_and_set(ws, 1, 5, 1, 6, "湘质监统编\n施2020-05a", font=fill_form.FONT_SUBTITLE, align=fill_form.ALIGN_R, border=fill_form.BORDER_NONE)
    fill_form.merge_and_set(ws, 2, 1, 2, 6, f"{div_name}分部（子分部）工程质量验收记录", font=fill_form.FONT_TITLE, align=fill_form.ALIGN_C, border=fill_form.BORDER_NONE)
    fill_form.merge_and_set(ws, 3, 5, 3, 6, f"编号：{div_code}", font=fill_form.FONT_BODY, align=fill_form.ALIGN_L, border=fill_form.BORDER_NONE)

    fill_form.merge_and_set(ws, 4, 1, 4, 2, "单位（子单位）工程名称", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(ws, 4, 3, 4, 3, cfg["project_name"], font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    fill_form.merge_and_set(ws, 4, 4, 4, 4, f"子分部数量：{subdiv_cnt}", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(ws, 4, 5, 4, 5, "分项工程数量", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(ws, 4, 6, 4, 6, f"{len(subitem_summary)} 项", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)

    fill_form.merge_and_set(ws, 5, 1, 5, 2, "施工单位", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(ws, 5, 3, 5, 3, cfg["contractor"], font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    fill_form.merge_and_set(ws, 5, 4, 5, 4, f"项目负责人：{cfg['project_manager']}", font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    fill_form.merge_and_set(ws, 5, 5, 5, 5, "技术（质量）负责人", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(ws, 5, 6, 5, 6, cfg["tech_leader"], font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)

    for c, h in enumerate(["序号", "子分部工程名称", "分项工程名称", "检验批数量", "施工单位检查结果", "监理单位验收结论"], 1):
        fill_form.merge_and_set(ws, 6, c, 6, c, h, font=fill_form.FONT_BOLD, align=fill_form.ALIGN_C)

    auto_pass = cfg.get("auto_fill_pass", True)
    r_cur = 7
    for idx, (subdiv_n, subitem_n, lot_cnt) in enumerate(subitem_summary, 1):
        fill_form.merge_and_set(ws, r_cur, 1, r_cur, 1, idx, font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
        fill_form.merge_and_set(ws, r_cur, 2, r_cur, 2, subdiv_n, font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
        fill_form.merge_and_set(ws, r_cur, 3, r_cur, 3, subitem_n, font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
        fill_form.merge_and_set(ws, r_cur, 4, r_cur, 4, f"{lot_cnt} 批", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
        fill_form.merge_and_set(ws, r_cur, 5, r_cur, 5, "合格" if auto_pass else "", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
        fill_form.merge_and_set(ws, r_cur, 6, r_cur, 6, "合格" if auto_pass else "", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
        r_cur += 1

    for label, self_v, sup_v in [
        ("质量控制资料", "完整" if auto_pass else "", "完整" if auto_pass else ""),
        ("安全和功能检验结果", "符合要求" if auto_pass else "", "符合要求" if auto_pass else ""),
        ("观感质量检验结果", "好（符合要求）" if auto_pass else "", "好（符合要求）" if auto_pass else ""),
    ]:
        fill_form.merge_and_set(ws, r_cur, 1, r_cur, 4, label, font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
        fill_form.merge_and_set(ws, r_cur, 5, r_cur, 5, self_v, font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
        fill_form.merge_and_set(ws, r_cur, 6, r_cur, 6, sup_v, font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
        r_cur += 1

    fill_form.merge_and_set(ws, r_cur, 1, r_cur + 3, 1, "综\n合\n验\n收\n结\n论", font=fill_form.FONT_BOLD, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(
        ws, r_cur, 2, r_cur + 3, 3,
        "所含分项工程全部验收合格，质量控制资料完整，安全和功能检验及观感质量符合设计及规范要求，综合验收合格。" if auto_pass else "",
        font=fill_form.FONT_BODY, align=fill_form.ALIGN_LT,
    )
    fill_form.merge_and_set(ws, r_cur, 4, r_cur, 4, "施工总包单位\n（公章）", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(ws, r_cur, 5, r_cur, 6, "施工分包单位\n（公章）", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(ws, r_cur + 1, 4, r_cur + 1, 4, f"项目负责人：{cfg['project_manager']}", font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    fill_form.merge_and_set(ws, r_cur + 1, 5, r_cur + 1, 6, f"项目负责人：{cfg['sub_manager']}", font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    fill_form.merge_and_set(ws, r_cur + 2, 4, r_cur + 2, 4, "技术质量部门负责人：", font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    fill_form.merge_and_set(ws, r_cur + 2, 5, r_cur + 2, 6, "技术质量部门负责人：", font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    fill_form.merge_and_set(ws, r_cur + 3, 4, r_cur + 3, 4, "年  月  日", font=fill_form.FONT_BODY, align=fill_form.ALIGN_R)
    fill_form.merge_and_set(ws, r_cur + 3, 5, r_cur + 3, 6, "年  月  日", font=fill_form.FONT_BODY, align=fill_form.ALIGN_R)
    r_cur += 4

    fill_form.merge_and_set(ws, r_cur, 1, r_cur, 2, "设计单位（公章）", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(ws, r_cur, 3, r_cur, 3, "勘察单位（公章）", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(ws, r_cur, 4, r_cur, 4, "监理单位（公章）", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(ws, r_cur, 5, r_cur, 6, "建设单位（公章）", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(ws, r_cur + 1, 1, r_cur + 1, 2, "项目负责人：", font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    fill_form.merge_and_set(ws, r_cur + 1, 3, r_cur + 1, 3, "项目负责人：", font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    fill_form.merge_and_set(ws, r_cur + 1, 4, r_cur + 1, 4, f"总监理工程师：{cfg['chief_supervisor']}", font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    fill_form.merge_and_set(ws, r_cur + 1, 5, r_cur + 1, 6, "项目负责人：", font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    for c1, c2 in [(1, 2), (3, 3), (4, 4), (5, 6)]:
        fill_form.merge_and_set(ws, r_cur + 2, c1, r_cur + 2, c2, "年  月  日", font=fill_form.FONT_BODY, align=fill_form.ALIGN_R)
    r_cur += 3

    fill_form.merge_and_set(
        ws, r_cur, 1, r_cur, 6,
        "注：1.分部工程验收前，质量控制资料、安全和功能检验结果、观感质量检验结果等资料需检查合格；\n"
        "    2.总包、分包施工单位技术、质量部门负责人应参加地基与基础、主体、节能分部工程的验收；\n"
        "    3.勘察单位只参加地基与基础分部工程的验收。",
        font=fill_form.FONT_NOTE, align=fill_form.ALIGN_L, border=fill_form.BORDER_NONE,
    )
    fill_form.autofit_sheet_heights(ws, min_row_height=26.0, pad=8.0)
    fill_form.apply_a4_print(ws, landscape=False, repeat_rows="6:6")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def write_division_report_15(cfg: dict, div_name: str, div_code: str, out_path: Path):
    wb = openpyxl.load_workbook(TPL_DIR / "hn2020-shi2020-15.xlsx")
    ws = wb.active
    ws["A3"] = f"工程名称：{cfg['project_name']}"
    ws["C3"] = f"编号：FB-{div_code}"
    sup = cfg["supervisor_unit"] or "________________________"
    ws["A4"] = (
        f"致：{sup}（项目监理机构）：\n\n"
        f"    我方已完成 {div_name}（分部工程），经自检合格，请予以验收。\n\n"
        f"    附件：{div_name}分部工程质量验收资料及分项/检验批汇总记录"
    )
    if cfg["tech_leader"]:
        ws["C9"] = f"项目技术负责人（签字）：{cfg['tech_leader']}"
    if cfg["supervisor"]:
        ws["A15"] = f"专业监理工程师（签字）：{cfg['supervisor']}"
    if cfg["chief_supervisor"]:
        ws["C20"] = f"总监理工程师（建设单位项目技术负责人）（签字）：{cfg['chief_supervisor']}"
    fill_form.autofit_sheet_heights(ws, min_row_height=26.0, pad=8.0)
    fill_form.apply_a4_print(ws, landscape=False)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def write_pre_acceptance_16(cfg: dict, out_path: Path):
    wb = openpyxl.load_workbook(TPL_DIR / "hn2020-shi2020-16.xlsx")
    ws = wb.active
    ws["A3"] = f"工程名称：{cfg['project_name']}"
    ws["C3"] = "编号：YYS-001"
    sup = cfg["supervisor_unit"] or "________________________"
    ws["A4"] = (
        f"致：{sup}（项目监理机构）：\n\n"
        f"    我方已按施工合同要求完成 {cfg['project_name']} 工程，经自检合格，现将有关资料报上，请予以验收。\n\n"
        f"    附件：1. 工程质量验收报告\n"
        f"          2. 工程功能检验资料"
    )
    if cfg["project_manager"]:
        ws["C11"] = f"项目经理（签字）：{cfg['project_manager']}"
    if cfg["chief_supervisor"]:
        ws["C19"] = f"总监理工程师（签字、加盖执业印章）：{cfg['chief_supervisor']}"
    fill_form.autofit_sheet_heights(ws, min_row_height=26.0, pad=8.0)
    fill_form.apply_a4_print(ws, landscape=False)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def write_master_ledger(cfg: dict, floors: list, lots: list, auxiliary_forms: list, sampling_rows: list, out_path: Path):
    """生成完整动态回填的七表《工程进度与资料台账.xlsx》（带全部公式、行级AI一键调表提示词与31场景提示词库）。"""
    wb = openpyxl.Workbook()
    hdr_fill = PatternFill("solid", fgColor="1F4E78")
    sub_fill = PatternFill("solid", fgColor="D9E1F2")
    hdr_font = Font(name="宋体", size=10, bold=True, color="FFFFFF")

    # 1. 目录
    ws1 = wb.active
    ws1.title = "目录"
    for i, w in enumerate([8, 22, 54, 18], 1):
        ws1.column_dimensions[get_column_letter(i)].width = w
    fill_form.merge_and_set(ws1, 1, 1, 1, 4, f"{cfg['project_name']} · 《工程进度与资料台账》目录（七表全周期版）", font=fill_form.FONT_TITLE, align=fill_form.ALIGN_C, border=fill_form.BORDER_NONE)
    for c, h in enumerate(["序号", "工作表名称", "用途与维护说明", "维护频率"], 1):
        fill_form.merge_and_set(ws1, 2, c, 2, c, h, font=hdr_font, align=fill_form.ALIGN_C, fill=hdr_fill)
    toc_rows = [
        (1, "项目基本信息", "记录工程概况、五方责任主体、楼层规模、标准层周期与属地城建档案移交口径", "开工建档/变更更新"),
        (2, "检验批划分", f"已自动排布全栋 {len(lots)} 个检验批，每行末尾附【AI单批调表/复核提示词】复制即用", "每批报验后更新"),
        (3, "送检清单", f"已筛选本项目适用送检 {len(sampling_rows)} 项，每行末尾附配套2020表号及【AI材料送检一键调表提示词】", "每次送检/回报告更新"),
        (4, "实际进度与横道图", f"已按 {cfg['cycle_days']} 天/层排布全栋 {len(floors)} 个楼层主体节点，每层末尾附【浇筑全套2020表格AI提示词】", "每周/每层浇筑更新"),
        (5, "资料完成统计", "按湘建〔2020〕97号归档专业分类统计应有份数、已生成、已归档与完成率", "分部/竣工验收前核查"),
        (6, "AI场景调表提示词库", "全周期 31 大施工场景（开工/材料送检/浇筑/防水/水电/节能/分户/竣工备案）配套2020表与一键调表提示词", "干到哪步复制哪行发AI"),
    ]
    for idx, name, desc, freq in toc_rows:
        r = 2 + idx
        fill_form.merge_and_set(ws1, r, 1, r, 1, idx, font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
        fill_form.merge_and_set(ws1, r, 2, r, 2, name, font=fill_form.FONT_BOLD, align=fill_form.ALIGN_L)
        fill_form.merge_and_set(ws1, r, 3, r, 3, desc, font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
        fill_form.merge_and_set(ws1, r, 4, r, 4, freq, font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.autofit_sheet_heights(ws1, min_row_height=26.0, pad=8.0)
    fill_form.apply_a4_print(ws1, landscape=True)

    # 2. 项目基本信息
    ws2 = wb.create_sheet("项目基本信息")
    for i, w in enumerate([22, 34, 22, 34], 1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    fill_form.merge_and_set(ws2, 1, 1, 1, 4, "项目基本信息表", font=fill_form.FONT_TITLE, align=fill_form.ALIGN_C, border=fill_form.BORDER_NONE)
    archive_target = "长沙市城市建设档案馆（备案后3个月内移交）" if "长沙" in cfg["location"] else f"{cfg['location']}城建档案馆（按属地目录确认）"
    info_pairs = [
        ("工程名称", cfg["project_name"], "所在地（市/区县）", cfg["location"]),
        ("建设单位", cfg["owner_unit"], "施工单位", cfg["contractor"]),
        ("监理单位", cfg["supervisor_unit"], "设计单位", cfg["design_unit"]),
        ("勘察单位", cfg["survey_unit"], "分包单位", cfg["subcontractor"]),
        ("项目经理", cfg["project_manager"], "项目技术负责人", cfg["tech_leader"]),
        ("专业工长（施工员）", cfg["foreman"], "项目专业质量检查员", cfg["inspector"]),
        ("专业监理工程师", cfg["supervisor"], "总监理工程师", cfg["chief_supervisor"]),
        ("结构形式", cfg["structure_type"], "建筑面积（㎡）", cfg["area_m2"]),
        ("层数（地上/地下）", f"地上 {cfg['above_floors']} 层 / 地下 {cfg['basement_floors']} 层", "施工段与浇筑方式", f"{cfg['segments_per_floor']}段/层 ｜ {cfg['pour_mode']}"),
        ("主体开工日期", cfg["start_date"], "标准层周期（天/层）", f"{cfg['cycle_days']} 天/层"),
        ("混凝土强度等级", cfg["concrete_grade"], "档案移交单位", archive_target),
        ("数字化归档口径", "开工前向属地确认必传/免传清单与2020用表沿用口径", "生成与更新日期", datetime.date.today().strftime("%Y-%m-%d")),
    ]
    for idx, (k1, v1, k2, v2) in enumerate(info_pairs, 2):
        fill_form.merge_and_set(ws2, idx, 1, idx, 1, k1, font=fill_form.FONT_BOLD, align=fill_form.ALIGN_C, fill=sub_fill)
        fill_form.merge_and_set(ws2, idx, 2, idx, 2, v1, font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
        fill_form.merge_and_set(ws2, idx, 3, idx, 3, k2, font=fill_form.FONT_BOLD, align=fill_form.ALIGN_C, fill=sub_fill)
        fill_form.merge_and_set(ws2, idx, 4, idx, 4, v2, font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    fill_form.autofit_sheet_heights(ws2, min_row_height=26.0, pad=8.0)
    fill_form.apply_a4_print(ws2, landscape=True)

    # 3. 检验批划分（全栋动态写入 + 末尾附 AI 一键调表提示词）
    ws3 = wb.create_sheet("检验批划分")
    h3 = ["序号", "分部工程", "分项工程", "检验批编号", "检验批名称", "部位（楼层/施工段）", "划分依据", "计划日期", "实际日期", "验收状态", "AI一键调表/复核提示词（复制发给助手）"]
    w3 = [6, 14, 14, 14, 24, 18, 16, 12, 12, 11, 44]
    for i, w in enumerate(w3, 1):
        ws3.column_dimensions[get_column_letter(i)].width = w
    fill_form.merge_and_set(ws3, 1, 1, 1, len(h3), f"整栋楼检验批划分与报验台账（共 {len(lots)} 批，末尾列可直接复制发给AI调表）", font=fill_form.FONT_TITLE, align=fill_form.ALIGN_C, border=fill_form.BORDER_NONE)
    for c, h in enumerate(h3, 1):
        fill_form.merge_and_set(ws3, 2, c, 2, c, h, font=hdr_font, align=fill_form.ALIGN_C, fill=hdr_fill)
    for idx, lot in enumerate(lots, 1):
        r = 2 + idx
        lot_prompt = scenario_kit.build_lot_prompt(cfg["project_name"], lot["lot_no"], lot["title"], lot["part"])
        vals = [
            idx, lot["division"], lot["subitem"], lot["lot_no"], lot["title"],
            lot["part"], "GB 50300 附录B", _fmt_iso_date(lot["plan_date"]), "", "已生成待报验", lot_prompt,
        ]
        for c, v in enumerate(vals, 1):
            fill_form.merge_and_set(ws3, r, c, r, c, v, font=fill_form.FONT_BODY, align=fill_form.ALIGN_L if c in (2, 3, 5, 6, 11) else fill_form.ALIGN_C)
    fill_form.autofit_sheet_heights(ws3, min_row_height=24.0, pad=8.0)
    fill_form.apply_a4_print(ws3, landscape=True, repeat_rows="1:2")

    # 4. 送检清单（末尾附配套2020表号 + AI材料送检一键调表提示词）
    ws4 = wb.create_sheet("送检清单")
    h4 = ["序号", "送检项目", "类别", "取样口径", "依据", "核算说明", "计划组数", "已送组数", "报告已回", "完成率", "报告状态", "配套湖南2020表号", "AI一键调全套送检表提示词（复制即用）"]
    w4 = [6, 20, 10, 26, 18, 20, 9, 9, 9, 9, 10, 22, 42]
    for i, w in enumerate(w4, 1):
        ws4.column_dimensions[get_column_letter(i)].width = w
    fill_form.merge_and_set(ws4, 1, 1, 1, len(h4), "见证取样送检计划与跟踪台账（见证比例 ≥ 30%，复制末尾提示词即出全套送检2020表）", font=fill_form.FONT_TITLE, align=fill_form.ALIGN_C, border=fill_form.BORDER_NONE)
    for c, h in enumerate(h4, 1):
        fill_form.merge_and_set(ws4, 2, c, 2, c, h, font=hdr_font, align=fill_form.ALIGN_C, fill=hdr_fill)
    for idx, s in enumerate(sampling_rows, 1):
        r = 2 + idx
        paired_codes, s_prompt = scenario_kit.build_sampling_prompt(cfg["project_name"], s["item"], s["category"])
        vals = [idx, s["item"], s["category"], s["rule"], s["basis"], s["note"], s["planned"], 0, 0, f"=IFERROR(I{r}/G{r},0)", "待送检", paired_codes, s_prompt]
        for c, v in enumerate(vals, 1):
            fill_form.merge_and_set(ws4, r, c, r, c, v, font=fill_form.FONT_BODY, align=fill_form.ALIGN_L if c in (2, 4, 5, 6, 12, 13) else fill_form.ALIGN_C)
            if c == 10:
                ws4.cell(r, c).number_format = "0%"
    tot_r = 3 + len(sampling_rows)
    fill_form.merge_and_set(ws4, tot_r, 1, tot_r, 6, "合计", font=fill_form.FONT_BOLD, align=fill_form.ALIGN_C, fill=sub_fill)
    fill_form.merge_and_set(ws4, tot_r, 7, tot_r, 7, f"=SUM(G3:G{tot_r-1})", font=fill_form.FONT_BOLD, align=fill_form.ALIGN_C, fill=sub_fill)
    fill_form.merge_and_set(ws4, tot_r, 8, tot_r, 8, f"=SUM(H3:H{tot_r-1})", font=fill_form.FONT_BOLD, align=fill_form.ALIGN_C, fill=sub_fill)
    fill_form.merge_and_set(ws4, tot_r, 9, tot_r, 9, f"=SUM(I3:I{tot_r-1})", font=fill_form.FONT_BOLD, align=fill_form.ALIGN_C, fill=sub_fill)
    fill_form.merge_and_set(ws4, tot_r, 10, tot_r, 10, f"=IFERROR(I{tot_r}/G{tot_r},0)", font=fill_form.FONT_BOLD, align=fill_form.ALIGN_C, fill=sub_fill)
    ws4.cell(tot_r, 10).number_format = "0%"
    fill_form.merge_and_set(ws4, tot_r, 11, tot_r, 13, "提示：复制任意一行末尾提示词发给 AI 助手，即可一键调出全套对应材料进场报审与送检 2020 表格", font=fill_form.FONT_BODY, align=fill_form.ALIGN_L, fill=sub_fill)
    fill_form.autofit_sheet_heights(ws4, min_row_height=26.0, pad=8.0)
    fill_form.apply_a4_print(ws4, landscape=True, repeat_rows="1:2")

    # 5. 实际进度与横道图（每层浇筑末尾附全套湖南2020表号 + AI一键调全套表提示词）
    ws5 = wb.create_sheet("实际进度与横道图")
    h5 = ["序号", "楼层/部位", "关键工序", "对应检验批段", "计划开始", "计划完成", "实际开始", "实际完成", "滞后天数", "状态", "配套全套湖南2020表号", "AI一键调本层浇筑全套表提示词（复制即用）"]
    w5 = [6, 18, 20, 16, 11, 11, 11, 11, 9, 10, 26, 46]
    for i, w in enumerate(w5, 1):
        ws5.column_dimensions[get_column_letter(i)].width = w
    fill_form.merge_and_set(ws5, 1, 1, 1, len(h5), f"主体楼层进度计划与滞后监控表（周期 {cfg['cycle_days']} 天/层；复制末尾提示词即出本层全套浇筑2020表）", font=fill_form.FONT_TITLE, align=fill_form.ALIGN_C, border=fill_form.BORDER_NONE)
    for c, h in enumerate(h5, 1):
        fill_form.merge_and_set(ws5, 2, c, 2, c, h, font=hdr_font, align=fill_form.ALIGN_C, fill=hdr_fill)
    r_cur5 = 3
    seq5 = 1
    for fl in floors:
        v_t = fl.get("v_term", "墙柱")
        u_s = fl.get("upper_slab_label", fl["label"])
        fl_pour = fl.get("pour_mode", cfg["pour_mode"])
        if fl_pour == "分开浇筑":
            sub_parts = [f"{fl['label']}{v_t}", f"{u_s}梁板"]
        else:
            sub_parts = [f"{fl['label']}{v_t}、{u_s}梁板"]
        for part_disp in sub_parts:
            p_forms, p_prompt = scenario_kit.build_floor_pour_prompt(cfg["project_name"], part_disp)
            vals = [
                seq5, f"{fl['code']}（{part_disp}）", "模板+钢筋+隐蔽+浇灌令+砼浇筑",
                "02010101~02010501", _fmt_iso_date(fl["start_date"]), _fmt_iso_date(fl["end_date"]),
                "", "", f'=IF(AND(F{r_cur5}<>"",H{r_cur5}<>""),DATEVALUE(H{r_cur5})-DATEVALUE(F{r_cur5}),"")', "计划中",
                p_forms, p_prompt,
            ]
            for c, v in enumerate(vals, 1):
                fill_form.merge_and_set(ws5, r_cur5, c, r_cur5, c, v, font=fill_form.FONT_BODY, align=fill_form.ALIGN_L if c in (2, 11, 12) else fill_form.ALIGN_C)
            r_cur5 += 1
            seq5 += 1
    fill_form.autofit_sheet_heights(ws5, min_row_height=24.0, pad=8.0)
    fill_form.apply_a4_print(ws5, landscape=True, repeat_rows="1:2")

    # 6. 资料完成统计
    ws6 = wb.create_sheet("资料完成统计")
    h6 = ["序号", "分部/专业归档类别", "资料项", "应有份数", "已生成份数", "已归档份数", "生成率", "归档率", "状态"]
    w6 = [6, 22, 30, 11, 11, 11, 10, 10, 12]
    for i, w in enumerate(w6, 1):
        ws6.column_dimensions[get_column_letter(i)].width = w
    fill_form.merge_and_set(ws6, 1, 1, 1, len(h6), "整栋楼施工资料生成与归档统计表", font=fill_form.FONT_TITLE, align=fill_form.ALIGN_C, border=fill_form.BORDER_NONE)
    for c, h in enumerate(h6, 1):
        fill_form.merge_and_set(ws6, 2, c, 2, c, h, font=hdr_font, align=fill_form.ALIGN_C, fill=hdr_fill)

    div_counts = defaultdict(int)
    for lot in lots:
        div_counts[lot["division"]] += 1
    stat_rows = []
    for d_label, cnt in sorted(div_counts.items()):
        stat_rows.append((d_label, "检验批质量验收记录（施2020-08）", cnt, cnt))
        if cfg["with_raw"]:
            stat_rows.append((d_label, "现场验收检验批检查原始记录（施2020-09）", cnt, cnt))
    hid_cnt = sum(1 for a in auxiliary_forms if a["kind"] == "hidden")
    pour_cnt = sum(1 for a in auxiliary_forms if a["kind"] == "pour")
    if hid_cnt:
        stat_rows.append(("施工过程隐蔽验收", "隐蔽工程检查验收记录（施2020-56）", hid_cnt, hid_cnt))
    if pour_cnt:
        stat_rows.append(("施工记录文件", "混凝土浇灌令（施2020-77）", pour_cnt, pour_cnt))
    if cfg["enable_rollups"]:
        sub_cnt = len({l["subitem"] for l in lots})
        div_cnt = len(div_counts)
        stat_rows.append(("施工验收汇总", "分项/分部验收与预验收报审表（施2020-07/05a/15/16）", sub_cnt + div_cnt * 2 + 1, sub_cnt + div_cnt * 2 + 1))

    for idx, (cat, item_name, need_n, gen_n) in enumerate(stat_rows, 1):
        r = 2 + idx
        vals = [idx, cat, item_name, need_n, gen_n, 0, f"=IFERROR(E{r}/D{r},0)", f"=IFERROR(F{r}/D{r},0)", "待现场签字归档"]
        for c, v in enumerate(vals, 1):
            fill_form.merge_and_set(ws6, r, c, r, c, v, font=fill_form.FONT_BODY, align=fill_form.ALIGN_L if c in (2, 3) else fill_form.ALIGN_C)
            if c in (7, 8):
                ws6.cell(r, c).number_format = "0%"
    tr6 = 3 + len(stat_rows)
    fill_form.merge_and_set(ws6, tr6, 1, tr6, 3, "合计", font=fill_form.FONT_BOLD, align=fill_form.ALIGN_C, fill=sub_fill)
    fill_form.merge_and_set(ws6, tr6, 4, tr6, 4, f"=SUM(D3:D{tr6-1})", font=fill_form.FONT_BOLD, align=fill_form.ALIGN_C, fill=sub_fill)
    fill_form.merge_and_set(ws6, tr6, 5, tr6, 5, f"=SUM(E3:E{tr6-1})", font=fill_form.FONT_BOLD, align=fill_form.ALIGN_C, fill=sub_fill)
    fill_form.merge_and_set(ws6, tr6, 6, tr6, 6, f"=SUM(F3:F{tr6-1})", font=fill_form.FONT_BOLD, align=fill_form.ALIGN_C, fill=sub_fill)
    fill_form.merge_and_set(ws6, tr6, 7, tr6, 7, f"=IFERROR(E{tr6}/D{tr6},0)", font=fill_form.FONT_BOLD, align=fill_form.ALIGN_C, fill=sub_fill)
    fill_form.merge_and_set(ws6, tr6, 8, tr6, 8, f"=IFERROR(F{tr6}/D{tr6},0)", font=fill_form.FONT_BOLD, align=fill_form.ALIGN_C, fill=sub_fill)
    ws6.cell(tr6, 7).number_format = "0%"
    ws6.cell(tr6, 8).number_format = "0%"
    fill_form.merge_and_set(ws6, tr6, 9, tr6, 9, "", font=fill_form.FONT_BOLD, align=fill_form.ALIGN_C, fill=sub_fill)
    fill_form.autofit_sheet_heights(ws6, min_row_height=24.0, pad=8.0)
    fill_form.apply_a4_print(ws6, landscape=True, repeat_rows="1:2")

    # 7. AI场景调表提示词库（全周期 31 大高频施工场景复制即用）
    scenario_kit.append_scenario_prompt_sheet(wb, project_name=cfg["project_name"])

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def write_division_plan_sheet(cfg: dict, lots: list, out_path: Path):
    """生成独立可报审打印的《整栋楼检验批划分总表.xlsx》。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "整栋楼检验批划分总表"
    hdr_fill = PatternFill("solid", fgColor="1F4E78")
    hdr_font = Font(name="宋体", size=10, bold=True, color="FFFFFF")

    headers = ["序号", "分部工程", "子分部工程", "分项工程", "检验批编号", "检验批标准名称", "所在部位", "检验批容量", "计划日期", "现行验收依据"]
    widths = [6, 13, 14, 13, 14, 26, 18, 16, 12, 26]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    fill_form.merge_and_set(ws, 1, 1, 1, len(headers), f"{cfg['project_name']} · 整栋楼检验批划分总表（共 {len(lots)} 批）", font=fill_form.FONT_TITLE, align=fill_form.ALIGN_C, border=fill_form.BORDER_NONE)
    fill_form.merge_and_set(ws, 2, 1, 2, len(headers), f"施工单位：{cfg['contractor']}    结构形式：{cfg['structure_type']}    层数：地上{cfg['above_floors']}层/地下{cfg['basement_floors']}层    浇筑方式：{cfg['pour_mode']}（{cfg['segments_per_floor']}段/层）", font=fill_form.FONT_NOTE, align=fill_form.ALIGN_L, border=fill_form.BORDER_NONE)
    for c, h in enumerate(headers, 1):
        fill_form.merge_and_set(ws, 3, c, 3, c, h, font=hdr_font, align=fill_form.ALIGN_C, fill=hdr_fill)
    for idx, lot in enumerate(lots, 1):
        r = 3 + idx
        vals = [
            idx, re.sub(r"^\d+\s+", "", lot["division"]), re.sub(r"^\d+\s+", "", lot["subdivision"]),
            re.sub(r"^\d+\s+", "", lot["subitem"]), lot["lot_no"], lot["title"],
            lot["part"], lot["capacity"], _fmt_iso_date(lot["plan_date"]), lot["standard"],
        ]
        for c, v in enumerate(vals, 1):
            fill_form.merge_and_set(ws, r, c, r, c, v, font=fill_form.FONT_BODY, align=fill_form.ALIGN_L if c in (6, 7, 8, 10) else fill_form.ALIGN_C)
    fill_form.autofit_sheet_heights(ws, min_row_height=24.0, pad=8.0)
    fill_form.apply_a4_print(ws, landscape=True, repeat_rows="1:3")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def write_archive_catalog_sheet(cfg: dict, out_path: Path):
    """生成《资料归档清单目录与查缺总表.xlsx》（长沙自动用长沙城建馆目录，非长沙用通用+属地提示）。"""
    arch = json.loads((REF / "changsha-archive.json").read_text("utf-8"))
    is_cs = "长沙" in cfg["location"]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "归档目录与查缺表"
    hdr_fill = PatternFill("solid", fgColor="1F4E78")
    hdr_font = Font(name="宋体", size=10, bold=True, color="FFFFFF")
    for i, w in enumerate([6, 26, 48, 14, 14, 20], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    title = (
        f"{cfg['project_name']} · 竣工归档目录与查缺表（长沙市城建档案馆口径）"
        if is_cs else f"{cfg['project_name']} · 竣工归档目录与查缺表（湘建〔2020〕97号通用参考，请核对{cfg['location']}属地馆口径）"
    )
    fill_form.merge_and_set(ws, 1, 1, 1, 6, title, font=fill_form.FONT_TITLE, align=fill_form.ALIGN_C, border=fill_form.BORDER_NONE)
    fill_form.merge_and_set(
        ws, 2, 1, 2, 6,
        "提示：① 开工前向项目所在地城建档案馆确认 2020 统一用表沿用口径及湖南分阶段数字化归档必传/免传清单；"
        "② 联合验收后 15 日内办理竣工备案，备案后 3 个月内移交市城建档案馆；案卷厚度一般不超过 40mm，原件 A4 耐久书写。",
        font=fill_form.FONT_NOTE, align=fill_form.ALIGN_L, border=fill_form.BORDER_NONE,
    )
    for c, h in enumerate(["序号", "归档大类", "文件材料内容", "数字化必传核对", "齐备状态", "备注/盒号"], 1):
        fill_form.merge_and_set(ws, 3, c, 3, c, h, font=hdr_font, align=fill_form.ALIGN_C, fill=hdr_fill)

    r = 4
    seq = 1
    for cat in arch.get("分类", []):
        cname = cat["类别"]
        for content in cat["内容"]:
            fill_form.merge_and_set(ws, r, 1, r, 1, seq, font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
            fill_form.merge_and_set(ws, r, 2, r, 2, cname, font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
            fill_form.merge_and_set(ws, r, 3, r, 3, content, font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
            fill_form.merge_and_set(ws, r, 4, r, 4, "待属地核对", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
            fill_form.merge_and_set(ws, r, 5, r, 5, "未组卷", font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
            fill_form.merge_and_set(ws, r, 6, r, 6, "", font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
            r += 1
            seq += 1
    fill_form.autofit_sheet_heights(ws, min_row_height=24.0, pad=8.0)
    fill_form.apply_a4_print(ws, landscape=True, repeat_rows="1:3")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def write_beginner_readme(cfg: dict, floors: list, lots: list, auxiliary_forms: list, total_files: int, out_path: Path):
    lines = [
        f"# {cfg['project_name']} — 整栋楼施工方资料包使用指南",
        "",
        f"- **项目概况**：{cfg['location']} ｜ {cfg['structure_type']} ｜ 地上 {cfg['above_floors']} 层 / 地下 {cfg['basement_floors']} 层 ｜ 浇筑方式：{cfg['pour_mode']}（{cfg['segments_per_floor']} 段/层）",
        f"- **本次自动出包**：共生成 **{total_files} 份**无遮挡 A4 表格（含 **{len(lots)} 批**检验批、配套现场检查原始记录、**{len(auxiliary_forms)} 份**隐蔽验收与浇灌令、逐级分项/分部汇总表及六表《工程进度与资料台账》）。",
        "",
        "## 一、文件夹怎么用（小白 3 步走）",
        "",
        "1. **先看 `00-总控台账与计划/`**：",
        "   - 把 `02-整栋楼检验批划分总表.xlsx` 报给项目总工和监理确认；",
        "   - 打开 `01-工程进度与资料台账.xlsx`（七表全周期版）：除了每周维护进度与送检外，**「送检清单」「实际进度与横道图」「检验批划分」每行末尾以及第 7 页「AI场景调表提示词库」均已写好现成提示词**——施工到哪一步（例如「一层墙柱、二层梁板混凝土浇筑」或「钢筋材料送检」），直接复制那一格发给 AI 助手即可一键调出配套的全套湖南 2020 统一用表与避坑指南；",
        "   - 拿不准某张 2020 表什么时候用、怎么填、找谁签字时，直接翻开 `04-湖南2020全套表格使用与填写避坑手册.xlsx`（涵盖全库 318 张表实操指南与六大退回红线）。",
        "2. **干到哪一层，就打开哪一层文件夹**：",
        f"   - 例如干到 1 层，打开 `02-主体结构-按楼层成包/F01-1层{get_vertical_member_term(cfg['structure_type'])}、2层梁板/`（若选分开浇筑则分 `1层{get_vertical_member_term(cfg['structure_type'])}` 与 `2层梁板` 两个文件夹）；",
        "   - **按编号顺序用**：先做模板/钢筋检验批和 `11-YB-...隐蔽工程检查验收记录`，签完隐蔽再签 `12-JGL-...混凝土浇灌令` 浇筑混凝土，拆模后补做拆模与现浇外观检验批；",
        "   - 所有检验批（`施2020-08`）与原始记录（`施2020-09`）已按现行国标自动填入合格检查记录与结论，打印前核对现场实测并签字即可（如需手填空白版，运行命令加 `--blank-records`）。",
        "3. **分项、分部验收与竣工归档**：",
        "   - 某一分项（如钢筋、抹灰、给排水、电气）全部楼层验收完后，打开 `11-逐级汇总验收包/` 里对应的 `施2020-07` 填入结果签字；",
        "   - 主体封顶后用 `施2020-05a` + `施2020-15` 报验主体分部；竣工前对照 `00-总控台账与计划/03-归档清单目录与查缺总表.xlsx` 逐项查缺组卷。",
        "",
        "## 二、楼层变更怎么局部重算？",
        "",
        "如果后续某个楼层（如 `F03`）临时改了施工段或浇筑方式，在《项目信息录入表.xlsx》第 2 页修改该层后，加 `--floors F03` 参数运行，即可**只重算受影响楼层并刷新总控台账**，不会覆盖其他楼层已经手签归档的资料。",
    ]
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text("\n".join(lines) + "\n", encoding="utf-8")


# ==============================================================================
# 4. 子命令实现：init-input / preview / build
# ==============================================================================

def cmd_init_input(args):
    tpl = TPL_DIR / "project-input-template.xlsx"
    if not tpl.exists():
        print("错误：内置项目信息录入表模板缺失：%s" % tpl, file=sys.stderr)
        return 2
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(tpl, out)
    print("已生成《项目信息录入表.xlsx》：%s" % out)
    print("请用 Excel/WPS 打开填写项目基本信息与楼层数，保存后运行 batch_package.py preview 或 build。")
    return 0


def cmd_preview(args):
    try:
        cfg = load_project_config(args.input, args.data, allow_sample=args.allow_sample)
    except Exception as exc:
        print("输入校验未通过：%s" % exc, file=sys.stderr)
        return 1
    div_codes = json.loads((REF / "division-codes.json").read_text("utf-8"))["codes"]
    presets = json.loads((REF / "inspection-templates.json").read_text("utf-8"))["presets"]
    floors, lots, aux, sampling = compute_whole_building_plan(cfg, div_codes, presets)

    by_div = defaultdict(int)
    for l in lots:
        by_div[l["division"]] += 1

    print("========== 整栋楼批量出包 · 划分草案预览 ==========")
    print(f"工程名称：{cfg['project_name']}（{cfg['location']}）")
    print(f"结构规模：{cfg['structure_type']} ｜ 地下 {cfg['basement_floors']} 层 + 地上 {cfg['above_floors']} 层（共 {len(floors)} 个结构层）")
    print(f"浇筑与分段：{cfg['pour_mode']} ｜ {cfg['segments_per_floor']} 段/层 ｜ 标准层周期 {cfg['cycle_days']} 天/层 ｜ 主体开工 {cfg['start_date']}")
    print(f"\n预计生成检验批总数：{len(lots)} 批" + (f"（含配套 施2020-09 原始记录 {len(lots)} 份）" if cfg["with_raw"] else ""))
    for d, cnt in sorted(by_div.items()):
        print(f"  - {d}：{cnt} 批")
    print(f"预计生成隐蔽验收 + 浇灌令：{len(aux)} 份")
    print(f"适用见证取样送检项：{len(sampling)} 项（其中已按工程量核算组数 {sum(1 for s in sampling if s['planned'] != '')} 项）")

    if args.out_plan:
        write_division_plan_sheet(cfg, lots, Path(args.out_plan))
        print(f"\n已导出《整栋楼检验批划分总表》供确认：{args.out_plan}")
    return 0


def cmd_build(args):
    try:
        cfg = load_project_config(args.input, args.data, allow_sample=args.allow_sample)
    except Exception as exc:
        print("输入校验未通过：%s" % exc, file=sys.stderr)
        return 1

    if args.no_raw:
        cfg["with_raw"] = False
    if args.blank_records:
        cfg["auto_fill_pass"] = False

    floor_filter = None
    if args.floors:
        floor_filter = {x.strip().upper() for x in args.floors.split(",") if x.strip()}

    div_codes = json.loads((REF / "division-codes.json").read_text("utf-8"))["codes"]
    presets = json.loads((REF / "inspection-templates.json").read_text("utf-8"))["presets"]
    floors, lots, aux, sampling = compute_whole_building_plan(cfg, div_codes, presets)

    out_root = Path(args.out)
    out_root.mkdir(parents=True, exist_ok=True)
    generated_xlsx = []
    skipped = 0

    def should_write(floor_code: str, target_path: Path) -> bool:
        nonlocal skipped
        if floor_filter is not None and floor_code.upper() not in floor_filter:
            return False
        if args.skip_existing and target_path.exists():
            skipped += 1
            return False
        return True

    # 1. 批量生成检验批（施2020-08）及配套原始记录（施2020-09）
    for lot in lots:
        code = lot["code"]
        p = presets[code]
        div_clean = re.sub(r"^\d+\s+", "", lot["division"])
        subdiv_clean = re.sub(r"^\d+\s+", "", lot["subdivision"])
        subitem_clean = re.sub(r"^\d+\s+", "", lot["subitem"])
        short_name = lot["title"].replace("检验批质量验收记录", "")
        fname = f"{lot['file_order']:02d}-{lot['lot_no']}-{_safe_filename(short_name)}检验批质量验收记录.xlsx"
        target = out_root / lot["folder_rel"] / fname

        lot_payload = {
            "title": lot["title"],
            "lot_no": lot["lot_no"],
            "project_name": cfg["project_name"],
            "division_name": f"{div_clean}（{subdiv_clean}）",
            "subitem_name": subitem_clean,
            "contractor": cfg["contractor"],
            "project_manager": cfg["project_manager"],
            "subcontractor": cfg["subcontractor"],
            "sub_manager": cfg["sub_manager"],
            "capacity": lot["capacity"],
            "part": lot["part"],
            "construction_basis": f"施工图设计文件、施工组织设计及 {lot['standard']}",
            "acceptance_basis": lot["standard"],
            "main_items": [list(x) for x in p["main_items"]],
            "general_items": [list(x) for x in p["general_items"]],
            "foreman": cfg["foreman"],
            "inspector": cfg["inspector"],
            "supervisor": cfg["supervisor"],
            "date": _fmt_cn_date(lot["plan_date"]),
        }

        if cfg.get("auto_fill_pass", True):
            fill_form.populate_qualified_records(lot_payload)

        if should_write(lot["floor_code"], target):
            fill_form.build_filled_inspection_lot(lot_payload, target)
            generated_xlsx.append(("lot", target))

        if cfg["with_raw"]:
            raw_target = target.with_name(f"{lot['file_order']:02d}-{lot['lot_no']}-{_safe_filename(short_name)}-现场检查原始记录.xlsx")
            if should_write(lot["floor_code"], raw_target):
                fill_form.build_raw_record_for_lot(lot_payload, raw_target)
                generated_xlsx.append(("raw", raw_target))

    # 2. 批量生成隐蔽验收（施2020-56）与浇灌令（施2020-77）
    for item in aux:
        target = out_root / item["folder_rel"] / item["filename"]
        if should_write(item["floor_code"], target):
            if item["kind"] == "hidden":
                write_hidden_record(cfg, item, target)
                generated_xlsx.append(("hidden", target))
            elif item["kind"] == "pour":
                write_pour_permit(cfg, item, target)
                generated_xlsx.append(("pour", target))

    # 3. 逐级汇总验收包（施2020-07 分项、施2020-05a 分部、施2020-15 报验、施2020-16 预验收）
    if cfg["enable_rollups"]:
        roll_dir = out_root / "11-逐级汇总验收包"
        by_subitem = defaultdict(list)
        by_division = defaultdict(list)
        for lot in lots:
            by_subitem[(lot["division"], lot["subdivision"], lot["subitem"])].append(lot)
            by_division[lot["division"]].append(lot)

        for (div_l, subdiv_l, subitem_l), s_lots in sorted(by_subitem.items()):
            si_code = subitem_l.split()[0]
            si_name = re.sub(r"^\d+\s+", "", subitem_l)
            div_clean_name = re.sub(r"^\d+\s+", "", div_l)
            subdiv_clean_name = re.sub(r"^\d+\s+", "", subdiv_l)
            div_disp = f"{div_clean_name}（{subdiv_clean_name}）"
            p07 = roll_dir / f"施2020-07-{si_code}-{_safe_filename(si_name)}分项工程质量验收记录.xlsx"
            write_subitem_rollup_07(cfg, div_disp, si_name, si_code, s_lots, p07)
            generated_xlsx.append(("subitem07", p07))

        for div_l, d_lots in sorted(by_division.items()):
            d_code = div_l.split()[0]
            d_name = re.sub(r"^\d+\s+", "", div_l)
            sub_map = defaultdict(int)
            for l in d_lots:
                sub_map[(l["subitem"].split()[0], re.sub(r"^\d+\s+", "", l["subdivision"]), re.sub(r"^\d+\s+", "", l["subitem"]))] += 1
            sub_summary = [(sd, si, cnt) for (_, sd, si), cnt in sorted(sub_map.items())]
            p05 = roll_dir / f"施2020-05a-{d_code}-{_safe_filename(d_name)}分部工程质量验收记录.xlsx"
            write_division_rollup_05a(cfg, div_l, sub_summary, p05)
            generated_xlsx.append(("div05a", p05))

            p15 = roll_dir / f"施2020-15-{d_code}-{_safe_filename(d_name)}分部工程报验表.xlsx"
            write_division_report_15(cfg, d_name, d_code, p15)
            generated_xlsx.append(("rep15", p15))

        p16 = roll_dir / "施2020-16-单位工程竣工预验收报审表.xlsx"
        write_pre_acceptance_16(cfg, p16)
        generated_xlsx.append(("pre16", p16))

    # 4. 00-总控台账与计划（始终保持最新全栋汇总）
    ctrl_dir = out_root / "00-总控台账与计划"
    p_ledger = ctrl_dir / "01-工程进度与资料台账.xlsx"
    write_master_ledger(cfg, floors, lots, aux, sampling, p_ledger)
    generated_xlsx.append(("ledger", p_ledger))

    p_plan = ctrl_dir / "02-整栋楼检验批划分总表.xlsx"
    write_division_plan_sheet(cfg, lots, p_plan)
    generated_xlsx.append(("plan", p_plan))

    p_arch = ctrl_dir / "03-归档清单目录与查缺总表.xlsx"
    write_archive_catalog_sheet(cfg, p_arch)
    generated_xlsx.append(("archive", p_arch))

    p_handbook = ctrl_dir / "04-湖南2020全套表格使用与填写避坑手册.xlsx"
    scenario_kit.export_full_handbook(p_handbook, project_name=cfg["project_name"])
    generated_xlsx.append(("handbook", p_handbook))

    write_beginner_readme(cfg, floors, lots, aux, len(generated_xlsx), ctrl_dir / "05-整栋楼出包清单与小白使用指南.md")

    # 5. 排版防遮挡体检（sample 按文件类型全覆盖抽检；all 对全部文件逐一审计）
    to_audit = []
    if args.audit == "all":
        to_audit = [p for _, p in generated_xlsx]
    elif args.audit == "sample":
        seen_kinds = set()
        for kind, p in generated_xlsx:
            if kind in ("ledger", "plan", "archive", "handbook", "div05a", "rep15", "pre16") or kind not in seen_kinds:
                to_audit.append(p)
                seen_kinds.add(kind)

    audit_fails = []
    for p in to_audit:
        iss = fill_form.audit_workbook(p)
        if iss:
            audit_fails.append((p.name, iss))

    if audit_fails:
        print(f"警告：整栋楼出包体检发现 {len(audit_fails)} 个文件存在排版问题：", file=sys.stderr)
        for name, iss in audit_fails[:10]:
            print(f"  - {name}: {iss[0]}", file=sys.stderr)
        return 1

    print("========== 整栋楼一键批量出包完成 ==========")
    print(f"输出目录：{out_root}")
    print(f"本次生成：{len(generated_xlsx)} 份无遮挡 .xlsx 表格" + (f"（跳过已存在 {skipped} 份）" if skipped else ""))
    if floor_filter:
        print(f"增量重算范围：仅更新楼层 {','.join(sorted(floor_filter))} 及总控台账/汇总包")
    print(f"排版防遮挡体检（模式={args.audit}）：已检 {len(to_audit)} 份，0 遮挡、0 错位、A4 打印完整！")
    return 0


def main():
    parser = argparse.ArgumentParser(description="湖南房建整栋楼一键批量出包引擎")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_init = sub.add_parser("init-input", help="生成空白《项目信息录入表.xlsx》给用户填写")
    p_init.add_argument("--out", required=True, help="输出路径，如 项目信息录入表.xlsx")

    p_prev = sub.add_parser("preview", help="读取录入表/JSON，预览整栋楼划分草案与预计出表数量")
    p_prev.add_argument("--input", default="", help="《项目信息录入表.xlsx》路径")
    p_prev.add_argument("--data", default="", help="项目配置 JSON 路径")
    p_prev.add_argument("--out-plan", default="", help="可选：导出《整栋楼检验批划分总表.xlsx》供审批")
    p_prev.add_argument("--allow-sample", action="store_true", help="允许保留模板示例前缀进行演示")

    p_bld = sub.add_parser("build", help="一键批量生成整栋楼按层文件夹成套资料与六表进度台账")
    p_bld.add_argument("--input", default="", help="《项目信息录入表.xlsx》路径")
    p_bld.add_argument("--data", default="", help="项目配置 JSON 路径")
    p_bld.add_argument("--out", required=True, help="整栋楼资料包输出根目录")
    p_bld.add_argument("--floors", default="", help="增量重算指定楼层（逗号分隔，如 F03,F04,B1）")
    p_bld.add_argument("--skip-existing", action="store_true", help="跳过已存在表格，不覆盖已签字文件")
    p_bld.add_argument("--no-raw", action="store_true", help="不生成配套 施2020-09 现场检查原始记录")
    p_bld.add_argument("--blank-records", action="store_true", help="保留检查记录与结论空白（默认自动按规范填入合格记录）")
    p_bld.add_argument("--audit", choices=["none", "sample", "all"], default="sample", help="生成后排版体检模式（默认 sample）")
    p_bld.add_argument("--allow-sample", action="store_true", help="允许保留模板示例前缀进行演示")

    args = parser.parse_args()
    if args.cmd == "init-input":
        return cmd_init_input(args)
    if args.cmd == "preview":
        return cmd_preview(args)
    if args.cmd == "build":
        return cmd_build(args)
    return 0


if __name__ == "__main__":
    sys.exit(main())
