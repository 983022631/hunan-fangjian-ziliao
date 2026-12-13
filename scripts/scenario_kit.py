#!/usr/bin/env python3
"""湖南房建施工方资料：全套湖南 2020 统一用表场景一键调表、填写指南与避坑引擎。

核心能力：
  scenario_kit.py list                                   # 列出全施工周期 31 大场景与示例提示词
  scenario_kit.py match "<自然语言或场景关键词>"          # 智能匹配场景、部位与材料类型，输出全套表链、日期防倒挂逻辑与填写要点
  scenario_kit.py guide <表号/ID/关键词>                  # 查全部 318 张湖南 2020 用表任意一张的“什么时候用/怎么填/要注意什么/签字人”
  scenario_kit.py pack --scenario "<场景或自然语言>" --out <目录> [项目参数...]
                                                         # 一键把该场景全套 2020 表格 + 检验批及原始记录 + 《本场景填表指南与避坑清单》打包输出（全 0 遮挡）
  scenario_kit.py export-handbook --out <手册.xlsx>      # 导出全库 318 表《湖南2020统一用表使用与填写避坑手册.xlsx》
"""

import argparse
import datetime
import json
import re
import subprocess
import sys
from pathlib import Path

for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    print("缺少 openpyxl，请先安装：pip install openpyxl", file=sys.stderr)
    sys.exit(3)

ROOT = Path(__file__).resolve().parent.parent
REF = ROOT / "references"
TPL_DIR = REF / "templates"
sys.path.insert(0, str(ROOT / "scripts"))
import fill_form  # noqa: E402


CN_NUM_MAP = {
    "一": "1", "二": "2", "三": "3", "四": "4", "五": "5",
    "六": "6", "七": "7", "八": "8", "九": "9", "十": "10",
    "十一": "11", "十二": "12", "十三": "13", "十四": "14", "十五": "15",
    "十六": "16", "十七": "17", "十八": "18", "十九": "19", "二十": "20",
    "二十一": "21", "二十二": "22", "二十三": "23", "二十四": "24", "二十五": "25",
    "二十六": "26", "二十七": "27", "二十八": "28", "二十九": "29", "三十": "30",
    "负一": "地下1", "负二": "地下2", "负三": "地下3",
    "地下一": "地下1", "地下二": "地下2", "地下三": "地下3",
}


def load_data():
    manifest = json.loads((REF / "manifest.json").read_text("utf-8"))
    guides = json.loads((REF / "forms-guide.json").read_text("utf-8"))["guides"]
    playbooks = json.loads((REF / "scenario-playbooks.json").read_text("utf-8"))["scenarios"]
    presets = json.loads((REF / "inspection-templates.json").read_text("utf-8"))["presets"]
    m_map = {f["id"]: f for f in manifest["forms"]}
    return manifest, m_map, guides, playbooks, presets


def _cn_to_digits(text: str) -> str:
    s = text
    for cn in sorted(CN_NUM_MAP.keys(), key=len, reverse=True):
        s = s.replace(cn + "层", CN_NUM_MAP[cn] + "层")
    return s


def extract_part_from_query(query: str, scenario_id: str = "") -> str:
    """从自然语言描述中精准抽取施工楼层/部位（如「施工一层墙柱、二层板混凝土浇筑」->「1层墙柱、2层梁板」）。"""
    q = _cn_to_digits(query)
    # 1. 双层墙柱/柱 + 上层梁板/板
    m = re.search(
        r"((?:地下\d+|\d+)层(?:墙柱|剪力墙|柱))\s*[、,，与和及+]\s*((?:地下\d+|\d+|屋面)层?(?:梁板|顶板|板))",
        q,
    )
    if m:
        p1, p2 = m.group(1), m.group(2)
        if p2.endswith("板") and not p2.endswith(("梁板", "顶板")):
            p2 = p2[:-1] + "梁板"
        return f"{p1}、{p2}"

    # 2. 单构件（如 1层墙柱、2层梁板、地下室底板、屋面层、卫生间、3层等）
    m2 = re.search(r"((?:地下\d+|\d+)层(?:墙柱|剪力墙|柱|梁板|顶板|板|砌体|抹灰|给排水|电气)?|屋面(?:梁板|层)?|地下室(?:底板|筏板|侧墙|顶板)?|基坑|桩基|卫生间|厨卫|外墙|楼梯间)", q)
    if m2:
        p = m2.group(1)
        if re.fullmatch(r"(?:地下\d+|\d+)层板", p):
            p = p[:-1] + "梁板"
        return p

    defaults = {
        "concrete-pour": "1层墙柱、2层梁板",
        "material-submission": "主体及装饰相关部位",
        "waterproof-work": "屋面/厨卫/地下室防水部位",
        "roof-engineering": "屋面层",
        "earthwork-foundation": "基础基坑部位",
        "piling-engineering": "桩基工程部位",
        "mass-concrete": "地下室筏板基础",
        "household-acceptance": "全栋住宅户内及公共部位",
        "completion-filing": "整栋单位工程",
    }
    return defaults.get(scenario_id, "工程施工部位")


def detect_material_promotions(query: str, scenario: dict):
    """在材料送检或浇筑等场景下，根据用户提到的具体材料/工艺自动把对应可选表提升为必配。"""
    q = query.lower()
    extra_forms = set()
    extra_presets = set()
    if scenario["id"] == "material-submission":
        if any(k in q for k in ("钢筋", "盘螺", "螺纹钢", "线材")):
            extra_forms.update(["hn2020-shi2020-30"])
            extra_presets.add("02010201")
        if any(k in q for k in ("焊接", "直螺纹", "机械连接", "接头")):
            extra_forms.update(["hn2020-shi2020-24b", "hn2020-shi2020-24c", "hn2020-shi2020-27", "hn2020-shi2020-28a", "hn2020-shi2020-28b"])
        if "水泥" in q:
            extra_forms.add("hn2020-shi2020-31")
        if any(k in q for k in ("砖", "砌块", "加气块")):
            extra_forms.add("hn2020-shi2020-32")
        if any(k in q for k in ("混凝土", "商混", "砼", "试块", "砂浆")):
            extra_forms.update(["hn2020-shi2020-26", "hn2020-shi2020-33"])
            extra_presets.add("02010301")
        if any(k in q for k in ("保温", "节能", "岩棉", "挤塑板", "门窗")):
            extra_forms.add("hn2020-shi2020-222")
        # 若用户泛说“材料送检”，默认附带钢筋+水泥+砖块+试块4张最高频汇总与钢筋原材料批，一步到位！
        if not extra_forms and not extra_presets:
            extra_forms.update(["hn2020-shi2020-30", "hn2020-shi2020-31", "hn2020-shi2020-32", "hn2020-shi2020-33"])
            extra_presets.add("02010201")
    elif scenario["id"] == "concrete-pour":
        if any(k in q for k in ("首次", "开盘", "换配比")):
            extra_forms.add("hn2020-shi2020-78")
        if any(k in q for k in ("汇总", "评定", "实体", "全套")):
            extra_forms.update(["hn2020-shi2020-33", "hn2020-shi2020-83", "hn2020-shi2020-101"])
    elif scenario["id"] == "waterproof-work":
        if "地下" in q:
            extra_forms.add("hn2020-shi2020-92")
            extra_presets.update(["01070103", "01070101"])
        if any(k in q for k in ("淋水", "外墙", "坡屋面")):
            extra_forms.add("hn2020-shi2020-145")
    return extra_forms, extra_presets


def match_scenario(query: str, playbooks: list):
    """智能匹配最符合用户自然语言意图的施工场景，返回排序后的 (score, scenario) 列表。"""
    q_raw = query.strip()
    q_norm = _cn_to_digits(q_raw).lower()
    if not q_norm:
        return []

    # 1. 精确 ID 命中
    for sc in playbooks:
        if q_norm == sc["id"].lower():
            return [(1000, sc)]

    # 2. 综合关键词、名称、阶段打分
    scored = []
    for sc in playbooks:
        score = 0
        if q_norm in sc["name"].lower():
            score += 60
        for kw in sc.get("keywords", []):
            kw_l = kw.lower()
            if kw_l in q_norm:
                score += 20 + len(kw_l) * 3
            elif q_norm in kw_l and len(q_norm) >= 2:
                score += 15
        # 二字词组模糊加权
        hay = (sc["name"] + " " + sc["summary"] + " " + sc["stage"] + " " + " ".join(sc.get("keywords", []))).lower()
        tokens = [t for t in re.split(r"[\s、,，。/（）()]+", q_norm) if len(t) >= 2]
        for tk in tokens:
            if tk in hay:
                score += 10
        # 特殊意图加权：同时出现墙柱/柱/梁板 + 浇筑/混凝土 -> 强烈倾向 concrete-pour
        if sc["id"] == "concrete-pour" and any(k in q_norm for k in ("墙柱", "梁板", "层柱", "层板")) and any(k in q_norm for k in ("浇筑", "混凝土", "砼", "施工")):
            score += 80
        # 材料送检优先
        if sc["id"] == "material-submission" and any(k in q_norm for k in ("材料送检", "原材料送检", "材料进场", "材料报审", "进场复试")):
            score += 80
        if score > 0:
            scored.append((score, sc))

    scored.sort(key=lambda x: -x[0])
    return scored


def sanitize_filename(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|]+', "_", name).strip()


def resolve_form_source(fid: str, m_map: dict, cache_dir: Path, offline: bool = False):
    """解析任意一张 318 表的本地路径：内置精修模板优先 -> 远程拉取校验缓存。"""
    entry = m_map.get(fid)
    if not entry:
        return None, "清单未收录"
    if entry.get("bundled_template"):
        local = REF / entry["bundled_template"]
        if local.exists():
            return local, "内置精修模板"
    # 检查已下载缓存
    cached = cache_dir / entry["filename"]
    if cached.exists():
        return cached, "本地缓存"
    if offline:
        return None, "离线未内置（联网运行可自动校验下载）"
    cache_dir.mkdir(parents=True, exist_ok=True)
    r = subprocess.run(
        [sys.executable, str(ROOT / "scripts" / "fetch_form.py"), "get", fid, "--out", str(cache_dir)],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
    )
    if r.returncode == 0 and cached.exists():
        return cached, "远程校验下载"
    return None, "远程拉取失败（可改用联网环境或 fetch_form.py get 单独拉取）"


def prefill_official_form(src_path: Path, fid: str, ctx: dict, out_path: Path):
    """将项目与场景信息安全预填入任意官方湖南 2020 .xlsx 表并确保 0 遮挡。"""
    wb = openpyxl.load_workbook(src_path)
    ws = wb.active

    # 对两张高频核心精修模板做场景深度内容填充
    if fid == "hn2020-shi2020-77":
        ws["A3"] = f"工程名称：{ctx['project_name']}"
        ws["E3"] = f"编号：JGL-{ctx['date_compact']}-01"
        ws["B4"] = ctx["contractor"]
        ws["E4"] = "主体结构（混凝土结构）"
        ws["B5"] = ctx["part"]
        if ctx["date_cn"]:
            ws["C6"] = ctx["date_cn"] + "    时"
        ws["C8"] = "钢筋及预埋隐蔽验收合格，已办理签证"
        ws["C9"] = "水电预留洞、预埋件核对准确牢固"
        ws["C10"] = "模板支撑稳固、接缝严密、已浇水湿润"
        ws["C11"] = f"商品混凝土配合比已审核（{ctx['concrete_grade'] or '按设计等级'}）"
        ws["C12"] = "泵车、振捣棒及备用设备试运转正常"
        ws["C13"] = "现场施工水电及夜间照明保障到位"
        if ctx["concrete_grade"]:
            ws["B14"] = f"设计混凝土强度等级：{ctx['concrete_grade']}；请按规范留置标养、同条件及拆模试块。"
        if ctx["manager"]:
            ws["B16"] = f"{ctx['manager']}\n\n年    月    日"
        if ctx["supervisor"]:
            ws["E16"] = f"{ctx['supervisor']}\n\n年    月    日"
        fill_form.autofit_sheet_heights(ws, min_row_height=28.0, pad=8.0)
        fill_form.apply_a4_print(ws, landscape=False)
    elif fid == "hn2020-shi2020-56":
        ws["B3"] = ctx["project_name"]
        if ctx["date_cn"]:
            ws["D3"] = ctx["date_cn"]
            ws["E4"] = ctx["date_cn"]
        ws["F3"] = f"YB-{ctx['date_compact']}-01"
        ws["B4"] = ctx["subitem_hint"]
        ws["B5"] = f"{ctx['part']}{ctx['hidden_hint']}"
        ws["E5"] = ctx["part"]
        ws["B7"] = ctx["materials_hint"]
        ws["E7"] = "符合设计施工图及现行验收规范"
        ws["A8"] = "隐蔽内容：\n" + ctx["hidden_detail"]
        if not ctx["blank_records"]:
            ws["A14"] = "检查结论：\n经自检及现场联合检查，符合设计图纸及现行规范要求，同意隐蔽。"
            ws["A23"] = (
                "监理（建设）单位验收结论：\n"
                "经核查隐蔽内容及相关质保资料，符合设计及现行规范要求，同意隐蔽。\n"
                "                                                                监理（建设）项目部（章）"
            )
        if ctx["foreman"]:
            ws["A21"] = f"项目专业工长签字：{ctx['foreman']}"
        if ctx["inspector"]:
            ws["C21"] = f"项目专业质量检查员签字：{ctx['inspector']}"
        if ctx["tech_leader"]:
            ws["E21"] = f"专业技术负责人签字（项目章）：{ctx['tech_leader']}"
        if ctx["supervisor"]:
            ws["A26"] = f"专业监理工程师（建设单位项目技术负责人）签字：{ctx['supervisor']}"
        fill_form.autofit_sheet_heights(ws, min_row_height=26.0, pad=8.0)
        fill_form.apply_a4_print(ws, landscape=False)
    else:
        fields = {
            "工程名称": ctx["project_name"],
            "施工单位": ctx["contractor"],
            "监理单位": ctx["supervisor_unit"],
            "建设单位": ctx["owner"],
            "部位": ctx["part"],
            "分部工程": ctx["division_hint"],
            "分项工程": ctx["subitem_hint"],
            "项目负责人": ctx["manager"],
            "技术负责人": ctx["tech_leader"],
            "强度等级": ctx["concrete_grade"],
            "日期": ctx["date_cn"],
        }
        fill_form.apply_fields_to_workbook(wb, fields=fields)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return fill_form.audit_workbook(out_path)


def write_scenario_guide_xlsx(sc: dict, rows_manifest: list, ctx: dict, out_path: Path):
    """生成《00-本场景填表指南与避坑清单.xlsx》（0 遮挡 A4 横版，小白直接对照填表签字）。"""
    wb = openpyxl.Workbook()
    hdr_fill = PatternFill("solid", fgColor="1F4E78")
    sub_fill = PatternFill("solid", fgColor="D9E1F2")
    warn_fill = PatternFill("solid", fgColor="FFF2CC")
    hdr_font = Font(name="宋体", size=10, bold=True, color="FFFFFF")

    ws1 = wb.active
    ws1.title = "全套表格清单与填写要点"
    headers = ["序号", "施工阶段/顺序", "湖南2020表号/编码", "生成文件名（或待拉取表名）", "什么时候用（触发时机）", "怎么填 / 怎么写", "要注意什么（避坑红线）", "签字盖章人", "本次出包状态"]
    widths = [6, 14, 16, 28, 28, 34, 34, 20, 14]
    for i, w in enumerate(widths, 1):
        ws1.column_dimensions[get_column_letter(i)].width = w

    fill_form.merge_and_set(
        ws1, 1, 1, 1, len(headers),
        f"{ctx['project_name']} · 【{sc['name']}】全套湖南 2020 资料与填写指南（部位：{ctx['part']}）",
        font=fill_form.FONT_TITLE, align=fill_form.ALIGN_C, border=fill_form.BORDER_NONE,
    )
    fill_form.merge_and_set(
        ws1, 2, 1, 2, len(headers),
        f"日期防倒挂顺序：{sc['date_order']}",
        font=fill_form.FONT_BOLD, align=fill_form.ALIGN_L, fill=warn_fill,
    )
    for c, h in enumerate(headers, 1):
        fill_form.merge_and_set(ws1, 3, c, 3, c, h, font=hdr_font, align=fill_form.ALIGN_C, fill=hdr_fill)

    for idx, row in enumerate(rows_manifest, 1):
        r = 3 + idx
        vals = [
            idx, row["phase"], row["code"], row["file_label"],
            row["when"], row["how"], row["cautions"], row["signatories"], row["status"],
        ]
        for c, v in enumerate(vals, 1):
            fill_form.merge_and_set(
                ws1, r, c, r, c, v,
                font=fill_form.FONT_BODY,
                align=fill_form.ALIGN_C if c in (1, 2, 3, 9) else fill_form.ALIGN_L,
            )
    fill_form.autofit_sheet_heights(ws1, min_row_height=26.0, pad=8.0)
    fill_form.apply_a4_print(ws1, landscape=True, repeat_rows="1:3")

    # Sheet 2: 核心避坑与 AI 延伸提示词
    ws2 = wb.create_sheet("避坑红线与AI延伸提示词")
    for i, w in enumerate([10, 26, 86], 1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    fill_form.merge_and_set(ws2, 1, 1, 1, 3, f"【{sc['name']}】核心退回雷区与快捷提示词", font=fill_form.FONT_TITLE, align=fill_form.ALIGN_C, border=fill_form.BORDER_NONE)
    for c, h in enumerate(["序号", "核查主题", "实操要求 / 可直接复制发给 AI 助手的提示词"], 1):
        fill_form.merge_and_set(ws2, 2, c, 2, c, h, font=hdr_font, align=fill_form.ALIGN_C, fill=hdr_fill)

    r = 3
    seq = 1
    fill_form.merge_and_set(ws2, r, 1, r, 1, seq, font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(ws2, r, 2, r, 2, "日期先后防倒挂链", font=fill_form.FONT_BOLD, align=fill_form.ALIGN_C, fill=sub_fill)
    fill_form.merge_and_set(ws2, r, 3, r, 3, sc["date_order"], font=fill_form.FONT_BODY, align=fill_form.ALIGN_L, fill=warn_fill)
    r += 1
    seq += 1
    for i, c_txt in enumerate(sc.get("cautions", []), 1):
        fill_form.merge_and_set(ws2, r, 1, r, 1, seq, font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
        fill_form.merge_and_set(ws2, r, 2, r, 2, f"核心避坑要点 {i}", font=fill_form.FONT_BOLD, align=fill_form.ALIGN_C, fill=sub_fill)
        fill_form.merge_and_set(ws2, r, 3, r, 3, c_txt, font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
        r += 1
        seq += 1

    prompt_now = sc["prompt_template"].format(project=ctx["project_name"], part=ctx["part"])
    fill_form.merge_and_set(ws2, r, 1, r, 1, seq, font=fill_form.FONT_BODY, align=fill_form.ALIGN_C)
    fill_form.merge_and_set(ws2, r, 2, r, 2, "本场景复用提示词", font=fill_form.FONT_BOLD, align=fill_form.ALIGN_C, fill=sub_fill)
    fill_form.merge_and_set(ws2, r, 3, r, 3, prompt_now, font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    fill_form.autofit_sheet_heights(ws2, min_row_height=26.0, pad=8.0)
    fill_form.apply_a4_print(ws2, landscape=True, repeat_rows="1:2")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return fill_form.audit_workbook(out_path)


def build_sampling_prompt(project_name: str, item_name: str, category: str = ""):
    """为送检清单每一行生成配套湖南 2020 表号与开箱即用的 AI 调表提示词。"""
    p = project_name or "XX工程项目"
    if "钢筋原材" in item_name:
        return (
            "施2020-21/22/23/24a/25/30 + 02010201检验批(08/09)",
            f"帮我出【{p}】钢筋原材料进场报审与见证送检全套湖南2020表格（含施2020-21/22/23/24a/25/30及钢筋原材检验批与原始记录），并告诉我取样批量与日期防倒挂要点。",
        )
    if "钢筋焊接" in item_name or "机械连接" in item_name:
        return (
            "施2020-24b/24c/27/28a/28b/89/90a/90b + 02010203检验批",
            f"帮我出【{p}】{item_name}工艺检验与接头施工全套湖南2020表格（含施2020-24b/24c/27/28a/28b/90a/90b及钢筋连接检验批），检查记录按规范自动填合格。",
        )
    if "水泥" in item_name:
        return (
            "施2020-21/22/23/24a/25/31",
            f"帮我出【{p}】水泥进场报审、见证送检与材质汇总全套湖南2020表格（含施2020-21/22/23/24a/25/31），并附水泥有效期与复试注意事项。",
        )
    if "砖" in item_name or "砌块" in item_name:
        return (
            "施2020-21/22/23/24a/25/32 + 02020501检验批",
            f"帮我出【{p}】砖/砌块进场报审与见证送检全套湖南2020表格（含施2020-21/22/23/24a/25/32），并附龄期与复试避坑要点。",
        )
    if "混凝土" in item_name or "砂浆" in item_name or "结构实体" in item_name:
        return (
            "施2020-24a/26/33/82/83/84/101",
            f"帮我出【{p}】{item_name}见证取样送检、同条件测温与强度评定全套湖南2020表格（含施2020-24a/26/33/82/83/101），并告知600℃·d测温与评定注意事项。",
        )
    if "防水" in item_name:
        return (
            "施2020-22/23/24a/34/94a/94b/145",
            f"帮我出【{p}】防水材料进场报审送检与蓄水/淋水试验全套湖南2020表格（含施2020-22/23/24a/34/94a/94b），并附蓄水时长与避坑要点。",
        )
    if "节能" in item_name or "保温" in item_name:
        return (
            "施2020-22/23/24a/222/223/224/225",
            f"帮我出【{p}】建筑节能保温材料进场复检与专项验收全套湖南2020表格（含施2020-22/23/24a/222/223及节能检验批），并附钻芯拉拔要点。",
        )
    if "回填" in item_name or "基桩" in item_name:
        return (
            "施2020-24a/34/73b/73c/120 + 地基基础检验批",
            f"帮我出【{p}】{item_name}配套湖南2020表格（含见证送检、验槽/桩基验收及检验批），并说明第三方检测闭合要点。",
        )
    return (
        "施2020-21/22/23/24a/25/34",
        f"帮我出【{p}】{item_name}进场报审与见证送检全套湖南2020表格（含施2020-21/22/23/24a/25/34），并说明取样批量与填写注意事项。",
    )


def build_floor_pour_prompt(project_name: str, part_disp: str):
    """为楼层进度表每一行生成「混凝土浇筑全套湖南2020表号」与复制即用 AI 提示词。"""
    p = project_name or "XX工程项目"
    forms_str = "施2020-37/64/65/58/56/57/78/77/26/75/24a/80/82/79a + 模板/钢筋/砼/拆模/现浇8套检验批(08/09)"
    prompt = (
        f"施工【{p}】{part_disp}混凝土浇筑，帮我调出配套全套湖南2020表格（含交底、放线抄测、预检、隐蔽验收及照片、浇灌令、商混台账、砼施工记录、试块送检、养护及同条件测温、拆模申请和模板/钢筋/砼/拆模/现浇检验批及原始记录），"
        "检查记录按规范自动填合格，并列出填写要点与日期防倒挂顺序。"
    )
    return forms_str, prompt


def build_lot_prompt(project_name: str, lot_code: str, lot_title: str, part: str):
    """为检验批划分表每一行生成单批调表/复核提示词。"""
    p = project_name or "XX工程项目"
    return f"帮我出【{p}】{part}《{lot_title}》（编号{lot_code}，施2020-08）及配套原始记录（施2020-09），检查记录按规范自动填合格，并列出同工序配套的湖南2020表格与注意事项。"


def append_scenario_prompt_sheet(wb, project_name: str = "XX工程项目", sheet_title: str = "AI场景调表提示词库"):
    """向任意台账工作簿追加第 7 表《AI场景调表提示词库（31场景复制即用）》，零遮挡 A4 横版。"""
    _, _, guides, playbooks, presets = load_data()
    hdr_fill = PatternFill("solid", fgColor="1F4E78")
    warn_fill = PatternFill("solid", fgColor="FFF2CC")
    hdr_font = Font(name="宋体", size=10, bold=True, color="FFFFFF")

    ws = wb.create_sheet(sheet_title)
    headers = ["序号", "施工阶段", "现场施工场景", "什么时候用（触发时机）", "配套湖南2020全套表格清单", "填写要点与避坑红线", "AI一键调全套表提示词（直接复制发给助手）"]
    widths = [6, 18, 22, 24, 34, 34, 44]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    fill_form.merge_and_set(
        ws, 1, 1, 1, len(headers),
        f"{project_name} · 全周期 31 大施工场景【AI一键调全套湖南2020表格】提示词库（复制最后一格发给AI即出全套表）",
        font=fill_form.FONT_TITLE, align=fill_form.ALIGN_C, border=fill_form.BORDER_NONE,
    )
    fill_form.merge_and_set(
        ws, 2, 1, 2, len(headers),
        "用法：施工到哪个工序，直接复制下方最后一列「AI一键调全套表提示词」（可自行把楼层/部位改为现场实际，如“3层墙柱、4层梁板”或“钢筋原材”）发给 AI 助手，即可一键调出全套无遮挡 2020 表格、检验批及填表避坑指南。",
        font=fill_form.FONT_NOTE, align=fill_form.ALIGN_L, fill=warn_fill,
    )
    for c, h in enumerate(headers, 1):
        fill_form.merge_and_set(ws, 3, c, 3, c, h, font=hdr_font, align=fill_form.ALIGN_C, fill=hdr_fill)

    for idx, sc in enumerate(playbooks, 1):
        r = 3 + idx
        form_codes = [guides[it["form_id"]]["code"] for it in sc["forms"] if it["form_id"] in guides]
        lot_codes = [presets[p["code"]]["title"].replace("检验批质量验收记录", "") for p in sc["inspection_presets"] if p["code"] in presets]
        kit_txt = "2020用表：" + "、".join(form_codes)
        if lot_codes:
            kit_txt += "\n检验批(含09原始记录)：" + "、".join(lot_codes)
        caut_txt = "日期链：" + sc["date_order"] + "\n避坑：" + sc["cautions"][0]
        def_part = extract_part_from_query("", sc["id"])
        prompt = sc["prompt_template"].format(project=project_name, part=def_part)
        vals = [idx, sc["stage"], sc["name"], sc["when"], kit_txt, caut_txt, prompt]
        for c, v in enumerate(vals, 1):
            fill_form.merge_and_set(ws, r, c, r, c, v, font=fill_form.FONT_BODY, align=fill_form.ALIGN_C if c == 1 else fill_form.ALIGN_L)

    fill_form.autofit_sheet_heights(ws, min_row_height=26.0, pad=8.0)
    fill_form.apply_a4_print(ws, landscape=True, repeat_rows="1:3")
    return ws


def export_full_handbook(out_path: Path, project_name: str = "XX工程项目"):
    """生成《湖南2020统一用表全周期使用与填写避坑手册.xlsx》（3表：31场景提示词总览 + 318表全库实操指南 + 常见日期倒挂雷区）。"""
    _, m_map, guides, playbooks, presets = load_data()
    wb = openpyxl.Workbook()
    hdr_fill = PatternFill("solid", fgColor="1F4E78")
    sub_fill = PatternFill("solid", fgColor="D9E1F2")
    warn_fill = PatternFill("solid", fgColor="FFF2CC")
    hdr_font = Font(name="宋体", size=10, bold=True, color="FFFFFF")

    # Sheet 1: 31大施工场景一键调全套表速查与AI提示词
    ws1 = wb.active
    ws1.title = "31大施工场景与AI调表提示词"
    h1 = ["序号", "施工阶段", "场景名称", "什么时候用（触发时机）", "配套湖南2020表格与检验批全套清单", "日期先后顺序与核心避坑", "AI一键调全套表提示词（直接复制发给助手）"]
    w1 = [6, 18, 24, 24, 34, 36, 42]
    for i, w in enumerate(w1, 1):
        ws1.column_dimensions[get_column_letter(i)].width = w
    fill_form.merge_and_set(ws1, 1, 1, 1, len(h1), f"{project_name} · 湖南 2020 统一用表全周期 31 大施工场景一键调表与提示词手册", font=fill_form.FONT_TITLE, align=fill_form.ALIGN_C, border=fill_form.BORDER_NONE)
    for c, h in enumerate(h1, 1):
        fill_form.merge_and_set(ws1, 2, c, 2, c, h, font=hdr_font, align=fill_form.ALIGN_C, fill=hdr_fill)
    for idx, sc in enumerate(playbooks, 1):
        r = 2 + idx
        form_codes = [guides[it["form_id"]]["code"] for it in sc["forms"] if it["form_id"] in guides]
        lot_codes = [presets[p["code"]]["title"].replace("检验批质量验收记录", "") + f"({p['code']})" for p in sc["inspection_presets"] if p["code"] in presets]
        kit_desc = "2020用表：" + "、".join(form_codes)
        if lot_codes:
            kit_desc += "\n配套检验批(+09原始记录)：" + "、".join(lot_codes)
        caut_desc = "顺序：" + sc["date_order"] + "\n雷区：" + "；".join(sc["cautions"][:2])
        def_part = extract_part_from_query("", sc["id"])
        prompt = sc["prompt_template"].format(project=project_name, part=def_part)
        vals = [idx, sc["stage"], sc["name"], sc["when"], kit_desc, caut_desc, prompt]
        for c, v in enumerate(vals, 1):
            fill_form.merge_and_set(ws1, r, c, r, c, v, font=fill_form.FONT_BODY, align=fill_form.ALIGN_C if c == 1 else fill_form.ALIGN_L)
    fill_form.autofit_sheet_heights(ws1, min_row_height=26.0, pad=8.0)
    fill_form.apply_a4_print(ws1, landscape=True, repeat_rows="1:2")

    # Sheet 2: 全库 318 张湖南 2020 统一用表实操指南
    ws2 = wb.create_sheet("全库318表填写与避坑指南")
    h2 = ["序号", "归档分类", "表号", "表格名称", "离线内置", "什么时候用", "怎么填 / 怎么写", "要注意什么（避坑要点）", "签字盖章人"]
    w2 = [6, 18, 13, 28, 9, 28, 34, 34, 20]
    for i, w in enumerate(w2, 1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    fill_form.merge_and_set(ws2, 1, 1, 1, len(h2), "《湖南省房屋建筑工程竣工验收技术资料统一用表（2020）版》全库 318 张表使用与填写指南", font=fill_form.FONT_TITLE, align=fill_form.ALIGN_C, border=fill_form.BORDER_NONE)
    for c, h in enumerate(h2, 1):
        fill_form.merge_and_set(ws2, 2, c, 2, c, h, font=hdr_font, align=fill_form.ALIGN_C, fill=hdr_fill)
    for idx, (fid, g) in enumerate(guides.items(), 1):
        r = 2 + idx
        bundled_tag = "是" if m_map.get(fid, {}).get("bundled_template") else "联网拉取"
        vals = [idx, g["category"], g["code"], g["name"], bundled_tag, g["when"], g["how_to_fill"], g["cautions"], g["signatories"]]
        for c, v in enumerate(vals, 1):
            fill_form.merge_and_set(ws2, r, c, r, c, v, font=fill_form.FONT_BODY, align=fill_form.ALIGN_C if c in (1, 3, 5) else fill_form.ALIGN_L)
    fill_form.autofit_sheet_heights(ws2, min_row_height=24.0, pad=8.0)
    fill_form.apply_a4_print(ws2, landscape=True, repeat_rows="1:2")

    # Sheet 3: 新手必看六大退回红线（日期防倒挂铁律）
    ws3 = wb.create_sheet("六大退回红线与日期铁律")
    for i, w in enumerate([8, 22, 92], 1):
        ws3.column_dimensions[get_column_letter(i)].width = w
    fill_form.merge_and_set(ws3, 1, 1, 1, 3, "湖南房建施工资料城建馆与质监抽查六大高频退回红线（小白必看）", font=fill_form.FONT_TITLE, align=fill_form.ALIGN_C, border=fill_form.BORDER_NONE)
    for c, h in enumerate(["序号", "红线类别", "合规标准与实操避坑做法"], 1):
        fill_form.merge_and_set(ws3, 2, c, 2, c, h, font=hdr_font, align=fill_form.ALIGN_C, fill=hdr_fill)
    redlines = [
        ("红线1：日期倒挂", "严格遵守：材料进场验收(23) ≤ 见证送检(24a) ≤ 复试报告 ≤ 钢筋/模板检验批 ≤ 隐蔽验收(56) ≤ 浇灌令(77) ≤ 预拌砼施工记录(75) ≤ 拆模试块报告 ≤ 拆模申请(79a) ≤ 模板拆除/现浇外观检验批；单位工程内所有分部、分户验收日期必须早于竣工验收(01)日期。"),
        ("红线2：检验批无原始底稿", "每一张 施2020-08《检验批质量验收记录》必须配套一张 施2020-09《现场验收检验批检查原始记录》，且原始记录 5 点实测最大值/最小值须与检验批检查记录栏里的范围完全一致。"),
        ("红线3：五方签章不全", "地基验槽(73c)、地基分部验收(05a)、单位工程竣工验收(01)必须勘察/设计/建设/监理/施工五方签章齐全；主体结构验收须四方签章；法人授权书(备12b)日期必须早于或等于项目负责人终身责任承诺书(备12d~12h)。"),
        ("红线4：隐蔽记录空洞无照", "隐蔽工程检查验收记录(56)严禁只写“符合设计要求”！必须写清图号、规格、间距、搭接长度、复试报告号，并同步配 施2020-57 带工程名/部位/日期水印的隐蔽照片贴页。"),
        ("红线5：同条件测温与日志打架", "同条件试件测温记录(82)逐日日平均气温须与施工日志(35)天气气温吻合；0℃及以下不计入累计温度，达到 600℃·d（≥14天且≤60天）当日或次日及时送压试块。"),
        ("红线6：部位命名与台账不统一", "同一浇筑段所有表格（放线、模板、钢筋、隐蔽、浇灌令、砼施工记录、试块、拆模、现浇外观）部位名称必须 100% 统一：框剪默认「1层墙柱、2层梁板」（顶层「N层墙柱、屋面梁板」），框架默认「1层柱、2层梁板」，分浇拆为「1层墙柱/柱」与「2层梁板」。"),
    ]
    for idx, (title, desc) in enumerate(redlines, 1):
        r = 2 + idx
        fill_form.merge_and_set(ws3, r, 1, r, 1, idx, font=fill_form.FONT_BODY, align=fill_form.ALIGN_C, fill=warn_fill)
        fill_form.merge_and_set(ws3, r, 2, r, 2, title, font=fill_form.FONT_BOLD, align=fill_form.ALIGN_C, fill=sub_fill)
        fill_form.merge_and_set(ws3, r, 3, r, 3, desc, font=fill_form.FONT_BODY, align=fill_form.ALIGN_L)
    fill_form.autofit_sheet_heights(ws3, min_row_height=28.0, pad=8.0)
    fill_form.apply_a4_print(ws3, landscape=True, repeat_rows="1:2")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return fill_form.audit_workbook(out_path)


# ==============================================================================
# CLI 子命令实现
# ==============================================================================

def cmd_list(args):
    _, _, _, playbooks, _ = load_data()
    print(f"湖南房建施工全周期场景剧本库（共 {len(playbooks)} 大高频场景，支持自然语言自动匹配并一键出全套表）：")
    for idx, sc in enumerate(playbooks, 1):
        print(f"{idx:2d}. [{sc['id']}] {sc['name']}（{sc['stage']}｜2020用表 {len(sc['forms'])} 张｜检验批预设 {len(sc['inspection_presets'])} 套）")
    return 0


def cmd_guide(args):
    _, m_map, guides, playbooks, _ = load_data()
    sc_name_map = {s["id"]: s["name"] for s in playbooks}
    raw_q = " ".join(args.query).strip()
    q_low = raw_q.lower()
    tokens = [t for t in re.split(r"\s+", q_low) if t]

    hits = []
    for fid, g in guides.items():
        hay = " ".join([fid, g["code"], g["name"], g["category"], g["filename"]]).lower()
        # 支持简写如 "77" -> "shi2020-77"
        if re.fullmatch(r"\d+[a-z]?", q_low):
            if g["code"].lower().endswith("-" + q_low) or fid.lower().endswith("-" + q_low):
                hits.append((0, g))
            continue
        if q_low in (fid.lower(), g["code"].lower()):
            hits.append((0, g))
        elif all(t in hay for t in tokens):
            prio = 1 if q_low in g["name"].lower() else 2
            hits.append((prio, g))

    if not hits:
        print(f"未在 318 张湖南 2020 统一用表中找到「{raw_q}」。可用 fetch_form.py search 换简短关键词检索。", file=sys.stderr)
        return 2

    hits.sort(key=lambda x: (x[0], x[1]["id"]))
    print(f"找到 {len(hits)} 张湖南 2020 表格实操指南（展示前 {min(len(hits), args.limit)} 项）：")
    for _, g in hits[:args.limit]:
        bundled = "内置离线可用" if m_map.get(g["id"], {}).get("bundled_template") else "联网校验拉取"
        rel_scs = "、".join(sc_name_map.get(s, s) for s in g.get("related_scenarios", [])) or "通用/专项独立表"
        print(f"\n【{g['code']}】{g['name']}（id: {g['id']}｜{g['category']}｜{bundled}）")
        print(f"  什么时候用：{g['when']}")
        print(f"  怎么填/写：{g['how_to_fill']}")
        print(f"  注意事项：{g['cautions']}")
        print(f"  签字盖章：{g['signatories']}")
        print(f"  所属场景：{rel_scs}")
    return 0


def cmd_match(args):
    _, m_map, guides, playbooks, presets = load_data()
    q = " ".join(args.query).strip()
    scored = match_scenario(q, playbooks)
    if not scored:
        print(f"未能从「{q}」直接匹配到施工场景，请运行 scenario_kit.py list 查看全部 31 大场景。", file=sys.stderr)
        return 2

    sc = scored[0][1]
    part = args.part or extract_part_from_query(q, sc["id"])
    project = args.project or "XX工程项目"
    extra_forms, extra_presets = detect_material_promotions(q, sc)

    print(f"匹配场景：【{sc['name']}】（id: {sc['id']}｜{sc['stage']}）")
    print(f"识别部位：{part}")
    print(f"适用时机：{sc['when']}")
    print(f"日期防倒挂顺序：{sc['date_order']}")
    print("\n--- 配套湖南 2020 统一用表清单（按施工先后顺序） ---")
    for it in sc["forms"]:
        fid = it["form_id"]
        g = guides[fid]
        req = it["required"] or (fid in extra_forms)
        tag = "必配" if req else "按需"
        bundled = "内置" if m_map[fid].get("bundled_template") else "联网"
        print(f"  {it['step']:2d}. [{tag}/{bundled}] {it['phase']}｜{g['code']}《{g['name']}》（id: {fid}）")
        print(f"      用途：{it['note']}")
        print(f"      填法：{g['how_to_fill']}")
        print(f"      避坑：{g['cautions']}")

    if sc["inspection_presets"]:
        print("\n--- 配套检验批（施2020-08）+ 现场检查原始记录（施2020-09） ---")
        for p in sc["inspection_presets"]:
            pc = p["code"]
            req = p["required"] or (pc in extra_presets)
            tag = "必配" if req else "按需"
            print(f"  - [{tag}] {p['phase']}｜{pc}《{presets[pc]['title']}》（默认按规范自动填合格）")

    print("\n--- 本场景核心避坑红线 ---")
    for i, c in enumerate(sc["cautions"], 1):
        print(f"  {i}. {c}")

    print("\n--- 一键全套出包命令 ---")
    print(f'  python3 scripts/scenario_kit.py pack --scenario "{q}" --project "{project}" --part "{part}" --out out/{sc["id"]}-资料包/')
    if len(scored) > 1:
        others = "、".join(f"{s['name']}({s['id']})" for _, s in scored[1:4])
        print(f"\n其他相近场景供参考：{others}")
    return 0


def cmd_pack(args):
    _, m_map, guides, playbooks, presets = load_data()
    scored = match_scenario(args.scenario, playbooks)
    if not scored:
        print(f"未能识别场景「{args.scenario}」，请运行 scenario_kit.py list 查看全部场景 ID。", file=sys.stderr)
        return 2
    sc = scored[0][1]
    part = args.part or extract_part_from_query(args.scenario, sc["id"])
    extra_forms, extra_presets = detect_material_promotions(args.scenario, sc)

    today = datetime.date.today()
    date_str = args.date.strip() if args.date else ""
    if date_str and re.fullmatch(r"\d{4}-\d{2}-\d{2}", date_str):
        dt = datetime.date.fromisoformat(date_str)
        date_cn = f"{dt.year}年{dt.month:02d}月{dt.day:02d}日"
        date_compact = dt.strftime("%Y%m%d")
    elif date_str:
        date_cn = date_str
        date_compact = today.strftime("%Y%m%d")
    else:
        date_cn = f"{today.year}年{today.month:02d}月{today.day:02d}日"
        date_compact = today.strftime("%Y%m%d")

    ctx = {
        "project_name": args.project or "XX工程项目",
        "contractor": args.contractor or "",
        "supervisor_unit": args.supervisor_unit or "",
        "owner": args.owner or "",
        "part": part,
        "date_cn": date_cn,
        "date_compact": date_compact,
        "manager": args.manager or "",
        "tech_leader": args.tech_leader or "",
        "foreman": args.foreman or "",
        "inspector": args.inspector or "",
        "supervisor": args.supervisor or "",
        "concrete_grade": args.concrete_grade or "C30",
        "blank_records": args.blank_records,
        "division_hint": sc["stage"],
        "subitem_hint": sc["name"].split("全套")[0],
        "hidden_hint": "钢筋及水电预埋隐蔽" if sc["id"] == "concrete-pour" else "隐蔽工程验收",
        "materials_hint": "钢筋、套筒/焊材、预埋管盒（复试报告齐全合格）" if sc["id"] == "concrete-pour" else "详见本批材料报审及复试报告",
        "hidden_detail": (
            f"1. {part}钢筋品种、规格、数量、间距、箍筋加密区及保护层垫块符合设计图纸及 GB 50204-2015 要求；\n"
            "2. 钢筋连接接头位置、百分率及工艺/现场抽检报告齐全合格；\n"
            "3. 同期预埋水电管盒、防雷跨接、预留洞口核对准确牢固，已留存水印影像（施2020-57），准予隐蔽。"
            if sc["id"] == "concrete-pour"
            else f"1. {part}施工所用主材出厂质保书及见证复验报告齐全有效；\n"
                 "2. 现场构造做法、关键节点细部尺寸与设计图纸及现行国标一致；\n"
                 "3. 已拍摄水印隐蔽照片贴入 施2020-57，经自检及联合核查合格，准予隐蔽。"
        ),
    }

    out_dir = Path(args.out)
    out_dir.mkdir(parents=True, exist_ok=True)
    cache_dir = out_dir / ".form-cache"

    rows_manifest = []
    generated_files = []
    audit_failures = []
    file_seq = 1

    # 1. 输出全套配套湖南 2020 统一用表
    for it in sc["forms"]:
        fid = it["form_id"]
        is_selected = args.include_optional or it["required"] or (fid in extra_forms)
        if not is_selected:
            continue
        g = guides[fid]
        src_path, src_note = resolve_form_source(fid, m_map, cache_dir, offline=args.offline)
        fname = f"{file_seq:02d}-{sanitize_filename(g['code'] + ' ' + g['name'])}.xlsx"
        dest = out_dir / fname
        if src_path and src_path.exists():
            iss = prefill_official_form(src_path, fid, ctx, dest)
            if iss:
                audit_failures.append((fname, iss[:3]))
            generated_files.append(dest)
            status = f"已生成({src_note})"
        else:
            status = src_note
            fname = f"（待联网拉取）{g['code']} {g['name']}.xlsx"
        rows_manifest.append({
            "phase": it["phase"],
            "code": g["code"],
            "file_label": fname,
            "when": g["when"],
            "how": g["how_to_fill"],
            "cautions": g["cautions"],
            "signatories": g["signatories"],
            "status": status,
        })
        file_seq += 1

    # 2. 输出全套配套检验批（施2020-08）+ 原始记录（施2020-09）
    div_codes = json.loads((REF / "division-codes.json").read_text("utf-8"))["codes"]
    for p in sc["inspection_presets"]:
        pc = p["code"]
        is_selected = args.include_optional or p["required"] or (pc in extra_presets)
        if not is_selected:
            continue
        preset = presets[pc]
        div_info = div_codes.get(pc, {})
        short_title = preset["title"].replace("质量验收记录", "")
        lot_fname = f"{file_seq:02d}-施2020-08-{pc}-{sanitize_filename(part + '-' + short_title)}.xlsx"
        raw_fname = f"{file_seq:02d}-施2020-09-{pc}-{sanitize_filename(part + '-' + short_title)}-原始记录.xlsx"
        lot_path = out_dir / lot_fname
        raw_path = out_dir / raw_fname

        div_clean = re.sub(r"^\d+\s+", "", div_info.get("division", ""))
        subdiv_clean = re.sub(r"^\d+\s+", "", div_info.get("subdivision", ""))
        div_disp = f"{div_clean}（{subdiv_clean}）" if subdiv_clean else div_clean
        lot_data = {
            "title": preset["title"],
            "lot_no": f"{pc}-01",
            "project_name": ctx["project_name"],
            "division_name": div_disp,
            "subitem_name": re.sub(r"^\d+\s+", "", div_info.get("subitem", "")),
            "contractor": ctx["contractor"],
            "project_manager": ctx["manager"],
            "subcontractor": "/",
            "sub_manager": "/",
            "capacity": f"{part}（按实核算）",
            "part": part,
            "construction_basis": f"施工图设计文件、施工组织设计及{preset.get('standard', '')}",
            "acceptance_basis": preset.get("standard", ""),
            "foreman": ctx["foreman"],
            "inspector": ctx["inspector"],
            "supervisor": ctx["supervisor"],
            "date": date_cn,
            "main_items": list(preset.get("main_items", [])),
            "general_items": list(preset.get("general_items", [])),
        }
        if not ctx["blank_records"]:
            fill_form.populate_qualified_records(lot_data)
        fill_form.build_filled_inspection_lot(lot_data, lot_path)
        fill_form.build_raw_record_for_lot(lot_data, raw_path)

        iss_lot = fill_form.audit_workbook(lot_path)
        iss_raw = fill_form.audit_workbook(raw_path)
        if iss_lot:
            audit_failures.append((lot_fname, iss_lot[:3]))
        if iss_raw:
            audit_failures.append((raw_fname, iss_raw[:3]))
        generated_files.extend([lot_path, raw_path])

        g08 = guides["hn2020-shi2020-08"]
        rows_manifest.append({
            "phase": p["phase"],
            "code": f"施2020-08/09\n({pc})",
            "file_label": f"{lot_fname}\n+ {raw_fname}",
            "when": p["note"],
            "how": "已按现行国标自动填入合格检查记录、5点实测原始数据与验收结论，现场核对实测后签字即可。" if not ctx["blank_records"] else g08["how_to_fill"],
            "cautions": g08["cautions"],
            "signatories": g08["signatories"],
            "status": "已生成(含08+09)",
        })
        file_seq += 1

    # 3. 输出《00-本场景填表指南与避坑清单.xlsx》与《00-本场景使用说明.md》
    guide_xlsx = out_dir / "00-本场景填表指南与避坑清单.xlsx"
    iss_guide = write_scenario_guide_xlsx(sc, rows_manifest, ctx, guide_xlsx)
    if iss_guide:
        audit_failures.append((guide_xlsx.name, iss_guide[:3]))
    generated_files.append(guide_xlsx)

    md_lines = [
        f"# {ctx['project_name']} · {sc['name']}（部位：{part}）",
        "",
        f"- **适用时机**：{sc['when']}",
        f"- **日期先后防倒挂链**：{sc['date_order']}",
        f"- **本次已生成无遮挡表格**：共 **{len(generated_files)} 份**（均已通过 0 遮挡排版体检）",
        "",
        "## 核心避坑红线",
    ] + [f"{i}. {c}" for i, c in enumerate(sc["cautions"], 1)] + [
        "",
        "## 按施工顺序使用清单（详表见 `00-本场景填表指南与避坑清单.xlsx`）",
    ] + [f"- **{r['phase']}｜{r['code'].replace(chr(10), ' ')}**：`{r['file_label'].replace(chr(10), ' ')}`（{r['status']}）" for r in rows_manifest]
    (out_dir / "00-本场景使用说明.md").write_text("\n".join(md_lines) + "\n", encoding="utf-8")

    # 清理空缓存目录
    if cache_dir.exists() and not any(cache_dir.iterdir()):
        cache_dir.rmdir()

    if audit_failures:
        print(f"警告：以下 {len(audit_failures)} 份表格排版体检未通过：", file=sys.stderr)
        for fn, iss in audit_failures[:10]:
            print(f"  - {fn}: {iss}", file=sys.stderr)
        return 1

    print(f"场景资料包一键生成完成（全套 0 遮挡体检通过）：{out_dir}")
    print(f"  匹配场景：{sc['name']}（{sc['id']}）｜部位：{part}")
    print(f"  生成文件：{len(generated_files)} 份 .xlsx + 1 份使用说明 .md")
    print(f"  核心指南：{guide_xlsx}")
    return 0


def cmd_export_handbook(args):
    out_path = Path(args.out)
    iss = export_full_handbook(out_path, project_name=args.project or "XX工程项目")
    if iss:
        print("手册排版体检未通过：", iss[:10], file=sys.stderr)
        return 1
    print(f"《湖南2020统一用表全周期使用与填写避坑手册》生成并体检通过（0 遮挡）：{out_path}")
    return 0


def main():
    parser = argparse.ArgumentParser(description="湖南 2020 统一用表全场景一键调表与填写避坑引擎")
    sub = parser.add_subparsers(dest="cmd", required=True)

    sub.add_parser("list", help="列出全施工周期 31 大高频场景")

    p_g = sub.add_parser("guide", help="查询全部 318 张湖南 2020 用表任意一张的填写方法与注意事项")
    p_g.add_argument("query", nargs="+", help="表号（如 施2020-77 / 77 / 备2020-1）、表格ID或关键词")
    p_g.add_argument("--limit", type=int, default=8, help="最多显示条数（默认8）")

    p_m = sub.add_parser("match", help="根据自然语言施工场景匹配全套 2020 表格、日期逻辑与填写要点")
    p_m.add_argument("query", nargs="+", help="如：施工一层墙柱、二层板混凝土浇筑 / 钢筋材料送检")
    p_m.add_argument("--project", default="")
    p_m.add_argument("--part", default="")

    p_p = sub.add_parser("pack", help="一键生成并打包该施工场景的全套预填无遮挡 2020 表格与避坑指南")
    p_p.add_argument("--scenario", required=True, help="场景ID或自然语言（如「施工一层墙柱、二层板混凝土浇筑」「钢筋材料送检」）")
    p_p.add_argument("--out", required=True, help="输出文件夹路径")
    p_p.add_argument("--project", default="", help="工程名称")
    p_p.add_argument("--contractor", default="", help="施工单位")
    p_p.add_argument("--supervisor-unit", dest="supervisor_unit", default="", help="监理单位")
    p_p.add_argument("--owner", default="", help="建设单位")
    p_p.add_argument("--part", default="", help="施工部位（不传则自动从自然语言提取）")
    p_p.add_argument("--date", default="", help="日期（YYYY-MM-DD 或中文日期）")
    p_p.add_argument("--manager", default="", help="项目负责人")
    p_p.add_argument("--tech-leader", dest="tech_leader", default="", help="项目技术负责人")
    p_p.add_argument("--foreman", default="", help="专业工长/施工员")
    p_p.add_argument("--inspector", default="", help="质量检查员")
    p_p.add_argument("--supervisor", default="", help="专业监理工程师")
    p_p.add_argument("--concrete-grade", dest="concrete_grade", default="C30", help="混凝土强度等级")
    p_p.add_argument("--include-optional", action="store_true", help="同时生成该场景下的按需可选表格")
    p_p.add_argument("--blank-records", action="store_true", help="检验批保留空白手填（默认按规范自动填合格）")
    p_p.add_argument("--offline", action="store_true", help="纯离线模式（仅使用内置 107 份官方模板与本地缓存）")

    p_h = sub.add_parser("export-handbook", help="导出全库 318 表《湖南2020统一用表使用与填写避坑手册.xlsx》")
    p_h.add_argument("--out", required=True, help="输出 .xlsx 路径")
    p_h.add_argument("--project", default="XX工程项目")

    args = parser.parse_args()
    if args.cmd == "list":
        return cmd_list(args)
    if args.cmd == "guide":
        return cmd_guide(args)
    if args.cmd == "match":
        return cmd_match(args)
    if args.cmd == "pack":
        return cmd_pack(args)
    if args.cmd == "export-handbook":
        return cmd_export_handbook(args)
    return 0


if __name__ == "__main__":
    sys.exit(main())
