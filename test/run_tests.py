#!/usr/bin/env python3
"""全量离线自检与端到端回归测试：
- 清单、内置精修模板哈希、交叉引用完整性；
- 检索（别名/id/多关键词/未收录）、--offline 前后置兼容；
- GB 50300 附录 B 防回归（02010101/02010201/02010301/02020501）；
- 阶段清单分户关联与 C2-C9 防错配回归；
- fill_form.py 填表（检验批+原始记录/通用填表/六表台账/inspect-form）及 0 遮挡 audit-xlsx 门禁。
"""

import json
import subprocess
import sys
import tempfile
from pathlib import Path

for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

ROOT = Path(__file__).resolve().parent.parent
FETCH = ROOT / "scripts" / "fetch_form.py"
FILL = ROOT / "scripts" / "fill_form.py"
BATCH = ROOT / "scripts" / "batch_package.py"
SCENARIO = ROOT / "scripts" / "scenario_kit.py"
REF = ROOT / "references"


def run_fetch(*args):
    r = subprocess.run([sys.executable, str(FETCH), *args], capture_output=True, text=True, encoding="utf-8", errors="replace")
    return r.returncode, r.stdout + r.stderr


def run_fill(*args):
    r = subprocess.run([sys.executable, str(FILL), *args], capture_output=True, text=True, encoding="utf-8", errors="replace")
    return r.returncode, r.stdout + r.stderr


def run_batch(*args):
    r = subprocess.run([sys.executable, str(BATCH), *args], capture_output=True, text=True, encoding="utf-8", errors="replace")
    return r.returncode, r.stdout + r.stderr


def run_scenario(*args):
    r = subprocess.run([sys.executable, str(SCENARIO), *args], capture_output=True, text=True, encoding="utf-8", errors="replace")
    return r.returncode, r.stdout + r.stderr


def main():
    fails = []

    # 0. SKILL.md 平台规范校验（WorkBuddy: examples_zh <= 3 且中英文示例数一致）
    skill_md = (ROOT / "SKILL.md").read_text("utf-8")
    fm = skill_md.split("---", 2)[1] if skill_md.startswith("---") else ""
    import re as _re
    m_zh = _re.search(r"examples_zh:\s*\n((?:- .+\n)+)", fm)
    m_en = _re.search(r"examples_en:\s*\n((?:- .+\n)+)", fm)
    n_zh = len(m_zh.group(1).strip().splitlines()) if m_zh else 0
    n_en = len(m_en.group(1).strip().splitlines()) if m_en else 0
    if not (1 <= n_zh <= 3) or n_zh != n_en:
        fails.append("SKILL.md frontmatter 示例不合规：examples_zh=%d, examples_en=%d（需 1~3 个且中英一致）" % (n_zh, n_en))

    # 1. 全库完整性与交叉引用
    code, out = run_fetch("check", "--offline")
    if code != 0 or "清单自检通过" not in out:
        fails.append("check 未通过: %s" % out[:250])

    # 2. 检索：别名精确置顶、id 精确检索、多关键词检索、--offline 前后置
    code, out = run_fetch("--offline", "search", "备2020-1")
    lines = out.splitlines()
    if code != 0 or len(lines) < 2 or "hn2020-bei2020-1" not in lines[1]:
        fails.append("编号精确检索失败: %s" % out[:200])

    code, out = run_fetch("search", "hn2020-shi2020-08", "--offline")
    if code != 0 or "hn2020-shi2020-08" not in out:
        fails.append("按 id 检索及后置 --offline 失败: %s" % out[:200])

    code, out = run_fetch("search", "gb50300-appendix-e", "--offline")
    if code != 0 or "gb50300-appendix-e" not in out:
        fails.append("按附录 id 检索失败: %s" % out[:200])

    code, out = run_fetch("search", "不存在的表xyz", "--offline")
    if code != 2:
        fails.append("未收录 search 应返回 2，实际 %s" % code)

    code, out = run_fetch("get", "no-such-id", "--offline")
    if code != 2:
        fails.append("未收录 get 应返回 2，实际 %s" % code)

    # 3. division 编码防回归检查
    for expected_code, expected_kw in [
        ("02010101", "模板安装"),
        ("02010201", "钢筋原材料"),
        ("02010301", "混凝土原材料"),
        ("02020501", "填充墙砌体"),
    ]:
        code, out = run_fetch("division", expected_code)
        if code != 0 or expected_kw not in out:
            fails.append("division 编码回归失败 %s 应含 %s，实际：%s" % (expected_code, expected_kw, out[:160]))

    # 4. stage / floor / sampling / archive / templates 检查
    code, out = run_fetch("stage", "竣工验收")
    if code != 0 or "hn2020-2020-1" not in out:
        fails.append("stage 竣工验收未关联分户2020-1: %s" % out[:200])

    code, out = run_fetch("stage", "C3 主体结构")
    if code != 0 or "hn2020-shi2020-21" in out:
        fails.append("stage C3 汇总项不应再错配到 shi2020-21: %s" % out[:200])

    for cmd_name in ("floor", "sampling", "archive", "templates"):
        code, out = run_fetch(cmd_name, "--offline") if cmd_name == "templates" else run_fetch(cmd_name)
        if code != 0:
            fails.append("%s 执行失败: %s" % (cmd_name, out[:200]))

    # 5. 内置模板离线秒取 + 填表 + 排版体检（全部 15 份内置模板 0 遮挡）
    with tempfile.TemporaryDirectory() as tmp:
        td = Path(tmp)
        code, out = run_fetch("get", "hn2020-shi2020-08", "--out", str(td), "--offline")
        if code != 0 or "校验通过" not in out:
            fails.append("离线获取内置 施2020-08 失败: %s" % out[:200])

        lot_out = td / "test_lot.xlsx"
        code, out = run_fill(
            "fill-lot", "--preset", "02010204",
            "--project", "测试项目1#楼", "--contractor", "测试施工单位",
            "--part", "1层墙柱、2层梁板", "--capacity", "1层/85t",
            "--out", str(lot_out), "--with-raw",
        )
        if code != 0 or not lot_out.exists() or not (td / "test_lot-现场检查原始记录.xlsx").exists():
            fails.append("fill-lot --with-raw 失败: %s" % out[:250])
        else:
            import openpyxl as _opx
            _wb = _opx.load_workbook(lot_out)
            _ws = _wb.active
            if _ws["J9"].value != "合格" or not _ws["H9"].value:
                fails.append("fill-lot 默认未自动填入合格检查记录与结果")

        f56_data = td / "f56.json"
        f56_data.write_text(json.dumps({"fields": {"工程名称": "测试项目1#楼", "隐蔽部位": "3层梁板"}}, ensure_ascii=False), encoding="utf-8")
        f56_out = td / "test_f56.xlsx"
        code, out = run_fill("fill-form", "--form-id", "hn2020-shi2020-56", "--data", str(f56_data), "--out", str(f56_out))
        if code != 0 or not f56_out.exists():
            fails.append("fill-form 失败: %s" % out[:250])

        led_out = td / "test_ledger.xlsx"
        code, out = run_fill("build-ledger", "--out", str(led_out))
        if code != 0 or not led_out.exists():
            fails.append("build-ledger 失败: %s" % out[:250])
        else:
            import openpyxl as _opx_l
            _wbl = _opx_l.load_workbook(led_out)
            if len(_wbl.sheetnames) != 7 or "AI场景调表提示词库" not in _wbl.sheetnames:
                fails.append("build-ledger 应为7表并包含 AI场景调表提示词库，实际：%s" % _wbl.sheetnames)

        # 5b. 全周期湖南 2020 场景调表与指南引擎测试（scenario_kit.py）
        code, out = run_scenario("list")
        if code != 0 or "concrete-pour" not in out or "material-submission" not in out:
            fails.append("scenario_kit list 失败: %s" % out[:200])

        for gq, expect_kw in [("施2020-77", "混凝土浇灌令"), ("备2020-1", "竣工验收备案表"), ("149", "通球")]:
            code, out = run_scenario("guide", gq)
            if code != 0 or expect_kw not in out or "什么时候用" not in out:
                fails.append("scenario_kit guide %s 失败: %s" % (gq, out[:200]))

        code, out = run_scenario("match", "施工一层墙柱、二层板混凝土浇筑", "--project", "测试项目1#楼")
        if code != 0 or "concrete-pour" not in out or "1层墙柱、2层梁板" not in out or "施2020-77" not in out:
            fails.append("scenario_kit match 混凝土浇筑失败: %s" % out[:200])

        pour_dir = td / "sc_pour"
        code, out = run_scenario(
            "pack", "--scenario", "施工一层墙柱、二层板混凝土浇筑",
            "--project", "测试项目1#楼", "--contractor", "湖南测试建设",
            "--offline", "--out", str(pour_dir),
        )
        if code != 0 or not (pour_dir / "00-本场景填表指南与避坑清单.xlsx").exists():
            fails.append("scenario_kit pack 混凝土浇筑失败: %s" % out[:250])
        elif len(list(pour_dir.glob("*.xlsx"))) < 28:
            fails.append("scenario_kit pack 混凝土浇筑全套表数量不足: %d" % len(list(pour_dir.glob("*.xlsx"))))

        mat_dir = td / "sc_mat"
        code, out = run_scenario(
            "pack", "--scenario", "钢筋材料送检",
            "--project", "测试项目1#楼", "--contractor", "湖南测试建设",
            "--offline", "--out", str(mat_dir),
        )
        if code != 0 or not (mat_dir / "00-本场景填表指南与避坑清单.xlsx").exists():
            fails.append("scenario_kit pack 钢筋材料送检失败: %s" % out[:250])
        elif not any("施2020-30" in p.name for p in mat_dir.glob("*.xlsx")):
            fails.append("scenario_kit pack 钢筋材料送检未自动配齐 施2020-30 钢筋材质汇总表")

        hb_out = td / "handbook.xlsx"
        code, out = run_scenario("export-handbook", "--project", "测试项目1#楼", "--out", str(hb_out))
        if code != 0 or not hb_out.exists():
            fails.append("scenario_kit export-handbook 失败: %s" % out[:250])

        code, out = run_fetch("search", "hn2020-inspection-samples", "--offline")
        if code != 0 or "hn2020-inspection-samples" not in out:
            fails.append("离线检索 检验批官方版式样本册 失败: %s" % out[:200])

        code, out = run_fetch("get", "hn2020-shi2020-77", "--out", str(td), "--offline")
        if code != 0 or "校验通过" not in out:
            fails.append("离线获取内置 施2020-77 混凝土浇灌令 失败: %s" % out[:200])

        code, out = run_fill("inspect-form", "hn2020-shi2020-56")
        if code != 0 or "隐蔽部位" not in out:
            fails.append("inspect-form 失败: %s" % out[:200])

        # 6. 整栋楼批量出包全链路测试（init-input -> preview -> build 全量体检 -> --floors 增量重算）
        inp_xlsx = td / "项目信息录入表.xlsx"
        code, out = run_batch("init-input", "--out", str(inp_xlsx))
        if code != 0 or not inp_xlsx.exists():
            fails.append("batch init-input 失败: %s" % out[:200])

        # 修改录入表成真实项目（地下1层 + 地上2层 + 全10大分部默认全开 + 含工程量）
        import openpyxl
        wb_in = openpyxl.load_workbook(inp_xlsx)
        ws_in = wb_in["项目基本信息"]
        updates = {
            "工程名称*": "长沙岳麓测试1#楼",
            "施工单位*": "湖南测试建设集团",
            "地下室层数*": 1,
            "地上层数*": 2,
            "钢筋总用量（t）": 180,
            "混凝土总方量（m³）": 1200,
        }
        for r_i in range(1, ws_in.max_row + 1):
            k = str(ws_in.cell(r_i, 1).value or "").strip()
            if k in updates:
                ws_in.cell(r_i, 2, updates[k])
        wb_in.save(inp_xlsx)

        code, out = run_batch("preview", "--input", str(inp_xlsx))
        if code != 0 or "划分草案预览" not in out:
            fails.append("batch preview 失败: %s" % out[:200])

        pkg_dir = td / "whole_building_pkg"
        code, out = run_batch("build", "--input", str(inp_xlsx), "--out", str(pkg_dir), "--audit", "all")
        if code != 0 or "整栋楼一键批量出包完成" not in out:
            fails.append("batch build (--audit all) 失败: %s" % out[:300])
        else:
            expected_paths = [
                pkg_dir / "00-总控台账与计划" / "01-工程进度与资料台账.xlsx",
                pkg_dir / "00-总控台账与计划" / "02-整栋楼检验批划分总表.xlsx",
                pkg_dir / "00-总控台账与计划" / "03-归档清单目录与查缺总表.xlsx",
                pkg_dir / "00-总控台账与计划" / "04-湖南2020全套表格使用与填写避坑手册.xlsx",
                pkg_dir / "01-地基与基础" / "02-地下防水工程",
                pkg_dir / "02-主体结构-按楼层成包" / "B1-地下1层墙柱、1层梁板",
                pkg_dir / "02-主体结构-按楼层成包" / "F01-1层墙柱、2层梁板",
                pkg_dir / "02-主体结构-按楼层成包" / "F02-2层墙柱、屋面梁板",
                pkg_dir / "03-砌体与二次结构" / "F02-2层填充墙砌体",
                pkg_dir / "04-建筑装饰装修" / "F02-2层装饰装修",
                pkg_dir / "05-屋面工程" / "RF-屋面层",
                pkg_dir / "06-建筑给水排水及供暖" / "F02-2层给排水",
                pkg_dir / "07-通风与空调（防排烟）" / "SYS-防排烟与通风系统",
                pkg_dir / "08-建筑电气与防雷接地" / "F02-2层电气工程",
                pkg_dir / "09-建筑节能工程" / "SYS-全栋建筑节能分部",
                pkg_dir / "10-智能建筑与电梯工程" / "SYS-弱电报警与电梯验收",
                pkg_dir / "11-逐级汇总验收包" / "施2020-16-单位工程竣工预验收报审表.xlsx",
            ]
            for ep in expected_paths:
                if not ep.exists():
                    fails.append("batch 输出缺失预期目录/文件: %s" % ep.relative_to(pkg_dir))

        # 测试框架结构 + 分开浇筑：应自动产出「1层柱」与「2层梁板」
        frame_cfg = td / "frame.json"
        frame_cfg.write_text(json.dumps({
            "project_name": "测试框架办公楼",
            "contractor": "湖南测试建设",
            "structure_type": "框架结构",
            "basement_floors": 0,
            "above_floors": 2,
            "pour_mode": "分开浇筑",
            "enable_foundation": False,
            "enable_masonry": False,
            "enable_decoration": False,
            "enable_roof": False,
            "enable_plumbing": False,
            "enable_hvac": False,
            "enable_electrical": False,
            "enable_energy": False,
            "enable_smart_elevator": False,
            "enable_rollups": False,
        }, ensure_ascii=False), encoding="utf-8")
        frame_dir = td / "frame_split_pkg"
        code, out = run_batch("build", "--data", str(frame_cfg), "--out", str(frame_dir), "--audit", "all")
        if code != 0:
            fails.append("框架分开浇筑测试失败: %s" % out[:200])
        else:
            for exp in [
                frame_dir / "02-主体结构-按楼层成包" / "F01-1层柱",
                frame_dir / "02-主体结构-按楼层成包" / "F01-2层梁板",
                frame_dir / "02-主体结构-按楼层成包" / "F02-2层柱",
                frame_dir / "02-主体结构-按楼层成包" / "F02-屋面梁板",
            ]:
                if not exp.exists():
                    fails.append("框架分开浇筑缺失预期文件夹: %s" % exp.name)

        # 测试增量重算单楼层
        code, out = run_batch("build", "--input", str(inp_xlsx), "--out", str(pkg_dir), "--floors", "F02", "--audit", "sample")
        if code != 0 or "增量重算范围" not in out:
            fails.append("batch 增量重算 --floors 失败: %s" % out[:200])

    # 校验全 10 大分部 72 套预设完整度（防退化）
    it = json.loads((REF / "inspection-templates.json").read_text(encoding="utf-8"))["presets"]
    divs_covered = {k[:2] for k in it}
    if len(it) < 70 or len(divs_covered) != 10:
        fails.append("inspection-templates 应覆盖全部 10 大分部(>=70套)，实际 %d 套 / %d 分部" % (len(it), len(divs_covered)))
    if len(it["02010101"]["general_items"]) < 20 or len(it["02010204"]["general_items"]) < 14:
        fails.append("inspection-templates 逐行允许偏差明细不完整")
    if len(it["02010203"]["main_items"]) != 3 or "5.4.3" not in it["02010203"]["main_items"][2][1]:
        fails.append("02010203 钢筋连接第5.4.3条应归入主控项目")

    sys.path.insert(0, str(ROOT / "scripts"))
    import fill_form as _ff_mod
    for tpl in sorted((REF / "templates").glob("*.xlsx")):
        iss = _ff_mod.audit_workbook(tpl)
        if iss:
            fails.append("内置模板排版体检未通过 %s: %s" % (tpl.name, iss[0][:200]))
    code, out = run_fill("audit-xlsx", str(REF / "templates" / "project-ledger-template.xlsx"))
    if code != 0:
        fails.append("audit-xlsx CLI 自检失败: %s" % out[:200])

    m = json.loads((REF / "manifest.json").read_text(encoding="utf-8"))
    if fails:
        print("自检失败 %d 项：" % len(fails))
        for f in fails:
            print("- %s" % f)
        return 1
    print("全部自检与端到端测试通过（清单 %d 张无遮挡 .xlsx 表，内置精修模板 %d 份，0 遮挡）。" % (
        len(m["forms"]),
        len(list((REF / "templates").glob("*.xlsx"))),
    ))
    return 0


if __name__ == "__main__":
    sys.exit(main())
