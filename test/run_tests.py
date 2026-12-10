#!/usr/bin/env python3
"""离线自检：清单完整性、精确检索、阶段清单、未收录行为。"""
import json
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SCRIPT = ROOT / "scripts" / "fetch_form.py"


def run(*args):
    r = subprocess.run([sys.executable, str(SCRIPT), "--offline", *args],
                       capture_output=True, text=True)
    return r.returncode, r.stdout + r.stderr


def main():
    fails = []

    code, out = run("check")
    if code != 0 or "自检通过" not in out:
        fails.append("check 未通过: %s" % out[:200])

    code, out = run("search", "备2020-1")
    if code != 0 or "hn2020-bei2020-1" not in out.splitlines()[1]:
        fails.append("编号精确检索失败: %s" % out[:200])

    code, out = run("search", "不存在的表xyz")
    if code != 2:
        fails.append("未收录应返回退出码2，实际 %s" % code)

    code, out = run("get", "no-such-id")
    if code != 2:
        fails.append("get 未收录应返回退出码2，实际 %s" % code)

    code, out = run("stage", "竣工验收")
    if code != 0 or "阶段清单共" not in out:
        fails.append("stage 检索失败: %s" % out[:200])

    m = json.loads((ROOT / "references" / "manifest.json").read_text(encoding="utf-8"))
    ids = [f["id"] for f in m["forms"]]
    if len(ids) != len(set(ids)):
        fails.append("manifest id 不唯一")

    if fails:
        print("自检失败 %d 项：" % len(fails))
        for f in fails:
            print("- %s" % f)
        return 1
    print("自检全部通过（清单 %d 张表）。" % len(ids))
    return 0


if __name__ == "__main__":
    sys.exit(main())
