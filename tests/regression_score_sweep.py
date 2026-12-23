#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""控分不变量回归：所有题型组合 × 0..100（0.5 步长）都必须满足
    0 <= 预计总分 <= 目标分 + 1e-9，且选择题作答数在 0..20。

优先用真实题库当前卷的评分点；读不到时退回内置合成卷，保证脚本随处可跑。
运行： python tests/regression_score_sweep.py
"""

import itertools
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import ncre_ms_answer as ncre   # noqa: E402

ROOT = r"G:\计算机\MS"


def real_sps():
    """读当前卷（组合卷）的真实评分点；失败返回 None。"""
    try:
        exam = {"MSW": 55, "MSE": 56, "MSP": 52, "MSB": 9, "MSI": 5}
        sps = ncre.read_score_points(ROOT, exam)
        return sps if sps else None
    except Exception:
        return None


def fake_sps():
    def sp(fen, **kw):
        d = {"strfen": str(fen), "strPoint": "", "strNew1": "", "strNew2": "",
             "strNew3": "", "strOld": "", "strNow": "", "strKey": "",
             "strDescrErr": "", "_file": ""}
        d.update(kw)
        return d
    return {
        "doc": [sp(30, _file="AWord1.xml"), sp(30, _file="AExcel1.xml"),
                sp(30, _file="APPT.xml")],
        "base": [sp(2, strKey="Base_Xinj"), sp(2, strKey="Base_Fuz"),
                 sp(2, strKey="Base_Shancwj")],
        "internet": [sp(1.5, strPoint="WebPage_SaveCotePic", strNew1="\\A.jpg"),
                     sp(2, strPoint="WebPage_SaveContent", strNew1="\\B.txt"),
                     sp(1.5, strPoint="WebPage_Brows", strNew1="http://localhost")],
        "outlook": [sp(2, strPoint="RecepEmail_DownAnnex", strNew3="x.txt"),
                    sp(3, strPoint="SendEmail")],
    }


def main():
    sps = real_sps()
    tag = "真实卷" if sps else "合成卷"
    if not sps:
        sps = fake_sps()
    targets = [x / 2.0 for x in range(0, 201)]
    combos = [set(c) for r in range(1, len(ncre.TYPE_ORDER) + 1)
              for c in itertools.combinations(ncre.TYPE_ORDER, r)]
    ncre.log = lambda *a, **k: None
    total = bad = 0
    for types in combos:
        for t in targets:
            plan = ncre.plan_score_control(sps, t, choice_enabled=("choice" in types),
                                           types=types)
            total += 1
            pred = plan["total_predicted"]
            if not (pred >= -1e-9 and pred <= t + 1e-9):
                bad += 1
                print("违例: types=%s target=%s pred=%s" % (sorted(types), t, pred))
            if not (0 <= plan["choice"] <= 20):
                bad += 1
                print("选择题数越界: types=%s target=%s choice=%s" % (sorted(types), t, plan["choice"]))
            if plan["choice"] == 0 or "choice" not in types:
                if "choice" not in types and plan["choice"] != 0:
                    bad += 1
                    print("未选选择题却计划作答: %s" % sorted(types))
    print("== %s：%d 组合 × %d 目标分 = %d 方案，违例 %d ==" % (tag, len(combos), len(targets), total, bad))
    return 0 if bad == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
