#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""真实题库回归脚本（需要本机存在 G:\\计算机\\MS 与 G:\\WEXAM 考生目录）。

思路：把考生目录和 Temp 素材副本复制到系统临时目录，在副本上真实跑一遍，
校验上网题取图/正文、基本操作题、文档题结果，再断言控分不超目标。
全程不写真实 G:\\WEXAM，只读题库。

运行： python tests/regression_realdata.py
题库与考生目录默认 G:\\计算机\\MS、G:\\WEXAM，可分别用环境变量 NCRE_MS_ROOT、
NCRE_WEXAM 覆盖；任一不存在时打印 SKIP 并退出 0。
"""

import os
import re
import shutil
import subprocess
import sys
import tempfile

PY = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                  "ncre_ms_answer.py")
# 题库根目录 / 考生根目录可用环境变量覆盖，默认本机路径；
# 其它机器上设 NCRE_MS_ROOT、NCRE_WEXAM 即可运行
ROOT = os.environ.get("NCRE_MS_ROOT", r"G:\计算机\MS")
WEXAM = os.environ.get("NCRE_WEXAM", r"G:\WEXAM")
CAND_NAME = "15300001"


def run(cand, *extra):
    # 一律带 --no-choice：回归只验证文件写入，选择题要靠真实点选窗口，这里不测
    cmd = [sys.executable, PY, "--root", ROOT, "--candidate", cand,
           "--no-choice"] + list(extra)
    p = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                       errors="replace", timeout=600)
    return p.returncode, (p.stdout or "") + (p.stderr or "")


def snapshot(base):
    out = {}
    for root, _dirs, files in os.walk(base):
        for fn in files:
            p = os.path.join(root, fn)
            out[os.path.relpath(p, base).lower()] = os.path.getsize(p)
    return out


def main():
    if not (os.path.isdir(ROOT) and os.path.isdir(os.path.join(WEXAM, CAND_NAME))):
        print("SKIP: 本机没有真实题库/考生目录，跳过真实回归")
        return 0
    tmp = tempfile.mkdtemp(prefix="ncre_regress_")
    tmp_wexam = os.path.join(tmp, "WEXAM")
    os.makedirs(tmp_wexam)
    cand = os.path.join(tmp_wexam, CAND_NAME)
    src_cand = os.path.join(WEXAM, CAND_NAME)
    src_temp = os.path.join(WEXAM, "Temp")
    shutil.copytree(src_cand, cand)
    if os.path.isdir(src_temp):
        shutil.copytree(src_temp, os.path.join(tmp_wexam, "Temp"))
    ok = True
    try:
        # 1) dry-run 不得改动任何文件
        before = snapshot(cand)
        rc, out = run(cand, "--dry-run")
        after = snapshot(cand)
        print("[1] dry-run rc=%s 文件变化=%d" % (rc, len(set(before.items()) ^ set(after.items()))))
        if rc != 0 or before != after:
            ok = False
            print(out[-2000:])

        # 2) 全量真实写入
        rc, out = run(cand)
        print("[2] 全量写入 rc=%s" % rc)
        if rc != 0:
            ok = False
            print(out[-3000:])
        checks = []
        libai = os.path.join(cand, "LIBAI.jpg")
        checks.append(("LIBAI.jpg 存在", os.path.isfile(libai)))
        if os.path.isfile(libai):
            src_img = os.path.join(ROOT, "Resour", "MSI005Que", "WEBSITE", "images", "libai.jpg")
            checks.append(("LIBAI.jpg 与 libai.jpg 同字节",
                           os.path.getsize(libai) == os.path.getsize(src_img)))
        lbdbz = os.path.join(cand, "LBDBZ.txt")
        checks.append(("LBDBZ.txt 存在", os.path.isfile(lbdbz)))
        if os.path.isfile(lbdbz):
            with open(lbdbz, "rb") as f:
                txt = f.read().decode("gbk", "replace")
            checks.append(("LBDBZ.txt 含关键字", "蜀道难" in txt and "黄河之水天上来" in txt))
            checks.append(("LBDBZ.txt 为整段正文", "奔流到海不复回" in txt))
        for name in ("WORD.docx", "excel.xlsx", "yswg.pptx", "jsjxkjj.txt"):
            checks.append((name + " 已就位", os.path.isfile(os.path.join(cand, name))))
        # 基本操作题产物：文件夹 / 改名后的对象，用 exists 判定
        for name in (os.path.join("DOSION", "AEUT.SEL"),
                     os.path.join("SORRY", "WINBJ")):
            checks.append((name + " 已就位", os.path.exists(os.path.join(cand, name))))
        if os.path.isdir(os.path.join(cand, "STORY")):
            # 本机考生副本若无 STORY 素材，改名那条本就无从执行，跳过该断言
            checks.append((os.path.join("STORY", "CHUN") + " 已就位",
                           os.path.exists(os.path.join(cand, "STORY", "CHUN"))))
        for label, good in checks:
            print("    %s %s" % ("OK " if good else "FAIL", label))
            if not good:
                ok = False
        if "有" in out and "项动作失败" in out:
            ok = False
            print("    存在失败项：\n" + out[-2000:])

        # 3) 控分：不得超目标（未选选择题时报告行是“预计操作题得分”）
        rc, out = run(cand, "--target-score", "50")
        m = re.search(r"预计(?:总分|操作题得分)\s*([\d.]+)", out)
        got = float(m.group(1)) if m else -1
        print("[3] 控分 50 rc=%s 预计得分=%s" % (rc, got))
        if rc != 0 or got < 0 or got > 50 + 1e-9:
            ok = False
            print(out[-2000:])
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    print("\n== 真实回归%s ==" % ("通过" if ok else "失败"))
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
