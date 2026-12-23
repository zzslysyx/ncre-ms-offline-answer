#!/usr/bin/env python3
# -*- coding: utf-8 -*-
r"""换卷抽样回归：用题库 Que 目录初始化多套临时考生卷，逐套真实跑一遍。

目的：验证 N3（按文件名取图）/ N4（按网页正文存文）在换卷后仍然成立，
而不是只在当前 MSW55/.../MSI5 组合卷上凑巧通过。

对每套 n：
  1) 把 MSW/MSE/MSP/MSB/MSI + nnn + Que 的内容合并复制到临时考生目录，
     Temp 副本同样内容（等价于软件开考后的状态）；
  2) 自动认卷并写入答案（--no-choice）；
  3) 按该套评分点逐项断言：文档成品存在、上网图片与同名素材同字节、
     上网文本包含全部关键字、退出码为 0。

运行： python tests/regression_multi_exam.py [套号...]
题库根目录默认 G:\计算机\MS，可用环境变量 NCRE_MS_ROOT 覆盖；目录不存在时打印 SKIP 并退出 0。
"""

import html
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
import ncre_ms_answer as ncre   # noqa: E402

PY = os.path.join(os.path.dirname(HERE), "ncre_ms_answer.py")
# 题库根目录可用环境变量覆盖，默认本机路径；其它机器上设 NCRE_MS_ROOT 即可运行
ROOT = os.environ.get("NCRE_MS_ROOT", r"G:\计算机\MS")
DEFAULT_SETS = (1, 3, 7)
IMAGE_EXT = ncre.IMAGE_EXT


def build_candidate(base, n):
    """按套号初始化临时考生目录与 Temp 副本。"""
    cand = os.path.join(base, "WEXAM", "15300001")
    temp = os.path.join(base, "WEXAM", "Temp")
    os.makedirs(cand)
    os.makedirs(temp)
    for cat in ncre.EXAM_CATS:
        que = os.path.join(ROOT, "Resour", "%s%03dQue" % (cat, n))
        if not os.path.isdir(que):
            continue
        for dst in (cand, temp):
            shutil.copytree(que, dst, dirs_exist_ok=True)
    return cand


def check_exam(n):
    base = tempfile.mkdtemp(prefix="ncre_exam%03d_" % n)
    fails = []
    try:
        cand = build_candidate(base, n)
        # 用 --exam 锁定套号：本测试只验证答案内容生成（N3/N4）。部分套号的 MSI 素材
        # 完全相同（如 3/4），没有 Temp 错误明细时认卷会平票并取先命中的套号——这属于
        # 认卷消歧范畴（真实考场 Temp 带 AInternetErr*.txt 可消歧），不在本测试范围内。
        p = subprocess.run([sys.executable, PY, "--root", ROOT, "--candidate", cand,
                            "--no-choice", "--exam", str(n)],
                           capture_output=True, text=True,
                           encoding="utf-8", errors="replace", timeout=300)
        out = (p.stdout or "") + (p.stderr or "")
        if p.returncode != 0:
            fails.append("退出码 %d" % p.returncode)
        if "第 %d 套" % n not in out:
            fails.append("未按第 %d 套执行" % n)

        exam = {c: n for c in ncre.EXAM_CATS}
        sps = ncre.read_score_points(ROOT, exam)

        # 文档题：Ans 目录里的成品应已落到考生目录
        for cat in ("MSW", "MSE", "MSP"):
            ans = os.path.join(ROOT, "Resour", "%s%03dAns" % (cat, n))
            if not os.path.isdir(ans):
                continue
            for rel, src, _sz, _h in ncre.walk_files(ans).values():
                if not os.path.isfile(os.path.join(cand, rel)):
                    fails.append("文档缺失 %s" % rel)

        # 上网题：逐条核对产物
        for sp in sps.get("internet", []):
            point = ncre.field(sp, "strPoint")
            n1 = ncre.field(sp, "strNew1")
            n2, n3 = ncre.field(sp, "strNew2"), ncre.field(sp, "strNew3")
            if point == "WebPage_Brows" or not n1.startswith("\\"):
                continue
            dst = ncre.rel_to_cand(n1, cand)
            if not os.path.isfile(dst):
                fails.append("上网产物缺失 %s" % n1)
                continue
            if n1.lower().endswith(IMAGE_EXT):
                same = os.path.join(ROOT, "Resour", "MSI%03dQue" % n, "WEBSITE",
                                    "images", os.path.basename(n1).lower())
                if os.path.isfile(same):
                    with open(dst, "rb") as f_dst, open(same, "rb") as f_same:
                        if f_dst.read() != f_same.read():
                            fails.append("图片内容与同名素材不一致 %s" % n1)
            else:
                with open(dst, "rb") as f:
                    raw = f.read()
                if dst.lower().endswith(".docx"):
                    # docx 是 zip 容器：正文在 word/document.xml，不能直接按文本解码
                    with zipfile.ZipFile(dst) as z:
                        text = html.unescape(z.read("word/document.xml").decode("utf-8"))
                else:
                    text = ""
                    for enc in ("gbk", "utf-8-sig"):
                        try:
                            text = raw.decode(enc)
                            break
                        except UnicodeDecodeError:
                            text = ""
                for kw in (n2, n3):
                    if kw and not kw.isdigit() and not kw.startswith("\\") and "/" not in kw:
                        if kw not in text:
                            fails.append("文本缺关键字 %s: %s" % (n1, kw))
        return fails, out
    finally:
        shutil.rmtree(base, ignore_errors=True)


def main():
    if not os.path.isdir(ROOT):
        print("SKIP: 无真实题库")
        return 0
    sets = [int(x) for x in sys.argv[1:]] or list(DEFAULT_SETS)
    ncre.log = lambda *a, **k: None
    bad = 0
    for n in sets:
        fails, out = check_exam(n)
        print("第 %d 套: %s" % (n, "通过" if not fails else "失败"))
        for f in fails:
            print("    - %s" % f)
        if fails:
            bad += 1
            print(out[-1500:])
    print("\n== 换卷回归：%d 套，失败 %d ==" % (len(sets), bad))
    return 0 if bad == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
