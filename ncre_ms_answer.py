#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
NCRE 一级 MS Office（汪老师的个人课堂 / NCREOneProject）模拟考场 · 离线答题脚本
================================================================================

作用
----
在**不启动考试软件、不打开 Office、不联网**的前提下，把「模拟考场」当前这套卷子
的操作题答案直接写到考生文件夹里，并在考试软件里进入「选择题」作答界面时自动点选
20 道选择题；之后回到软件点「交卷/评分」即可。

选择题（20 分）说明
------------------
考试软件的选择题作答界面是一个全屏窗口（右上角「结束选择题」、底部题号 1..20、
四个单选项 A/B/C/D）。软件本身不把已选项落盘，因此无法靠写文件完成，只能模拟鼠标点选。
脚本只读扫描安装目录 UserData\\ChooseFile\\*.xml（MS1..4.xml、MSCH1..40.xml）建立
「(题干, A/B/C/D 选项文本) -> 正确字母」对照表（按题干+选项匹配，避免同名题干冲突），
默认在写完操作题答案后进入监听：等你打开「选择题 -> 开始答题」，逐题点选正确选项，
点「结束选择题」并在确认框点「确定」。可用 --no-choice 关闭监听、--choice-only 只做选择题。

原理
----
软件安装目录（默认 G:\\计算机\\MS）里自带完整题库：
    Resour\\MSW001Que / MSW001Ans ...   Que = 发给考生的原始素材，Ans = 做完后的标准答案
    Resour\\MSE... / MSP...              Excel / PPT 同理
    Resour\\MSB... / MSI...              基本操作题 / 上网题（仅前 10 套卷有）
    XmlScorePoint\\Exam001 ...          每套卷的评分点（判分规则 + 期望值）
    UserData\\OperationFile\\ExamN\\     题目文字与操作解析（RTF）
考生答题目录（默认 G:\\WEXAM\\15300001），软件另存一份原始素材到 G:\\WEXAM\\Temp。

卷子可能是「跨题型组合卷」：软件从各题型题库分别抽题，Word/Excel/PPT/基本操作/上网邮件
可能各自属于不同套号（实测出现过 Word=68、Excel=66、PPT=69、基本操作=9、上网邮件=4）。
因此脚本按「题型 -> 套号」映射工作；所有类别同号时等价于旧版单一卷号。
依据优先级：命令行 --exam-map > --exam > 软件评分明细 Temptxt\\*Err.txt 反查 > 素材哈希按类别投票。

脚本把 Temp 里的素材与所有 Que 目录做哈希比对，按类别认出套号，然后：
    1) Word / Excel / PPT：复制对应 Ans 目录里的成品文件覆盖考生文件夹同名文件；
    2) 基本操作题：按 ABase*.xml 的 strKey 指令执行复制/移动/改名/删除/新建/属性/快捷方式，
       再用 Ans 目录做文件树对齐兜底；
    3) 上网题：按 AInternet.xml 生成要求保存的图片（优先按题目要求的文件名匹配素材图，
       其次按期望字节数）、txt / docx / html（优先保存题目所指网页的整段正文，
       找不到时退化为评分点给出的期望关键字）；
    4) 邮件题：按 AOutLook.xml 落地要求保存/插入的附件文件；
       收信、发信、通讯簿这类需要软件内"仿真 IE / 仿真 Outlook"状态的项目，
       脚本无法伪造，会明确列出剩余分值和操作步骤。
    5) 选择题：只读 UserData\\ChooseFile\\*.xml 建答案表，等考试软件打开选择题作答
       窗口后自动鼠标点选；不修改题库文件与 PracticeInfo.xml。

用法
----
    双击「一键答题.bat」                          # 打开图形界面：勾选要作答的题型、填最终需要的分数，
                                                  # 先「预览方案（不改动）」再「开始答题」，日志实时显示
    双击「命令行答题.bat」                        # 旧版控制台全自动：跨盘找题库/考生目录 -> 认卷 -> 答题 -> 报告
    把整个文件夹拷进 U 盘，插到别的 Windows 机器双击即可，路径全部相对、自动跨盘定位
    python ncre_ms_answer.py --gui                # 图形界面（tkinter；随包便携 Python 已内置）
    python ncre_ms_answer.py                      # 命令行方式（覆盖前自动备份）
    python ncre_ms_answer.py --answer-types "choice,word,ppt"
                                                  # 只作答这些题型：choice选择题 word字处理 excel电子表格
                                                  # ppt演示文稿 base基本操作 internet上网 outlook邮件
                                                  # 也接受中文名（如 "选择题,基本操作题"）或 all；默认全部
    python ncre_ms_answer.py --answer-types "base,internet" --target-score 60
                                                  # 只做基本操作+上网题，并使预计总分不超过 60 且尽量贴近
    python ncre_ms_answer.py --discover            # 只打印自动探测到的路径，不答题
    python ncre_ms_answer.py --dry-run            # 只预览将要做的动作，不写任何文件
    python ncre_ms_answer.py --exam 8             # 指定第 8 套卷（所有题型统一，不自动识别）
    python ncre_ms_answer.py --exam-map "W=68,E=66,P=69,B=9,N=4"
                                                  # 组合卷：按题型分别指定套号（可只给部分）
                                                  # W=Word E=Excel P=PPT B=基本操作 N=上网/邮件
    python ncre_ms_answer.py --browse             # 若软件正开着模拟考场，顺带访问 localhost 页面
                                                   # 以留下"浏览网页"记录（WebPage_Brows 分值）
    python ncre_ms_answer.py --root ... --candidate ...
    python ncre_ms_answer.py --no-backup          # 不做覆盖前全量备份
    python ncre_ms_answer.py --txt-encoding utf-8-sig   # 上网题文本改用 UTF-8 BOM
    python ncre_ms_answer.py --target-score 60    # 控分：目标整卷总分（含选择题 20 分）。
                                                  # 在已选题型内部决定选择题作答几题（0..20），并放弃部分
                                                  # 得分单元（整题型/单条基本操作/单条上网题保存），
                                                  # 使预计总分不超过 S 且尽量接近 S
                                                  # 注：选择题每题 1 分；已交卷实测 20/20=20 分、
                                                  # 10/20=10 分（未作答不扣分），预计分可按线性计分
    python ncre_ms_answer.py --no-choice          # 不自动作答选择题（只写操作题文件）
    python ncre_ms_answer.py --choice-only        # 只监听并自动点选选择题，不写操作题文件

执行前默认把整个考生文件夹全量备份到 WEXAM\\_答案备份_<时间戳>（不在考生目录内），
可完整回滚基本操作题的删除/移动/重命名；备份失败即中止，不对考生文件夹做任何修改。
单项写入失败不会中断，会在结尾汇总列出。

依赖：Python 3.7+ 标准库（Windows 7 请用 3.8.10）；随包 _python38（64 位）
与 _python38_x86（32 位）均为免安装便携版，启动器按系统位数自动选择；仅 Windows。
"""

import argparse
import ctypes
import datetime
import hashlib
import html
import os
import re
import shutil
import subprocess
import sys
import threading
import time
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

DEFAULT_ROOT = r"G:\计算机\MS"
DEFAULT_WEXAM = r"G:\WEXAM"
LNK_PATH = r"C:\Users\Public\Desktop\汪老师的个人课堂-计算机一级MS Office应用.lnk"
CAT_NAME = {"MSW": "字处理题", "MSE": "电子表格题", "MSP": "演示文稿题",
           "MSB": "基本操作题", "MSI": "上网题"}
EXAM_CATS = ("MSW", "MSE", "MSP", "MSB", "MSI")
# --exam-map 的简写：W/E/P/B/N，也接受全称与常见英文别名
EXAM_ALIAS = {"W": "MSW", "E": "MSE", "P": "MSP", "B": "MSB", "N": "MSI", "I": "MSI",
              "WORD": "MSW", "EXCEL": "MSE", "PPT": "MSP", "BASE": "MSB",
              "NET": "MSI", "MAIL": "MSI", "INTERNET": "MSI", "OUTLOOK": "MSI"}
IMAGE_EXT = (".jpg", ".jpeg", ".png", ".gif", ".bmp")

# 题型（供界面 / --answer-types / 控分使用）
TYPE_ORDER = ("choice", "word", "excel", "ppt", "base", "internet", "outlook")
# 会写考生文件夹的题型：只有选中其中至少一种时才需要全量备份
FILE_TYPES = frozenset(("word", "excel", "ppt", "base", "internet", "outlook"))
TYPE_LABEL = {"choice": "选择题", "word": "字处理题(Word)", "excel": "电子表格题(Excel)",
              "ppt": "演示文稿题(PPT)", "base": "基本操作题", "internet": "上网题",
              "outlook": "邮件题"}
TYPE_ALIAS = {
    "choice": "choice", "x": "choice", "选择题": "choice",
    "word": "word", "w": "word", "doc": "word", "字处理": "word", "字处理题": "word",
    "excel": "excel", "e": "excel", "电子表格": "excel", "电子表格题": "excel",
    "ppt": "ppt", "p": "ppt", "演示文稿": "ppt", "演示文稿题": "ppt",
    "base": "base", "b": "base", "基本操作": "base", "基本操作题": "base",
    "internet": "internet", "net": "internet", "n": "internet", "上网": "internet", "上网题": "internet",
    "outlook": "outlook", "mail": "outlook", "o": "outlook", "邮件": "outlook", "邮件题": "outlook",
}

# 选择题监听/点选的取消标志（图形界面点「停止」时置位）
STOP_EVENT = threading.Event()

# Windows 文件属性
FILE_ATTRIBUTE_READONLY = 0x0001
FILE_ATTRIBUTE_HIDDEN = 0x0002
FILE_ATTRIBUTE_ARCHIVE = 0x0020

FAILURES = []


def log(msg=""):
    print(msg)


def fail(msg):
    """记录非致命失败，让脚本继续跑完其余动作。"""
    FAILURES.append(msg)
    log("    ! %s" % msg)


# --------------------------------------------------------------------------- #
# 基础工具
# --------------------------------------------------------------------------- #
def md5(path):
    """计算文件 MD5；读不了（被占用 / 无权限 / 已删除）时返回空串。

    修复 N2：原实现没有异常保护，考生目录里只要有一个文件正被 Word/Excel 打开，
    整个脚本就会在认卷阶段抛异常退出（连备份都还没做）。返回空串让上层跳过该文件。
    """
    h = hashlib.md5()
    try:
        with open(path, "rb") as f:
            for block in iter(lambda: f.read(1 << 20), b""):
                h.update(block)
        return h.hexdigest()
    except (OSError, ValueError):
        return ""


def walk_files(base):
    """返回 {相对路径(小写键, 原值): (相对路径, 绝对路径, size, md5)}。

    修复 N2：单个文件不可读时跳过（记入日志），不影响其余文件的哈希比对，
    避免考生目录中被打开的 Office 文档把整个认卷过程拖垮。
    """
    out = {}
    for root, _dirs, files in os.walk(base):
        for fn in files:
            p = os.path.join(root, fn)
            try:
                rel = os.path.relpath(p, base)
                size = os.path.getsize(p)
                h = md5(p)
            except OSError as e:
                log("    ~ 跳过不可读文件 %s: %s" % (p, e))
                continue
            if not h:
                log("    ~ 跳过不可读文件 %s（哈希读取失败）" % p)
                continue
            out[rel.lower()] = (rel, p, size, h)
    return out


def parse_lnk_target(lnk):
    """从 .lnk 里粗略提取目标 exe 路径（用于自动定位安装目录）。"""
    try:
        with open(lnk, "rb") as f:
            d = f.read()
        m = re.search(rb"[A-Za-z]:\\[\x20-\x7e\x80-\xff]{2,200}?\.exe", d)
        if m:
            return m.group(0).decode("gbk", "ignore")
    except Exception:
        pass
    return None


SKIP_DIRS = {"windows", "program files", "program files (x86)", "programdata",
             "users", "documents and settings", "$recycle.bin",
             "system volume information", "recovery", "appdata", "temp"}

# 第三层只深入名称像「安装/软件/考试」的目录，避免全盘递归
DEEP_HINT = ("软件", "考试", "等级", "计算机", "ncre", "一级", "office",
             "program", "应用", "工具", "学习", "教学", "题库")


def available_drives():
    """返回本机可用盘符根目录列表，如 ['C:\\\\', 'D:\\\\']。"""
    out = []
    try:
        mask = ctypes.windll.kernel32.GetLogicalDrives()
    except Exception:
        return out
    for i in range(26):
        if mask & (1 << i):
            d = chr(ord("A") + i) + ":\\"
            try:
                if os.path.isdir(d):
                    out.append(d)
            except Exception:
                pass
    return out


def drive_type(path):
    """GetDriveTypeW：2=可移动(U盘) 3=本地硬盘 4=网络 5=光驱 6=RAM盘。"""
    try:
        ctypes.windll.kernel32.GetDriveTypeW.argtypes = [ctypes.c_wchar_p]
        ctypes.windll.kernel32.GetDriveTypeW.restype = ctypes.c_uint
        d = os.path.splitdrive(os.path.abspath(path))[0]
        return ctypes.windll.kernel32.GetDriveTypeW(d + os.sep) if d else 0
    except Exception:
        return 0


def _valid_root(p):
    """真题库特征：含 Resour 与 XmlScorePoint，且 Resour 下有 MSxNNNQue 目录。"""
    if not (os.path.isdir(p) and
            os.path.isdir(os.path.join(p, "Resour")) and
            os.path.isdir(os.path.join(p, "XmlScorePoint"))):
        return False
    try:
        return any(re.fullmatch(r"MS[WEBPI]\d{3}Que", x, re.I)
                   for x in os.listdir(os.path.join(p, "Resour")))
    except Exception:
        return False


def _rank_root(p, shortcut_dir):
    """候选打分：快捷方式指向 > 同盘有 WEXAM > 本地硬盘 > 可移动盘(U盘)。"""
    drive = os.path.splitdrive(os.path.abspath(p))[0]
    dt = drive_type(p)
    score = 0
    if shortcut_dir and os.path.normcase(os.path.normpath(p)) == \
            os.path.normcase(os.path.normpath(shortcut_dir)):
        score += 100
    if drive and os.path.isdir(os.path.join(drive + os.sep, "WEXAM")):
        score += 40
    if dt == 3:
        score += 10
    elif dt == 2:
        score -= 20
    return -score


def discover_root():
    """跨盘自动定位软件安装目录（U 盘插入其它机器时也能找到本地题库）。

    顺序：桌面快捷方式 -> 各盘常见安装名 -> 各盘三层浅扫（第三层仅深入像安装目录的项）。
    候选按「快捷方式指向 / 同盘有 WEXAM / 本地硬盘 / 可移动盘」打分，
    优先目标机器本地题库，避免把 U 盘自身的杂散目录误认成题库。
    """
    cands = []
    shortcut_dir = None
    t = parse_lnk_target(LNK_PATH)
    if t and os.path.isfile(t):
        shortcut_dir = os.path.dirname(t)
        cands.append(shortcut_dir)
    for d in available_drives():
        for name in ("计算机\\MS", "NCRE", "NCREOneProject", "MS Office",
                     "计算机等级考试", "一级MS", "NCRE1"):
            p = os.path.join(d, name)
            if os.path.isdir(p):
                cands.append(p)
        try:
            entries = os.listdir(d)
        except Exception:
            continue
        for e in entries:
            if e.lower() in SKIP_DIRS or e.startswith("$"):
                continue
            p = os.path.join(d, e)
            if not os.path.isdir(p):
                continue
            if _valid_root(p):
                cands.append(p)
                continue
            try:
                for e2 in os.listdir(p):
                    if e2.lower() in SKIP_DIRS:
                        continue
                    p2 = os.path.join(p, e2)
                    if not os.path.isdir(p2):
                        continue
                    if _valid_root(p2):
                        cands.append(p2)
                        continue
                    if not any(h in e2.lower() for h in DEEP_HINT):
                        continue
                    try:
                        for e3 in os.listdir(p2):
                            p3 = os.path.join(p2, e3)
                            if os.path.isdir(p3) and _valid_root(p3):
                                cands.append(p3)
                    except Exception:
                        pass
            except Exception:
                pass
    seen, uniq = set(), []
    for p in cands:
        p = os.path.normpath(p)
        if p.lower() in seen:
            continue
        seen.add(p.lower())
        if _valid_root(p):
            uniq.append(p)
    for p in sorted(uniq, key=lambda x: _rank_root(x, shortcut_dir)):
        return p
    return None


def discover_wexam(root):
    """跨盘定位 WEXAM 根目录：优先题库同盘，其次本地硬盘，可移动盘降权。"""
    cands = []
    if root:
        drive = os.path.splitdrive(root)[0]
        if drive:
            cands.append(os.path.join(drive + os.sep, "WEXAM"))
    for d in available_drives():
        cands.append(os.path.join(d, "WEXAM"))
    seen, uniq = set(), []
    for p in cands:
        p = os.path.normpath(p)
        if p.lower() in seen or not os.path.isdir(p):
            continue
        seen.add(p.lower())
        try:
            subs = os.listdir(p)
        except Exception:
            continue
        if os.path.isdir(os.path.join(p, "Temp")) or any(
                x[:1].isdigit() and os.path.isdir(os.path.join(p, x))
                and not x.startswith("_答案备份_") for x in subs):
            uniq.append(p)
    root_drive = os.path.splitdrive(root)[0].upper() if root else ""
    uniq.sort(key=lambda x: (
        0 if root_drive and os.path.splitdrive(x)[0].upper() == root_drive else 1,
        drive_type(x) == 2,
        x))
    return uniq[0] if uniq else None


def find_root(arg_root):
    if arg_root:
        return arg_root
    t = parse_lnk_target(LNK_PATH)
    if t and os.path.isfile(t) and _valid_root(os.path.dirname(t)):
        return os.path.dirname(t)
    if _valid_root(DEFAULT_ROOT):
        return DEFAULT_ROOT
    return discover_root()


def find_candidate(root, arg_candidate, wexam):
    if arg_candidate:
        # 显式指定考生目录时仍找同级 Temp 作干净素材副本：考生目录可能已被写入
        # 答案文件，用它认卷会污染哈希（组合卷尤其容易把基本操作套号判错）。
        t = os.path.join(os.path.dirname(os.path.abspath(arg_candidate)), "Temp")
        return arg_candidate, t if os.path.isdir(t) else None
    base = wexam or discover_wexam(root) or (
        DEFAULT_WEXAM if os.path.isdir(DEFAULT_WEXAM) else None)
    if not base:
        return None, None
    temp = os.path.join(base, "Temp")
    subs = [d for d in os.listdir(base)
            if os.path.isdir(os.path.join(base, d))
            and d.lower() != "temp"
            and not d.startswith("_答案备份_")] if os.path.isdir(base) else []
    cand = None
    if "15300001" in subs:
        cand = os.path.join(base, "15300001")
    if cand is None and subs:
        cand = os.path.join(base, sorted(subs)[0])
    return cand, temp if os.path.isdir(temp) else None


def read_score_points(root, exam):
    """返回 {类别: [dict,...]}，类别按文件名前缀划分。

    exam 为 int 时读单一 ExamNNN 目录（旧版行为）；为 {题型: 套号} 映射时，
    按题型从各自的 ExamNNN 目录读取对应前缀的 XML（跨题型组合卷）。
    """
    out = defaultdict(list)
    if isinstance(exam, dict):
        pairs = []
        for cat, num in exam.items():
            if cat not in EXAM_CATS:
                continue
            d = os.path.join(root, "XmlScorePoint", "Exam%03d" % num)
            if not os.path.isdir(d):
                continue
            for fn in sorted(os.listdir(d)):
                if fn.lower().endswith(".xml") and score_cat(fn) == cat:
                    pairs.append((d, fn))
    else:
        d = os.path.join(root, "XmlScorePoint", "Exam%03d" % exam)
        pairs = [(d, fn) for fn in sorted(os.listdir(d))] if os.path.isdir(d) else []
    for d, fn in pairs:
        cat = ("base" if fn.startswith("ABase") else
               "internet" if fn.startswith("AInternet") else
               "outlook" if fn.startswith("AOutLook") else "doc")
        try:
            tree = ET.parse(os.path.join(d, fn))
        except Exception as e:
            log("  ! 评分点解析失败 %s: %s" % (fn, e))
            continue
        for sp in tree.getroot().iter():
            if sp.tag.split("}")[-1] != "ScorePoint":
                continue
            g = {}
            for c in sp:
                g[c.tag.split("}")[-1]] = (c.text or "").strip()
            g["_file"] = fn
            out[cat].append(g)
    return out


def field(sp, *names):
    for n in names:
        v = sp.get(n, "")
        if v:
            return v
    return ""


def exam_of(exam, cat):
    """exam 可以是 int（旧版：所有题型同一套）或 {题型: 套号} 映射。"""
    if isinstance(exam, dict):
        v = exam.get(cat)
        if v:
            return v
        # 映射不完整时的兜底，避免 %03d 收到 None
        return exam.get("MSB") or next(iter(exam.values()), 1)
    return exam


def score_cat(fn):
    """评分点 XML 文件名 -> 题型键（用于按套号分别读取）。"""
    if fn.startswith("ABase"):
        return "MSB"
    if fn.startswith("AInternet") or fn.startswith("AOutLook"):
        return "MSI"
    if fn.startswith("AWord"):
        return "MSW"
    if fn.startswith("AExcel"):
        return "MSE"
    if fn.startswith("APPT"):
        return "MSP"
    return None


def parse_exam_map(s):
    """解析 --exam-map "W=68,E=66,P=69,B=9,N=4"，允许只给部分类别。"""
    out = {}
    for part in s.replace(";", ",").split(","):
        part = part.strip()
        if not part:
            continue
        if "=" not in part:
            raise ValueError("格式应为 类别=套号，例如 W=68：%s" % part)
        k, v = part.split("=", 1)
        k = EXAM_ALIAS.get(k.strip().upper(), k.strip().upper())
        if k not in EXAM_CATS:
            raise ValueError("未知题型 %s（可用 %s）" % (k, "/".join(EXAM_CATS)))
        n = int(v.strip())
        if not 1 <= n <= 72:
            raise ValueError("套号 %d 超出 1..72" % n)
        out[k] = n
    return out


def parse_answer_types(s):
    """解析 --answer-types：逗号/空格分隔，可用英文键或中文名（all/全部 = 全部题型）。

    空字符串 / 纯分隔符视为误传，直接报错；要作答全部题型请省略参数或显式写 all。
    """
    if s is None:
        return set(TYPE_ORDER)
    raw = str(s).strip().lower()
    if not raw:
        raise ValueError("题型列表为空；若要作答全部题型请省略该参数，或显式写 all / 全部")
    toks = [t for t in re.split(r"[,;，；、\s+]+", raw) if t]
    if not toks:
        raise ValueError("题型列表里没有可识别的题型名；若要作答全部请写 all / 全部")
    out = set()
    for t in toks:
        if t in ("all", "全部", "所有", "*"):
            out.update(TYPE_ORDER)
            continue
        k = TYPE_ALIAS.get(t)
        if not k:
            raise ValueError("未知题型 %s（可用 %s，或中文名）" % (t, ",".join(TYPE_ORDER)))
        out.add(k)
    return out


def types_desc(types):
    """把题型集合按固定顺序转成中文描述。"""
    return "、".join(TYPE_LABEL[t] for t in TYPE_ORDER if t in types) or "（无）"


def _type_of_unit(u):
    """控分单元归属的题型键。"""
    if u["kind"] == "doc":
        return {"MSW": "word", "MSE": "excel", "MSP": "ppt"}.get(u.get("cat"), "word")
    if u["kind"] == "base":
        return "base"
    if u["kind"] == "inet":
        return "internet"
    return ""


def exam_desc(exam):
    """日志里的卷号描述：统一套号沿用旧格式，组合卷逐项列出。"""
    if not isinstance(exam, dict):
        return "第 %d 套" % exam
    vals = set(exam.values())
    if len(vals) == 1:
        return "第 %d 套" % vals.pop()
    return "组合卷 " + " ".join("%s=%d" % (k, exam_of(exam, k))
                               for k in EXAM_CATS if exam.get(k))


def _outlook_uncoverable(sps):
    """与 apply_outlook 一致的“软件内状态项”判定：需要仿真 Outlook 状态，文件脚本拿不到。"""
    todo = []
    for sp in sps.get("outlook", []):
        p = field(sp, "strPoint")
        n2, n3 = field(sp, "strNew2"), field(sp, "strNew3")
        name = n3 if p == "RecepEmail_DownAnnex" else (n2 if p == "RecepEmail_InstAnnex" else "")
        if not name or p == "RecepEmail_InstAnnex":
            todo.append(sp)
    return todo


def _inet_key(sp):
    """上网题评分点归属的目标文件键（同一目标文件的多个评分点视为一个控分单元）。"""
    return os.path.normcase(field(sp, "strNew1").replace("/", "\\"))


def build_score_units(sps):
    """列出可控分单元：整题型(Word/Excel/PPT)、单条基本操作、单条上网题目标文件。

    这些单元都可以“整块不做”：不复制该题型成品 / 不执行该条基本操作并还原 /
    不保存该上网文件。软件内状态项（浏览网页、收发邮件状态）本就算在不可得里，
    不在可控单元内。
    """
    units = []
    cat_map = (("AWord", "MSW"), ("AExcel", "MSE"), ("APPT", "MSP"))
    cat_sum = defaultdict(float)
    for sp in sps.get("doc", []):
        fn = sp.get("_file", "")
        for pref, cat in cat_map:
            if fn.startswith(pref):
                cat_sum[cat] += float(field(sp, "strfen", "0") or 0)
                break
    names = {"MSW": "字处理题(Word)", "MSE": "电子表格题(Excel)", "MSP": "演示文稿题(PPT)"}
    for cat in ("MSW", "MSE", "MSP"):
        s = round(cat_sum.get(cat, 0.0), 2)
        if s > 0:
            units.append({"id": "doc:" + cat, "kind": "doc", "cat": cat,
                          "label": names[cat], "score": s})
    for i, sp in enumerate(sps.get("base", [])):
        s = round(float(field(sp, "strfen", "0") or 0), 2)
        if s > 0:
            desc = (field(sp, "strDescrErr") or field(sp, "strKey"))[:46]
            units.append({"id": "base:%d" % i, "kind": "base", "idx": i,
                          "label": "基本操作·%s" % desc, "score": s})
    groups, order = {}, []
    for sp in sps.get("internet", []):
        if field(sp, "strPoint") == "WebPage_Brows":
            continue
        s = round(float(field(sp, "strfen", "0") or 0), 2)
        if s <= 0:
            continue
        key = _inet_key(sp)
        if key not in groups:
            groups[key] = {"id": "inet:" + key, "kind": "inet", "key": key,
                           "label": "上网题·保存 %s" % os.path.basename(key),
                           "score": 0.0}
            order.append(key)
        groups[key]["score"] = round(groups[key]["score"] + s, 2)
    for key in order:
        units.append(groups[key])
    return units


def _solve_op_units(baseline, units, target):
    """在操作题可控单元里做 0.1 分子集和，返回 (drop, sel, predicted, note)。"""
    if target >= baseline - 1e-9:
        return 0.0, [], round(baseline, 2), ""
    need = int(round((baseline - target) * 10))
    dp = {0: []}
    for idx, u in enumerate(units):
        w = int(round(u["score"] * 10))
        if w <= 0:
            continue
        nd = dict(dp)
        for s, sel in dp.items():
            ns = s + w
            if ns not in nd:
                nd[ns] = sel + [idx]
        dp = nd
    cands = [(s, sel) for s, sel in dp.items() if s >= need]
    note = ""
    if cands:
        best_s, sel = min(cands, key=lambda x: (x[0], len(x[1])))
    else:
        best_s, sel = max(dp.items(), key=lambda x: x[0])
        note = "可控得分点不足以压到目标分，已放弃全部可控得分点"
    drop = round(best_s / 10.0, 2)
    return drop, sel, round(baseline - drop, 2), note


def _apply_skip(plan, units, sel):
    plan["skipped"] = [units[i] for i in sel]
    for u in plan["skipped"]:
        if u["kind"] == "doc":
            plan["skip"]["doc"].add(u["cat"])
        elif u["kind"] == "base":
            plan["skip"]["base"].add(u["idx"])
        elif u["kind"] == "inet":
            plan["skip"]["inet"].add(u["key"])


def plan_score_control(sps, target, choice_enabled=True, types=None):
    """按题型选择 + 目标整卷总分，规划要放弃的得分单元（子集和，尽量贴近目标且不超过）。

    types：要作答的题型键集合（None=全部）。未勾选的题型整题不答，不计入可得分上限；
           已勾选的题型若分数超出目标，再按评分点单元主动放弃一部分。
    choice_enabled=False 等价于不做选择题（兼容旧 --no-choice）。
    target=None：不做分数控制，所选题型尽量拿满；target 为数值：预计总分不超过 target 且最接近。
    """
    sel = set(TYPE_ORDER) if types is None else (set(types) & set(TYPE_ORDER))
    if not choice_enabled:
        sel.discard("choice")
    full = 0.0
    for cat in ("doc", "base", "internet", "outlook"):
        full += sum(float(field(sp, "strfen", "0") or 0) for sp in sps.get(cat, []))
    full = round(full, 2)
    brows = round(sum(float(field(sp, "strfen", "0") or 0)
                      for sp in sps.get("internet", [])
                      if field(sp, "strPoint") == "WebPage_Brows"), 2)
    state = round(sum(float(field(sp, "strfen", "0") or 0)
                      for sp in _outlook_uncoverable(sps)), 2)
    out_total = round(sum(float(field(sp, "strfen", "0") or 0)
                          for sp in sps.get("outlook", [])), 2)
    out_cover = round(max(0.0, out_total - state), 2)   # 邮件题里可由文件覆盖的附件部分
    units_all = build_score_units(sps)
    allowed = [u for u in units_all if _type_of_unit(u) in sel]
    op_avail = round(sum(u["score"] for u in allowed) +
                     (out_cover if "outlook" in sel else 0.0), 2)
    has_choice = "choice" in sel
    max_total = round(op_avail + (CHOICE_FULL if has_choice else 0.0), 2)
    excluded = [t for t in TYPE_ORDER if t not in sel]
    plan = {"target": target, "types": sorted(sel), "excluded_types": excluded,
            "full": full, "state": state, "brows": brows,
            "baseline_all": round(full - state - brows, 2),
            "baseline": op_avail, "units": allowed, "skipped": [], "drop": 0.0,
            "predicted": op_avail, "total_predicted": max_total,
            "choice": 20 if has_choice else 0, "choice_skip": 0 if has_choice else 20,
            "choice_enabled": has_choice,
            "skip": {"doc": set(), "base": set(), "inet": set()}, "note": ""}
    if target is None:
        return plan
    if target < 0:
        plan["note"] = "目标分为负，按 0 处理"
        target = 0
        plan["target"] = 0

    if target >= max_total - 1e-9:
        plan["note"] = ("目标分不低于所选题型可得分上限 %g，不放弃所选得分点" % max_total
                        if target > max_total + 1e-9
                        else "目标分等于所选题型可得分上限，不放弃得分点")
        return plan

    best = None       # (total, n_ans, drop, sel, op_pred, note)
    fallback = None   # 连 0 分都压不到时，取总分最低方案
    ns = list(range(20, -1, -1)) if has_choice else [0]
    for n_ans in ns:
        drop, sel_idx, op_pred, note = _solve_op_units(op_avail, allowed, target - n_ans)
        total = round(n_ans + op_pred, 2)
        if total <= target + 1e-9:
            if best is None or (total, n_ans) > (best[0], best[1]):
                best = (total, n_ans, drop, sel_idx, op_pred, note)
        if fallback is None or (total, -n_ans) < (fallback[0], -fallback[1]):
            fallback = (total, n_ans, drop, sel_idx, op_pred, note)
    if best is None:
        total, n_ans, drop, sel_idx, op_pred, _note = fallback
        note = "可控得分点不足以压到目标分，已尽量压到预计总分 %g 分" % total
    else:
        total, n_ans, drop, sel_idx, op_pred, note = best
    if has_choice and n_ans < 20:
        extra = "选择题只作答前 %d 题、其余 %d 题留空" % (n_ans, 20 - n_ans)
        note = (note + "；" if note else "") + extra
    plan["choice"] = n_ans
    plan["choice_skip"] = (20 - n_ans) if has_choice else 20
    plan["drop"] = drop
    plan["predicted"] = op_pred
    plan["total_predicted"] = round(total, 2)
    plan["note"] = note
    _apply_skip(plan, allowed, sel_idx)
    return plan


def log_score_plan(plan):
    if plan.get("excluded_types"):
        log("题型选择: 只作答 %s；不作答 %s"
            % (types_desc(set(plan["types"])), types_desc(set(plan["excluded_types"]))))
    if plan.get("target") is not None:
        if plan.get("choice_enabled"):
            log("控分目标: %g 分（整卷总分，含选择题 20 分）" % plan["target"])
        else:
            log("控分目标: %g 分（操作题部分，不含选择题 20 分）" % plan["target"])
    log("  当前卷评分点合计 %g 分；其中软件内状态项 %g 分、浏览网页 %g 分本就无法文件覆盖，"
        "所选题型文件级可得分上限 %g 分" % (plan["full"], plan["state"], plan["brows"], plan["baseline"]))
    if plan.get("choice_enabled") and plan.get("target") is not None:
        log("  选择题：自动作答 %d/20 题（%g 分），其余 %d 题留空"
            % (plan["choice"], plan["choice"], plan["choice_skip"]))
    if plan["skipped"]:
        log("  控分方案: 操作题主动放弃 %g 分 -> 预计操作题 %g 分；预计总分 %g 分"
            % (plan["drop"], plan["predicted"], plan["total_predicted"]))
        for u in plan["skipped"]:
            log("      - 放弃 %g 分：%s" % (u["score"], u["label"]))
    elif plan.get("target") is None:
        log("  题型方案: 预计操作题 %g 分 + 选择题 %g 分 = 预计总分 %g 分"
            % (plan["predicted"], plan["choice"] if plan.get("choice_enabled") else 0,
               plan["total_predicted"]))
    else:
        log("  控分方案: 操作题不放弃得分点 -> 预计操作题 %g 分；预计总分 %g 分"
            % (plan["predicted"], plan["total_predicted"]))
    if plan["note"]:
        log("  说明: %s" % plan["note"])


def rel_to_cand(raw, cand):
    """把评分点里的 '\\XXX\\YYY' 或 '\\WEXAM\\15300001\\XXX' 转成考生目录下的绝对路径。

    修复 N1：原实现不过滤 '..'，评分点 XML 里若出现 '..\\..\\Windows\\xxx'，
    os.path.join 会拼出考生目录之外的路径，而调用方（基本操作题的复制/移动/删除、
    上网题的保存）都是写入或删除动作，可能破坏考生目录外的文件。这里过滤掉
    '.'/'..' 并在规范化后再校验一次是否仍在考生目录内，越界一律回落到考生目录本身。
    """
    s = (raw or "").strip().strip('"').replace("/", "\\").lstrip("\\")
    parts = [p for p in s.split("\\")
             if p and p not in (".", "..") and ":" not in p]
    if len(parts) >= 2 and parts[0].upper() == "WEXAM" and parts[1].isdigit():
        parts = parts[2:]
    out = os.path.join(cand, *parts) if parts else cand
    base = os.path.normpath(cand)
    norm = os.path.normpath(out)
    try:
        inside = os.path.normcase(norm).startswith(os.path.normcase(base) + os.sep) \
            or os.path.normcase(norm) == os.path.normcase(base)
    except Exception:
        inside = False
    if not inside:
        log("    ! 评分点路径越出考生目录，已忽略: %s" % raw)
        return cand
    return out


def win_attr(path, readonly=None, hidden=None, archive=None):
    """设置/清除 Windows 只读、隐藏、存档属性。"""
    if os.name != "nt":
        return
    k = ctypes.windll.kernel32
    k.GetFileAttributesW.restype = ctypes.c_uint32
    cur = k.GetFileAttributesW(ctypes.c_wchar_p(path))
    if cur == 0xFFFFFFFF:
        return
    for flag, val in ((FILE_ATTRIBUTE_READONLY, readonly),
                      (FILE_ATTRIBUTE_HIDDEN, hidden),
                      (FILE_ATTRIBUTE_ARCHIVE, archive)):
        if val is None:
            continue
        cur = (cur | flag) if val else (cur & ~flag)
    k.SetFileAttributesW(ctypes.c_wchar_p(path), ctypes.c_uint32(cur))


def get_file_attr(path):
    """读取 Windows 文件属性原始值（失败返回 0xFFFFFFFF）。"""
    if os.name != "nt":
        return 0xFFFFFFFF
    try:
        k = ctypes.windll.kernel32
        k.GetFileAttributesW.restype = ctypes.c_uint32
        k.GetFileAttributesW.argtypes = [ctypes.c_wchar_p]
        return int(k.GetFileAttributesW(path))
    except Exception:
        return 0xFFFFFFFF


def capture_path(path):
    """记录路径现状（不存在/文件内容+属性/目录树），供控分跳过基本操作后还原。"""
    if not os.path.exists(path):
        return ("missing",)
    if os.path.isfile(path):
        with open(path, "rb") as f:
            data = f.read()
        return ("file", data, get_file_attr(path))
    entries = []
    for root, dirs, files in os.walk(path):
        for d in dirs:
            entries.append(("d", os.path.relpath(os.path.join(root, d), path), b"", 0))
        for fn in files:
            p = os.path.join(root, fn)
            with open(p, "rb") as f:
                data = f.read()
            entries.append(("f", os.path.relpath(p, path), data, get_file_attr(p)))
    return ("dir", entries)


def _rmtree_force(path):
    def _onerr(func, p, _exc):
        try:
            win_attr(p, readonly=False, hidden=False)
            func(p)
        except Exception:
            pass
    shutil.rmtree(path, onerror=_onerr)


def restore_path(path, snap):
    """把路径还原成 capture_path 记录的状态（控分用）。"""
    if os.path.isdir(path) and not os.path.islink(path):
        win_attr(path, readonly=False, hidden=False)
        _rmtree_force(path)
    elif os.path.exists(path):
        win_attr(path, readonly=False, hidden=False)
        try:
            os.remove(path)
        except OSError:
            pass
    if not snap or snap[0] == "missing":
        return
    if snap[0] == "file":
        parent = os.path.dirname(path)
        if parent:
            os.makedirs(parent, exist_ok=True)
        with open(path, "wb") as f:
            f.write(snap[1])
        if snap[2] not in (0xFFFFFFFF, None):
            try:
                ctypes.windll.kernel32.SetFileAttributesW(
                    ctypes.c_wchar_p(path), ctypes.c_uint32(snap[2]))
            except Exception:
                pass
        return
    os.makedirs(path, exist_ok=True)
    for kind, rel, data, attr in snap[1]:
        p = os.path.join(path, rel)
        if kind == "d":
            os.makedirs(p, exist_ok=True)
        else:
            os.makedirs(os.path.dirname(p), exist_ok=True)
            with open(p, "wb") as f:
                f.write(data)
            if attr not in (0xFFFFFFFF, None):
                try:
                    ctypes.windll.kernel32.SetFileAttributesW(
                        ctypes.c_wchar_p(p), ctypes.c_uint32(attr))
                except Exception:
                    pass


def safe_copy(src, dst, dry, note=""):
    """复制单个文件；失败只记录不中断（考试软件可能正占用目标文件）。"""
    if dry:
        log("    [预览] 复制 %s -> %s %s" % (os.path.basename(src), os.path.basename(dst), note))
        return True
    try:
        os.makedirs(os.path.dirname(dst), exist_ok=True)
        if os.path.exists(dst):
            win_attr(dst, readonly=False, hidden=False)
        shutil.copy2(src, dst)
        log("    + %s %s" % (os.path.basename(dst), note))
        return True
    except Exception as e:
        fail("复制 %s 失败: %s（文件可能被 Office/考试软件占用）" % (os.path.basename(dst), e))
        return False


def _copytree_into(src, dst):
    """把 src 的内容复制进已存在的 dst（兼容没有 dirs_exist_ok 的 Python 3.7）。"""
    for name in os.listdir(src):
        s, d = os.path.join(src, name), os.path.join(dst, name)
        if os.path.isdir(s):
            os.mkdir(d)
            _copytree_into(s, d)
        else:
            shutil.copy2(s, d)
    shutil.copystat(src, dst)


def make_backup(cand, dry):
    """全量备份考生文件夹到 WEXAM\\_答案备份_<时间戳>[_序号]。

    全量而非按需备份：基本操作题含删除/移动/重命名，只备份被覆盖文件无法回滚。
    备份目录位于考生文件夹之外，不会干扰评分。

    名字先用 os.mkdir 原子占住，同一秒内再次备份（或两份面板并发）只会拿到带
    序号的新名字；因此失败清理时删除的一定是「本次新建」的目录，绝不会误删
    上一次已经做好的备份。失败返回 None，由调用方中止——没有可回滚的副本
    就不能执行破坏性操作。
    """
    if dry:
        return None
    parent = os.path.dirname(cand)
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    for i in range(1000):
        dest = os.path.join(parent, "_答案备份_%s%s"
                            % (stamp, "" if i == 0 else "_%03d" % i))
        try:
            os.mkdir(dest)
        except FileExistsError:
            continue
        except Exception as e:
            log("全量备份失败: 无法创建备份目录 %s: %s" % (dest, e))
            return None
        try:
            if sys.version_info >= (3, 8):
                shutil.copytree(cand, dest, dirs_exist_ok=True)
            else:
                _copytree_into(cand, dest)
            return dest
        except Exception as e:
            try:
                _rmtree_force(dest)
            except Exception:
                pass
            log("全量备份失败: %s（已清理本次新建的备份目录，未影响其它备份）" % e)
            return None
    log("全量备份失败: 同一秒内备份目录重名过多，请稍后重试。")
    return None


# --------------------------------------------------------------------------- #
# 卷号识别
# --------------------------------------------------------------------------- #
def detect_from_errors(root, fresh_after=None):
    """用软件评分后生成的 MS\\Temptxt\\*Err.txt 反查各题型套号。

    明细里每行形如「错误类型^没有将……」，正好对应评分点 XML 的 strDescrErr。
    逐套比对描述集合，取命中最多且覆盖 >=80% 的一套；组合卷下比素材哈希精确。

    fresh_after 为素材副本(Temp)的 mtime：早于它的明细属于上一套卷，必须忽略，
    否则换卷后残留的旧明细会把新卷套号带偏（实测曾导致整卷答案写错套）。
    """
    tmp = os.path.join(root, "Temptxt")
    if not os.path.isdir(tmp):
        return {}, "无评分明细"
    sp_root = os.path.join(root, "XmlScorePoint")
    pref = {"MSW": ("AWord",), "MSE": ("AExcel",), "MSP": ("APPT",),
            "MSB": ("ABase",), "MSI": ("AInternet", "AOutLook")}
    pairs = [("AWordErr1.txt", "MSW"), ("AExcelErr1.txt", "MSE"),
             ("APPTErr.txt", "MSP"), ("AInternetErr.txt", "MSI"),
             ("AOutLookErr.txt", "MSI")]
    out, notes = {}, []
    desc_cache = {}     # (类别, 套号) -> 该套该类别的评分点描述集合（见 N6）
    for fn, cat in pairs:
        p = os.path.join(tmp, fn)
        if not os.path.isfile(p):
            continue
        try:
            st = os.path.getmtime(p)
        except OSError:
            continue
        if fresh_after and st < fresh_after - 2:
            notes.append("%s 早于素材刷新，已忽略（疑为上一套卷的明细）" % fn)
            continue
        try:
            with open(p, "r", encoding="utf-8-sig", errors="replace") as f:
                t = f.read()
        except Exception:
            continue
        errs = set(l.split("^")[-1].strip() for l in t.splitlines() if "^" in l)
        if not errs:
            continue
        best_n, best_hit = None, 0
        for n in range(1, 73):
            # 修复 N6：每份明细都要跑 72 套卷，组合卷下同一 (套号, 类别) 会被重复解析
            # 上千次。这里按 (类别, 套号) 缓存已解析的描述集合，只解析一次。
            ck = (cat, n)
            if ck in desc_cache:
                desc = desc_cache[ck]
            else:
                d = os.path.join(sp_root, "Exam%03d" % n)
                desc = set()
                if os.path.isdir(d):
                    for f in os.listdir(d):
                        if not f.lower().endswith(".xml") or not f.startswith(pref[cat]):
                            continue
                        try:
                            tree = ET.parse(os.path.join(d, f))
                        except Exception:
                            continue
                        for el in tree.getroot().iter():
                            if el.tag.split("}")[-1] != "ScorePoint":
                                continue
                            for c in el:
                                if c.tag.split("}")[-1] in ("strDescrErr", "strDescr"):
                                    v = (c.text or "").strip()
                                    if v:
                                        desc.add(v)
                desc_cache[ck] = desc
            hit = len(errs & desc)
            if hit > best_hit:
                best_n, best_hit = n, hit
        if best_n and best_hit >= 3 and best_hit >= len(errs) * 0.8:
            prev = out.get(cat)
            if prev and prev != best_n:
                notes.append("%s 类两份明细分别指向第 %d/%d 套，取后者" % (cat, prev, best_n))
            out[cat] = best_n
            notes.append("%s=%d(%d/%d 条命中)" % (cat, best_n, best_hit, len(errs)))
    return out, "；".join(notes) or "评分明细无有效线索"


def detect_exam(root, temp_dir, cand):
    """按题型识别套号，返回 ({题型: 套号}, 说明)。

    软件可能抽「跨题型组合卷」：Word/Excel/PPT/基本操作/上网邮件分别来自不同套。
    旧版把类别投票压成单一数字会写错套答案，这里改为按类别各取最优套号；
    MSI 网站素材在多套间完全复用而平票时，用评分明细反查消歧。
    """
    source = temp_dir if temp_dir and os.path.isdir(temp_dir) else cand
    if not source or not os.path.isdir(source):
        return None, "找不到素材目录"
    cur = walk_files(source)
    per_cat = defaultdict(Counter)
    hits = defaultdict(list)
    res = os.path.join(root, "Resour")
    try:
        res_entries = os.listdir(res)
    except OSError as e:
        # 题库目录突然不可读（盘符掉线 / 权限变化）时给出可读的失败原因，而不是抛异常
        return None, "无法读取题库素材目录 %s: %s" % (res, e)
    for d in res_entries:
        m = re.fullmatch(r"(MS[WEBPI])(\d{3})Que", d, re.I)
        if not m:
            continue
        cat, num = m.group(1).upper(), int(m.group(2))
        q = walk_files(os.path.join(res, d))
        same = sum(1 for rel, (_r, _p, _s, h) in q.items()
                   if rel in cur and cur[rel][3] == h and cur[rel][2] == _s)
        if same:
            per_cat[cat][num] += same
            hits[num].append("%s:%d" % (d, same))
    fresh_after = None
    try:
        fresh_after = os.path.getmtime(temp_dir if temp_dir and os.path.isdir(temp_dir)
                                      else source)
    except OSError:
        pass
    err_map, err_note = detect_from_errors(root, fresh_after)
    if not per_cat and not err_map:
        return None, "素材与题库 Que 目录无哈希匹配（可能已改过或卷子未初始化），且无评分明细线索"
    mapping, warns = {}, []
    for cat in EXAM_CATS:
        counter = per_cat.get(cat)
        if counter:
            best = max(counter.values())
            tied = sorted(n for n, v in counter.items() if v == best)
            if len(tied) > 1:
                pick = err_map.get(cat)
                if pick in tied:
                    mapping[cat] = pick
                    warns.append("%s 类素材在第 %s 套间复用，依评分明细取第 %d 套"
                                 % (cat, "/".join(map(str, tied)), pick))
                else:
                    mapping[cat] = tied[0]
                    warns.append("%s 类素材在第 %s 套间复用，暂取第 %d 套（建议 --exam-map 指定）"
                                 % (cat, "/".join(map(str, tied)), tied[0]))
            else:
                mapping[cat] = tied[0]
        # 评分明细只用于填补哈希缺失的类别、以及平票消歧；素材哈希是干净的
        # Temp 副本算出来的，比可能过期的明细更可信，冲突时不覆盖。
        if cat in err_map and cat not in mapping:
            mapping[cat] = err_map[cat]
        elif cat in err_map and mapping.get(cat) != err_map[cat]:
            warns.append("%s 类评分明细第 %d 套与素材哈希第 %d 套冲突，以素材哈希为准"
                         % (cat, err_map[cat], mapping[cat]))
    if not mapping:
        return None, "各题型均无可用套号线索；请用 --exam N 或 --exam-map 指定"
    fallback = Counter(mapping.values()).most_common(1)[0][0]
    for cat in EXAM_CATS:
        if cat not in mapping:
            mapping[cat] = fallback
            warns.append("%s 无独立线索，沿用第 %d 套" % (cat, fallback))
    hit_desc = ", ".join(x for n in sorted(set(mapping.values())) for x in hits.get(n, []))
    why = "素材 %s；按题型套号 %s；哈希命中 %s" % (
        source, " ".join("%s=%d" % (k, mapping[k]) for k in EXAM_CATS),
        hit_desc or "(无)")
    if err_map or "已忽略" in err_note:
        why += "；评分明细: " + err_note
    if warns:
        why += "；⚠ " + "；".join(warns)
    return mapping, why


# --------------------------------------------------------------------------- #
# 1. Word / Excel / PPT 成品答案
# --------------------------------------------------------------------------- #
def apply_doc_answers(root, exam, cand, dry, skip_cats=None):
    log("\n[1] 字处理 / 电子表格 / 演示文稿：写入标准答案文件")
    skip_cats = skip_cats or set()
    total = 0
    for cat in ("MSW", "MSE", "MSP"):
        if cat in skip_cats:
            log("  - %s：按题型/控分方案跳过（不写入答案）" % CAT_NAME[cat])
            continue
        n = exam_of(exam, cat)
        ans = os.path.join(root, "Resour", "%s%03dAns" % (cat, n))
        if not os.path.isdir(ans):
            log("  - %s：本卷无此题库目录，跳过" % CAT_NAME[cat])
            continue
        files = walk_files(ans)
        if not files:
            log("  - %s：答案目录为空，跳过" % CAT_NAME[cat])
            continue
        log("  %s <- %s%03dAns (%d 个文件)" % (CAT_NAME[cat], cat, n, len(files)))
        for rel, src, _sz, _h in files.values():
            dst = os.path.join(cand, rel)
            safe_copy(src, dst, dry)
            total += 1
    return total


# --------------------------------------------------------------------------- #
# 2. 基本操作题
# --------------------------------------------------------------------------- #
def apply_base(root, exam, cand, sps, dry, skip_idx=None, skip_all=False):
    log("\n[2] 基本操作题：按 ABase 评分点执行文件操作")
    pts = sps.get("base", [])
    skip_idx = set(skip_idx or ())
    if not pts:
        log("  - 本卷无基本操作题（新版真题已取消），跳过")
        return 0
    if skip_all:
        log("  - 基本操作题：按题型选择跳过（不执行任何文件操作）")
        return 0
    done = 0
    # 控分跳过的基本操作：先记录涉及路径的原状，全部对齐后还原，避免被答案树
    # 对齐（复制 Ans 文件 / 清理 Que 多余文件）把跳过的得分点又“补”回来。
    # 修复 N8：若同一条路径也被未跳过的评分点操作过，还原会把它覆盖回去（非跳过
    # 项反而失分）。这里先统计未跳过项涉及的全部路径，还原时跳过这些路径。
    snaps = []
    touched = set()
    if skip_idx:
        for i, sp in enumerate(pts):
            if i in skip_idx:
                continue
            for key in ("strOld", "strNow"):
                raw = sp.get(key, "")
                if raw:
                    touched.add(os.path.normcase(rel_to_cand(raw, cand)))
    if skip_idx and not dry:
        for i, sp in enumerate(pts):
            if i not in skip_idx:
                continue
            for key in ("strOld", "strNow"):
                raw = sp.get(key, "")
                if not raw:
                    continue
                p = rel_to_cand(raw, cand)
                # 路径退化为考生目录本身（畸形 strOld/strNow）时绝不快照整个目录
                if os.path.normcase(p) == os.path.normcase(cand):
                    log("    ~ [控分] 评分点路径无效，跳过还原: %s" % raw)
                    continue
                if os.path.normcase(p) in touched:
                    log("    ~ [控分] %s 同时被其它评分点使用，跳过还原以免覆盖正常作答"
                        % os.path.relpath(p, cand))
                    continue
                if not any(os.path.normcase(p) == os.path.normcase(x) for x, _s in snaps):
                    snaps.append((p, capture_path(p)))

    def yes(v):
        return v.strip().startswith("是")

    for i, sp in enumerate(pts):
        if i in skip_idx:
            log("    ~ [控分] 跳过 %s：%s" % (field(sp, "strKey"),
                                             (field(sp, "strDescrErr") or "")[:50]))
            continue
        key = field(sp, "strKey")
        old = rel_to_cand(sp.get("strOld", ""), cand)
        now = rel_to_cand(sp.get("strNow", ""), cand)
        desc = field(sp, "strDescrErr")
        try:
            if key == "Base_Fuz":                       # 复制文件或文件夹
                if os.path.isdir(old):
                    if not dry:
                        os.makedirs(os.path.dirname(now), exist_ok=True)
                        if os.path.exists(now):
                            shutil.rmtree(now, ignore_errors=True)
                        shutil.copytree(old, now)
                    log("    + 复制目录 %s -> %s" % (os.path.relpath(old, cand), os.path.relpath(now, cand)))
                elif os.path.isfile(old):
                    safe_copy(old, now, dry)
                else:
                    log("    ~ 源不存在（可能已完成）: %s" % os.path.relpath(old, cand))
                done += 1
            elif key in ("Base_Yid", "Base_Chongmm"):   # 移动 / 重命名
                if os.path.exists(old):
                    if not dry:
                        os.makedirs(os.path.dirname(now), exist_ok=True)
                        if os.path.exists(now):
                            os.remove(now) if os.path.isfile(now) else shutil.rmtree(now)
                        shutil.move(old, now)
                    log("    + %s %s -> %s" % ("移动/改名" if key == "Base_Yid" else "重命名",
                                               os.path.relpath(old, cand), os.path.relpath(now, cand)))
                else:
                    log("    ~ 源不存在（可能已完成）: %s" % os.path.relpath(old, cand))
                done += 1
            elif key == "Base_Xinj":                    # 新建文件夹
                if not dry:
                    os.makedirs(now, exist_ok=True)
                log("    + 新建文件夹 %s" % os.path.relpath(now, cand))
                done += 1
            elif key == "Base_Shancwj":                 # 删除文件或文件夹
                if os.path.isdir(old):
                    if not dry:
                        win_attr(old, readonly=False, hidden=False)
                        shutil.rmtree(old, ignore_errors=True)
                    log("    - 删除目录 %s" % os.path.relpath(old, cand))
                elif os.path.isfile(old):
                    if not dry:
                        win_attr(old, readonly=False, hidden=False)
                        os.remove(old)
                    log("    - 删除文件 %s" % os.path.relpath(old, cand))
                else:
                    log("    ~ 已不存在: %s" % os.path.relpath(old, cand))
                done += 1
            elif key == "Base_Shezsx":                  # 只读 / 隐藏 / 存档
                r, h = field(sp, "strNew1"), field(sp, "strNew2")
                a = field(sp, "strNew3")
                if not dry and os.path.exists(now):
                    win_attr(now,
                             readonly=True if yes(r) else False,
                             hidden=True if yes(h) else (False if h else None),
                             archive=False if a.strip().startswith("否") else
                                     (True if a.strip().startswith("是") else None))
                log("    * 属性 %s 只读=%s 隐藏=%s 存档=%s" %
                    (os.path.relpath(now, cand), r or "-", h or "-", a or "-"))
                done += 1
            elif key == "Base_Kuaijfs":                 # 创建快捷方式
                make_shortcut(old, now, dry)
                done += 1
            else:
                log("    ! 未实现的指令 %s：%s" % (key, desc[:60]))
        except Exception as e:
            log("    ! %s 执行失败: %s" % (key, e))

    # 兜底：用 MSBxxxAns 对齐文件树（覆盖指令未覆盖到的细节）
    nb = exam_of(exam, "MSB")
    ans = os.path.join(root, "Resour", "MSB%03dAns" % nb)
    que = os.path.join(root, "Resour", "MSB%03dQue" % nb)
    if os.path.isdir(ans):
        af = walk_files(ans)
        log("  对齐标准答案树 %s (%d 个文件)" % (os.path.basename(ans), len(af)))
        for rel, src, _sz, _h in af.values():
            safe_copy(src, os.path.join(cand, rel), dry)
        if os.path.isdir(que):
            qf, akeys = walk_files(que), set(af.keys())
            for rel, _src, _sz, _h in qf.values():
                if rel.lower() not in akeys:
                    p = os.path.join(cand, rel)
                    if os.path.isfile(p):
                        if not dry:
                            win_attr(p, readonly=False, hidden=False)
                            os.remove(p)
                        log("    - 清理（答案树中不存在）%s" % rel)
    # 对齐后重新落实属性（复制会清掉只读位）；控分跳过的那条不再落实
    if not dry:
        for i, sp in enumerate(pts):
            if i in skip_idx:
                continue
            if field(sp, "strKey") == "Base_Shezsx":
                now = rel_to_cand(sp.get("strNow", ""), cand)
                r, h, a = field(sp, "strNew1"), field(sp, "strNew2"), field(sp, "strNew3")
                if os.path.exists(now):
                    win_attr(now, readonly=True if yes(r) else False,
                             hidden=True if yes(h) else (False if h else None),
                             archive=False if a.strip().startswith("否") else
                                     (True if a.strip().startswith("是") else None))
    if skip_idx:
        if dry:
            log("    [预览] 控分跳过的 %d 条基本操作将在对齐后还原为原状" % len(skip_idx))
        elif snaps:
            for p, s in reversed(snaps):
                try:
                    restore_path(p, s)
                except Exception as e:
                    fail("控分还原 %s 失败: %s" % (os.path.relpath(p, cand), e))
            log("    ~ [控分] 已将 %d 条跳过的基本操作还原为原状" % len(skip_idx))
    return done


def make_shortcut(target, lnk, dry):
    """Base_Kuaijfs：创建 .lnk（用 PowerShell 的 WScript.Shell，用户终端可用）。

    修复 N5：原实现把路径用单引号转义后拼进命令字符串，虽对单引号本身安全，但路径
    来自题库 XML（与 N1 同源），一旦 XML 被改动就可能注入额外 PowerShell 语句。
    改为把三个路径放进子进程环境变量，脚本正文固定不变、只读 $env:，彻底消除拼接。
    """
    if os.path.exists(lnk):
        return
    if dry:
        log("    + 创建快捷方式 %s -> %s" % (os.path.basename(lnk), target))
        return
    ps = ('$s=(New-Object -ComObject WScript.Shell).CreateShortcut($env:NCRE_LNK);'
          '$s.TargetPath=$env:NCRE_TGT;$s.WorkingDirectory=$env:NCRE_WD;$s.Save()')
    env = dict(os.environ)
    env.update({"NCRE_LNK": lnk, "NCRE_TGT": target,
                "NCRE_WD": os.path.dirname(target)})
    try:
        subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
                       check=True, capture_output=True, timeout=20, env=env)
        log("    + 创建快捷方式 %s" % os.path.basename(lnk))
    except Exception as e:
        log("    ! 快捷方式创建失败（该评分点 2 分需手动创建）: %s" % e)


# --------------------------------------------------------------------------- #
# 3. 上网题
# --------------------------------------------------------------------------- #
def make_min_docx(path, text, dry):
    """不依赖 python-docx，手写最小 OOXML docx。"""
    if dry:
        log("    [预览] 生成 %s，内容: %s" % (os.path.basename(path), text[:70]))
        return
    os.makedirs(os.path.dirname(path), exist_ok=True)
    esc = (text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
          '</Types>')
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
            '</Relationships>')
    doc = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
           '<w:body><w:p><w:r><w:t xml:space="preserve">%s</w:t></w:r></w:p>'
           '<w:sectPr/></w:body></w:document>' % esc)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", rels)
        z.writestr("word/document.xml", doc)


def _website_dirs(root, exam, cand):
    """上网题素材网页可能出现的目录：考生文件夹 WEBSITE、题库 MSIxxQue 及其 WEBSITE。"""
    ni = exam_of(exam, "MSI")
    return [os.path.join(cand, "WEBSITE"),
            os.path.join(root, "Resour", "MSI%03dQue" % ni, "WEBSITE"),
            os.path.join(root, "Resour", "MSI%03dQue" % ni)]


def _extract_page_text(path):
    """把本地 html 转成纯文本（去脚本/样式/标签、还原实体、压缩空白）。"""
    try:
        with open(path, "rb") as f:
            raw = f.read()
    except OSError:
        return ""
    text = ""
    for enc in ("utf-8", "gbk"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if not text:
        text = raw.decode("gbk", "replace")
    text = re.sub(r"(?is)<(script|style|head)[^>]*>.*?</\1>", " ", text)
    text = re.sub(r"(?is)<br\s*/?>", " ", text)
    text = re.sub(r"(?s)<[^>]+>", " ", text)
    text = html.unescape(text)
    return re.sub(r"\s+", " ", text).strip()


def _find_page_text(root, exam, cand, keywords):
    """按关键字定位题目所指的网页，返回 (正文, 网页路径)。

    修复 N4：评分点只给出 strNew2/strNew3 两个关键字，旧实现直接把关键字拼成文件
    内容，若判分比对的是整段正文就会失分。这里在素材网页里找同时包含最多关键字的
    那一页，取它的纯文本作为保存内容；找不到时由调用方回退为拼关键字。
    """
    keys = [k for k in keywords if k]
    if not keys:
        return None, None
    best = None
    seen = set()
    for d in _website_dirs(root, exam, cand):
        if not os.path.isdir(d):
            continue
        for _rel, p, _sz, _h in walk_files(d).values():
            if not p.lower().endswith((".html", ".htm")):
                continue
            key = os.path.normcase(os.path.abspath(p))
            if key in seen:
                continue
            seen.add(key)
            t = _extract_page_text(p)
            if not t:
                continue
            hits = sum(1 for k in keys if k in t)
            if hits and (best is None or hits > best[0]):
                best = (hits, t, p)
    if not best:
        return None, None
    return best[1], best[2]


def collect_images(root, exam, cand):
    """收集可用作'保存网页图片'的素材图，返回 (按字节数索引, 按文件名索引)。

    修复 N3：原实现只按字节数索引，评分点没给期望字节数时只能瞎取池中第一张。
    增加文件名索引后，可以按题目要求的文件名（如 LIBAI.jpg）精确取图。
    """
    by_size = defaultdict(list)
    by_name = defaultdict(list)
    seen = set()
    for d in _website_dirs(root, exam, cand):
        if not os.path.isdir(d):
            continue
        for _rel, p, sz, _h in walk_files(d).values():
            key = os.path.normcase(os.path.abspath(p))
            if key not in seen and p.lower().endswith(IMAGE_EXT):
                seen.add(key)
                by_size[sz].append(p)
                by_name[os.path.basename(p).lower()].append(p)
    return by_size, by_name


def apply_internet(root, exam, cand, sps, dry, browse, txt_encoding, skip_keys=None, skip_all=False):
    log("\n[3] 上网题：生成要求保存的网页内容 / 图片")
    pts = sps.get("internet", [])
    if not pts:
        log("  - 本卷无上网题，跳过")
        return 0
    if skip_all:
        log("  - 上网题：按题型选择跳过（不生成任何文件）")
        return 0
    skip_keys = skip_keys or set()
    if skip_keys:
        kept = []
        for sp in pts:
            if field(sp, "strPoint") != "WebPage_Brows" and _inet_key(sp) in skip_keys:
                log("    ~ [控分] 跳过保存 %s（%s 分）" %
                    (os.path.basename(_inet_key(sp)), field(sp, "strfen", "0")))
                continue
            kept.append(sp)
        pts = kept
    by_size, by_name = collect_images(root, exam, cand)
    # 目标名 -> 期望大小
    pics = defaultdict(lambda: {"size": None, "keys": []})
    texts = defaultdict(list)
    for sp in pts:
        p = field(sp, "strPoint")
        n1, n2, n3 = field(sp, "strNew1"), field(sp, "strNew2"), field(sp, "strNew3")
        if p in ("WebPage_SaveCotePic", "WebPage_SaveContentPic", "WebPage_SaveFileSize") or (
                p == "WebPage_SaveContent" and n1.lower().endswith(IMAGE_EXT)):
            # 目标是图片的一律走"按文件名/大小匹配素材图"，绝不生成文本覆盖图片
            if n1.startswith("\\"):
                pics[n1]["keys"].append(p)
                # 同一目标文件有多个评分点时以第一个非空期望字节数为准，避免反复覆盖
                if n2.isdigit() and pics[n1]["size"] is None:
                    pics[n1]["size"] = int(n2)
        elif p == "WebPage_SaveContent":
            for v in (n2, n3):
                if v and not v.isdigit() and not v.startswith("\\") and "/" not in v:
                    texts[n1].append(v)
        elif p == "WebPage_Brows" and browse:
            url = re.sub(r"(?i)^https?://localhost", "http://127.0.0.1", n1)
            try:
                import urllib.request
                urllib.request.urlopen(url, timeout=2).read(4096)
                log("    * 已访问 %s（留下浏览记录）" % url)
            except Exception as e:
                log("    ~ 无法访问 %s：%s（软件未启动模拟考场时正常）" % (url, e))
    done = 0
    for name, info in pics.items():
        dst = rel_to_cand(name, cand)
        size, src = info["size"], None

        def _sz(p):
            try:
                return os.path.getsize(p)
            except OSError:
                return -1

        # 修复 N3：优先按题目要求的文件名取图（如 \LIBAI.jpg -> images\libai.jpg），
        # 不再在没有字节数提示时盲取素材池第一张。文件名一致时若字节数不同，
        # 内容仍是对的，只提示大小类评分点可能失分。
        same_name = by_name.get(os.path.basename(name.replace("/", "\\")).lower()) or []
        if same_name:
            exact = [p for p in same_name if size and _sz(p) == size]
            src = exact[0] if exact else same_name[0]
            if size and _sz(src) != size:
                log("    ~ 同名素材 %s 为 %d 字节，与期望 %d 字节不符（内容正确，大小类评分点可能失分）"
                    % (os.path.basename(src), _sz(src), size))
        elif size and size in by_size:
            src = by_size[size][0]
        elif size and by_size:
            nearest = min(by_size, key=lambda s: abs(s - size))
            src = by_size[nearest][0]
            log("    ~ 无 %d 字节的精确素材，改用最接近的 %d 字节（该文件大小类评分点可能失分）"
                % (size, nearest))
        elif by_size:
            src = next(iter(by_size.values()))[0]
            log("    ! 既无同名素材也无期望字节数，暂取素材池中一张 %s（可能不是题目要求的图片）"
                % os.path.basename(src))
        if src:
            if not dry and os.path.exists(dst):
                win_attr(dst, readonly=False, hidden=False)
            safe_copy(src, dst, dry, "(期望 %s 字节, 实取 %d)" % (size or "?", _sz(src)))
        else:
            log("    ! 找不到可用图片素材: %s" % name)
        done += 1
    for name, keys in texts.items():
        dst = rel_to_cand(name, cand)
        uniq = list(dict.fromkeys(keys))
        text = "，".join(uniq)
        # 修复 N4：优先保存题目所指网页的正文（含全部关键字），而不是只拼关键字。
        page_text, page_path = _find_page_text(root, exam, cand, uniq)
        if page_text:
            text = page_text
            log("    * 正文取自网页 %s（包含全部 %d 个关键字）"
                % (os.path.basename(page_path), len(uniq)))
        elif uniq:
            log("    ~ 未找到含关键字的素材网页，退化为仅写关键字（换卷时可能失分）")
        ext = os.path.splitext(dst)[1].lower()
        if dry:
            log("    [预览] 生成 %s，内容: %s" % (os.path.basename(dst), text[:100]))
        else:
            if ext == ".docx":
                make_min_docx(dst, text, dry)
            else:
                os.makedirs(os.path.dirname(dst), exist_ok=True)
                body = ("<html><body>%s</body></html>" % text) if ext in (".htm", ".html") else text
                try:
                    data = body.encode(txt_encoding)
                except (UnicodeEncodeError, LookupError):
                    data = body.encode("utf-8-sig")
                with open(dst, "wb") as f:
                    f.write(data)
            log("    + %s 内容: %s (编码 %s)" % (os.path.basename(dst), text[:100], txt_encoding))
        done += 1
    rest = [sp for sp in pts if field(sp, "strPoint") == "WebPage_Brows"]
    if rest:
        log("  * WebPage_Brows（浏览页面）共 %s 分：需在软件里点【启动 IE】打开一次题目网址，"
            "或软件开着时加 --browse" % sum(float(field(sp, "strfen", "0") or 0) for sp in rest))
    return done


# --------------------------------------------------------------------------- #
# 4. 邮件题
# --------------------------------------------------------------------------- #
def find_attachment(root, exam, cand, name):
    for d in (os.path.join(root, "Res"),
              os.path.join(root, "Resour", "MSI%03dQue" % exam_of(exam, "MSI")),
              os.path.join(root, "Resour", "MSB%03dAns" % exam_of(exam, "MSB")),
              cand):
        if not os.path.isdir(d):
            continue
        for _rel, p, _sz, _h in walk_files(d).values():
            if os.path.basename(p).lower() == name.lower():
                return p
    return None


def apply_outlook(root, exam, cand, sps, dry, skip_all=False):
    log("\n[4] 邮件题：落地要求保存 / 插入的附件")
    pts = sps.get("outlook", [])
    if not pts:
        log("  - 本卷无邮件题，跳过")
        return 0, []
    if skip_all:
        log("  - 邮件题：按题型选择跳过（不复制任何附件）")
        return 0, []
    done, todo = 0, []
    for sp in pts:
        p = field(sp, "strPoint")
        n2, n3 = field(sp, "strNew2"), field(sp, "strNew3")
        name = n3 if p == "RecepEmail_DownAnnex" else (n2 if p == "RecepEmail_InstAnnex" else "")
        if name:
            name = os.path.basename(name.replace("\\", "/"))
            src = find_attachment(root, exam, cand, name)
            dst = os.path.join(cand, name)
            if src and os.path.abspath(src) != os.path.abspath(dst):
                safe_copy(src, dst, dry, "(附件素材)")
            elif not os.path.exists(dst):
                if dry:
                    log("    [预览] 生成占位附件 %s" % name)
                else:
                    with open(dst, "wb") as f:
                        f.write(b"")
                    log("    + 生成占位附件 %s（题库里无同名素材）" % name)
            else:
                log("    ~ 附件已存在 %s" % name)
            done += 1
            if p == "RecepEmail_InstAnnex":
                # 附件文件已就位，但"作为附件发送"由仿真 Outlook 状态判定，计入未覆盖项
                todo.append(sp)
        else:
            todo.append(sp)
    score = sum(float(field(sp, "strfen", "0") or 0) for sp in todo)
    if todo:
        log("  * 以下 %d 项（合计 %g 分）由软件内「仿真 Outlook」状态判定，纯文件脚本无法伪造：" %
            (len(todo), score))
        for sp in todo:
            tag = "（附件文件已就位，仍需发送）" if field(sp, "strPoint") == "RecepEmail_InstAnnex" else ""
            log("      - %s %s" % (field(sp, "strDescrErr")[:90], tag))
    return done, todo


# --------------------------------------------------------------------------- #
# 报告
# --------------------------------------------------------------------------- #
# ============================================================================
# 选择题自动作答（只读题库 + 模拟鼠标点选考试软件的选择题窗口）
# ============================================================================
CHOICE_FULL = 20.0
_U = None
_UT = None
_WNDENUMPROC = None


def _choice_norm(s):
    return re.sub(r"\s+", "", s or "")


def _choice_core(s):
    return re.sub(r"[\W_]+", "", s or "", flags=re.UNICODE)


def _choice_opt(s):
    s = _choice_norm(s)
    return re.sub(r"^[A-Da-d][）)．.、:：]\s*", "", s)


def load_choice_bank(root):
    """只读扫描 UserData\\ChooseFile\\*.xml，建立选择题答案表。

    返回 (bank, by_title, alt)：
      bank[(规范化题干, (A,B,C,D 选项))] = 'A'..'D'
      alt[...] 用去掉标点后的题干/选项再建一份索引，容错全半角标点差异
      by_title[题干] = {'A'..'D'}，仅在题干唯一对应一个答案时用于兜底
    """
    base = os.path.join(root, "UserData", "ChooseFile")
    bank, by_title, alt = {}, defaultdict(set), {}
    if not os.path.isdir(base):
        return bank, by_title, alt
    rx = re.compile(r"<ChooseQuestion>(.*?)</ChooseQuestion>", re.S)
    for fn in sorted(os.listdir(base)):
        if not fn.lower().endswith(".xml"):
            continue
        try:
            with open(os.path.join(base, fn), "rb") as f:
                s = f.read().decode("utf-8", "ignore")
        except Exception:
            continue
        for q in rx.findall(s):
            def _tag(name, q=q):
                m = re.search(r"<%s>(.*?)</%s>" % (name, name), q, re.S)
                return m.group(1) if m else ""

            c = _tag("Correct_option").strip()
            if not c:
                continue
            try:
                ans = chr(int(c))
            except ValueError:
                continue
            if ans not in "ABCD":
                continue
            title = _choice_norm(_tag("QuestionTitle"))
            if not title:
                continue
            opts = tuple(_choice_opt(_tag(k + "_Option")) for k in "ABCD")
            bank[(title, opts)] = ans
            by_title[title].add(ans)
            akey = (_choice_core(title), tuple(_choice_core(x) for x in opts))
            if akey not in alt:
                alt[akey] = ans
            elif alt[akey] != ans:
                alt[akey] = None
    return bank, by_title, alt


def _choice_lookup(bank, by_title, alt, title, opts):
    t = _choice_norm(title)
    ot = tuple(opts)
    if all(ot):
        ans = bank.get((t, ot))
        if ans:
            return ans, ""
        ans = alt.get((_choice_core(t), tuple(_choice_core(x) for x in ot)))
        if ans:
            return ans, "去标点匹配"
    cand = by_title.get(t)
    if cand and len(cand) == 1:
        return next(iter(cand)), "仅题干匹配"
    return None, ""


def _init_win():
    global _U, _UT, _WNDENUMPROC
    if _U is not None:
        return _U
    if os.name != "nt":
        return None
    import ctypes.wintypes as wt
    u = ctypes.windll.user32
    try:
        u.SetProcessDPIAware()
    except Exception:
        pass
    _WNDENUMPROC = ctypes.WINFUNCTYPE(wt.BOOL, wt.HWND, wt.LPARAM)
    u.EnumWindows.argtypes = [_WNDENUMPROC, wt.LPARAM]
    u.EnumWindows.restype = wt.BOOL
    u.EnumChildWindows.argtypes = [wt.HWND, _WNDENUMPROC, wt.LPARAM]
    u.EnumChildWindows.restype = wt.BOOL
    u.SendMessageW.argtypes = [wt.HWND, wt.UINT, wt.WPARAM, wt.LPARAM]
    u.SendMessageW.restype = ctypes.c_ssize_t
    u.GetWindowRect.argtypes = [wt.HWND, ctypes.POINTER(wt.RECT)]
    u.GetWindowRect.restype = wt.BOOL
    u.GetClassNameW.argtypes = [wt.HWND, wt.LPWSTR, ctypes.c_int]
    u.GetClassNameW.restype = ctypes.c_int
    u.GetWindowTextW.argtypes = [wt.HWND, wt.LPWSTR, ctypes.c_int]
    u.GetWindowTextW.restype = ctypes.c_int
    u.GetWindowTextLengthW.argtypes = [wt.HWND]
    u.GetWindowTextLengthW.restype = ctypes.c_int
    u.IsWindowVisible.argtypes = [wt.HWND]
    u.IsWindowVisible.restype = wt.BOOL
    u.IsWindow.argtypes = [wt.HWND]
    u.IsWindow.restype = wt.BOOL
    u.SetForegroundWindow.argtypes = [wt.HWND]
    u.SetForegroundWindow.restype = wt.BOOL
    u.SetWindowPos.argtypes = [wt.HWND, wt.HWND, ctypes.c_int, ctypes.c_int,
                               ctypes.c_int, ctypes.c_int, wt.UINT]
    u.SetWindowPos.restype = wt.BOOL
    u.SetCursorPos.argtypes = [ctypes.c_int, ctypes.c_int]
    u.SetCursorPos.restype = wt.BOOL
    u.mouse_event.argtypes = [wt.DWORD, wt.DWORD, wt.DWORD, wt.DWORD, ctypes.c_size_t]
    u.mouse_event.restype = None
    _U = u
    _UT = wt
    return u


def _win_children(h):
    u = _init_win()
    out = []

    def _cb(k, l):
        out.append(k)
        return True

    cb = _WNDENUMPROC(_cb)
    u.EnumChildWindows(h, cb, 0)
    return out


def _top_windows():
    u = _init_win()
    out = []

    def _cb(h, l):
        if u.IsWindowVisible(h):
            out.append(h)
        return True

    cb = _WNDENUMPROC(_cb)
    u.EnumWindows(cb, 0)
    return out


def _wclass(h):
    buf = ctypes.create_unicode_buffer(256)
    _U.GetClassNameW(h, buf, 256)
    return buf.value


def _wtitle(h):
    n = _U.GetWindowTextLengthW(h)
    buf = ctypes.create_unicode_buffer(max(n + 2, 8))
    _U.GetWindowTextW(h, buf, len(buf))
    return buf.value


def _wtext(h):
    n = int(_U.SendMessageW(h, 0x000E, 0, 0))
    if n <= 0:
        n = 256
    n = min(max(n + 2, 64), 65536)
    buf = ctypes.create_unicode_buffer(n)
    _U.SendMessageW(h, 0x000D, n, ctypes.addressof(buf))
    return buf.value


def _wrect(h):
    r = _UT.RECT()
    _U.GetWindowRect(h, ctypes.byref(r))
    return r.left, r.top, r.right - r.left, r.bottom - r.top


def _is_visible(h):
    return bool(h) and bool(_U.IsWindowVisible(h))


def _click_xy(x, y):
    _U.SetCursorPos(int(x), int(y))
    time.sleep(0.08)
    _U.mouse_event(0x0002, 0, 0, 0, 0)
    time.sleep(0.05)
    _U.mouse_event(0x0004, 0, 0, 0, 0)


def _click_hwnd(h):
    l, t, w, hh = _wrect(h)
    if w <= 0 or hh <= 0:
        return False
    _click_xy(l + w // 2, t + hh // 2)
    return True


def _force_front(h):
    try:
        # HWND_TOPMOST 就是 (HWND)-1；ctypes 会把 -1 转成对应位宽的无符号值（修复 N7：
        # 原来用位运算手算，正确但难读）
        top = ctypes.c_void_p(-1)
        _U.SetWindowPos(h, top, 0, 0, 0, 0, 0x0001 | 0x0002 | 0x0040)
    except Exception:
        pass
    try:
        _U.SetForegroundWindow(h)
    except Exception:
        pass
    time.sleep(0.12)


def _find_choice_window():
    u = _init_win()
    if not u:
        return None
    for h in _top_windows():
        try:
            for k in _win_children(h):
                if "BUTTON" in _wclass(k) and _wtext(k).strip() == "结束选择题":
                    return h
        except Exception:
            continue
    return None


def _find_dialog(sub):
    for h in _top_windows():
        try:
            if sub in _wtitle(h):
                return h
        except Exception:
            continue
    return None


def _read_choice_view(win):
    kids = _win_children(win)
    wl, wt0, ww, wh = _wrect(win)
    qnum, title = None, ""
    opts, buttons = {}, {}
    for k in kids:
        cls = _wclass(k)
        txt = _wtext(k)
        if "RichEdit" in cls and not title:
            l, t, w, h = _wrect(k)
            if w > 150 and h < 160 and txt.strip():
                title = txt.strip()
        if "BUTTON" in cls:
            t2 = txt.strip()
            if t2 in ("上一题", "下一题", "结束选择题", "确定", "取消"):
                buttons.setdefault(t2, k)
            m = re.match(r"^([A-Da-d])\s*[）)．.、:：]", t2)
            if m:
                opts[m.group(1).upper()] = (_choice_opt(t2), k)
        elif "STATIC" in cls and qnum is None:
            t2 = txt.strip()
            if t2.isdigit() and 1 <= int(t2) <= 30:
                l, t, w, h = _wrect(k)
                if l < wl + ww * 0.12 and wt0 + wh * 0.05 < t < wt0 + wh * 0.35:
                    qnum = int(t2)
    return {"qnum": qnum, "title": title, "opts": opts,
            "buttons": buttons, "kids": kids}


def _read_choice_dialog(dlg):
    info = {"unans": None, "total": None, "buttons": {}, "kids": None}
    kids = _win_children(dlg)
    info["kids"] = kids
    for k in kids:
        cls = _wclass(k)
        txt = _wtext(k).strip()
        if "BUTTON" in cls and txt in ("确定", "取消"):
            info["buttons"][txt] = k
        m = re.search(r"共有\s*(\d+)\s*题未作答", txt)
        if m:
            info["unans"] = int(m.group(1))
        m2 = re.search(r"总题量[：:\s]*\[?\s*(\d+)", txt)
        if m2:
            info["total"] = int(m2.group(1))
    return info


def _wait_dialog(timeout):
    t0 = time.time()
    while time.time() - t0 < timeout:
        dlg = _find_dialog("作答进度")
        if dlg:
            return dlg
        time.sleep(0.15)
    return None


def _answer_pass(win, bank, by_title, alt, limit, log):
    """从第 1 题顺序点选到第 limit 题；每题选项连点两次防漏点。"""
    _force_front(win)
    view = _read_choice_view(win)
    for _ in range(35):
        if view["qnum"] == 1:
            break
        btn = view["buttons"].get("上一题")
        if not btn:
            break
        old = view["qnum"]
        _click_hwnd(btn)
        t0 = time.time()
        while time.time() - t0 < 1.2:
            time.sleep(0.12)
            view = _read_choice_view(win)
            if view["qnum"] != old:
                break
    if view["qnum"] != 1:
        log("  提示: 未能回到第 1 题（当前题号 %s），从当前题继续。" % view["qnum"])
    answered, unknown = 0, []
    stuck = 0
    while True:
        if STOP_EVENT.is_set():
            log("  已停止，本轮已作答 %d 题，不再继续点选。" % answered)
            break
        view = _read_choice_view(win)
        q = view["qnum"]
        if q is None:
            stuck += 1
            if stuck > 15:
                log("  第 %d 题读不到题号，停止本轮。" % (answered + 1))
                break
            time.sleep(0.15)
            continue
        if q > limit:
            break
        ans, why = _choice_lookup(bank, by_title, alt, view["title"],
                                  [view["opts"].get(L, ("", None))[0] for L in "ABCD"])
        if ans and ans in view["opts"]:
            h = view["opts"][ans][1]
            _click_hwnd(h)
            time.sleep(0.32)
            _click_hwnd(h)
            time.sleep(0.28)
            answered += 1
            log("  第 %02d 题 -> %s%s" % (q, ans, "（%s）" % why if why else ""))
        else:
            unknown.append(q)
            log("  第 %02d 题 -> 未在题库匹配到唯一答案，保持原样：%s"
                % (q, view["title"][:38]))
        if q >= limit:
            break
        nxt = view["buttons"].get("下一题")
        if not nxt:
            break
        old = q
        _click_hwnd(nxt)
        moved = False
        t0 = time.time()
        while time.time() - t0 < 1.6:
            time.sleep(0.15)
            if _read_choice_view(win)["qnum"] != old:
                moved = True
                break
        if not moved:
            _click_hwnd(nxt)
            time.sleep(0.45)
    return {"answered": answered, "unknown": unknown}


def _solve_choice(win, bank, by_title, alt, limit, log):
    """作答、结束选择题并在应答进度框确认；漏点会自动重试最多 3 轮。"""
    total_q = 20
    last = {"ok": False, "answered": 0, "unans": None, "rounds": 0}
    for attempt in range(1, 4):
        if STOP_EVENT.is_set():
            log("  已收到停止请求，中断选择题自动作答（可回到软件手动完成或重新运行）。")
            last["cancelled"] = True
            last["reason"] = "用户停止"
            return last
        if limit > 0:
            log("选择题自动点选：第 %d 轮（计划作答前 %d 题，其余留空）..." % (attempt, limit))
            st = _answer_pass(win, bank, by_title, alt, limit, log)
        else:
            st = {"answered": 0, "unknown": []}
        if STOP_EVENT.is_set():
            last["answered"] = st.get("answered", 0)
            last["cancelled"] = True
            last["reason"] = "用户停止"
            log("  已收到停止请求，不再点「结束选择题」，交回人工处理。")
            return last
        last["rounds"] = attempt
        last["answered"] = st["answered"]
        _force_front(win)
        view = _read_choice_view(win)
        end = view["buttons"].get("结束选择题")
        if not end:
            log("  找不到「结束选择题」按钮，停止选择题自动作答。")
            return last
        _click_hwnd(end)
        dlg = _wait_dialog(4.0)
        if not dlg:
            if not _is_visible(win):
                log("选择题作答完成（窗口已关闭）：本轮点选 %d 题。" % st["answered"])
                last.update({"ok": True, "answered": st["answered"], "unans": 0})
                return last
            time.sleep(0.6)
            dlg = _wait_dialog(1.0)
            if not dlg:
                log("  点击「结束选择题」后未出现确认框，窗口仍存在，请人工检查。")
                return last
        _force_front(dlg)
        info = _read_choice_dialog(dlg)
        n = info["unans"]
        if n is None:
            n = 0
        tq = info["total"] or total_q
        expect_blank = max(0, tq - limit)
        log("  作答进度确认框：共 %d 题，未作答 %d 题（应留空 %d 题）" % (tq, n, expect_blank))
        if n <= expect_blank:
            actu = max(0, tq - n)
            mismatch = None
            if actu != limit:
                # 卷面上原本已有更多作答（例如上一轮答过 20 题、这轮计划 19 题）：
                # 脚本只能补点、不能清除已选项，实际分数会高于控分计划，必须显式告警。
                mismatch = ("卷面已作答 %d 题，与计划 %d 题不符（多答 %d 题），"
                            "预计总分可能偏高，需人工处理" % (actu, limit, actu - limit))
                log("  警告: %s" % mismatch)
            btn = info["buttons"].get("确定")
            if btn:
                _click_hwnd(btn)
            time.sleep(0.6)
            for _ in range(25):
                if not _is_visible(win) and not _is_visible(dlg):
                    break
                time.sleep(0.2)
            ok = not _is_visible(win)
            log("选择题自动作答完成：实际已作答 %d/%d 题，未作答 %d 题（预计选择题 %d 分）。"
                % (actu, tq, n, actu))
            last.update({"ok": ok, "answered": actu, "unans": n})
            if mismatch:
                last["mismatch"] = mismatch
            return last
        if attempt < 3:
            log("  本轮有 %d 题点击未生效（多于应留空），点「取消」重试..." % (n - expect_blank))
            btn = info["buttons"].get("取消")
            if btn:
                _click_hwnd(btn)
            time.sleep(0.45)
            for _ in range(15):
                if not _is_visible(dlg):
                    break
                time.sleep(0.15)
            continue
        log("  重试 3 轮后仍有 %d 题未作答（多于应留空），按当前状态确认结束。" % n)
        btn = info["buttons"].get("确定")
        if btn:
            _click_hwnd(btn)
        time.sleep(0.6)
        for _ in range(25):
            if not _is_visible(win) and not _is_visible(dlg):
                break
            time.sleep(0.2)
        ok = not _is_visible(win)
        actu = max(0, tq - n)
        mismatch = ("计划作答 %d 题，实际仅作答 %d 题（少 %d 题），预计总分可能偏低，需人工处理"
                    % (limit, actu, limit - actu))
        log("  警告: %s" % mismatch)
        last.update({"ok": ok, "answered": actu, "unans": n, "mismatch": mismatch})
        return last
    return last


def watch_choice(root, limit=20, timeout=0, log=log):
    """等待考试软件打开选择题窗口并自动点选前 limit 题。"""
    u = _init_win()
    if not u:
        log("选择题自动作答仅支持 Windows。")
        return {"ok": False, "reason": "非 Windows"}
    limit = max(0, min(20, int(limit)))
    bank, by_title, alt = load_choice_bank(root)
    if not bank:
        log("未找到选择题题库（%s\\UserData\\ChooseFile\\*.xml 为空），无法自动作答选择题。"
            % root)
        return {"ok": False, "reason": "无选择题库"}
    log("选择题题库: 只读加载 %d 条，按题干+选项匹配答案" % len(bank))
    if timeout and timeout > 0:
        log("等待进入「选择题」作答界面（最多等 %d 秒，Ctrl+C 可取消）..." % timeout)
    else:
        log("等待进入「选择题」作答界面（不限时，Ctrl+C 可取消等待）...")
    log("  请在考试软件里依次点击：选择题 -> 开始答题；脚本会自动点选并结束选择题。")
    t0 = time.time()
    win = None
    while True:
        if STOP_EVENT.is_set():
            log("已取消等待选择题作答窗口，未作答选择题。")
            return {"ok": False, "cancelled": True, "reason": "用户停止"}
        win = _find_choice_window()
        if win:
            break
        if timeout and timeout > 0 and time.time() - t0 > timeout:
            log("等待超时：%d 秒内未发现选择题作答窗口，选择题未作答。" % timeout)
            return {"ok": False, "reason": "timeout"}
        time.sleep(0.3)
    log("发现选择题作答窗口，开始自动点选（计划作答 %d/20 题）..." % limit)
    if STOP_EVENT.is_set():
        log("已收到停止请求，不做选择题点选。")
        return {"ok": False, "cancelled": True, "reason": "用户停止"}
    try:
        res = _solve_choice(win, bank, by_title, alt, limit, log)
    except Exception as e:
        log("选择题自动作答出错: %s" % e)
        return {"ok": False, "reason": str(e)}
    # 兜底：只要点了「停止」且未完成，就统一按取消处理（rc=130），不是失败
    if STOP_EVENT.is_set() and not res.get("ok"):
        res = dict(res)
        res.setdefault("cancelled", True)
        res.setdefault("reason", "用户停止")
    return res


def report(root, exam, cand, sps, todo_outlook, dry, plan=None):
    """末尾汇总。分值口径随题型选择变化：勾选部分题型时只统计所选题型，
    避免仍打印整卷参考值而与「预计总分」自相矛盾；题型选择行由上方日志统一打印。
    """
    sel = set(plan["types"]) if plan else set(TYPE_ORDER)
    restricted = bool(plan and plan.get("excluded_types"))
    scope = "（所选题型）" if restricted else "（整卷）"

    def fen(sp):
        return float(field(sp, "strfen", "0") or 0)

    def doc_type(sp):
        # 与 build_score_units 相同的文件名前缀判定，保证分项口径一致
        fn = sp.get("_file", "")
        for pref, key in (("AWord", "word"), ("AExcel", "excel"), ("APPT", "ppt")):
            if fn.startswith(pref):
                return key
        return ""

    docs = sum(fen(sp) for sp in sps.get("doc", []) if doc_type(sp) in sel)
    base = sum(fen(sp) for sp in sps.get("base", [])) if "base" in sel else 0.0
    inet = sum(fen(sp) for sp in sps.get("internet", [])) if "internet" in sel else 0.0
    out = sum(fen(sp) for sp in sps.get("outlook", [])) if "outlook" in sel else 0.0
    missing = sum(fen(sp) for sp in todo_outlook) if "outlook" in sel else 0.0
    brows = (sum(fen(sp) for sp in sps.get("internet", [])
                 if field(sp, "strPoint") == "WebPage_Brows")
             if "internet" in sel else 0.0)
    total = docs + base + inet + out
    log("\n" + "=" * 66)
    log("卷号: %s   考生文件夹: %s" % (exam_desc(exam), cand))
    log("评分点分值%s: Word/Excel/PPT %g + 基本操作 %g + 上网 %g + 邮件 %g = %g 分（%s）"
        % (scope, docs, base, inet, out, total,
           "选择题 20 分另计" if "choice" in sel else "选择题本次未作答"))
    log("文件级可得分上限%s: 约 %g 分；软件内状态项: 浏览网页 %g 分、收发邮件/通讯簿 %g 分"
        % (scope, total - missing - brows, brows, missing))
    if restricted:
        log("  以上仅统计所选题型；当前卷整卷合计与控分基线见上方「题型/控分方案」日志。")
    if plan:
        if plan.get("target") is None:
            log("预计: 操作题 %g 分%s -> 预计总分 %g 分"
                % (plan["predicted"],
                   (" + 选择题 %g 分" % plan["choice"]) if plan.get("choice_enabled") else "",
                   plan["total_predicted"]))
        elif plan.get("choice_enabled"):
            log("控分: 目标总分 %g 分；选择题作答 %d/20 题（%g 分），操作题放弃 %g 分（%s）"
                % (plan["target"], plan["choice"], plan["choice"], plan["drop"],
                   "；".join(u["label"] for u in plan["skipped"]) or "无"))
            log("  -> 预计操作题 %g 分 + 选择题 %g 分 = 预计总分 %g 分"
                % (plan["predicted"], plan["choice"], plan["total_predicted"]))
        else:
            if plan["skipped"]:
                log("控分: 目标操作题 %g 分，已主动放弃 %g 分（%s）-> 预计操作题得分 %g 分"
                    % (plan["target"], plan["drop"],
                       "；".join(u["label"] for u in plan["skipped"]), plan["predicted"]))
            else:
                log("控分: 目标操作题 %g 分，未放弃任何得分点 -> 预计操作题得分 %g 分"
                    % (plan["target"], plan["predicted"]))
        if plan["note"]:
            log("控分说明: %s" % plan["note"])
    if plan and not plan.get("choice_enabled"):
        log("选择题: 本次未勾选，不监听、不点选。")
    else:
        log("选择题: 只读扫描 UserData\\ChooseFile\\*.xml 建答案表；题库文件与 PracticeInfo.xml 不修改。")
    if dry:
        log("*** 预览模式：以上动作均未执行（也不会监听/点选选择题） ***")
    log("=" * 66)


def main(argv=None):
    del FAILURES[:]
    ap = argparse.ArgumentParser(description="NCRE 一级 MS Office 模拟考场离线答题脚本")
    ap.add_argument("--root", help="软件安装目录，默认从桌面快捷方式/ %s 推断" % DEFAULT_ROOT)
    ap.add_argument("--wexam", help="WEXAM 根目录，默认 %s" % DEFAULT_WEXAM)
    ap.add_argument("--candidate", help="考生文件夹，默认 WEXAM\\15300001")
    ap.add_argument("--exam", type=int, help="指定卷号 1..72（所有题型统一；默认自动识别）")
    ap.add_argument("--exam-map",
                    help='按题型指定套号，如 "W=68,E=66,P=69,B=9,N=4"（W=Word E=Excel P=PPT '
                         'B=基本操作 N=上网/邮件；可只给部分，其余自动识别）')
    ap.add_argument("--target-score", type=float, metavar="S",
                    help="控分：目标整卷总分（0..100，含选择题 20 分）。脚本自动决定选择题作答几题，"
                         "并故意放弃部分操作题得分单元（整题型/单条基本操作/单条上网题保存），"
                         "使预计总分不超过 S 且尽量接近 S")
    ap.add_argument("--dry-run", action="store_true", help="只预览，不写文件")
    ap.add_argument("--no-backup", action="store_true",
                    help="覆盖前不备份原文件（基本操作题的删除/移动/改名将无法回滚）")
    ap.add_argument("--browse", action="store_true", help="尝试访问 localhost 页面以留下浏览记录")
    ap.add_argument("--txt-encoding", choices=["gbk", "utf-8", "utf-8-sig"], default="gbk",
                    help="上网题保存的 txt/html 编码（默认 gbk；判分不匹配时试 utf-8-sig）")
    ap.add_argument("--no-choice", action="store_true",
                    help="不自动作答选择题（只写操作题文件，不等待/不点选选择题窗口）")
    ap.add_argument("--choice-only", action="store_true",
                    help="只等待并自动点选选择题，不写操作题文件、不做备份")
    ap.add_argument("--choice-timeout", type=int, default=0, metavar="SEC",
                    help="等待选择题作答窗口出现的超时秒数（默认 0=一直等，Ctrl+C 可取消）")
    ap.add_argument("--discover", action="store_true",
                    help="只打印自动探测到的盘符/题库/考生目录，不执行任何答题动作")
    ap.add_argument("--answer-types", "--types", dest="answer_types", metavar="LIST", default=None,
                    help="只作答这些题型，逗号分隔：choice(选择题),word(字处理),excel(电子表格),"
                         "ppt(演示文稿),base(基本操作),internet(上网),outlook(邮件)；"
                         "也可用中文名或 all；默认全部作答")
    a = ap.parse_args(argv)
    if a.no_choice and a.choice_only:
        log("参数冲突：--no-choice（不点选选择题）与 --choice-only（只点选选择题）不能同时使用。")
        return 2
    try:
        types = parse_answer_types(a.answer_types)
    except ValueError as e:
        log("--answer-types 错误: %s" % e)
        return 2
    if a.no_choice:
        types.discard("choice")
    if a.choice_only:
        types = set(TYPE_ORDER)
    if not a.choice_only and not types:
        log("至少要选择一种要作答的题型（--answer-types 为空，且 --no-choice 后没有操作题）。")
        return 2
    if a.exam is not None and not (1 <= a.exam <= 72):
        log("--exam 需在 1..72 之间（题库只有 72 套评分点目录）。")
        return 2
    if a.target_score is not None and not (0 <= a.target_score <= 100):
        if "choice" not in types:
            log("--target-score 需在 0..100 之间（未选选择题时为操作题部分）。")
        else:
            log("--target-score 需在 0..100 之间（整卷总分，含选择题 20 分）。")
        return 2
    user_map = {}
    if a.exam_map:
        try:
            user_map = parse_exam_map(a.exam_map)
        except (ValueError, TypeError) as e:
            log("--exam-map 格式错误: %s" % e)
            return 2
        if not user_map:
            log("--exam-map 未解析出任何题型套号。")
            return 2

    if a.discover:
        r = a.root or find_root(None)
        w = a.wexam or discover_wexam(r)
        c = a.candidate
        if not c and w:
            c, _t = find_candidate(r or "", None, w)
        log("自动探测结果：")
        log("  可用盘符  : %s" % (", ".join(available_drives()) or "(无)"))
        log("  可移动盘  : %s" % (", ".join(d for d in available_drives()
                                          if drive_type(d) == 2) or "(无)"))
        log("  快捷方式  : %s" % (parse_lnk_target(LNK_PATH) or "(未找到)"))
        log("  软件目录  : %s %s" % (r or "(未找到)", "[题库有效]" if r and _valid_root(r) else ""))
        log("  WEXAM目录 : %s" % (w or "(未找到)"))
        log("  考生目录  : %s" % (c or "(未找到)"))
        log("未执行任何答题动作。")
        return 0

    root = find_root(a.root)
    if not root or not _valid_root(root):
        log("找不到有效题库目录。请用 --root 指定软件安装目录（需含 Resour 与 XmlScorePoint，且 Resour 下有 MSW/MSE/MSP/MSB/MSI+三位编号+Que 目录）。")
        return 2
    if a.choice_only:
        log("仅作答选择题模式（不写操作题文件、不做备份）。")
        if a.target_score is not None:
            log("提示: 仅选择题模式固定作答 20 题，--target-score 不生效；"
                "如需控分请用常规模式并勾选选择题。")
        if a.answer_types is not None:
            log("提示: 仅选择题模式下 --answer-types 不生效（固定只作答选择题）。")
        if a.dry_run:
            bank_n, _bt, _alt = load_choice_bank(root)
            log("软件目录: %s" % root)
            log("选择题题库: 只读加载 %d 条；预览模式不监听、不点选。" % len(bank_n))
            return 0 if bank_n else 1
        res = watch_choice(root, 20, a.choice_timeout)
        if res.get("cancelled"):
            log("已停止选择题监听。")
            return 130
        if res.get("mismatch"):
            log("⚠ 选择题作答与计划不一致: %s" % res["mismatch"])
            log("  交卷后得分可能偏离预期，需人工处理。")
        if res.get("ok") and not res.get("mismatch"):
            return 0
        log("选择题未完成: %s" % (res.get("reason") or res.get("mismatch") or "unknown"))
        return 1
    cand, temp = find_candidate(root, a.candidate, a.wexam)
    if not cand or not os.path.isdir(cand):
        log("找不到考生文件夹。请用 --candidate 指定考生文件夹绝对路径")
        return 2
    log("软件目录: %s" % root)
    log("考生目录: %s" % cand)
    log("素材副本: %s" % (temp or "(无，用考生目录识别)"))

    if a.exam:
        exam, why = a.exam, "命令行指定"
    else:
        exam, why = detect_exam(root, temp, cand)
    if not exam:
        log("无法识别卷号：%s。可加 --exam N / --exam-map 手动指定。" % why)
        return 3
    if user_map:
        base = (dict.fromkeys(EXAM_CATS, exam) if not isinstance(exam, dict)
                else dict(exam))
        base.update(user_map)
        exam = base
        why += "；--exam-map 覆盖 %s" % " ".join("%s=%d" % (k, v)
                                                for k, v in sorted(user_map.items()))
    log("识别卷号: %s  (%s)" % (exam_desc(exam), why))
    sps = read_score_points(root, exam)
    if not sps:
        log("警告: 按 %s 找不到任何评分点 XML，仍会按题库编号写答案文件。"
            % exam_desc(exam))

    plan = plan_score_control(sps, a.target_score, choice_enabled=("choice" in types), types=types)
    if a.target_score is not None and not sps:
        log("控分: 当前卷找不到评分点 XML，无法按分值规划，已忽略 --target-score。")
    if sps:
        log_score_plan(plan)
    elif types != set(TYPE_ORDER):
        log("题型选择: 只作答 %s；不作答 %s"
            % (types_desc(types), types_desc(set(TYPE_ORDER) - types)))
    skip = plan["skip"]
    doc_skip = set(skip["doc"])
    for t, cat in (("word", "MSW"), ("excel", "MSE"), ("ppt", "MSP")):
        if t not in types:
            doc_skip.add(cat)
    skip_base_all = "base" not in types
    skip_inet_all = "internet" not in types
    skip_outlook_all = "outlook" not in types

    need_backup = bool(types & FILE_TYPES)
    backup = None
    if need_backup and not (a.dry_run or a.no_backup):
        backup = make_backup(cand, False)
    if backup:
        log("覆盖前备份: %s" % backup)
    elif need_backup and not a.dry_run and not a.no_backup:
        log("\n已中止：没有生成可回滚的备份，未对考生文件夹做任何修改。")
        log("请先排除上面的备份失败原因（常见于文件被 Word/考试软件占用或磁盘空间不足）。")
        log("若确认不需要回滚，可加 --no-backup 重跑——此时基本操作题的删除/移动/改名将无法恢复。")
        return 5
    elif not need_backup and not a.dry_run:
        log("备份: 本次只作答选择题，无文件写入，按需跳过全量备份。")

    try:
        apply_doc_answers(root, exam, cand, a.dry_run, doc_skip)
        apply_base(root, exam, cand, sps, a.dry_run, skip["base"], skip_all=skip_base_all)
        apply_internet(root, exam, cand, sps, a.dry_run, a.browse, a.txt_encoding,
                       skip["inet"], skip_all=skip_inet_all)
        _done, todo = apply_outlook(root, exam, cand, sps, a.dry_run, skip_all=skip_outlook_all)
        report(root, exam, cand, sps, todo, a.dry_run, plan)
        do_choice = "choice" in types
        if a.dry_run or not do_choice:
            if a.dry_run:
                log("预览模式：不监听、不点选选择题。")
            else:
                log("已选择不作答选择题：不监听、不点选。")
        else:
            limit = plan["choice"] if plan.get("choice_enabled") else 20
            if limit <= 0:
                log("方案要求选择题不作答（0 题）：不监听、不点选选择题。")
            else:
                log("")
                log("-" * 66)
                res = watch_choice(root, limit, a.choice_timeout)
                if res.get("cancelled"):
                    log("已停止选择题监听（之后可用 --choice-only 只补做选择题）。")
                    return 130
                if res.get("mismatch"):
                    log("⚠ 选择题作答与控分计划不一致: %s" % res["mismatch"])
                    log("  预计总分会偏离所填目标；如需精确控分，请还原备份后重新开考或人工处理。")
                    FAILURES.append("选择题实际作答与控分计划不一致: %s" % res["mismatch"])
                if not res.get("ok"):
                    FAILURES.append("选择题自动作答未完成: %s" % (res.get("reason") or "未知原因"))
    except Exception as e:
        log("\n执行中断: %s" % e)
        return 4
    if FAILURES:
        log("\n⚠ 有 %d 项动作失败，相关评分点可能失分：" % len(FAILURES))
        for f in FAILURES:
            log("   - %s" % f)
        return 1
    return 0


# ============================================================================
# 简易图形界面（tkinter；便携 Python 已内置）
# ============================================================================
_GUI_MUTEX_HANDLE = None


def _gui_alert(msg, title="NCRE 离线答题面板"):
    """pythonw 入口没有控制台，用系统弹窗给用户可见的错误提示。"""
    try:
        ctypes.windll.user32.MessageBoxW(None, str(msg), str(title), 0x10)
    except Exception:
        pass
    try:
        log(msg)
    except Exception:
        pass


def _gui_single_instance():
    """命名互斥体：同一会话只允许一个答题面板，避免并发写同一考生目录 / 抢鼠标。

    CreateMutexW 返回 ERROR_ALREADY_EXISTS(183) 时说明已有面板在运行；互斥体句柄
    保存在模块级，窗口关闭前不会被 GC 回收，避免互斥体提前失效。
    """
    global _GUI_MUTEX_HANDLE
    if sys.platform != "win32":
        return True
    try:
        k32 = ctypes.WinDLL("kernel32", use_last_error=True)
        k32.CreateMutexW.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_wchar_p]
        k32.CreateMutexW.restype = ctypes.c_void_p
        h = k32.CreateMutexW(None, False, "Local\\NCRE_MS_ANSWER_GUI_PANEL")
        if not h:
            return True
        if ctypes.get_last_error() == 183:
            return False
        _GUI_MUTEX_HANDLE = h
        return True
    except Exception:
        return True


def _tk_env():
    """把 Tcl/Tk 库目录指到随包 _python38\\tcl（随包目录有效时优先，避免失效变量）。"""
    base = os.path.dirname(os.path.abspath(sys.executable))
    for var, sub, marker in (("TCL_LIBRARY", ("tcl", "tcl8.6"), "init.tcl"),
                             ("TK_LIBRARY", ("tcl", "tk8.6"), "tk.tcl")):
        p = os.path.join(base, *sub)
        if not (os.path.isdir(p) and os.path.isfile(os.path.join(p, marker))):
            continue
        cur = os.environ.get(var)
        if not cur or not os.path.isfile(os.path.join(cur, marker)):
            os.environ[var] = p


def run_gui():
    """简易界面：勾选要作答的题型 + 填最终需要的分数 + 预览/开始答题 + 实时日志。"""
    if not _gui_single_instance():
        _gui_alert("答题面板已经在运行，同一时间只允许打开一个窗口。\n"
                   "请切换到已打开的窗口操作；若确认没有窗口，请稍后重试或重启电脑。")
        return 2
    _tk_env()
    try:
        import tkinter as tk
        from tkinter import ttk, messagebox
        import queue
        import io
        import traceback
    except Exception as e:
        _gui_alert("无法启动图形界面（缺少 tkinter）：%s\n\n"
                   "请使用随包的 一键答题.bat（内置便携 Python 已含 tkinter），"
                   "或改用「命令行答题.bat」。" % e)
        return 2
    try:
        if sys.platform == "win32":
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass

    try:
        root = tk.Tk()
    except Exception as e:
        _gui_alert("图形界面初始化失败（Tcl/Tk 未能加载）：%s\n\n"
                   "常见原因：随包 tcl 目录缺失或被安全软件隔离、TCL_LIBRARY 指向失效路径。\n"
                   "请改用文件夹里的「命令行答题.bat」，或重新完整解压 U 盘版压缩包后重试。" % e)
        return 2
    root.title("NCRE 一级 MS Office 模拟考场 · 离线答题面板")
    try:
        sc = max(1.0, min(3.0, root.winfo_fpixels("1i") / 96.0))
    except Exception:
        sc = 1.0
    sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
    ww = min(int(860 * sc), int(sw * 0.95))
    wh = min(int(720 * sc), int(sh * 0.90))
    xx = max(0, (sw - ww) // 2)
    yy = max(0, (sh - wh) // 3)
    root.geometry("%dx%d+%d+%d" % (ww, wh, xx, yy))
    root.minsize(min(int(720 * sc), ww), min(int(600 * sc), wh))
    try:
        style = ttk.Style(root)
        if "vista" in style.theme_names():
            style.theme_use("vista")
    except Exception:
        pass
    try:
        import tkinter.font as tkfont
        fams = set(tkfont.families(root))
        fam = next((f for f in ("Microsoft YaHei UI", "Microsoft YaHei", "SimSun") if f in fams),
                   "Microsoft YaHei")
        for n in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
            try:
                tkfont.nametofont(n).configure(family=fam, size=10)
            except Exception:
                pass
    except Exception:
        fam = "SimSun"

    outer = ttk.Frame(root, padding=14)
    outer.pack(fill="both", expand=True)
    ttk.Label(outer, text="NCRE 一级 MS Office · 模拟考场离线答题",
              font=(fam, 14, "bold")).pack(anchor="w")
    ttk.Label(outer, foreground="#555",
              text="选择要作答的题型，可填写最终需要的分数；涉及文件写入时会自动全量备份"
                   "（只勾选选择题则不备份）。").pack(anchor="w", pady=(2, 10))

    # ① 题型选择
    lf1 = ttk.LabelFrame(outer, text=" ① 选择要作答的题型（不勾的题型整题不做） ", padding=(12, 8))
    lf1.pack(fill="x")
    lf1.columnconfigure(0, weight=1)
    lf1.columnconfigure(1, weight=1)
    var_map, chk_widgets = {}, []
    items = [("choice", "选择题（自动点选，20 分）"), ("base", "基本操作题（增删改移 / 属性）"),
             ("word", "字处理题（Word）"), ("internet", "上网题（保存网页 / 图片）"),
             ("excel", "电子表格题（Excel）"), ("outlook", "邮件题（保存附件）"),
             ("ppt", "演示文稿题（PPT）")]
    for i, (key, lab) in enumerate(items):
        v = tk.BooleanVar(value=True)
        var_map[key] = v
        c = ttk.Checkbutton(lf1, text=lab, variable=v)
        c.grid(row=i // 2, column=i % 2, sticky="w", padx=(0, 20), pady=3)
        chk_widgets.append(c)
    mini = ttk.Frame(lf1)
    mini.grid(row=3, column=1, sticky="w", pady=3)
    b_all = ttk.Button(mini, text="全选", width=7,
                       command=lambda: [v.set(True) for v in var_map.values()])
    b_none = ttk.Button(mini, text="全不选", width=7,
                        command=lambda: [v.set(False) for v in var_map.values()])
    b_all.pack(side="left", padx=(0, 6))
    b_none.pack(side="left")

    # ② 目标分数
    lf2 = ttk.LabelFrame(outer, text=" ② 最终需要的分数 ", padding=(12, 8))
    lf2.pack(fill="x", pady=(10, 0))
    row2 = ttk.Frame(lf2)
    row2.pack(fill="x")
    ttk.Label(row2, text="目标总分（0–100，含选择题 20 分）：").pack(side="left")
    target_var = tk.StringVar()
    ent = ttk.Entry(row2, textvariable=target_var, width=8, font=(fam, 11))
    ent.pack(side="left", padx=(4, 4))
    ttk.Label(row2, text="分").pack(side="left")
    ttk.Label(row2, text="留空 = 不控分，按所选题型尽量拿满", foreground="#0a6").pack(side="left", padx=(16, 0))
    hint = ttk.Label(lf2, foreground="#555", wraplength=770, justify="left",
                     text="填写后：先按勾选的题型算出文件级可得分上限；若超过目标，会在已勾选题型内部再放弃部分评分点，"
                          "使预计总分不超过所填分数并尽量贴近（选中的选择题会只作答前 N 题，其余留空）。")
    hint.pack(anchor="w", pady=(6, 0))

    def _wrap(e):
        try:
            hint.configure(wraplength=max(300, e.width - 24))
        except Exception:
            pass
    lf2.bind("<Configure>", _wrap)

    # 按钮行
    rowb = ttk.Frame(outer)
    rowb.pack(fill="x", pady=(12, 0))
    status_var = tk.StringVar(value="就绪")
    status_label = ttk.Label(rowb, textvariable=status_var, foreground="#0a6")
    btn_preview = ttk.Button(rowb, text="预览方案（不改动）")
    btn_start = ttk.Button(rowb, text="开始答题")
    btn_stop = ttk.Button(rowb, text="停止", state="disabled", width=8)
    btn_exit = ttk.Button(rowb, text="退出", width=8)
    btn_preview.pack(side="left")
    ttk.Frame(rowb, width=8).pack(side="left")
    btn_start.pack(side="left")
    ttk.Frame(rowb, width=8).pack(side="left")
    btn_stop.pack(side="left")
    ttk.Frame(rowb, width=8).pack(side="left")
    btn_exit.pack(side="left")
    status_label.pack(side="right")

    # 日志区
    lf3 = ttk.LabelFrame(outer, text=" 运行日志 ", padding=(8, 6))
    lf3.pack(fill="both", expand=True, pady=(10, 0))
    txt = tk.Text(lf3, height=15, wrap="word", state="disabled", font=(fam, 9),
                  relief="solid", borderwidth=1)
    sb = ttk.Scrollbar(lf3, orient="vertical", command=txt.yview)
    txt.configure(yscrollcommand=sb.set)
    txt.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")

    def append_log(line):
        txt.configure(state="normal")
        txt.insert("end", str(line) + "\n")
        try:
            txt.see("end")
        except Exception:
            pass
        txt.configure(state="disabled")

    append_log("使用步骤：")
    append_log("  1) 勾选要作答的题型；2) 需要控分就填写目标总分（留空 = 尽量拿满）；")
    append_log("  3) 先点「预览方案（不改动）」查看题型 / 分值与控分方案；4) 确认后点「开始答题」。")
    append_log("  勾选「选择题」时：写入操作题后脚本会等待，请在考试软件中点「选择题 → 开始答题」，脚本自动点选。")

    q = queue.Queue()
    state = {"busy": False}

    class _Writer(io.TextIOBase):
        def __init__(self, q):
            self.q = q
            self.buf = ""

        def write(self, s):
            if not s:
                return 0
            self.buf += s
            while "\n" in self.buf:
                line, self.buf = self.buf.split("\n", 1)
                self.q.put(("log", line))
            return len(s)

        def flush(self):
            if self.buf:
                self.q.put(("log", self.buf))
                self.buf = ""

    def work(argv):
        w = _Writer(q)
        old_out, old_err = sys.stdout, sys.stderr
        sys.stdout = w
        sys.stderr = w
        rc = 1
        try:
            try:
                rc = main(argv)
                if rc is None:
                    rc = 0
            except SystemExit as e:
                rc = e.code if isinstance(e.code, int) else (0 if e.code is None else 2)
            except BaseException:
                for ln in traceback.format_exc().splitlines():
                    q.put(("log", ln))
                rc = 4
        finally:
            try:
                w.flush()
            except Exception:
                pass
            sys.stdout, sys.stderr = old_out, old_err
        q.put(("done", int(rc)))

    RC_TEXT = {
        0: ("完成", "#0a6"),
        1: ("完成，但有项目失败（见日志）", "#c60"),
        2: ("参数或路径错误（见日志）", "#c00"),
        3: ("无法识别卷号（见日志）", "#c00"),
        4: ("执行中断（见日志）", "#c00"),
        5: ("备份失败，未改动考生文件夹（见日志）", "#c00"),
        130: ("已停止 / 已取消", "#c60"),
    }

    def set_busy(busy):
        state["busy"] = busy
        st = "disabled" if busy else "normal"
        for w in chk_widgets + [b_all, b_none]:
            w.configure(state=st)
        ent.configure(state=st)
        btn_preview.configure(state=st)
        btn_start.configure(state=st)
        btn_stop.configure(state="normal" if busy else "disabled")
        if busy:
            status_var.set("运行中…（过程见下方日志）")
            status_label.configure(foreground="#06c")

    def on_done(rc):
        set_busy(False)
        text, color = RC_TEXT.get(rc, ("结束（退出码 %d）" % rc, "#555"))
        status_var.set(text)
        status_label.configure(foreground=color)
        append_log("")
        append_log("—— %s（退出码 %d）——" % (text, rc))

    def on_stop():
        if not state["busy"]:
            return
        STOP_EVENT.set()
        status_var.set("正在停止…")
        status_label.configure(foreground="#c60")
        append_log("[提示] 已请求停止：等待选择题窗口会立即停止；若正在自动点选，会在当前题结束后停止。")

    def on_exit():
        if state["busy"]:
            messagebox.showinfo("任务进行中", "答题任务仍在运行。\n请先点【停止】，等状态回到「就绪」后再关闭窗口。",
                                parent=root)
            return
        root.destroy()

    def on_start(dry):
        if state["busy"]:
            return
        sel = [k for k in TYPE_ORDER if var_map[k].get()]
        if not sel:
            messagebox.showwarning("请选择题型", "至少勾选一种要作答的题型。", parent=root)
            return
        raw = target_var.get().strip().replace("分", "").strip()
        argv = ["--answer-types", ",".join(sel)]
        if raw:
            try:
                v = float(raw.replace("，", ".").replace(",", "."))
            except ValueError:
                messagebox.showerror("分数格式不正确", "目标总分请填写 0–100 之间的数字；不控分请留空。", parent=root)
                return
            if not (0 <= v <= 100):
                messagebox.showerror("分数超出范围", "目标总分需在 0–100 之间；不控分请留空。", parent=root)
                return
            argv += ["--target-score", ("%g" % v)]
        if dry:
            argv.append("--dry-run")
        else:
            if set(sel) & FILE_TYPES:
                msg = "将按所选题型修改考生文件夹（修改前自动全量备份）。"
            else:
                msg = "本次只作答选择题，不写操作题文件、无需全量备份。"
            if "choice" in sel:
                msg += ("\n\n写入操作题后脚本会等待选择题界面：请在考试软件里点「选择题 → 开始答题」，"
                        "脚本会自动点选（期间请勿动鼠标）。")
            msg += "\n\n确定开始吗？"
            if not messagebox.askokcancel("开始答题", msg, parent=root):
                return
        txt.configure(state="normal")
        txt.delete("1.0", "end")
        txt.configure(state="disabled")
        append_log("===== %s =====" % ("预览（不改动）" if dry else "开始答题"))
        append_log("作答题型: %s；目标: %s" % (types_desc(set(sel)),
                                              ("%s 分（不超过且尽量贴近）" % raw) if raw else "不控分（尽量拿满）"))
        append_log("")
        STOP_EVENT.clear()
        set_busy(True)
        threading.Thread(target=work, args=(argv,), daemon=True).start()

    btn_preview.configure(command=lambda: on_start(True))
    btn_start.configure(command=lambda: on_start(False))
    btn_stop.configure(command=on_stop)
    btn_exit.configure(command=on_exit)
    root.protocol("WM_DELETE_WINDOW", on_exit)

    def poll():
        try:
            while True:
                kind, payload = q.get_nowait()
                if kind == "log":
                    append_log(payload)
                elif kind == "done":
                    on_done(payload)
        except queue.Empty:
            pass
        root.after(70, poll)

    root.after(70, poll)
    try:
        root.mainloop()
    except Exception:
        return 2
    return 0


if __name__ == "__main__":
    try:
        if "--gui" in sys.argv[1:]:
            sys.exit(run_gui())
        sys.exit(main())
    except KeyboardInterrupt:
        log("\n已中断")
        sys.exit(130)
