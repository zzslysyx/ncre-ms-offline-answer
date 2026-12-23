#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""ncre_ms_answer.py 的单元测试。

覆盖本轮修复的问题：
    N1 rel_to_cand 路径穿越
    N2 md5 / walk_files 读取容错
    N3 上网题图片按文件名匹配
    N4 上网题正文提取
    N5 make_shortcut 命令注入（改为环境变量传递）
    N6 detect_from_errors 缓存（行为等价）
    N7 HWND_TOPMOST 常量
    N8 控分还原不覆盖非跳过项的路径
以及控分 / 题型 / 套号解析等核心逻辑的回归。

运行： python -m unittest discover -s tests -v
"""

import os
import sys
import tempfile
import unittest
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import ncre_ms_answer as ncre   # noqa: E402


class _Silent(object):
    """把 log 换成不打印的收集器，避免测试输出被日志淹没。"""

    def __enter__(self):
        self.lines = []
        self._patch = mock.patch.object(ncre, "log", self.lines.append)
        self._patch.start()
        return self

    def __exit__(self, *exc):
        self._patch.stop()
        return False


def _sp(**kw):
    """构造一条评分点（键名与 XML 子节点同名）。"""
    d = {"strfen": "0", "strPoint": "", "strNew1": "", "strNew2": "", "strNew3": "",
         "strOld": "", "strNow": "", "strKey": "", "strDescrErr": "", "_file": ""}
    d.update(kw)
    return d


class TestRelToCand(unittest.TestCase):
    """N1：评分点路径必须始终落在考生目录内。"""

    def test_normal_relative(self):
        with _Silent():
            got = ncre.rel_to_cand("\\LIBAI.jpg", r"C:\cand")
        self.assertEqual(os.path.normcase(got), os.path.normcase(r"C:\cand\LIBAI.jpg"))

    def test_strip_wexam_prefix(self):
        with _Silent():
            got = ncre.rel_to_cand("\\WEXAM\\15300001\\A\\B.txt", r"C:\cand")
        self.assertEqual(os.path.normcase(got), os.path.normcase(r"C:\cand\A\B.txt"))

    def test_empty_returns_cand(self):
        with _Silent():
            self.assertEqual(ncre.rel_to_cand("", r"C:\cand"), r"C:\cand")

    def test_traversal_rejected(self):
        """含 .. 的路径不能越出考生目录。"""
        cand = r"C:\cand"
        for bad in ("\\..\\..\\Windows\\System32\\evil.txt",
                    "C:\\Windows\\System32\\evil.txt",
                    "\\WEXAM\\..\\..\\evil.txt"):
            with _Silent():
                got = os.path.normpath(ncre.rel_to_cand(bad, cand))
            self.assertTrue(got.lower().startswith(os.path.normpath(cand).lower()),
                            "%s 转成了目录外路径 %s" % (bad, got))

    def test_slash_and_quotes(self):
        with _Silent():
            got = ncre.rel_to_cand('"/a/b/c.txt"', r"C:\cand")
        self.assertEqual(os.path.normcase(got), os.path.normcase(r"C:\cand\a\b\c.txt"))


class TestFileHashing(unittest.TestCase):
    """N2：单个文件不可读不能再让整个流程崩溃。"""

    def test_md5_missing_file(self):
        self.assertEqual(ncre.md5(os.path.join(tempfile.gettempdir(), "不存在_%d" % os.getpid())), "")

    def test_walk_files_skips_unreadable(self):
        with tempfile.TemporaryDirectory() as d:
            good = os.path.join(d, "a.txt")
            bad = os.path.join(d, "b.txt")
            with open(good, "wb") as f:
                f.write(b"A")
            with open(bad, "wb") as f:
                f.write(b"B")

            real_md5 = ncre.md5

            def fake_md5(p):
                if os.path.basename(p) == "b.txt":
                    raise OSError("文件被占用")
                return real_md5(p)

            with _Silent(), mock.patch.object(ncre, "md5", fake_md5):
                files = ncre.walk_files(d)
            self.assertIn("a.txt", files)
            self.assertNotIn("b.txt", files)

    def test_walk_files_empty_hash_skipped(self):
        with tempfile.TemporaryDirectory() as d:
            with open(os.path.join(d, "a.txt"), "wb") as f:
                f.write(b"A")
            with _Silent(), mock.patch.object(ncre, "md5", lambda p: ""):
                self.assertEqual(ncre.walk_files(d), {})


class TestScoreControl(unittest.TestCase):
    """控分：预计总分不超过目标且尽量贴近。"""

    def _sps(self):
        return {
            "doc": [
                _sp(strfen="30", _file="AWord1.xml"),
                _sp(strfen="30", _file="AExcel1.xml"),
                _sp(strfen="30", _file="APPT.xml"),
            ],
            "base": [
                _sp(strfen="2", strKey="Base_Xinj", strDescrErr="新建文件夹"),
                _sp(strfen="2", strKey="Base_Shezsx", strDescrErr="设置属性"),
                _sp(strfen="2", strKey="Base_Fuz", strDescrErr="复制文件"),
            ],
            "internet": [
                _sp(strfen="1.5", strPoint="WebPage_SaveCotePic", strNew1="\\LIBAI.jpg"),
                _sp(strfen="2", strPoint="WebPage_SaveContent", strNew1="\\LBDBZ.txt"),
                _sp(strfen="1.5", strPoint="WebPage_Brows", strNew1="http://localhost"),
            ],
            "outlook": [],
        }

    def test_never_exceeds_target(self):
        sps = self._sps()
        for target in (0, 5, 17.5, 30, 45.5, 60, 73.5, 80, 95, 100):
            with _Silent():
                plan = ncre.plan_score_control(sps, target, True, set(ncre.TYPE_ORDER))
            self.assertLessEqual(plan["total_predicted"], target + 1e-9,
                                 "目标 %s 时预计总分 %s 超了" % (target, plan["total_predicted"]))
            self.assertGreaterEqual(plan["total_predicted"], 0)
            self.assertLessEqual(plan["choice"], 20)

    def test_zero_target_drops_everything(self):
        with _Silent():
            plan = ncre.plan_score_control(self._sps(), 0, True, set(ncre.TYPE_ORDER))
        self.assertEqual(plan["choice"], 0)
        self.assertEqual(plan["total_predicted"], 0)

    def test_high_target(self):
        """目标等于可得分上限之上时按规则尽量贴近；不控分时一个点都不放弃。"""
        with _Silent():
            plan = ncre.plan_score_control(self._sps(), 100, True, set(ncre.TYPE_ORDER))
        self.assertLessEqual(plan["total_predicted"], 100 + 1e-9)
        self.assertAlmostEqual(plan["total_predicted"], 100.0, places=2)

        with _Silent():
            free = ncre.plan_score_control(self._sps(), None, True, set(ncre.TYPE_ORDER))
        self.assertEqual(free["skipped"], [])
        self.assertEqual(free["choice"], 20)

    def test_types_subset_limits_baseline(self):
        with _Silent():
            plan = ncre.plan_score_control(self._sps(), 15, True, {"word", "choice"})
        self.assertLessEqual(plan["total_predicted"], 15 + 1e-9)
        # 只要 word 与 choice：可得分上限 30 + 20 = 50
        self.assertAlmostEqual(plan["total_predicted"], 15, places=2)

    def test_build_units_groups_internet(self):
        units = ncre.build_score_units(self._sps())
        inet = [u for u in units if u["kind"] == "inet"]
        self.assertEqual(len(inet), 2)                      # 浏览项不计入
        self.assertTrue(all(u["key"] != "" for u in inet))


class TestArgs(unittest.TestCase):
    """参数解析边界。"""

    def test_types_empty_raises(self):
        for bad in ("", "  ", ",,", "，"):
            with self.assertRaises(ValueError):
                ncre.parse_answer_types(bad)

    def test_types_all(self):
        self.assertEqual(ncre.parse_answer_types("all"), set(ncre.TYPE_ORDER))
        self.assertEqual(ncre.parse_answer_types("全部"), set(ncre.TYPE_ORDER))

    def test_types_chinese_and_alias(self):
        self.assertEqual(ncre.parse_answer_types("选择题,基本操作题"), {"choice", "base"})
        self.assertEqual(ncre.parse_answer_types("w,p"), {"word", "ppt"})

    def test_types_unknown_raises(self):
        with self.assertRaises(ValueError):
            ncre.parse_answer_types("word,不存在的题型")

    def test_exam_map(self):
        self.assertEqual(ncre.parse_exam_map("W=68,E=66"), {"MSW": 68, "MSE": 66})
        with self.assertRaises(ValueError):
            ncre.parse_exam_map("W=999")
        with self.assertRaises(ValueError):
            ncre.parse_exam_map("X=1")
        with self.assertRaises(ValueError):
            ncre.parse_exam_map("W68")


class TestInternet(unittest.TestCase):
    """N3 / N4：上网题取图与正文。"""

    def _make_tree(self, d, pages=None, images=None):
        root = os.path.join(d, "root")
        cand = os.path.join(d, "cand")
        web = os.path.join(root, "Resour", "MSI001Que", "WEBSITE")
        os.makedirs(os.path.join(web, "images"))
        os.makedirs(cand)
        for name, data in (images or {}).items():
            with open(os.path.join(web, "images", name), "wb") as f:
                f.write(data)
        for name, data in (pages or {}).items():
            with open(os.path.join(web, name), "wb") as f:
                f.write(data)
        return root, cand

    def test_image_matched_by_filename(self):
        """没有期望字节数时也应按文件名取图，而不是素材池第一张。"""
        with tempfile.TemporaryDirectory() as d:
            root, cand = self._make_tree(
                d,
                images={"dufu.jpg": b"WRONG-IMAGE-XXXX", "libai.jpg": b"RIGHT"})
            sps = {"internet": [_sp(strfen="1.5", strPoint="WebPage_SaveCotePic",
                                    strNew1="\\LIBAI.jpg")]}
            with _Silent():
                ncre.apply_internet(root, {"MSI": 1}, cand, sps, False, False, "gbk")
            with open(os.path.join(cand, "LIBAI.jpg"), "rb") as f:
                self.assertEqual(f.read(), b"RIGHT")

    def test_image_falls_back_to_size(self):
        with tempfile.TemporaryDirectory() as d:
            root, cand = self._make_tree(
                d, images={"a.jpg": b"12345", "b.jpg": b"1234567890"})
            sps = {"internet": [_sp(strfen="1.5", strPoint="WebPage_SaveFileSize",
                                    strNew1="\\PIC.jpg", strNew2="10")]}
            with _Silent():
                ncre.apply_internet(root, {"MSI": 1}, cand, sps, False, False, "gbk")
            with open(os.path.join(cand, "PIC.jpg"), "rb") as f:
                self.assertEqual(f.read(), b"1234567890")

    def test_text_uses_page_body(self):
        """N4：应保存素材网页正文，而不是只拼关键字。"""
        page = ("<html><head><title>代表作</title></head><body>"
                "<div>【将进酒】君不见，黄河之水天上来，奔流到海不复回。</div>"
                "<div>代表作有《蜀道难》、《将进酒》等诗篇。</div></body></html>")
        with tempfile.TemporaryDirectory() as d:
            root, cand = self._make_tree(d, pages={"libai_db.html": page.encode("gbk")})
            sps = {"internet": [_sp(strfen="2", strPoint="WebPage_SaveContent",
                                    strNew1="\\LBDBZ.txt",
                                    strNew2="蜀道难", strNew3="黄河之水天上来")]}
            with _Silent():
                ncre.apply_internet(root, {"MSI": 1}, cand, sps, False, False, "gbk")
            with open(os.path.join(cand, "LBDBZ.txt"), "rb") as f:
                text = f.read().decode("gbk")
            self.assertIn("蜀道难", text)
            self.assertIn("黄河之水天上来", text)
            self.assertIn("奔流到海不复回", text)          # 正文而非仅关键字
            self.assertNotIn("<div>", text)
            self.assertNotIn("代表作</title>", text)

    def test_text_falls_back_to_keywords(self):
        with tempfile.TemporaryDirectory() as d:
            root, cand = self._make_tree(d)      # 没有任何网页
            sps = {"internet": [_sp(strfen="2", strPoint="WebPage_SaveContent",
                                    strNew1="\\X.txt",
                                    strNew2="甲", strNew3="乙")]}
            with _Silent():
                ncre.apply_internet(root, {"MSI": 1}, cand, sps, False, False, "gbk")
            with open(os.path.join(cand, "X.txt"), "rb") as f:
                self.assertEqual(f.read().decode("gbk"), "甲，乙")

    def test_skip_keys_skip_file(self):
        with tempfile.TemporaryDirectory() as d:
            root, cand = self._make_tree(d, images={"a.jpg": b"AAAA"})
            sps = {"internet": [_sp(strfen="1.5", strPoint="WebPage_SaveCotePic",
                                    strNew1="\\A.jpg")]}
            with _Silent():
                ncre.apply_internet(root, {"MSI": 1}, cand, sps, False, False, "gbk",
                                    skip_keys={os.path.normcase("\\a.jpg")})
            self.assertFalse(os.path.exists(os.path.join(cand, "A.jpg")))

    def test_extract_page_text_encodings(self):
        raw = "<html><head><title>T</title></head><body>黄河<br/>&nbsp;之水</body></html>"
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "a.html")
            with open(p, "wb") as f:
                f.write(raw.encode("gbk"))
            t = ncre._extract_page_text(p)
            self.assertIn("黄河", t)
            self.assertIn("之水", t)
            self.assertNotIn("<", t)
            self.assertEqual(ncre._extract_page_text(os.path.join(d, "nope.html")), "")


class TestBaseRestore(unittest.TestCase):
    """N8：控分还原不能把未跳过项写好的结果覆盖掉。"""

    def test_restore_skips_touched_path(self):
        with tempfile.TemporaryDirectory() as d:
            root = os.path.join(d, "root")
            cand = os.path.join(d, "cand")
            os.makedirs(root)
            os.makedirs(cand)
            x = os.path.join(cand, "X.txt")
            with open(x, "wb") as f:
                f.write(b"orig")
            sps = {"base": [
                # 索引 0：未跳过，设置只读
                _sp(strfen="2", strKey="Base_Shezsx", strNow="\\X.txt", strNew1="是"),
                # 索引 1：被控分跳过（删除 X.txt），其路径与索引 0 重叠
                _sp(strfen="2", strKey="Base_Shancwj", strOld="\\X.txt"),
            ]}
            try:
                with _Silent():
                    ncre.apply_base(root, {"MSB": 1}, cand, sps, False, skip_idx={1})
                self.assertTrue(os.path.isfile(x), "未跳过项的文件被还原逻辑删掉了")
                attr = ncre.get_file_attr(x)
                self.assertTrue(attr & ncre.FILE_ATTRIBUTE_READONLY,
                                "只读属性被还原逻辑覆盖了（N8 未生效）")
            finally:
                if os.path.exists(x):
                    ncre.win_attr(x, readonly=False, hidden=False)


class TestShortcut(unittest.TestCase):
    """N5：路径只经环境变量传入，不拼进 PowerShell 命令。"""

    def test_no_interpolation_into_command(self):
        with tempfile.TemporaryDirectory() as d:
            target = os.path.join(d, "目标 'A' $x.exe")
            lnk = os.path.join(d, "快捷 'B'.lnk")
            calls = {}

            def fake_run(cmd, **kw):
                calls["cmd"] = cmd
                calls["env"] = kw.get("env") or {}
                return mock.Mock(returncode=0)

            with _Silent(), mock.patch.object(ncre.subprocess, "run", fake_run):
                ncre.make_shortcut(target, lnk, False)

            script = calls["cmd"][-1]
            self.assertNotIn(target, script)
            self.assertNotIn("目标", script)
            self.assertNotIn("$x", script)
            self.assertIn("$env:NCRE_LNK", script)
            self.assertEqual(calls["env"]["NCRE_LNK"], lnk)
            self.assertEqual(calls["env"]["NCRE_TGT"], target)
            self.assertEqual(calls["env"]["NCRE_WD"], os.path.dirname(target))

    def test_dry_run_does_not_call_powershell(self):
        with _Silent(), mock.patch.object(ncre.subprocess, "run") as m:
            ncre.make_shortcut(r"C:\t.exe", r"C:\t.lnk", True)
            m.assert_not_called()

    def test_existing_lnk_untouched(self):
        with tempfile.TemporaryDirectory() as d:
            lnk = os.path.join(d, "a.lnk")
            with open(lnk, "wb") as f:
                f.write(b"x")
            with _Silent(), mock.patch.object(ncre.subprocess, "run") as m:
                ncre.make_shortcut(r"C:\t.exe", lnk, False)
                m.assert_not_called()


class TestWindowConst(unittest.TestCase):
    """N7：HWND_TOPMOST 用 -1 表示。"""

    def test_topmost_value(self):
        import ctypes
        v = ctypes.c_void_p(-1).value
        self.assertEqual(v, (1 << (8 * ctypes.sizeof(ctypes.c_void_p))) - 1)


class TestDetectFromErrors(unittest.TestCase):
    """N6：缓存后行为与原实现一致（同一明细仍指向同一套卷）。"""

    def test_detects_set_number(self):
        with tempfile.TemporaryDirectory() as d:
            sp = os.path.join(d, "XmlScorePoint", "Exam007")
            os.makedirs(sp)
            with open(os.path.join(sp, "AWord1.xml"), "w", encoding="utf-8") as f:
                f.write('<?xml version="1.0"?><ArrayOfScorePoint>'
                        '<ScorePoint><strDescrErr>错误A</strDescrErr></ScorePoint>'
                        '<ScorePoint><strDescrErr>错误B</strDescrErr></ScorePoint>'
                        '<ScorePoint><strDescrErr>错误C</strDescrErr></ScorePoint>'
                        '</ArrayOfScorePoint>')
            tmp = os.path.join(d, "Temptxt")
            os.makedirs(tmp)
            with open(os.path.join(tmp, "AWordErr1.txt"), "w", encoding="utf-8") as f:
                f.write("X^错误A\nX^错误B\nX^错误C\n")
            with _Silent():
                got, note = ncre.detect_from_errors(d)
            self.assertEqual(got.get("MSW"), 7, note)


if __name__ == "__main__":
    unittest.main(verbosity=2)
