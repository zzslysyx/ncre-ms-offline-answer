# NCRE 一级 MS Office 模拟考场 · 离线答题脚本

一套 Windows 离线脚本，用于在**本机已安装的「汪老师的个人课堂」模拟考场练习环境**中，自动完成「除选择题外」的**文件级**操作题。

> **用途边界与免责声明**
> - 本项目仅用于本地练习环境下的自动化技术学习与文件操作研究，**不针对正式考试**，也不建议在正式考试或未经许可的场合使用。
> - 仓库**不含任何题库、试卷素材或答案文件**；脚本运行时才从本机软件安装目录读取评分点与答案目录。
> - 使用前请自行确认符合软件许可协议及所在机房/场所的规定。作者不对使用后果负责。
> - 选择题相关文件（`UserData\ChooseFile`、`PracticeInfo.xml`）全程不读取、不修改。

## 它能做什么

| 步骤 | 内容 |
|---|---|
| 自动定位 | 从桌面快捷方式、默认路径或跨盘浅扫找到软件目录（`Resour` + `XmlScorePoint`）、`WEXAM` 与考生目录 |
| 识别卷号 | 按题型素材哈希独立投票，**支持跨题型组合卷**；素材平票时用软件评分明细反查消歧，并带时效门防止旧卷明细污染 |
| Word / Excel / PPT | 把对应 `MSW/MSE/MSP` + 套号 + `Ans` 目录里的成品文件复制到考生目录 |
| 基本操作题 | 按 `ABase*.xml` 的 `strKey` 执行新建/删除/改名/移动/复制/属性/快捷方式，并对齐标准答案树 |
| 上网题 | 按 `AInternet*.xml` 保存网页图片、文本/HTML 文件（编码可选） |
| 邮件题 | 按 `AOutLook*.xml` 落地要求保存/插入的附件 |
| 安全 | **覆盖前全量备份**到 `WEXAM\_答案备份_<时间戳>`；备份失败即中止且考生目录零写入；提供 `--dry-run` 预览 |

**明确做不到**：`WebPage_Brows`（浏览网页）与 `SendEmail_*` / `RecepEmail_*`（收发邮件、通讯簿）由软件内部状态判定，纯文件脚本无法伪造；脚本会把这些项及对应分值列在末尾报告里。

## 快速开始

1. 目标机安装「汪老师的个人课堂」，并**打开过一次模拟考场**（用于生成 `WEXAM` 目录与素材副本）。
2. 准备 Python 3.8（Windows 7 需 SP1 + KB2533623；详见「环境与依赖」）。推荐把免安装版放在脚本同目录：
   - `_python38\python.exe`（64 位）
   - `_python38_x86\python.exe`（32 位）
3. 双击 `一键答题.bat` 正式答题；或双击 `预览_不改动.bat`（等价于 `--dry-run`）先看动作清单。
4. 回到模拟考场软件点「评分」。

> 本仓库**只含源码与文档**；含免安装 Python 与 UCRT DLL 的完整便携包见 [Releases](https://github.com/zzslysyx/ncre-ms-offline-answer/releases) 中的 `ncre-ms-answer-portable-v1.0.0.zip`（即 `一键答题_U盘版.zip`）。若缺少同目录 `_python38*`，bat 会依次回退到 `py -3.8`、PATH 中的 python 以及常见安装路径；启动时先做 `python -c "import sys"` 自检，起不来会以退出码 6 结束，不会写任何答案。

## 命令行参数

```bat
python ncre_ms_answer.py --dry-run
python ncre_ms_answer.py --root "G:\计算机\MS" --candidate "G:\WEXAM\15300001"
python ncre_ms_answer.py --exam 8
python ncre_ms_answer.py --exam-map "W=68,E=66,P=69,B=9,N=4"
```

| 参数 | 说明 |
|---|---|
| `--root` | 软件安装目录（需含 `Resour` 与 `XmlScorePoint`） |
| `--wexam` | WEXAM 根目录 |
| `--candidate` | 考生文件夹绝对路径 |
| `--exam N` | 强制所有题型统一用第 N 套（1..72），兼容旧行为 |
| `--exam-map` | 按题型指定套号：`W`=Word `E`=Excel `P`=PPT `B`=基本操作 `N`=上网/邮件；可只给部分 |
| `--dry-run` | 只预览动作，不写任何文件 |
| `--no-backup` | 跳过覆盖前备份（删除/改名将不可回滚） |
| `--browse` | 尝试访问 localhost 页面以留下浏览记录 |
| `--txt-encoding` | 上网题文本编码：`gbk` / `utf-8` / `utf-8-sig` |
| `--discover` | 只打印自动探测结果，不执行答题 |

退出码：`0` 成功、`1` 部分动作失败、`2` 路径/参数错误、`3` 无法识别卷号、`4` 执行中断、`5` 备份失败、`6` 便携 Python 无法启动（由 bat 给出）。

## 关于组合卷

该模拟考场可能从 72 套题库中**按题型分别抽题**组成一套卷，因此不存在单一卷号。脚本的 `detect_exam` 返回 `{MSW, MSE, MSP, MSB, MSI: 套号}` 映射，`read_score_points` 与各个 apply 函数按类别从各自的 `ExamNNN` 目录取评分点。已知复用情况（如 `MSW048Que == MSW056Que`、多套共享 `MSI` 网站素材）会造成哈希平票：

- 平票时若有**当前卷**的评分明细（`MS\Temptxt\*Err.txt`，mtime 晚于素材副本刷新）则用它消歧；
- 否则取序号最小的一套并打印 ⚠ 警告，此时建议用 `--exam-map` 手工指定；
- 早于素材刷新的旧明细一律忽略，避免换卷后写错套。

## 环境与依赖

- Python 3.8.x（脚本不含 3.9+ 语法）；Windows 7 需 SP1 及 KB2533623（`LOAD_LIBRARY_SEARCH_*` 等 Kernel32 API），缺 VC++ 2015-2019 运行库时可用 app-local 的 UCRT / `api-ms-win-*` DLL 补齐。
- 32/64 位均可，bat 按 `%PROCESSOR_ARCHITECTURE%` 自动选择便携 Python 目录。
- 需先启动过一次模拟考场；题目素材副本位于 `WEXAM\Temp`，用于干净地识别卷号。

## 目录结构

```
ncre-ms-offline-answer/
├─ README.md
├─ LICENSE                     MIT（仅覆盖本仓库源码）
├─ .gitignore
├─ ncre_ms_answer.py           主脚本
├─ 一键答题.bat                正式入口（自动选便携/系统 Python）
├─ 预览_不改动.bat             预览入口（--dry-run）
└─ docs/
   ├─ NCRE离线答题脚本_总结报告.html
   └─ NCRE离线答题脚本_代码审查报告.html
```

`docs/` 内两份报告为开发过程的历史快照，其中提到的行数/版本号以当前源码为准。

## 许可

本仓库源码采用 [MIT License](LICENSE)。Python 解释器、UCRT / VC++ 运行库、模拟考场软件及其题库分属各自版权方，不在本许可范围内，也未包含在本仓库中。
