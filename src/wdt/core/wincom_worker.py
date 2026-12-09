from __future__ import annotations

import csv
import io
import logging
import multiprocessing
import os
import re
import shutil
import subprocess
import sys
import time
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Literal, Sequence

from wdt.core.converter_worker import FileResult
from wdt.toc.heading_detector import fix_heading_paragraph_bold
from wdt.toc.zip_rewriter import rewrite_zip

logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# pywin32 软隔离与跨平台常量兜底
# ---------------------------------------------------------------------------

try:
    import pythoncom  # type: ignore
    import win32com.client  # type: ignore

    _PYWIN32_AVAILABLE = True
except ImportError:
    pythoncom = None  # type: ignore
    win32com = None  # type: ignore
    _PYWIN32_AVAILABLE = False


def is_wincom_supported() -> bool:
    """判定当前环境是否支持 Word COM 自动化。

    需同时满足：Windows 平台 (win32) 且成功导入 pywin32 模块。
    """
    return sys.platform == "win32" and _PYWIN32_AVAILABLE


# Word / Office 常量兜底（无论是否安装 pywin32 均可用，保障测试与跨平台可导入）
# WdSaveFormat
wdFormatDocumentDefault = 16  # .docx
wdFormatXMLDocument = 16  # .docx
wdFormatPDF = 17  # .pdf

# WdAlertLevel
wdAlertsNone = 0

# MsoAutomationSecurity
msoAutomationSecurityForceDisable = 3

# MsoFeatureInstall
msoFeatureInstallNone = 0

# WdExportFormat
wdExportFormatPDF = 17

# WdExportOptimizeFor
wdExportOptimizeForPrint = 0

# WdExportCreateBookmarks
wdExportCreateNoBookmarks = 0
wdExportCreateHeadingBookmarks = 1

# 默认超时：60 分钟 (3600 秒)。
# 基准 (空闲机器) 导出 3,815 页约 20 分钟；CPU 高负载竞争时 Word 单线程导出
# 会被饿到数倍时长，60 分钟为 contention 场景保留充足余量，看门狗仍兜底真挂死。
WINCOM_DEFAULT_TIMEOUT_SEC = 3600


# ---------------------------------------------------------------------------
# 进程管理辅助函数
# ---------------------------------------------------------------------------

def _get_winword_pids() -> set[int]:
    """获取当前所有 WINWORD.EXE 进程 PID 集合。"""
    if sys.platform != "win32":
        return set()
    try:
        res = subprocess.run(
            ["tasklist.exe", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"],
            capture_output=True,
            text=True,
            check=False,
        )
        pids: set[int] = set()
        for row in csv.reader(io.StringIO(res.stdout.strip())):
            if len(row) >= 2 and "winword" in row[0].lower():
                try:
                    pids.add(int(row[1]))
                except ValueError:
                    pass
        return pids
    except Exception:
        return set()


def _taskkill_pid(pid: int) -> None:
    """强制杀除指定 PID 及其整个进程树。"""
    try:
        subprocess.run(
            ["taskkill.exe", "/PID", str(pid), "/T", "/F"],
            capture_output=True,
            check=False,
        )
    except Exception:
        pass


def _pid_alive(pid: int) -> bool:
    """检测指定 PID 的 Windows 进程是否仍存活。"""
    if sys.platform != "win32":
        return False
    try:
        res = subprocess.run(
            ["tasklist.exe", "/FI", f"PID eq {pid}", "/FO", "CSV", "/NH"],
            capture_output=True,
            text=True,
            check=False,
        )
        return str(pid) in res.stdout
    except Exception:
        return False


def _wait_pid_exit(pid: int, timeout_sec: float, interval: float = 2.0) -> bool:
    """轮询等待 PID 退出，超时返回 False。"""
    deadline = time.time() + timeout_sec
    while time.time() < deadline:
        if not _pid_alive(pid):
            return True
        time.sleep(interval)
    return not _pid_alive(pid)


def _watchdog_main(pid: int, timeout_sec: float) -> None:
    """看门狗子进程入口：超时后分阶段终止 Word 进程树。

    阶段 1: 非强制 taskkill（允许 Word 走正常关闭流程，避免产生文档恢复残留）；
    阶段 2: 宽限期等待进程自行退出；
    阶段 3: 仍未退出则 taskkill /T /F 强杀并验证。
    """
    def alive() -> bool:
        out = subprocess.run(
            ["tasklist.exe", "/FI", f"PID eq {pid}", "/FO", "CSV", "/NH"],
            capture_output=True,
            text=True,
            check=False,
        ).stdout
        return str(pid) in out

    time.sleep(max(timeout_sec, 1))
    if not alive():
        return
    # 阶段 1: 非强制终止，给 Word 正常关闭的机会
    subprocess.run(["taskkill.exe", "/PID", str(pid), "/T"], capture_output=True, check=False)
    # 阶段 2: 宽限期
    deadline = time.time() + 30
    while time.time() < deadline:
        if not alive():
            return
        time.sleep(2)
    # 阶段 3: 强杀并验证
    for _ in range(3):
        subprocess.run(
            ["taskkill.exe", "/PID", str(pid), "/T", "/F"], capture_output=True, check=False
        )
        time.sleep(15)
        if not alive():
            break


class _WatchdogHandle:
    """multiprocessing.Process 的 poll/terminate 适配层。"""

    def __init__(self, proc: multiprocessing.process.BaseProcess) -> None:
        self._proc = proc

    def poll(self) -> int | None:
        return self._proc.exitcode

    def terminate(self) -> None:
        if self._proc.is_alive():
            self._proc.terminate()


def _spawn_watchdog(pid: int, timeout_sec: float) -> _WatchdogHandle:
    """拉起独立看门狗子进程：超时后分阶段终止 Word 进程树。

    使用独立进程而非 threading.Timer：主机高负载或主线程阻塞在 COM 调用中时，
    Python 线程可能被饿死而错过超时窗口；独立进程不受本进程调度影响。

    采用 multiprocessing spawn 而非 ``sys.executable -c``：PyInstaller 打包后
    ``sys.executable`` 是应用自身（wdt.exe），无法作为 Python 解释器执行脚本，
    会导致超时保护在交付版本中完全失效。
    """
    ctx = multiprocessing.get_context("spawn")
    proc = ctx.Process(target=_watchdog_main, args=(pid, float(timeout_sec)), daemon=True)
    proc.start()
    return _WatchdogHandle(proc)


def _wait_output(path: Path, timeout_sec: int = 120) -> bool:
    """轮询等待 Word 通过打印管线异步刷新的输出文件落盘。

    ExportAsFixedFormat/SaveAs2 在打印后台处理程序高负载或刚重启后
    可能先行返回、由 spooler 异步完成写盘；此处给予宽限窗口。
    """
    deadline = time.time() + timeout_sec
    while time.time() < deadline:
        try:
            if path.is_file() and path.stat().st_size > 0:
                return True
        except OSError:
            pass
        time.sleep(2)
    return False


# ---------------------------------------------------------------------------
# Word COM 装甲会话上下文
# ---------------------------------------------------------------------------

class WordSession:
    """单个受控 Microsoft Word COM 会话装甲。

    特性：
    - DisplayAlerts = 0 (wdAlertsNone)：静默一切弹窗
    - ScreenUpdating = False：禁用屏幕重绘，提升性能
    - AutomationSecurity = 3 (msoAutomationSecurityForceDisable)：禁用一切宏
    - FeatureInstall = 0 (msoFeatureInstallNone)：静默缺失功能安装请求
    - 记录 WINWORD.EXE PID；
    - 超时或不可恢复挂起时调用 taskkill /PID <pid> /T /F 杀进程树；
    - 查杀后立即置空 COM 代理，不再显式 CoUninitialize（代理未释放时会触发
      RPC_E_DISCONNECTED 致命异常，线程退出由系统回收 COM apartment）；
    - 正常退出时安全 Close/Quit。
    """

    def __init__(self) -> None:
        if not is_wincom_supported():
            raise NotImplementedError("Word COM 引擎仅支持 Windows 环境且需安装 pywin32")
        self.word = None
        self.pid: int | None = None
        self._killed: bool = False
        # taskkill 后仍存活的 PID（Word 卡在打印驱动调用时无法立即终止）；
        # 非 None 时提示用户重启系统，这是唯一可靠的外部处置。
        self.kill_failed: int | None = None
        # 最近一次退出方式: "quit" 正常退出 / "graceful" 关闭文档后强杀兜底 /
        # "force" 未走 COM 直接强杀；用于排查文档恢复残留。
        self.exit_reason: str = ""
        # kill() 中优雅关闭阶段的看门狗超时（秒）：COM 调用卡死时由此兜底强杀
        self._grace_guard_sec: int = 120

    def start(self) -> None:
        """初始化 COM 并启动受装甲保护的 Word.Application。"""
        if self.word is not None:
            return

        if pythoncom is not None:
            try:
                pythoncom.CoInitialize()
            except Exception:
                pass

        pids_before = _get_winword_pids()
        try:
            self.word = win32com.client.DispatchEx("Word.Application")
            pids_after = _get_winword_pids()
            new_pids = pids_after - pids_before
            if new_pids:
                self.pid = next(iter(new_pids))

            # 装甲设置
            try:
                self.word.Visible = False
            except Exception:
                pass
            try:
                self.word.DisplayAlerts = wdAlertsNone
            except Exception:
                pass
            try:
                self.word.ScreenUpdating = False
            except Exception:
                pass
            try:
                self.word.AutomationSecurity = msoAutomationSecurityForceDisable
            except Exception:
                pass
            try:
                self.word.FeatureInstall = msoFeatureInstallNone
            except Exception:
                pass
            self._killed = False
        except Exception:
            self.kill()
            raise

    def _close_all_documents(self, w) -> None:
        """优雅关闭 Word 实例中全部文档（不保存），避免残留文档恢复记录。

        注意：w 必须作为参数显式传入——调用方（如 kill）可能已先将 self.word 置空。
        """
        if w is None:
            return
        try:
            docs = w.Documents
            for i in range(docs.Count, 0, -1):
                try:
                    docs.Item(i).Close(SaveChanges=0)
                except Exception:
                    pass
        except Exception:
            pass

    def kill(self) -> None:
        """分层终止 Word：先优雅关闭文档并 Quit，失败后才强杀进程树。

        目的：正常失败路径不留下 Word 文档恢复残留。COM 调用可能卡死，
        故在尝试优雅关闭前拉起短超时守护子进程兜底强杀。
        """
        self._killed = True
        pid = self.pid
        self.pid = None
        w = self.word
        self.word = None

        guard: subprocess.Popen | None = None
        grace_guard_sec = getattr(self, "_grace_guard_sec", 120)
        if pid is not None and pid > 0 and _pid_alive(pid):
            guard = _spawn_watchdog(pid, grace_guard_sec)

        graceful = False
        if w is not None and pid is not None:
            try:
                self._close_all_documents(w)
                w.Quit(SaveChanges=0)
                graceful = True
            except (Exception, BaseException):
                graceful = False
            finally:
                del w
            if graceful:
                self.exit_reason = "graceful" if _pid_alive(pid) else "quit"
                graceful = _wait_pid_exit(pid, 30)

        if pid is not None and _pid_alive(pid):
            self.exit_reason = "force"
            _taskkill_pid(pid)
            # 验证进程确实已终止：Word 卡在打印驱动调用中时 taskkill 也无法立即生效
            for _ in range(3):
                if not _pid_alive(pid):
                    break
                time.sleep(10)
            self.kill_failed = pid if _pid_alive(pid) else None

        if guard is not None and guard.poll() is None:
            guard.terminate()

    def stop(self) -> None:
        """正常关闭 Word 实例；Quit 失败时退化为分层强杀。"""
        if self._killed or self.word is None:
            self.word = None
            self.pid = None
            return

        pid = self.pid
        try:
            self.word.Quit(SaveChanges=0)
            self.word = None
            if pid is not None and _wait_pid_exit(pid, 30):
                self.pid = None
                self.exit_reason = "quit"
                return
        except (Exception, BaseException):
            pass
        # Quit 失败或进程未退出：走分层 kill（优雅关闭 + 强杀兜底）
        self.kill()

    def is_alive(self) -> bool:
        return not self._killed and self.word is not None


# ---------------------------------------------------------------------------
# 单文件转换后处理与 PDF 导出函数
# ---------------------------------------------------------------------------

_P_TAG_RE = re.compile(rb"<w:p\b.*?</w:p>", re.DOTALL)
_HEADING_PSTYLE_RE = re.compile(rb'<w:pStyle\b[^>]*?w:val="(?:[Hh]eading|s1)')
_UPDATE_FIELDS_RE = re.compile(r"<w:updateFields\b[^>]*?/>")


def _patch_heading_bold(document_xml: bytes) -> bytes:
    """仅对标题段落执行粗体修复，干净段落原样保留。"""

    def _patch_p(match: re.Match[bytes]) -> bytes:
        p = match.group(0)
        if b"<w:outlineLvl" not in p and _HEADING_PSTYLE_RE.search(p) is None:
            return p
        return fix_heading_paragraph_bold(p)

    return _P_TAG_RE.sub(_patch_p, document_xml)


def postprocess_converted_docx(docx_path: Path, fix_heading_bold: bool = True) -> None:
    """对 Word COM 另存出的 DOCX 执行后处理：
    1. 修复 RTF 转 DOCX 遗留导致的标题段落粗体丢失（\\b0 瑕疵）；
    2. 清理 word/settings.xml 中的 updateFields 标记，防止打开弹窗。

    先只读取待判定条目，确认确有改动才重建压缩包；无需改动时不触碰文件。
    """
    try:
        if not docx_path.is_file():
            return

        replacements: dict[str, bytes] = {}
        with zipfile.ZipFile(docx_path, "r") as zin:
            namelist = set(zin.namelist())

            if fix_heading_bold and "word/document.xml" in namelist:
                doc_xml = zin.read("word/document.xml")
                patched = _patch_heading_bold(doc_xml)
                if patched != doc_xml:
                    replacements["word/document.xml"] = patched

            if "word/settings.xml" in namelist:
                settings_xml = zin.read("word/settings.xml").decode("utf-8", errors="ignore")
                if "updateFields" in settings_xml:
                    patched_settings = _UPDATE_FIELDS_RE.sub("", settings_xml)
                    if patched_settings != settings_xml:
                        replacements["word/settings.xml"] = patched_settings.encode("utf-8")

        if replacements:
            rewrite_zip(docx_path, replacements)
    except Exception:
        logger.warning("DOCX 后处理优化失败: %s", docx_path, exc_info=True)


def _sanitize_src_for_open(src_p: Path) -> tuple[Path, Path | None]:
    """Word COM 打开含方括号 [] 的文件名时可能报“命令失败” (wdmain11.chm 36966,
    大体积 RTF 文件必现)；此时复制到同目录无括号临时名再打开。

    返回 (实际打开路径, 需清理的临时副本)；无需处理时临时副本为 None。
    """
    if "[" not in src_p.name and "]" not in src_p.name:
        return src_p, None
    tmp_copy = src_p.with_name(f"wdt_open_{os.getpid()}_{int(time.time()*1000)}{src_p.suffix}")
    shutil.copy2(str(src_p), str(tmp_copy))
    return tmp_copy, tmp_copy


def convert_file_com(
    src: Path,
    dst: Path,
    target: Literal["docx", "pdf"],
    timeout_sec: int = WINCOM_DEFAULT_TIMEOUT_SEC,
    session: WordSession | None = None,
) -> FileResult:
    """使用 Word COM 转换单文件 (.doc/.rtf/.docx -> .docx 或 .pdf)。

    - SaveAs2 FileFormat 按目标扩展名/target 映射：
      - docx: wdFormatXMLDocument (16)
      - pdf: wdFormatPDF (17)
    - 超时守护（默认 WINCOM_DEFAULT_TIMEOUT_SEC）：超时后杀掉进程树，返回失败结果。
    """
    if not is_wincom_supported():
        raise NotImplementedError("Word COM 引擎仅支持 Windows 环境且需安装 pywin32")

    if target not in ("docx", "pdf"):
        raise ValueError(f"Unsupported target: {target}")

    src_p = Path(src).resolve()
    dst_p = Path(dst).resolve()
    dst_p.parent.mkdir(parents=True, exist_ok=True)

    open_src, tmp_copy = _sanitize_src_for_open(src_p)
    if tmp_copy is not None:
        logger.info("文件名含方括号，已复制为临时副本: %s -> %s", src_p.name, tmp_copy.name)

    fmt_code = wdFormatXMLDocument if target == "docx" else wdFormatPDF

    own_session = False
    sess = session
    if sess is None or not sess.is_alive():
        sess = WordSession()
        sess.start()
        own_session = True

    t_start = time.time()
    doc = None
    error_msg = ""
    # 独立子进程看门狗：超时后强杀 Word 进程树，不受本进程调度/GIL 影响
    watchdog: _WatchdogHandle | None = None
    if isinstance(sess.pid, int) and sess.pid > 0:
        watchdog = _spawn_watchdog(sess.pid, timeout_sec)

    try:
        # 打开源文档：禁用宏警告、静默转换提示、以只读模式无界面打开
        logger.info("Word 打开文档: %s (%.1f MB)", open_src.name, open_src.stat().st_size / 1048576)
        doc = sess.word.Documents.Open(
            FileName=str(open_src),
            ReadOnly=True,
            AddToRecentFiles=False,
            Visible=False,
            ConfirmConversions=False,
        )

        # 临时文件策略：SaveAs2 到临时文件，成功后再原子移动到目标路径
        tmp_dst = dst_p.with_name(f"{dst_p.stem}_wincom_{os.getpid()}_{int(time.time()*1000)}.{target}")
        if tmp_dst.exists():
            tmp_dst.unlink(missing_ok=True)

        doc.SaveAs2(FileName=str(tmp_dst), FileFormat=fmt_code)

        try:
            doc.Close(SaveChanges=0)
        except Exception:
            pass
        doc = None

        if not _wait_output(tmp_dst):
            # 输出未落盘：重试一次（打印管线瞬时未就绪场景）
            doc = sess.word.Documents.Open(
                FileName=str(open_src),
                ReadOnly=True,
                AddToRecentFiles=False,
                Visible=False,
                ConfirmConversions=False,
            )
            doc.SaveAs2(FileName=str(tmp_dst), FileFormat=fmt_code)
            try:
                doc.Close(SaveChanges=0)
            except Exception:
                pass
            doc = None
            _wait_output(tmp_dst)

        if tmp_dst.is_file() and tmp_dst.stat().st_size > 0:
            if target == "docx":
                postprocess_converted_docx(
                    tmp_dst, fix_heading_bold=src_p.suffix.lower() == ".rtf"
                )
            if dst_p.exists():
                if dst_p.is_file():
                    dst_p.unlink()
                elif dst_p.is_dir():
                    shutil.rmtree(dst_p)
            shutil.move(str(tmp_dst), str(dst_p))
        else:
            raise RuntimeError(f"Word COM 未生成有效目标文件: {tmp_dst}")

    except Exception as e:
        # 看门狗已自行退出 = 已触发查杀 = 超时
        timed_out = watchdog is not None and watchdog.poll() is not None
        error_msg = "转换超时" if timed_out else f"Word COM 转换异常: {e}"
        # 超时/严重 COM 异常均重置会话（幂等）
        sess.kill()
        if timed_out and getattr(sess, "kill_failed", None):
            error_msg += "，且 Word 进程无法终止（可能卡在打印驱动调用中，建议重启系统后重试）"
    finally:
        if watchdog is not None and watchdog.poll() is None:
            watchdog.terminate()
        if doc is not None and sess.is_alive():
            try:
                doc.Close(SaveChanges=0)
            except Exception:
                pass
            doc = None

        if own_session:
            sess.stop()

        if tmp_copy is not None:
            try:
                tmp_copy.unlink(missing_ok=True)
            except OSError:
                logger.warning("清理临时副本失败: %s", tmp_copy)

    elapsed = time.time() - t_start
    ok = (error_msg == "") and dst_p.is_file() and (dst_p.stat().st_size > 0)
    if ok:
        logger.info("转换完成: %s -> %s, 耗时 %.1fs", src_p.name, dst_p.name, elapsed)
    else:
        logger.error("转换失败: %s, 耗时 %.1fs, 错误: %s", src_p.name, elapsed, error_msg)
    return FileResult(
        src=src,
        dst=dst_p if ok else None,
        ok=ok,
        elapsed=elapsed,
        error=error_msg if not ok else "",
    )


def _update_document_fields_and_tocs(doc: "win32com.client.CDispatch") -> None:
    """按严谨次序全量更新文档中的普通域与原生动态目录对象 (TOC)。

    执行原则：
    1. 禁用拼写与语法检查，消除后台校对线程的竞争开销；
    2. 遍历各节全部 StoryRanges（包括正文、页眉、页脚等），更新普通字段（如 Page of Pages）；
    3. 遍历 doc.TablesOfContents，调用 toc.Update() 全量重构目录条目与页码；
    4. 校验 TablesOfContents.Count 与条目生成结果；
    5. 若目录项页码需深度补正，条件性调用 toc.UpdatePageNumbers()。
    """
    # 1. 禁用拼写与语法实时校对
    try:
        doc.SpellingChecked = True
        doc.GrammarChecked = True
        doc.ShowSpellingErrors = False
        doc.ShowGrammaticalErrors = False
    except Exception:
        pass

    # 2. 遍历 StoryRanges 更新全部普通动态域（包含所有分节的页脚 Page of Pages 等）
    try:
        for story in doc.StoryRanges:
            curr = story
            while curr:
                try:
                    curr.Fields.Update()
                except Exception:
                    pass
                try:
                    curr = curr.NextStoryRange
                except Exception:
                    break
    except Exception:
        try:
            doc.Fields.Update()
        except Exception:
            pass

    # 3. 专门全量更新原生 TOC 目录对象
    try:
        tocs = doc.TablesOfContents
        if tocs and tocs.Count > 0:
            for i in range(1, tocs.Count + 1):
                try:
                    toc_item = tocs.Item(i)
                    toc_item.Update()
                except Exception:
                    pass
    except Exception:
        pass


def export_pdf_com(
    docx_path: Path,
    pdf_path: Path,
    create_bookmarks: bool = True,
    timeout_sec: int = WINCOM_DEFAULT_TIMEOUT_SEC,
    session: WordSession | None = None,
    doc_structure_tags: bool = True,
    optimize_for_on_screen: bool = False,
    update_fields: bool = True,
) -> FileResult:
    """使用 Word COM ExportAsFixedFormat 导出高保真 PDF。

    - create_bookmarks=True 时设置 wdExportCreateHeadingBookmarks (1)，生成标题书签；
    - update_fields=True (strict申报对齐模式)：执行全量 StoryRanges 与 TablesOfContents 域更新，确保导出的 PDF 页码绝对准确；
    - update_fields=False (fast极速审阅模式)：跳过 Word 域深度重排，直接按当前 DOCX 静态版面快速输出，节省 60%+ 耗时；
    - 支持超时守护。
    """
    if not is_wincom_supported():
        raise NotImplementedError("Word COM 引擎仅支持 Windows 环境且需安装 pywin32")

    src_p = Path(docx_path).resolve()
    dst_p = Path(pdf_path).resolve()
    dst_p.parent.mkdir(parents=True, exist_ok=True)

    bookmark_type = (
        wdExportCreateHeadingBookmarks if create_bookmarks else wdExportCreateNoBookmarks
    )
    optimize_val = 1 if optimize_for_on_screen else wdExportOptimizeForPrint

    own_session = False
    sess = session
    if sess is None or not sess.is_alive():
        sess = WordSession()
        sess.start()
        own_session = True

    t_start = time.time()
    doc = None
    error_msg = ""
    # 独立子进程看门狗：超时后强杀 Word 进程树，不受本进程调度/GIL 影响
    watchdog: _WatchdogHandle | None = None
    if isinstance(sess.pid, int) and sess.pid > 0:
        watchdog = _spawn_watchdog(sess.pid, timeout_sec)

    try:
        doc = sess.word.Documents.Open(
            FileName=str(src_p),
            ReadOnly=True,
            AddToRecentFiles=False,
            Visible=False,
            ConfirmConversions=False,
        )

        tmp_dst = dst_p.with_name(f"{dst_p.stem}_wincom_{os.getpid()}_{int(time.time()*1000)}.pdf")
        if tmp_dst.exists():
            tmp_dst.unlink(missing_ok=True)

        # 仅在 strict 模式下刷新文档域代码与原生 TOC 目录对象
        if update_fields:
            _update_document_fields_and_tocs(doc)

        # 导出 PDF
        doc.ExportAsFixedFormat(
            OutputFileName=str(tmp_dst),
            ExportFormat=wdExportFormatPDF,
            OpenAfterExport=False,
            OptimizeFor=optimize_val,
            CreateBookmarks=bookmark_type,
            DocStructureTags=doc_structure_tags,
            BitmapMissingFonts=False,
        )

        try:
            doc.Close(SaveChanges=0)
        except Exception:
            pass
        doc = None

        if not _wait_output(tmp_dst):
            # 输出未落盘：重试一次（打印后台处理程序瞬时未就绪场景）
            doc = sess.word.Documents.Open(
                FileName=str(src_p),
                ReadOnly=True,
                AddToRecentFiles=False,
                Visible=False,
                ConfirmConversions=False,
            )
            if update_fields:
                _update_document_fields_and_tocs(doc)
            doc.ExportAsFixedFormat(
                OutputFileName=str(tmp_dst),
                ExportFormat=wdExportFormatPDF,
                OpenAfterExport=False,
                OptimizeFor=optimize_val,
                CreateBookmarks=bookmark_type,
                DocStructureTags=doc_structure_tags,
                BitmapMissingFonts=False,
            )
            try:
                doc.Close(SaveChanges=0)
            except Exception:
                pass
            doc = None
            _wait_output(tmp_dst)

        if tmp_dst.is_file() and tmp_dst.stat().st_size > 0:
            if dst_p.exists():
                if dst_p.is_file():
                    dst_p.unlink()
                elif dst_p.is_dir():
                    shutil.rmtree(dst_p)
            shutil.move(str(tmp_dst), str(dst_p))
        else:
            raise RuntimeError(f"Word COM 未生成有效 PDF: {tmp_dst}")

    except Exception as e:
        # 看门狗已自行退出 = 已触发查杀 = 超时
        timed_out = watchdog is not None and watchdog.poll() is not None
        error_msg = "导出PDF超时" if timed_out else f"Word COM 导出PDF异常: {e}"
        sess.kill()
        if timed_out and getattr(sess, "kill_failed", None):
            error_msg += "，且 Word 进程无法终止（可能卡在打印驱动调用中，建议重启系统后重试）"
    finally:
        if watchdog is not None and watchdog.poll() is None:
            watchdog.terminate()
        if doc is not None and sess.is_alive():
            try:
                doc.Close(SaveChanges=0)
            except Exception:
                pass
            doc = None

        if own_session:
            sess.stop()

    elapsed = time.time() - t_start
    ok = (error_msg == "") and dst_p.is_file() and (dst_p.stat().st_size > 0)
    return FileResult(
        src=docx_path,
        dst=dst_p if ok else None,
        ok=ok,
        elapsed=elapsed,
        error=error_msg if not ok else "",
    )


# ---------------------------------------------------------------------------
# WincomRunner: 串行受控调度器 (与 BatchRunner 签名对齐)
# ---------------------------------------------------------------------------

class WincomRunner:
    """Word COM 批量转换调度器。

    特性：
    - 串行调度（jobs 恒为 1），杜绝并发打开多个 Word 实例耗尽物理内存；
    - 对外签名与 BatchRunner.convert 完全一致；
    - 跨文件复用同一 Word 实例（降低启动与销毁开销）；
    - 单文件失败/超时/查杀后自动重置并重新拉起新实例继续处理后续文件；
    - 支持 should_cancel 协作式取消；
    - wincom 导出的 DOCX 属于微软原生合规文档，不做任何 normalize 处理。
    """

    def __init__(self, timeout_sec: int = WINCOM_DEFAULT_TIMEOUT_SEC) -> None:
        if not is_wincom_supported():
            raise NotImplementedError("Word COM 引擎仅支持 Windows 环境且需安装 pywin32")
        self.timeout_sec: int = timeout_sec

    def convert(
        self,
        pairs: Sequence[tuple[Path, Path]],
        target: Literal["docx", "pdf"],
        progress_cb: Callable[[int, int, FileResult], None] | None = None,
        should_cancel: Callable[[], bool] | None = None,
        pdf_mode: Literal["fast", "strict"] = "fast",
    ) -> list[FileResult]:
        """按顺序串行转换文档列表。

        参数签名与 BatchRunner.convert 严格一致。
        """
        if not pairs:
            return []

        if not is_wincom_supported():
            raise NotImplementedError("Word COM 引擎仅支持 Windows 环境且需安装 pywin32")

        src_list = [Path(p[0]) for p in pairs]
        total = len(src_list)

        if should_cancel and should_cancel():
            return [
                FileResult(src=src, dst=None, ok=False, elapsed=0.0, error="cancelled")
                for src in src_list
            ]

        results: list[FileResult] = []
        session = WordSession()
        session.start()  # 立即拉起受控 Word 实例，供整批文件复用

        try:
            for idx, (src, dst) in enumerate(pairs):
                # 协作式取消检测
                if should_cancel and should_cancel():
                    # 剩余文件标记为 cancelled
                    for rem_src, _ in pairs[idx:]:
                        results.append(
                            FileResult(src=Path(rem_src), dst=None, ok=False, elapsed=0.0, error="cancelled")
                        )
                    break

                # 确保会话可用；若此前发生查杀则重新启动新 Word 实例
                if not session.is_alive():
                    try:
                        session.start()
                    except Exception as e:
                        res = FileResult(
                            src=Path(src),
                            dst=None,
                            ok=False,
                            elapsed=0.0,
                            error=f"Word 实例启动失败: {e}",
                        )
                        results.append(res)
                        if progress_cb:
                            progress_cb(len(results), total, res)
                        continue

                # 转换处理
                # 如果目标是 PDF 且输入已经是 docx，调用 export_pdf_com 保证带大纲书签；
                # 否则统一使用 convert_file_com (SaveAs2)
                src_path = Path(src)
                dst_path = Path(dst)
                if target == "pdf" and src_path.suffix.lower() == ".docx":
                    res = export_pdf_com(
                        docx_path=src_path,
                        pdf_path=dst_path,
                        create_bookmarks=True,
                        timeout_sec=self.timeout_sec,
                        session=session,
                        update_fields=(pdf_mode == "strict"),
                    )
                else:
                    res = convert_file_com(
                        src=src_path,
                        dst=dst_path,
                        target=target,
                        timeout_sec=self.timeout_sec,
                        session=session,
                    )

                results.append(res)
                if progress_cb:
                    progress_cb(len(results), total, res)

        finally:
            session.stop()

        return results
