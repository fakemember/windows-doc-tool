"""
PySide6 主窗口界面交互与参数映射单元测试。
"""

from __future__ import annotations

import os

# 必须在 import PySide6 之前设置 offscreen 平台插件
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from pathlib import Path
from unittest.mock import MagicMock

import pytest
from PySide6.QtWidgets import QApplication, QMessageBox

from tests.fixtures_factory import build_docx
from wdt.pipeline import PipelineEvent, PipelineOptions, Stage
from wdt.toc.docx_stream_patcher import Position
from wdt.toc.page_calculator import PageMode
from wdt.toc.styles_templates import TocStyle
from wdt.ui.main_window import MainWindow


@pytest.fixture(scope="session")
def qapp():
    """管理全局 QApplication 单例。"""
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


@pytest.fixture
def main_window(qapp):
    """创建新的 MainWindow 实例，并在测试结束后清理。"""
    win = MainWindow()
    yield win
    # 清理测试遗留的 mock worker，避免 closeEvent 弹出真实确认框阻塞测试
    win.worker = None
    win.split_worker = None
    win.close()


def test_main_window_init(main_window):
    """测试主窗口与核心控件初始化。"""
    assert main_window.windowTitle().startswith("TFLOW")
    assert main_window.table.columnCount() == 5
    assert main_window.btn_start.isEnabled() is True
    assert main_window.btn_cancel.isEnabled() is False
    assert main_window.progress_bar.value() == 0


def test_add_paths_and_filtering(tmp_path: Path, main_window):
    """测试 add_paths 文件收集、目录展开与临时文件过滤。"""
    # 构造有效文件
    doc1 = tmp_path / "valid1.doc"
    rtf1 = tmp_path / "valid2.rtf"
    docx1 = tmp_path / "valid3.docx"
    doc1.write_bytes(b"dummy doc")
    rtf1.write_bytes(b"dummy rtf")
    docx1.write_bytes(b"dummy docx")

    # 构造应被过滤的文件
    tmp_file = tmp_path / "~$temp.docx"
    txt_file = tmp_path / "readme.txt"
    tmp_file.write_bytes(b"temp")
    txt_file.write_bytes(b"text")

    # 构造子目录及内部文件
    sub_dir = tmp_path / "nested"
    sub_dir.mkdir()
    nested_docx = sub_dir / "nested.docx"
    nested_docx.write_bytes(b"nested")

    # 执行添加
    main_window.add_paths([doc1, rtf1, docx1, tmp_file, txt_file, sub_dir])

    # 应只收录 doc1, rtf1, docx1, nested_docx (共 4 个)
    assert len(main_window.files_list) == 4
    assert main_window.table.rowCount() == 4

    names = [main_window.files_list[i].name for i in range(4)]
    assert "valid1.doc" in names
    assert "valid2.rtf" in names
    assert "valid3.docx" in names
    assert "nested.docx" in names
    assert "~$temp.docx" not in names
    assert "readme.txt" not in names


def test_ui_options_mapping_run_mode(main_window):
    """测试 UI 控件状态精准映射到 PipelineOptions (run 模式)。"""
    main_window.chk_docx.setChecked(True)
    main_window.chk_pdf.setChecked(True)
    main_window.chk_force.setChecked(True)

    # 选择英文规范样式
    main_window.card_en.setChecked(True)
    assert main_window.edit_toc_title.text() == "Table of Contents"
    main_window.combo_depth.setCurrentIndex(2)  # 1-3 级
    main_window.edit_toc_title.setText("临床试验报告目录")
    main_window.combo_position.setCurrentIndex(1)  # before-first-heading
    main_window.combo_page_mode.setCurrentIndex(1)  # static-offset
    main_window.spin_offset.setValue(5)
    main_window.chk_backup.setChecked(False)

    opts: PipelineOptions = main_window.get_pipeline_options()

    assert opts.mode == "run"
    assert opts.make_docx is True
    assert opts.make_pdf is True
    assert opts.force is True

    assert opts.toc is not None
    assert opts.toc.style == TocStyle.EN
    assert opts.toc.depth == 3
    assert opts.toc.title == "临床试验报告目录"
    assert opts.toc.position == Position.BEFORE_FIRST_HEADING
    assert opts.toc.page_mode == PageMode.STATIC_OFFSET
    assert opts.toc.page_offset == 5
    assert opts.toc.backup is False


def test_ui_options_mapping_convert_modes(main_window):
    """测试关闭目录生成或源文档已有目录时，自动切换为 convert 模式。"""
    # 1. 关闭“生成目录” -> 仅转换
    main_window.chk_enable_toc.setChecked(False)
    main_window.chk_docx.setChecked(False)
    main_window.chk_pdf.setChecked(True)
    opts_conv = main_window.get_pipeline_options()
    assert opts_conv.mode == "convert"
    assert opts_conv.make_docx is False
    assert opts_conv.make_pdf is True

    # 2. 源文档已有目录 -> 仅转换
    main_window.radio_src_has_toc.setChecked(True)
    opts_src_toc = main_window.get_pipeline_options()
    assert opts_src_toc.mode == "convert"


def test_pipeline_event_elapsed_column(tmp_path: Path, main_window):
    """耗时列应来自结构化 elapsed 字段，而不是解析中文消息文本。"""
    doc = tmp_path / "report.docx"
    doc.write_bytes(b"x")
    main_window.add_paths([doc])

    main_window._on_pipeline_event(
        PipelineEvent(
            stage=Stage.TOC,
            src=doc.resolve(),
            status="ok",
            message="条目: 3, 时长: 1.23s (Word COM 原生单遍直出)",
            elapsed=1.234,
        )
    )
    assert main_window.table.item(0, 3).text() == "1.23s"


def test_close_during_running_worker_stays_open(main_window, monkeypatch):
    """任务运行中关闭窗口需先确认；选择“否”时取消退出。"""
    fake_worker = MagicMock()
    fake_worker.isRunning.return_value = True
    main_window.worker = fake_worker

    monkeypatch.setattr(
        QMessageBox,
        "question",
        lambda *a, **k: QMessageBox.StandardButton.No,
    )
    event = MagicMock()
    main_window.closeEvent(event)

    fake_worker.cancel.assert_not_called()
    event.ignore.assert_called_once()
    event.accept.assert_not_called()

    main_window.worker = None


def test_close_running_worker_waits_for_shutdown(main_window, monkeypatch):
    """确认退出后应请求取消并等待线程结束，再接受关闭事件。"""
    fake_worker = MagicMock()
    fake_worker.isRunning.side_effect = [True, True, False]
    main_window.worker = fake_worker

    monkeypatch.setattr(
        QMessageBox,
        "question",
        lambda *a, **k: QMessageBox.StandardButton.Yes,
    )
    event = MagicMock()
    main_window.closeEvent(event)

    fake_worker.cancel.assert_called_once()
    fake_worker.wait.assert_called_once()
    event.accept.assert_called_once()

    main_window.worker = None


def test_cancel_button_state(main_window):
    """测试中止操作时按钮状态切换。"""
    mock_worker = MagicMock()
    mock_worker.isRunning.return_value = True
    main_window.worker = mock_worker

    main_window.btn_cancel.setEnabled(True)
    main_window.btn_cancel.setText("⏹ 中止")

    main_window.on_cancel_pipeline()

    # 应当调用 worker.cancel()，并将文案切换为正在中止
    mock_worker.cancel.assert_called_once()
    assert main_window.btn_cancel.text() == "正在中止…"
    assert main_window.btn_cancel.isEnabled() is False

    main_window.worker = None


def test_clear_and_remove_items(tmp_path: Path, main_window):
    """测试清空列表与移除选中项。"""
    f1 = tmp_path / "1.doc"
    f2 = tmp_path / "2.docx"
    f1.write_bytes(b"1")
    f2.write_bytes(b"2")

    main_window.add_paths([f1, f2])
    assert main_window.table.rowCount() == 2

    # 选中第一行并移除
    main_window.table.selectRow(0)
    main_window.on_remove_selected()
    assert main_window.table.rowCount() == 1
    assert main_window.files_list == [f2.resolve()]

    # 清空列表
    main_window.on_clear_files()
    assert main_window.table.rowCount() == 0
    assert len(main_window.files_list) == 0


def test_missing_word_engine_dialog_interception(tmp_path: Path, main_window, monkeypatch):
    """测试 Word 引擎缺失时拦截并弹出警告。"""
    from wdt.core.engine_finder import WordEngine
    main_window.word_engine = WordEngine(available=False, version="", app_path=None, error="Word not installed")

    doc = tmp_path / "a.docx"
    doc.write_bytes(b"test")
    main_window.add_paths([doc])

    main_window.chk_pdf.setChecked(True)

    alert_called = False

    def mock_critical(parent, title, text):
        nonlocal alert_called
        alert_called = True
        assert "缺少 Word COM 引擎" in title

    monkeypatch.setattr(QMessageBox, "critical", mock_critical)
    main_window.on_start_pipeline()

    assert alert_called is True
    assert main_window.worker is None


def test_ui_source_has_toc_direct_convert(main_window):
    """原文档已有目录 → 跳过目录编排，支持转换 DOCX / PDF。"""
    main_window.radio_src_has_toc.setChecked(True)

    # 目录编排被禁用，但输出格式复选框保持可用
    assert main_window.chk_enable_toc.isChecked() is False
    assert main_window.chk_enable_toc.isEnabled() is False
    assert main_window.chk_docx.isEnabled() is True
    assert main_window.chk_pdf.isEnabled() is True

    # 测试仅勾选 DOCX
    main_window.chk_docx.setChecked(True)
    main_window.chk_pdf.setChecked(False)
    opts_docx = main_window.get_pipeline_options()
    assert opts_docx.mode == "convert"
    assert opts_docx.make_docx is True
    assert opts_docx.make_pdf is False

    # 测试仅勾选 PDF
    main_window.chk_docx.setChecked(False)
    main_window.chk_pdf.setChecked(True)
    opts_pdf = main_window.get_pipeline_options()
    assert opts_pdf.mode == "convert"
    assert opts_pdf.make_docx is False
    assert opts_pdf.make_pdf is True

    # 切回全新编排：恢复流水线默认值
    main_window.radio_src_no_toc.setChecked(True)
    opts2 = main_window.get_pipeline_options()
    assert opts2.mode == "run"
    assert main_window.chk_enable_toc.isChecked() is True
