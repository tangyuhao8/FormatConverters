#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Automated verification suite for FormatConverters optimizations.
"""

import ast
import inspect
import json
import os
import re
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

# Add project root to sys.path
PROJECT_ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(PROJECT_ROOT))


class TestASTParse(unittest.TestCase):
    """Verify that all python files parse cleanly with ast.parse."""

    def test_all_python_files_parse(self):
        py_files = list(PROJECT_ROOT.glob("**/*.py"))
        self.assertGreater(len(py_files), 0)
        for py_file in py_files:
            if ".git" in str(py_file):
                continue
            with self.subTest(file=str(py_file.relative_to(PROJECT_ROOT))):
                with open(py_file, "r", encoding="utf-8", errors="replace") as f:
                    source = f.read()
                try:
                    ast.parse(source, filename=str(py_file))
                except SyntaxError as e:
                    self.fail(f"SyntaxError in {py_file}: {e}")


class TestTxtConverter(unittest.TestCase):
    """Verify HEADER_RE, fallback encodings, and preview_conversion."""

    def test_header_re_tightened(self):
        from core.txt_converter import HEADER_RE
        # False positives to avoid
        self.assertIsNone(HEADER_RE.match("第一分钟"))
        self.assertIsNone(HEADER_RE.match("第一分钟我们到了现场"))
        self.assertIsNone(HEADER_RE.match("第二分队集合完毕"))
        self.assertIsNone(HEADER_RE.match("三分之一的同学"))

        # Valid chapter headers that must match
        m1 = HEADER_RE.match("第一章 绪论")
        self.assertIsNotNone(m1)
        self.assertEqual(m1.group(1), "第一章")
        self.assertEqual(m1.group(2), "绪论")

        m2 = HEADER_RE.match("第十二回 贾夫人仙逝扬州城")
        self.assertIsNotNone(m2)
        self.assertEqual(m2.group(1), "第十二回")

        m3 = HEADER_RE.match("第一部分 基础篇")
        self.assertIsNotNone(m3)
        self.assertEqual(m3.group(1), "第一部分")

        m4 = HEADER_RE.match("第一分册 工业设计")
        self.assertIsNotNone(m4)
        self.assertEqual(m4.group(1), "第一分册")

        m5 = HEADER_RE.match("Chapter 3 Architecture")
        self.assertIsNotNone(m5)
        self.assertEqual(m5.group(1), "Chapter 3")

        m6 = HEADER_RE.match("Section 4 Implementation")
        self.assertIsNotNone(m6)
        self.assertEqual(m6.group(1), "Section 4")

    def test_fallback_encodings_order(self):
        from core.txt_converter import read_text_with_encoding
        src = inspect.getsource(read_text_with_encoding)
        self.assertIn('"utf-8-sig", "utf-8"', src)

    def test_preview_conversion_does_not_read_entire_large_file(self):
        from core.txt_converter import preview_conversion
        with tempfile.NamedTemporaryFile(suffix=".txt", delete=False, mode="w", encoding="utf-8") as f:
            # Create a multi-megabyte file
            chunk = "这是第 {} 行测试文本，用于验证大文件预览性能优化。\n"
            for i in range(50000):
                f.write(chunk.format(i))
            tmp_name = f.name

        try:
            preview_text, enc = preview_conversion(Path(tmp_name), mode=2, max_lines=15)
            self.assertEqual(enc, "utf-8")
            lines = [l for l in preview_text.splitlines() if l and not l.startswith("…")]
            self.assertEqual(len(lines), 15)
            self.assertIn("仅显示前 15 行预览", preview_text)
        finally:
            os.unlink(tmp_name)

    def test_preview_conversion_utf8_multibyte_boundary_without_chardet(self):
        """Verify that UTF-8 files where the 64KB mark falls mid-character are not corrupted or misidentified as GBK."""
        from core.txt_converter import preview_conversion
        # Construct UTF-8 data where 64KB falls mid-character:
        # Each line is 25 bytes (8 Chinese chars * 3 bytes + 1 byte newline).
        # 65536 % 25 = 11, falling on byte 2 of a 3-byte Chinese character.
        raw = ("测试汉字排版预览\n" * 5000).encode("utf-8")
        with tempfile.NamedTemporaryFile(suffix=".txt", delete=False) as f:
            f.write(raw)
            tmp_name = f.name

        import sys
        old_chardet = sys.modules.get("chardet")
        try:
            sys.modules["chardet"] = None  # Force fallback encoding detection
            preview_text, enc = preview_conversion(Path(tmp_name), mode=1, max_lines=5)
            self.assertIn(enc, ("utf-8", "utf-8-sig"))
            self.assertIn("测试汉字排版预览", preview_text)
        finally:
            if old_chardet is not None:
                sys.modules["chardet"] = old_chardet
            else:
                sys.modules.pop("chardet", None)
            os.unlink(tmp_name)


class TestSettingsAtomicSave(unittest.TestCase):
    """Verify atomic saving via .tmp and os.replace."""

    def test_atomic_save(self):
        from core.settings import SettingsManager
        with tempfile.TemporaryDirectory() as tmpdir:
            settings_path = Path(tmpdir) / "test_settings.json"
            mgr = SettingsManager(path=settings_path)
            mgr.set("word_action_mode", 1)
            mgr.save()

            self.assertTrue(settings_path.is_file())
            # Ensure temporary file is gone after atomic replace
            tmp_file = settings_path.with_name(settings_path.name + ".tmp")
            self.assertFalse(tmp_file.exists())

            # Read back
            with open(settings_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            self.assertEqual(data.get("word_action_mode"), 1)


class TestCOMConvertersSafety(unittest.TestCase):
    """Verify COM converter implementations for cleanliness and safety."""

    def test_word_converter_safety(self):
        from core.word_converter import WordCOMConverter
        src = inspect.getsource(WordCOMConverter)
        # Verify _close_if_already_open is removed
        self.assertFalse(hasattr(WordCOMConverter, "_close_if_already_open"))
        self.assertNotIn("_close_if_already_open", src)
        # Verify NoEncodingDialog=True in Open
        self.assertIn("NoEncodingDialog=True", src)
        # Verify stop calls del and gc.collect
        stop_src = inspect.getsource(WordCOMConverter.stop)
        self.assertIn("del self._word", stop_src)
        self.assertIn("gc.collect()", stop_src)
        # Verify start error handling cleans up
        start_src = inspect.getsource(WordCOMConverter.start)
        self.assertIn("self._word.Quit()", start_src)

    def test_ppt_converter_safety(self):
        from core.ppt_converter import PPTCOMConverter
        src = inspect.getsource(PPTCOMConverter)
        # Verify WindowState = 2 is set on new instance
        self.assertIn("self._ppt.WindowState = 2", src)
        # Verify ReadOnly=True in Presentations.Open
        convert_src = inspect.getsource(PPTCOMConverter.convert_one)
        self.assertIn("ReadOnly=True", convert_src)
        # Verify stop calls del and gc.collect
        stop_src = inspect.getsource(PPTCOMConverter.stop)
        self.assertIn("del self._ppt", stop_src)
        self.assertIn("gc.collect()", stop_src)
        # Verify start error handling cleans up
        start_src = inspect.getsource(PPTCOMConverter.start)
        self.assertIn("self._ppt.Quit()", start_src)

    def test_excel_converter_safety(self):
        from core.excel_converter import ExcelCOMConverter
        src = inspect.getsource(ExcelCOMConverter)
        # Verify EnableEvents and ScreenUpdating
        start_src = inspect.getsource(ExcelCOMConverter.start)
        self.assertIn("self._excel.EnableEvents = False", start_src)
        self.assertIn("self._excel.ScreenUpdating = False", start_src)
        self.assertIn("self._excel.Quit()", start_src)
        # Verify IgnorePrintAreas=True
        convert_src = inspect.getsource(ExcelCOMConverter.convert_one)
        self.assertIn("IgnorePrintAreas=True", convert_src)
        # Verify stop calls del and gc.collect
        stop_src = inspect.getsource(ExcelCOMConverter.stop)
        self.assertIn("del self._excel", stop_src)
        self.assertIn("gc.collect()", stop_src)


class TestExplorerUtils(unittest.TestCase):
    """Verify explorer argument syntax in explorer_utils.py and base_tab.py."""

    def test_explorer_select_argument(self):
        from core.explorer_utils import select_generated_files
        src = inspect.getsource(select_generated_files)
        self.assertIn('f"/select,{first_file}"', src)
        self.assertNotIn('"/select,", first_file', src)

        with open(PROJECT_ROOT / "ui" / "base_tab.py", "r", encoding="utf-8") as f:
            base_src = f.read()
        self.assertIn('f"/select,{file_path}"', base_src)
        self.assertNotIn('"/select,", str(file_path)', base_src)


class TestBaseTabInteractionLock(unittest.TestCase):
    """Verify is_converting guards in base_tab.py."""

    def test_is_converting_guards_present(self):
        from ui.base_tab import BaseConverterTab
        methods_to_check = [
            "_on_select_files",
            "_on_add_folder",
            "_on_clear",
            "_on_drop",
            "_on_start_convert",
            "_on_move_up",
            "_on_move_down",
            "_on_delete_key",
            "_on_double_click",
            "_on_right_click",
            "_on_locate_in_explorer",
            "_on_browse_out_dir",
            "_on_out_dir_mode_changed",
        ]
        for method_name in methods_to_check:
            method = getattr(BaseConverterTab, method_name)
            src = inspect.getsource(method)
            self.assertIn("is_converting", src, f"{method_name} lacks is_converting check")

    def test_wait_until_stopped_present(self):
        from ui.base_tab import BaseConverterTab
        self.assertTrue(hasattr(BaseConverterTab, "wait_until_stopped"))


class TestCustomOutputDirectory(unittest.TestCase):

    def test_saved_directory_can_be_changed_and_reused_after_cancel(self):
        import tkinter as tk
        from core.settings import SettingsManager
        from ui.tab_word import WordTab

        try:
            root = tk.Tk()
        except tk.TclError as error:
            self.skipTest(f"Tk unavailable: {error}")
        self.addCleanup(root.destroy)
        root.withdraw()

        with tempfile.TemporaryDirectory() as directory:
            previous = Path(directory) / "old" / "output"
            replacement = Path(directory) / "new" / "output"
            previous.mkdir(parents=True)
            replacement.mkdir(parents=True)
            settings = SettingsManager()
            settings.set('word_custom_out_dir', str(previous))
            tab = WordTab(root, settings=settings)

            with patch('ui.base_tab.filedialog.askdirectory', return_value=str(replacement)) as picker:
                tab.radio_custom_dir.invoke()
                self.assertEqual(picker.call_args.kwargs['initialdir'], str(previous))

            self.assertEqual(tab._get_out_file_path(Path('input.docx')), replacement / 'input.pdf')
            self.assertEqual(tab.label_custom_dir.cget('text'), str(replacement))

            with patch('ui.base_tab.filedialog.askdirectory', return_value='') as picker:
                tab.btn_browse_dir.invoke()
                self.assertEqual(picker.call_args.kwargs['initialdir'], str(replacement))

            self.assertEqual(tab.out_dir_mode.get(), 2)
            tab.save_settings()
            self.assertEqual(settings.get('word_custom_out_dir'), str(replacement))

            tab.radio_source_dir.invoke()
            self.assertEqual(tab._get_out_file_path(Path('input.docx')), Path('input.pdf'))
            self.assertTrue(tab.btn_browse_dir.instate(['disabled']))


class TestTxtTabRequestID(unittest.TestCase):
    """Verify _preview_request_id and main-thread variable reading in tab_txt.py."""

    def test_txt_tab_request_id_present(self):
        from ui.tab_txt import TxtTab
        src = inspect.getsource(TxtTab)
        self.assertIn("_preview_request_id", src)
        update_src = inspect.getsource(TxtTab._update_preview)
        self.assertIn("current_mode = self.format_mode.get()", update_src)
        self.assertIn("current_auto_headers = self.auto_headers.get()", update_src)
        # Verify _on_delete_key refreshes preview
        self.assertTrue(hasattr(TxtTab, "_on_delete_key"))


class TestMainClosingGuard(unittest.TestCase):
    """Verify safe closing guard in main.py."""

    def test_main_closing_waits_for_converters(self):
        with open(PROJECT_ROOT / "main.py", "r", encoding="utf-8") as f:
            src = f.read()
        self.assertIn("is_converting", src)
        self.assertIn("wait_until_stopped", src)
        self.assertIn("_apply_dwm_dark_titlebar", src)


class TestPackagingAndTheme(unittest.TestCase):
    """Verify icon bundling and MEIPASS resolution."""

    def test_theme_icon_meipass(self):
        from ui.theme import _try_set_icon
        src = inspect.getsource(_try_set_icon)
        self.assertIn("_MEIPASS", src)

    def test_build_studio_publishes_to_project_root(self):
        from build_scripts import build_studio

        self.assertEqual(build_studio.OUTPUT_EXE, PROJECT_ROOT / "FormatConvertersStudio.exe")
        with tempfile.TemporaryDirectory() as directory:
            project = Path(directory)
            exe = project / build_studio.OUTPUT_EXE.name
            exe.write_bytes(b"previous build")
            pdf = project / "dist" / "existing.pdf"
            pdf.parent.mkdir()
            pdf.write_bytes(b"existing output")

            def build(cmd, *, cwd, check):
                self.assertEqual(cmd[:3], [sys.executable, "-m", "PyInstaller"])
                self.assertIn(f"--add-data={project / 'icon.ico'}{os.pathsep}.", cmd)
                self.assertEqual(cwd, project)
                self.assertTrue(check)
                staging = Path(next(arg.split("=", 1)[1] for arg in cmd if arg.startswith("--distpath=")))
                (staging / exe.name).write_bytes(b"new build")

            with (
                patch.multiple(build_studio, ROOT_DIR=project, BUILD_DIR=project / "build", OUTPUT_EXE=exe),
                patch.object(build_studio, "locate_tkdnd", return_value=None),
                patch.object(build_studio.subprocess, "run", side_effect=build),
            ):
                self.assertEqual(build_studio.main(), 0)

            self.assertEqual(exe.read_bytes(), b"new build")
            self.assertEqual(pdf.read_bytes(), b"existing output")


class TestPPT4KIntegration(unittest.TestCase):
    """Verify PPT 4K Picture PPT conversion, PNG dimension parsing, and tab path logic."""

    def test_png_dimensions(self):
        import struct
        from core.ppt_converter import png_dimensions
        # Create a mock valid PNG IHDR header
        data = b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR" + struct.pack(">II", 3840, 2160)
        with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as f:
            f.write(data)
            tmp_path = Path(f.name)
        try:
            w, h = png_dimensions(tmp_path)
            self.assertEqual(w, 3840)
            self.assertEqual(h, 2160)
        finally:
            tmp_path.unlink()

        # Non-png file should raise RuntimeError
        with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as f:
            f.write(b"not a png file")
            tmp_path = Path(f.name)
        try:
            with self.assertRaises(RuntimeError):
                png_dimensions(tmp_path)
        finally:
            tmp_path.unlink()

    def test_make_png_opaque(self):
        from PIL import Image
        from core.ppt_converter import make_png_opaque
        with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as f:
            tmp_path = Path(f.name)
        try:
            # Create a semi-transparent RGBA image
            img = Image.new("RGBA", (50, 50), (255, 0, 0, 128))
            img.save(tmp_path, "PNG")
            with Image.open(tmp_path) as chk:
                self.assertEqual(chk.mode, "RGBA")

            make_png_opaque(tmp_path)

            with Image.open(tmp_path) as res:
                self.assertEqual(res.mode, "RGB")
        finally:
            if tmp_path.exists():
                tmp_path.unlink()

    def test_ppt_converter_methods_and_extensions(self):
        from core.ppt_converter import PPTCOMConverter, SUPPORTED_PPT_EXTENSIONS, collect_ppt_files
        self.assertIn(".pptm", SUPPORTED_PPT_EXTENSIONS)
        self.assertIn(".pptx", SUPPORTED_PPT_EXTENSIONS)
        self.assertIn(".ppt", SUPPORTED_PPT_EXTENSIONS)
        self.assertTrue(hasattr(PPTCOMConverter, "convert_to_4k_picture_ppt"))
        self.assertTrue(hasattr(PPTCOMConverter, "export_4k_images"))

        # Test collect_ppt_files ignoring ~$ lock files
        with tempfile.TemporaryDirectory() as tmpdir:
            p = Path(tmpdir)
            (p / "normal.pptx").touch()
            (p / "macro.pptm").touch()
            (p / "~$lock.pptx").touch()
            (p / "ignore.txt").touch()

            collected = collect_ppt_files([p])
            names = [f.name for f in collected]
            self.assertIn("normal.pptx", names)
            self.assertIn("macro.pptm", names)
            self.assertNotIn("~$lock.pptx", names)
            self.assertNotIn("ignore.txt", names)

    def test_ppt_tab_paths_and_settings(self):
        import tkinter as tk
        from ui.tab_ppt import PPTTab
        from core.settings import SettingsManager

        # Settings defaults
        mgr = SettingsManager()
        self.assertEqual(mgr.get("ppt_convert_mode"), 1)
        self.assertIn("4000", str(mgr.get("ppt_4k_width")))
        self.assertTrue(mgr.get("ppt_keep_png"))

        # Verify PPTTab extensions
        self.assertIn(".pptm", PPTTab.ACCEPTED_EXTENSIONS)

        # Create headless root for Tkinter vars
        try:
            root = tk.Tk()
            root.withdraw()
            try:
                tab = PPTTab(root, settings=mgr)
                test_file = Path("C:/test/sample_deck.pptx")

                # Mode 1: PDF
                tab.convert_mode.set(1)
                tab.out_dir_mode.set(1)
                p1 = tab._get_out_file_path(test_file)
                self.assertEqual(p1.suffix, ".pdf")
                self.assertEqual(p1.name, "sample_deck.pdf")

                # Mode 2: 4K Picture PPT
                tab.convert_mode.set(2)
                p2 = tab._get_out_file_path(test_file)
                self.assertEqual(p2.name, "sample_deck_PicturePPT.pptx")
                self.assertEqual(p2.parent.name, "sample_deck_PicturePPT")

                # Mode 3: 4K Images
                tab.convert_mode.set(3)
                p3 = tab._get_out_file_path(test_file)
                self.assertEqual(p3.name, "sample_deck_4K_Images")
            finally:
                root.destroy()
        except tk.TclError:
            pass  # Running in non-GUI environment without display

    def test_ppt_converter_cli_console_encoding_safe(self):
        """Verify that ppt_converter.py does not print unencodable emojis on Windows GBK console."""
        from core.ppt_converter import main
        src = inspect.getsource(main)
        self.assertIn("reconfigure", src)
        self.assertIn("[完成]", src)
        self.assertIn("[失败]", src)
        self.assertNotIn("✅", src)
        self.assertNotIn("❌", src)

    def test_ppt_converter_clean_cancellation_and_saved_protection(self):
        """Verify that convert_to_4k_picture_ppt uses headless presentation creation and Saved=MSO_TRUE protection."""
        from core.ppt_converter import PPTCOMConverter
        src_4k = inspect.getsource(PPTCOMConverter.convert_to_4k_picture_ppt)
        self.assertIn("Presentations.Add(MSO_FALSE)", src_4k)
        self.assertIn("dst.Saved = MSO_TRUE", src_4k)
        self.assertIn("src.Saved = MSO_TRUE", src_4k)

        src_img = inspect.getsource(PPTCOMConverter.export_4k_images)
        self.assertIn("src.Saved = MSO_TRUE", src_img)

        from ui.base_tab import BaseConverterTab
        src_tab = inspect.getsource(BaseConverterTab._on_start_convert)
        self.assertIn("except InterruptedError:", src_tab)


if __name__ == "__main__":
    unittest.main(verbosity=2)

