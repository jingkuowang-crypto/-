from __future__ import annotations

import importlib.util
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch


MODULE_PATH = Path(__file__).with_name("报关退税.py")


def load_module():
    spec = importlib.util.spec_from_file_location("baoguan_tuishui", MODULE_PATH)
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


class RunProcessingTests(unittest.TestCase):
    def test_run_processing_handles_single_xlsx_file(self):
        module = load_module()
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            input_file = tmp_path / "单文件.xlsx"
            input_file.write_bytes(b"placeholder")
            calls = []

            def fake_process_file(path, output_dir):
                calls.append((path, output_dir))
                return module.ProcessResult(file_name=path.name, status="成功", output_file=str(output_dir / path.name))

            with patch.object(module, "process_file", fake_process_file):
                results, log_file = module.run_processing(input_file)

            self.assertEqual([item.file_name for item in results], ["单文件.xlsx"])
            self.assertEqual(calls, [(input_file, tmp_path / module.DEFAULT_OUTPUT_DIR_NAME)])
            self.assertEqual(log_file, tmp_path / module.DEFAULT_OUTPUT_DIR_NAME / "处理日志.csv")

    def test_run_processing_handles_folder_input(self):
        module = load_module()
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            source_dir = tmp_path / "待处理"
            source_dir.mkdir()
            output_dir = source_dir / module.DEFAULT_OUTPUT_DIR_NAME
            (source_dir / "A.xlsx").write_bytes(b"placeholder")
            (source_dir / "B.xlsx").write_bytes(b"placeholder")
            (source_dir / "~$临时.xlsx").write_bytes(b"placeholder")
            processed = []

            def fake_process_file(path, selected_output_dir):
                processed.append(path.name)
                return module.ProcessResult(file_name=path.name, status="成功", output_file=str(selected_output_dir / path.name))

            with patch.object(module, "process_file", fake_process_file):
                results, log_file = module.run_processing(source_dir)

            self.assertEqual(processed, ["A.xlsx", "B.xlsx"])
            self.assertEqual([item.file_name for item in results], ["A.xlsx", "B.xlsx"])
            self.assertEqual(log_file, output_dir / "处理日志.csv")

    def test_main_launches_gui_when_cli_flag_is_not_used(self):
        module = load_module()

        with patch.object(module, "parse_args") as parse_args, patch.object(module, "launch_gui") as launch_gui:
            parse_args.return_value = type("Args", (), {"cli": False})()

            exit_code = module.main()

        self.assertEqual(exit_code, 0)
        launch_gui.assert_called_once_with()

    def test_main_uses_processing_when_cli_flag_is_used(self):
        module = load_module()
        result = module.ProcessResult(file_name="A.xlsx", status="成功", output_file="out/A.xlsx")
        args = type("Args", (), {"cli": True, "source_dir": Path("in"), "output_dir": Path("out")})()

        with patch.object(module, "parse_args", return_value=args), patch.object(
            module, "run_processing", return_value=([result], Path("out") / "处理日志.csv")
        ) as run_processing:
            exit_code = module.main()

        self.assertEqual(exit_code, 0)
        run_processing.assert_called_once_with(Path("in"), Path("out"))


if __name__ == "__main__":
    unittest.main()
