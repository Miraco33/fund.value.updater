import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from unittest.mock import patch
from zipfile import BadZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference

import main


class RequestTimeoutTests(unittest.TestCase):
    def test_get_adds_default_timeout_only_when_omitted(self):
        with patch.object(main, "_original_get") as original:
            main.requests.get("https://example.invalid")
            original.assert_called_once_with("https://example.invalid", timeout=(3.0, 10.0))
            for timeout in (None, 4, (1, 2)):
                with self.subTest(timeout=timeout):
                    main.requests.get("https://example.invalid", timeout=timeout)
                    original.assert_called_with("https://example.invalid", timeout=timeout)


class SnapshotTests(unittest.TestCase):
    def test_each_run_shares_successful_snapshots_across_sheets(self):
        with (
            tempfile.TemporaryDirectory() as tmp_dir,
            patch.object(main, "DATA_DIR", Path(tmp_dir)),
            patch.object(main, "HAS_AKSHARE", True),
            patch.object(main, "load_fund_name_map", return_value={"000001": "样本"}),
            patch.object(main, "fetch_fund_data", side_effect=[
                {"nav": 1.1, "today_pct": 2}, {"nav": 1.2, "today_pct": -1}
            ]) as fetch,
            patch.object(main.time, "sleep") as sleep,
            patch("builtins.print"),
        ):
            path = main.get_today_filename()
            wb = Workbook()
            wb.active.title = main.MANUAL_SHEET
            wb.active["A2"] = "000999"
            for sheet, code in zip(main.AUTO_SHEETS, (1, "000001", "1")):
                ws = wb.create_sheet(sheet)
                ws.append(main.HEADERS)
                ws.append([code])
            wb.save(path)

            for i, (nav, growth) in enumerate([(1.1, 0.02), (1.2, -0.01)], start=1):
                main.main()
                self.assertEqual(fetch.call_count, i)
                self.assertEqual(sleep.call_count, i)
                fetch.assert_called_with("000001")
                result = load_workbook(path)
                self.assertEqual(result[main.MANUAL_SHEET]["A2"].value, "000999")
                for sheet in main.AUTO_SHEETS:
                    self.assertEqual([c.value for c in result[sheet]["B2:D2"][0]],
                                     ["样本", nav, growth])
                result.close()

    def test_repeated_code_retries_failure_and_empty_data_with_throttling(self):
        ws = Workbook().active
        ws.title = "ETF"
        ws.append(main.HEADERS)
        for _ in range(4):
            ws.append(["000001"])
        responses = [RuntimeError("离线故障"), {"is_building_period": True, "name": "样本"},
                     {"nav": 1.3, "today_pct": 1}]
        with (
            patch.object(main, "fetch_fund_data", side_effect=responses) as fetch,
            patch.object(main, "fetch_fund_name_from_akshare", return_value=None),
            patch.object(main.time, "sleep") as sleep,
            self.assertLogs(level="WARNING") as logs,
        ):
            self.assertEqual(main.update_sheet(ws), (4, 3, 1))
        self.assertIn("离线故障", logs.output[0])
        self.assertEqual(fetch.call_count, 3)
        self.assertEqual(sleep.call_count, 3)
        for call in sleep.call_args_list:
            self.assertTrue(main.REQUEST_INTERVAL_MIN <= call.args[0] <= main.REQUEST_INTERVAL_MAX)
        self.assertEqual([ws[f"C{i}"].value for i in (2, 3)], [1.3, 1.3])
        self.assertEqual(ws["B4"].value, "数据获取失败")

    def test_manual_and_custom_sheets_are_skipped_even_when_called_directly(self):
        with patch.object(main, "fetch_fund_data") as fetch:
            for title in (main.MANUAL_SHEET, "自定义"):
                ws = Workbook().active
                ws.title = title
                ws["A2"] = "000001"
                self.assertEqual(main.update_sheet(ws), (0, 0, 0))
                self.assertEqual(ws.dimensions, "A2:A2")
            fetch.assert_not_called()

    def test_name_map_preserves_leading_zeros_and_last_nonempty_name(self):
        table = main.pd.DataFrame({"代码": [" 000001 ", "000001", "000001", " "],
                                   "简称": ["旧名", " 新名 ", "", "无效"]})
        with (
            patch.object(main, "_fund_name_map", None),
            patch.object(main, "HAS_AKSHARE", True),
            patch.object(main, "ak", create=True) as ak,
        ):
            ak.fund_name_em.return_value = table
            self.assertEqual(main.load_fund_name_map(), {"000001": "新名"})
            main._fund_name_map = None
            ak.fund_name_em.side_effect = RuntimeError("离线故障")
            ak.fund_em_fund_name.return_value = table
            self.assertEqual(main.load_fund_name_map(), {"000001": "新名"})


class WorkbookContractTests(unittest.TestCase):
    def test_first_run_creates_template_only_at_save(self):
        with tempfile.TemporaryDirectory() as tmp_dir, patch.object(main, "DATA_DIR", Path(tmp_dir)):
            wb, target = main.load_or_inherit_workbook()
            self.assertFalse(target.exists())
            main.save_workbook(wb, target)
            result = load_workbook(target)
            self.assertEqual(result.sheetnames, main.SHEET_ORDER)
            for title in main.AUTO_SHEETS:
                self.assertEqual(list(next(result[title].values)), main.HEADERS)
            self.assertIsNone(result[main.MANUAL_SHEET]["A1"].value)
            result.close()

    def test_legacy_migration_uses_memory_copy_only(self):
        with tempfile.TemporaryDirectory() as tmp_dir, patch.object(main, "DATA_DIR", Path(tmp_dir)):
            source = Path(tmp_dir) / "fund_tracker_2000-01-01.xlsx"
            wb = Workbook()
            wb.active.title = "私募"
            wb.active.append(["代码", "名称"])
            wb.active.append(["P1", "样本", 1.1, None, None, 0.1, 0.2, 0.3])
            wb.save(source)
            original = source.read_bytes()
            with patch.object(main, "merge_legacy_sheets", side_effect=ValueError("迁移中断")):
                with self.assertRaises(ValueError):
                    main.load_or_inherit_workbook()
            self.assertFalse(main.get_today_filename().exists())
            result, target = main.load_or_inherit_workbook()
            self.assertNotIn("私募", result.sheetnames)
            self.assertEqual([c.value for c in result[main.MANUAL_SHEET][2]],
                             ["P1", "样本", 1.1, 0.1, 0.2, 0.3])
            main.save_workbook(result, target)
            self.assertEqual(source.read_bytes(), original)

    def test_bad_history_never_becomes_an_empty_today_file(self):
        with tempfile.TemporaryDirectory() as tmp_dir, patch.object(main, "DATA_DIR", Path(tmp_dir)):
            source = Path(tmp_dir) / "fund_tracker_2000-01-01.xlsx"
            source.write_bytes(b"invalid")
            with self.assertRaises(BadZipFile):
                main.load_or_inherit_workbook()
            self.assertEqual(source.read_bytes(), b"invalid")
            self.assertFalse(main.get_today_filename().exists())

    def test_failed_save_or_replace_preserves_existing_file_and_cleans_up(self):
        with tempfile.TemporaryDirectory() as tmp_dir:
            target = Path(tmp_dir) / "today.xlsx"
            wb = Workbook()
            wb.active["A1"] = "原始数据"
            wb.save(target)
            original = target.read_bytes()
            wb.active["A1"] = "变更"

            def interrupted_write(path):
                Path(path).write_bytes(b"partial")
                raise OSError("模拟写入中断")

            for failure in (patch.object(wb, "save", side_effect=interrupted_write),
                            patch.object(main.os, "replace", side_effect=PermissionError("文件被占用"))):
                with failure, self.assertRaises(OSError):
                    main.save_workbook(wb, target)
                self.assertEqual(target.read_bytes(), original)
                self.assertEqual(list(Path(tmp_dir).iterdir()), [target])

    def test_reorder_sheets_preserves_unknown_sheets(self):
        wb = Workbook()
        wb.remove(wb.active)
        for name in ["自定义甲", "ETF", "主推公募", "自定义乙", "私募资管", "个人关注产品"]:
            wb.create_sheet(name)

        main.reorder_sheets(wb)

        self.assertEqual(
            wb.sheetnames,
            ["主推公募", "ETF", "私募资管", "个人关注产品", "自定义甲", "自定义乙"],
        )

    def test_auto_sheet_views_do_not_change_manual_or_custom_sheets(self):
        wb = Workbook()
        auto_ws = wb.active
        auto_ws.title = "主推公募"
        auto_ws.append(main.HEADERS)
        manual_ws = wb.create_sheet(main.MANUAL_SHEET)
        manual_ws.append(["手工列", "公式列"])
        manual_ws.append([1, "=A2+1"])
        manual_ws.auto_filter.ref = "A1:A2"
        manual_ws.freeze_panes = "C3"
        manual_ws.column_dimensions["A"].width = 37
        custom_ws = wb.create_sheet("自定义")
        custom_ws.append(["x"])
        custom_ws.freeze_panes = "D4"
        custom_ws.column_dimensions["A"].width = 42

        main.adjust_auto_sheet_column_widths(wb)
        main.configure_auto_sheet_views(wb)

        self.assertEqual(auto_ws.auto_filter.ref, auto_ws.dimensions)
        self.assertEqual(auto_ws.freeze_panes, "B2")
        self.assertEqual(manual_ws.auto_filter.ref, "A1:A2")
        self.assertEqual(manual_ws.freeze_panes, "C3")
        self.assertEqual(manual_ws["B2"].value, "=A2+1")
        self.assertEqual(manual_ws.column_dimensions["A"].width, 37)
        self.assertEqual(custom_ws.freeze_panes, "D4")
        self.assertEqual(custom_ws.column_dimensions["A"].width, 42)

    def test_inheritance_preserves_custom_chart_and_manual_formula(self):
        with tempfile.TemporaryDirectory() as tmp_dir, patch.object(main, "DATA_DIR", Path(tmp_dir)):
            source = Path(tmp_dir) / "fund_tracker_2000-01-01.xlsx"
            wb = Workbook()
            wb.active.title = "自定义数据"
            wb.active["A1"] = 42
            chart = BarChart()
            chart.add_data(Reference(wb.active, min_col=1, min_row=1))
            wb.create_chartsheet("走势图").add_chart(chart)
            wb.create_sheet(main.MANUAL_SHEET)["A1"] = "=1+1"
            wb.create_sheet("备注")["A1"] = "保留"
            wb.save(source)
            original = source.read_bytes()

            inherited, target = main.load_or_inherit_workbook()
            main.adjust_auto_sheet_column_widths(inherited)
            main.configure_auto_sheet_views(inherited)
            main.reorder_sheets(inherited)
            self.assertFalse(target.exists())
            main.save_workbook(inherited, target)
            inherited.close()

            result = load_workbook(target)
            self.assertEqual(result.sheetnames, [*main.SHEET_ORDER, "自定义数据", "走势图", "备注"])
            self.assertEqual(len(result["走势图"]._charts), 1)
            self.assertEqual(result[main.MANUAL_SHEET]["A1"].value, "=1+1")
            self.assertEqual(result["自定义数据"]["A1"].value, 42)
            self.assertEqual(result["备注"]["A1"].value, "保留")
            result.close()
            self.assertEqual(source.read_bytes(), original)

    def test_fetch_failure_clears_inherited_metrics_before_sorting(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "ETF"
        ws.append(main.HEADERS)
        ws.append(["000001", "旧名称", *([1] * 8)])
        ws.append(["000002", "正常"])
        responses = [RuntimeError("离线测试"), {"name": "正常", "today_pct": -2}]
        with (
            patch.object(main, "fetch_fund_data", side_effect=responses),
            patch.object(main, "fetch_fund_name_from_akshare", return_value=None),
            patch.object(main.time, "sleep"),
        ):
            self.assertEqual(main.update_sheet(ws), (2, 1, 1))
        with tempfile.TemporaryDirectory() as tmp_dir:
            target = Path(tmp_dir) / "result.xlsx"
            wb.save(target)
            result = load_workbook(target)
            self.assertEqual(result["ETF"]["D2"].value, -0.02)
            self.assertEqual([cell.value for cell in result["ETF"]["A3:J3"][0]],
                             ["000001", "数据获取失败", *([None] * 8)])
            result.close()

    def test_existing_workbook_is_loaded_with_formulas(self):
        with tempfile.TemporaryDirectory() as tmp_dir:
            data_dir = Path(tmp_dir)
            with patch.object(main, "DATA_DIR", data_dir):
                file_path = main.get_today_filename()
                wb = Workbook()
                wb.active.title = "主推公募"
                wb.active.append(main.HEADERS)
                wb.create_sheet("ETF").append(main.HEADERS)
                manual_ws = wb.create_sheet(main.MANUAL_SHEET)
                manual_ws["A1"] = 1
                manual_ws["B1"] = "=A1+1"
                manual_ws.auto_filter.ref = "A1:B1"
                manual_ws.freeze_panes = "C3"
                wb.create_sheet("个人关注产品").append(main.HEADERS)
                wb.create_sheet("用户自定义")["A1"] = "保留"
                wb.save(file_path)

                loaded_wb, loaded_path = main.load_or_inherit_workbook()
                main.configure_auto_sheet_views(loaded_wb)
                main.reorder_sheets(loaded_wb)
                loaded_wb.save(loaded_path)
                loaded_wb.close()

                reloaded_wb = load_workbook(loaded_path)
                self.assertEqual(loaded_path, file_path)
                self.assertEqual(reloaded_wb[main.MANUAL_SHEET]["B1"].value, "=A1+1")
                self.assertEqual(reloaded_wb[main.MANUAL_SHEET].auto_filter.ref, "A1:B1")
                self.assertEqual(reloaded_wb[main.MANUAL_SHEET].freeze_panes, "C3")
                self.assertEqual(reloaded_wb["用户自定义"]["A1"].value, "保留")
                reloaded_wb.close()

    def test_historical_search_accepts_new_and_legacy_prefixes(self):
        with tempfile.TemporaryDirectory() as tmp_dir:
            data_dir = Path(tmp_dir)
            (data_dir / "营业部关注基金追踪表_2026-07-13.xlsx").touch()
            expected = data_dir / "fund_tracker_2026-07-14.xlsx"
            expected.touch()
            (data_dir / "营业部关注基金追踪表_2026-07-15.xlsx").touch()
            (data_dir / "notes.xlsx").touch()

            with patch.object(main, "DATA_DIR", data_dir):
                actual = main.find_latest_historical_file(datetime(2026, 7, 15))

            self.assertEqual(actual, expected)


if __name__ == "__main__":
    unittest.main()
