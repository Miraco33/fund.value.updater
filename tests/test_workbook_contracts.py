import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from unittest.mock import patch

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


class WorkbookContractTests(unittest.TestCase):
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
            inherited.save(target)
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
