"""版面變動回歸測試：欄位位置不可寫死，必須依表頭文字定位。

背景：115 年 11 月起，財政部因預算調增而省略「占累計分配預算數比率」欄，
「本年度預算數」整體左移一欄，原本寫死欄位位置的程式因此停止匯入。
這裡用 115/9 的固定資料「拿掉那一欄」來模擬新版面，不需要另外的 Excel 檔。
"""

import re
import sys
import unittest
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import processor  # noqa: E402

FIXTURES = ROOT / "tests" / "fixtures" / "11509"
RATIO_HEADER = "占累計分配預算數比率"

_original_read_cells = processor.read_cells


def fixture_path(code):
    return FIXTURES / f"{code}_11509.xlsx"


def drop_allocated_ratio_column(cells):
    """模擬 115/11 的新版面：刪掉「占累計分配預算數比率」欄，右側整體左移。"""
    ratio_cols = {
        col for (row, col), value in cells.items()
        if row <= 6 and RATIO_HEADER in re.sub(r"\s+", "", value)
    }
    if not ratio_cols:
        return cells
    assert len(ratio_cols) == 1, ratio_cols
    gone = ratio_cols.pop()
    return {
        (row, col if col < gone else col - 1): value
        for (row, col), value in cells.items()
        if col != gone
    }


def entry():
    return {
        "year": 115, "month": 9, "news_url": "", "status": "success",
        "files": {
            code: {"path": str(fixture_path(code)), "url": ""}
            for code in processor.TABLES
        },
    }


class HeaderDrivenColumnsTest(unittest.TestCase):

    def test_old_layout_positions_are_unchanged(self):
        expected = {
            "6820": {"month": 2, "cum": 6, "budget": 11},
            "6900": {"month": 1, "cum": 5, "budget": 10},
            "6920": {"month": 1, "cum": 5, "budget": 10},
            "6951": {"month": 2, "cum": 6, "budget": 11},
        }
        for code, cols in expected.items():
            cells = _original_read_cells(fixture_path(code))
            self.assertEqual(
                processor.locate_columns(cells, "test", code), cols, code
            )

    def test_budget_column_moves_left_when_ratio_column_is_dropped(self):
        expected = {
            "6820": {"month": 2, "cum": 6, "budget": 10},
            "6900": {"month": 1, "cum": 5, "budget": 9},
            "6920": {"month": 1, "cum": 5, "budget": 9},
            "6951": {"month": 2, "cum": 6, "budget": 10},
        }
        for code, cols in expected.items():
            cells = drop_allocated_ratio_column(
                _original_read_cells(fixture_path(code))
            )
            self.assertEqual(
                processor.locate_columns(cells, "test", code), cols, code
            )

    def test_whole_month_parses_identically_in_new_layout(self):
        old_records, old_check, _ = processor.parse_month(entry())

        with patch.object(
            processor, "read_cells",
            side_effect=lambda path: drop_allocated_ratio_column(
                _original_read_cells(path)
            ),
        ):
            new_records, new_check, _ = processor.parse_month(entry())

        self.assertEqual(len(new_records), 82)
        self.assertEqual(new_records, old_records)
        self.assertEqual(new_check, old_check)

    def test_ratio_to_budget_header_is_not_mistaken_for_budget(self):
        # 「占本年度預算數比率」含有「本年度預算數」字樣，但不是預算欄。
        cells = _original_read_cells(fixture_path("6820"))
        cells = {k: v for k, v in cells.items() if not (k[0] <= 6 and k[1] == 11)}
        with self.assertRaisesRegex(ValueError, "本年度預算數.*找不到"):
            processor.locate_columns(cells, "test", "6820")

    def test_missing_core_header_is_rejected(self):
        for col in (2, 6):  # 當月、累計
            cells = _original_read_cells(fixture_path("6820"))
            cells = {
                k: v for k, v in cells.items() if not (k[0] <= 6 and k[1] == col)
            }
            with self.assertRaisesRegex(ValueError, "找不到"):
                processor.locate_columns(cells, "test", "6820")

    def test_duplicated_core_header_is_rejected(self):
        cells = _original_read_cells(fixture_path("6820"))
        cells[(5, 3)] = "本年度預算數"
        with self.assertRaisesRegex(ValueError, "出現多次"):
            processor.locate_columns(cells, "test", "6820")

    def test_wrong_order_is_rejected(self):
        cells = _original_read_cells(fixture_path("6820"))
        cells[(4, 2)], cells[(4, 11)] = cells[(4, 11)], cells[(4, 2)]
        with self.assertRaisesRegex(ValueError, "順序異常"):
            processor.locate_columns(cells, "test", "6820")


class BudgetVersionTest(unittest.TestCase):

    def test_legal_budget_wordings(self):
        # 115/9 的寫法
        self.assertEqual(
            processor.budget_version("本次發布均改依法定數計算預算達成率"),
            "依法定數",
        )
        # 115/10、115/11 的寫法
        self.assertEqual(
            processor.budget_version("中央政府法定預算於9月18日公布調增6,000億元"),
            "依法定數",
        )

    def test_original_budget_wording(self):
        self.assertEqual(
            processor.budget_version(
                "115年度中央政府總預算案尚未經總統公布，暫以預算案數列計"
            ),
            "原預算數",
        )


if __name__ == "__main__":
    unittest.main()
