"""表格单元格 Markdown 解析的单元测试。"""

from io import BytesIO

import pytest
from openpyxl import load_workbook

from pastemd.service.spreadsheet.formatting import CellFormat
from pastemd.service.spreadsheet.generator import SpreadsheetGenerator
from pastemd.service.spreadsheet.parser import parse_markdown_table


def _parse(text):
    cell = CellFormat(text)
    cell.parse()
    return [(seg.text, seg.bold, seg.italic) for seg in cell.segments]


@pytest.mark.parametrize("text", [
    "user_id_list",
    "get__all__items",
    "https://example.com/a_b_c",
    r"C:\Users\name",
    r"$\alpha_1 + \beta_2$",
    "2 * 3 * 4",
    "a _ b _ c",
])
def test_literal_characters_are_kept(text):
    assert _parse(text) == [(text, False, False)]


@pytest.mark.parametrize("text, expected", [
    ("*斜体*", [("斜体", False, True)]),
    ("_斜体_", [("斜体", False, True)]),
    ("**粗体**", [("粗体", True, False)]),
    ("__粗体__", [("粗体", True, False)]),
    ("***粗斜体***", [("粗斜体", True, True)]),
    ("_user_id_", [("user_id", False, True)]),
    ("*a **b** c*", [("a ", False, True), ("b", True, True), (" c", False, True)]),
    ("_a __b__ c_", [("a ", False, True), ("b", True, True), (" c", False, True)]),
    ("**user_id**: _x_", [("user_id", True, False), (": ", False, False), ("x", False, True)]),
    (r"\*a\* user\_id", [("*a* user_id", False, False)]),
])
def test_markdown_formatting_is_still_parsed(text, expected):
    assert _parse(text) == expected


@pytest.mark.parametrize("keep_format", [True, False])
def test_xlsx_cells_keep_literal_characters(keep_format):
    table = parse_markdown_table(
        "| 字段 | 路径 | 算式 |\n"
        "|---|---|---|\n"
        "| user_id_list | C:\\Users\\name | 2 * 3 * 4 |\n"
    )
    xlsx = SpreadsheetGenerator.generate_xlsx_bytes(table, keep_format)
    rows = list(load_workbook(BytesIO(xlsx)).active.values)
    assert rows[1] == ("user_id_list", "C:\\Users\\name", "2 * 3 * 4")
