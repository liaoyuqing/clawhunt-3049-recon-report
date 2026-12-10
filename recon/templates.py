"""Fictional source workbooks used by the tests (no real company data).

rows are (行号, 企业名称, 联系人, 手机号, 会员级别, 年度会费(分), 签约日期);
a row number missing from `rows` is written as an all-empty sheet row.
"""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook

from .loader import HEADERS


def write_rows(path: str | Path, rows: list[list], sheet: str = "会员企业", last_row: int | None = None):
    path = Path(path)
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    ws.append(HEADERS)
    by_no = {int(r[0]): r for r in rows}
    last = last_row or (max(by_no) if by_no else 1)
    for row_no in range(2, last + 1):
        ws.append(by_no[row_no] if row_no in by_no else [None] * len(HEADERS))
    wb.save(path)
    return path


CLEAN = [
    [2, "星河智造有限公司", "林予安", "13800010001", "理事", 1200000, "2024-03-12"],
    [3, "青禾供应链有限公司", "周慕白", "13800010002", "标准", 600000, "2024-05-08"],
    [4, "南岭新材料科技有限公司", "陈知远", "13800010003", "基础", 300000, "2024-06-01"],
]

THREE_ERRORS = [
    [2, "云栖数字服务有限公司", "苏澈", "13800010004", "标准", 600000, "2024-07-19"],
    [3, "北辰物流集团有限公司", "何思远", "1380001O005", "标准", 600000, "2024-08-02"],
    [4, "长川精密仪器有限公司", "许沐", "13800010009", "标准", 600000, "2024-13-45"],
    [5, "白鹭文旅发展有限公司", "沈清和", "13800010008", "理事", "1200000.5", "2024-10-11"],
    [7, "和风城市更新有限公司", "曹语", "13800010010", "基础", 300000, "2024-11-20"],
]
