"""Build the fictional sample workbook shipped in samples/."""

from __future__ import annotations

import argparse
from pathlib import Path

from .templates import write_rows

ROWS = [
    [2, "星河智造有限公司", "林予安", "13800010001", "理事", 1200000, "2024-03-12"],
    [3, "青禾供应链有限公司", "周慕白", "13800010002", "标准", 600000, "2024-05-08"],
    [4, "南岭新材料科技有限公司", "陈知远", "13800010003", "基础", 300000, "2024-06-01"],
    [5, "云栖数字服务有限公司", "苏澈", "13800010004", "标准", 600000, "2024-07-19"],
    [6, "北辰物流集团有限公司", "何思远", "1380001O005", "标准", 600000, "2024-08-02"],
    [7, "东篱农业科技有限公司", "罗一舟", "13800010006", "黄金", 600000, "2024-08-15"],
    [8, "南岭新材料科技有限公司", "顾晨", "13800010007", "基础", 300000, "2024-09-03"],
    [9, "白鹭文旅发展有限公司", "沈清和", "13800010008", "理事", 1200000, "2024-10-11"],
    [10, "长川精密仪器有限公司", "许沐", "13800010009", "标准", 600000, "2024-13-45"],
    [12, "和风城市更新有限公司", "曹语", "13800010010", "基础", 300000, "2024-11-20"],
    [13, "启明检测技术有限公司", "郑栖", None, "标准", 600000, "2024-12-01"],
]


def build(path: str | Path) -> Path:
    """Rows 2..13 with row 11 left empty (blank_skipped = 1)."""
    return write_rows(path, ROWS, last_row=13)


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("path", nargs="?", default="samples/会员企业导入_样例.xlsx")
    args = parser.parse_args(argv)
    print(build(args.path))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
