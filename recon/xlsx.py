"""xlsx export of a reconcile report.

Sheets, in order: 汇总 / 检查项 / 错误明细 / 警告明细 / 未匹配引用.
Failed checks are red-filled on both 汇总 and 检查项; a failed check cell on
汇总 also carries the spreadsheet cell comment, so the red is readable by a
text-only reader as well as visible in the rendered sheet.
"""

from __future__ import annotations

import re
from pathlib import Path

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

SHEETS = ("汇总", "检查项", "错误明细", "警告明细", "未匹配引用")

RED = PatternFill(fill_type="solid", fgColor="FFFF0000")
YELLOW = PatternFill(fill_type="solid", fgColor="FFFFF2CC")
HEAD = Font(bold=True)
BAD = Font(bold=True, color="FF9C0006")
OK = Font(color="FF006100")

CHECK_HEADERS = ("检查项", "源值", "目标值", "差值", "结论")
ERROR_HEADERS = ("原始行号", "字段", "原始值", "问题代码", "问题说明")
WARN_HEADERS = ("原始行号", "字段", "原始值", "问题代码", "说明")
REF_HEADERS = ("原始行号", "引用类型", "原始值", "来源列")

_UNSAFE = re.compile(r"[\\/:*?\"<>|\s]+")


def _safe(text: str) -> str:
    return _UNSAFE.sub("_", str(text)).strip("_") or "unknown"


def xlsx_filename(report: dict, today=None) -> str:
    """导入对账_来源_批次号前8位_日期.xlsx (date = YYYYMMDD)."""
    batch = report["batch"]
    stamp = today or batch["generated_at"][:10]
    day = stamp.replace("-", "")
    return "导入对账_{source}_{batch8}_{day}.xlsx".format(
        source=_safe(batch["source_type"]), batch8=batch["id"][:8], day=day
    )


def _autosize(ws, widths) -> None:
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width


def _write_check_row(ws, row_idx: int, item: dict) -> None:
    ws.cell(row=row_idx, column=1, value=item["name"])
    ws.cell(row=row_idx, column=2, value=item["source_value"])
    ws.cell(row=row_idx, column=3, value=item["target_value"])
    ws.cell(row=row_idx, column=4, value=item["diff"])
    verdict = ws.cell(row=row_idx, column=5, value="通过" if item["passed"] else "未通过")
    if item["passed"]:
        verdict.font = OK
    else:
        verdict.fill = RED
        verdict.font = BAD
        verdict.comment = Comment("未通过检查：%s" % item["name"], "recon")
        for col in (1, 2, 3, 4):
            ws.cell(row=row_idx, column=col).fill = YELLOW


def export_xlsx(report: dict, path: str | Path) -> Path:
    """Write the five-sheet workbook and return the written path."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    batch = report["batch"]
    counts = report["counts"]
    checks = report["checks"]

    wb = Workbook()
    ws = wb.active
    ws.title = SHEETS[0]
    ws["A1"] = "导入对账报告"
    ws["A1"].font = Font(bold=True, size=14)
    head = [
        ("批次ID", batch["id"]),
        ("来源类型", batch["source_type"]),
        ("源文件", batch["source_file"]),
        ("工作表", batch["sheet"]),
        ("映射器版本", batch["mapper_version"]),
        ("操作人", batch["operator"]),
        ("阶段", "预演" if batch["phase"] == "dry_run" else "正式导入"),
        ("生成时间", batch["generated_at"]),
        ("总体结论", "通过" if report["passed"] else "未通过"),
    ]
    row = 3
    for key, value in head:
        ws.cell(row=row, column=1, value=key).font = HEAD
        cell = ws.cell(row=row, column=2, value=value)
        if key == "总体结论" and not report["passed"]:
            cell.fill = RED
            cell.font = BAD
        row += 1

    row += 1
    ws.cell(row=row, column=1, value="计数").font = HEAD
    ws.cell(row=row, column=2, value="数值").font = HEAD
    row += 1
    for key in ("source_rows", "blank_skipped", "parsed_rows", "create", "update",
                "unchanged", "error", "warning"):
        ws.cell(row=row, column=1, value=key)
        ws.cell(row=row, column=2, value=int(counts[key]))
        row += 1

    row += 1
    ws.cell(row=row, column=1, value="检查项结论").font = HEAD
    row += 1
    for col, value in enumerate(CHECK_HEADERS, start=1):
        ws.cell(row=row, column=col, value=value).font = HEAD
    row += 1
    for item in checks:
        _write_check_row(ws, row, item)
        row += 1
    failed = [c for c in checks if not c["passed"]]
    row += 1
    ws.cell(row=row, column=1, value="未通过检查项数")
    cell = ws.cell(row=row, column=2, value=len(failed))
    if failed:
        cell.fill = RED
        cell.font = BAD
    _autosize(ws, (26, 34, 22))
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 12
    ws.column_dimensions["E"].width = 12

    ws2 = wb.create_sheet(SHEETS[1])
    for col, value in enumerate(CHECK_HEADERS, start=1):
        ws2.cell(row=1, column=col, value=value).font = HEAD
    for idx, item in enumerate(checks, start=2):
        _write_check_row(ws2, idx, item)
    _autosize(ws2, (30, 16, 16, 12, 12))

    ws3 = wb.create_sheet(SHEETS[2])
    for col, value in enumerate(ERROR_HEADERS, start=1):
        ws3.cell(row=1, column=col, value=value).font = HEAD
    for idx, item in enumerate(report["error_details"], start=2):
        ws3.cell(row=idx, column=1, value=int(item["row_no"]))
        ws3.cell(row=idx, column=2, value=item["field"])
        ws3.cell(row=idx, column=3, value=None if item["value"] is None else str(item["value"]))
        ws3.cell(row=idx, column=4, value=item["code"])
        ws3.cell(row=idx, column=5, value=item.get("message", ""))
    _autosize(ws3, (12, 16, 22, 20, 40))

    ws4 = wb.create_sheet(SHEETS[3])
    for col, value in enumerate(WARN_HEADERS, start=1):
        ws4.cell(row=1, column=col, value=value).font = HEAD
    for idx, item in enumerate(report["warnings"], start=2):
        ws4.cell(row=idx, column=1, value=int(item["row_no"]))
        ws4.cell(row=idx, column=2, value=item["field"])
        ws4.cell(row=idx, column=3, value=None if item["value"] is None else str(item["value"]))
        ws4.cell(row=idx, column=4, value=item["code"])
        ws4.cell(row=idx, column=5, value=item["message"])
    _autosize(ws4, (12, 16, 22, 20, 40))

    ws5 = wb.create_sheet(SHEETS[4])
    for col, value in enumerate(REF_HEADERS, start=1):
        ws5.cell(row=1, column=col, value=value).font = HEAD
    for idx, item in enumerate(report["unmatched_refs"], start=2):
        ws5.cell(row=idx, column=1, value=int(item["row_no"]))
        ws5.cell(row=idx, column=2, value={"enterprise": "企业", "contact": "联系人"}.get(item["ref_type"], item["ref_type"]))
        ws5.cell(row=idx, column=3, value=None if item["raw_value"] is None else str(item["raw_value"]))
        ws5.cell(row=idx, column=4, value=item["column"])
    _autosize(ws5, (12, 14, 26, 20))

    for sheet in wb.worksheets:
        sheet.freeze_panes = "A2"
        for cell_row in sheet.iter_rows():
            for cell in cell_row:
                if cell.alignment is None or cell.alignment.vertical != "top":
                    cell.alignment = Alignment(vertical="top", wrap_text=False)
    wb.save(path)
    return path


def read_sheet_names(path: str | Path) -> list[str]:
    from openpyxl import load_workbook

    wb = load_workbook(path)
    return list(wb.sheetnames)
