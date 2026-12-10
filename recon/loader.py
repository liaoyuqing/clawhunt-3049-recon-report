"""Load a fictional source workbook and re-run the dry run / formal import.

The importer is a deliberately small stand-in for the production writer: it
only needs to produce ImportBatchRow records (outcome + target_id + the
per-row issue/warning/reference buckets) so the reconcile report has facts to
check. Column layout of the 会员企业 sheet:

    row_no | 企业名称 | 联系人 | 手机号 | 会员级别 | 年度会费(分) | 签约日期

production integration point: replace `import_sheet` with the real mapper
writer; the report generator only reads import_batch / import_batch_row.
"""

from __future__ import annotations

import datetime as dt
import re
import uuid
from pathlib import Path

from openpyxl import load_workbook
from sqlalchemy.orm import Session

from .models import ImportBatch, ImportBatchRow, utcnow

MEMBER_LEVELS = {"基础", "标准", "理事", "会长"}
PHONE = re.compile(r"^1\d{10}$")
# issue code written when the formal import skips a row that stayed an error
ABNORMAL_IGNORE = "ABNORMAL_IGNORE"
DATE = re.compile(r"^\d{4}-(0[1-9]|1[0-2])-(0[1-9]|[12]\d|3[01])$")

HEADERS = ["行号", "企业名称", "联系人", "手机号", "会员级别", "年度会费(分)", "签约日期"]


def _issue(code: str, field: str, value, message: str) -> dict:
    return {"code": code, "field": field, "value": value, "message": message}


def _sheet_sum(values: list) -> int:
    """Integer fen of a row, read straight from the sheet (no parsing rules)."""
    raw = values[5] if len(values) > 5 else None
    try:
        return int(raw) if raw not in (None, "") else 0
    except (TypeError, ValueError):
        return 0


def _read_sheet(path: Path, sheet: str) -> tuple[list[tuple[int, list]], int, int, int]:
    wb = load_workbook(path, data_only=True)
    ws = wb[sheet]
    rows: list[tuple[int, list]] = []
    blank = 0
    source_rows = 0
    sheet_amount_fen = 0
    for idx, values in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if values is None or all(v in (None, "") for v in values):
            blank += 1
            continue
        source_rows += 1
        sheet_amount_fen += _sheet_sum(values)
        row_no = int(values[0]) if values[0] not in (None, "") else idx
        rows.append((row_no, list(values)))
    wb.close()
    return rows, source_rows, blank, sheet_amount_fen


def import_sheet(session: Session, path: str | Path, *, source_type: str = "member",
                 sheet: str = "会员企业", operator: str = "importer-01",
                 org_id: str, site_id: str, mapper_version: str = "member-mapper@1.2.0",
                 known_enterprises: dict[str, str] | None = None,
                 existing_targets: dict[str, str] | None = None,
                 phase: str = "dry_run",
                 injected_rows: list[dict] | None = None
                 ) -> ImportBatch:
    """Parse the workbook and store the batch rows (dry run or formal import)."""
    path = Path(path)
    rows, source_rows, blank, sheet_amount_fen = _read_sheet(path, sheet)
    known = dict(known_enterprises or {})
    existing = dict(existing_targets or {})
    now = utcnow()
    batch = ImportBatch(
        org_id=org_id,
        site_id=site_id,
        source_type=source_type,
        source_file=path.name,
        sheet=sheet,
        mapper_version=mapper_version,
        operator=operator,
        status=phase,
        created_by=operator,
        created_at=now,
        updated_at=now,
    )
    session.add(batch)
    session.flush()

    seen_keys: dict[str, int] = {}
    created: dict[str, str] = {}
    metas = {"source_rows": source_rows, "blank_skipped": blank, "parsed_rows": len(rows),
             "sheet_amount_fen": sheet_amount_fen}
    for position, (row_no, values) in enumerate(rows):
        name, contact, phone, level, fee, signed = (list(values) + [None] * 7)[1:7]
        errors: list[dict] = []
        warnings: list[dict] = []
        refs: list[dict] = []
        fee_value = None
        if not name:
            errors.append(_issue("REQUIRED_MISSING", "企业名称", name, "企业名称不能为空"))
        if fee not in (None, ""):
            try:
                fee_value = int(fee)
                if isinstance(fee, float):
                    raise ValueError
            except (TypeError, ValueError):
                errors.append(_issue("BAD_INTEGER", "年度会费(分)", fee, "金额必须是整数分"))
        if phone not in (None, "") and not PHONE.match(str(phone)):
            errors.append(_issue("BAD_ENUM", "手机号", phone, "手机号格式不正确"))
        if level not in (None, "") and level not in MEMBER_LEVELS:
            errors.append(_issue("UNKNOWN_ENUM", "会员级别", level, "会员级别不在允许范围"))
        if signed not in (None, "") and not DATE.match(str(signed)):
            errors.append(_issue("BAD_DATE", "签约日期", signed, "日期格式应为 YYYY-MM-DD"))
        key = str(name).strip() if name else ""
        if key:
            if key in seen_keys:
                errors.append(_issue("DUPLICATE_KEY", "企业名称", name, "企业主键在第 %d 行已出现" % seen_keys[key]))
            else:
                seen_keys[key] = row_no
        if phone in (None, ""):
            warnings.append(_issue("REQUIRED_MISSING", "手机号", phone, "手机号为空，导入后可补录"))
        if errors:
            outcome = "error"
        elif key in existing:
            outcome = "unchanged" if phase == "committed" else "update"
        elif phase == "committed" and key in created:
            outcome = "unchanged"
        else:
            outcome = "create"
        target_id = None
        if outcome == "update":
            target_id = existing[key]
        elif outcome == "unchanged":
            target_id = existing.get(key) or created[key]
        elif outcome == "create" and phase == "committed":
            target_id = created[key] = "t-" + str(uuid.uuid4())
        if key and known_enterprises is not None and key not in known:
            refs.append({"ref_type": "enterprise", "raw_value": name, "column": "企业名称"})
            if target_id:
                known[key] = target_id
            warnings.append(_issue("REF_NOT_FOUND", "企业名称", name,
                                   "企业主数据中不存在，已关联本次导入生成的企业"))
        raw = {
            "source_row": values,
            "error_details": errors,
            "warnings": warnings,
            "unmatched_refs": refs,
            "amount_fen": fee_value,
        }
        if position == 0:
            raw["sheet_meta"] = metas
        session.add(ImportBatchRow(
            org_id=org_id,
            site_id=site_id,
            batch_id=batch.id,
            row_no=row_no,
            outcome=outcome,
            target_id=target_id,
            source_refs={"enterprise": name, "contact": contact},
            raw_row=raw,
            created_by=operator,
        ))
    # rows appended by the writer after parsing (e.g. rows the parser could not
    # read at all); they are still counted as errors of this batch.
    for item in injected_rows or []:
        session.add(ImportBatchRow(
            org_id=org_id,
            site_id=site_id,
            batch_id=batch.id,
            row_no=int(item["row_no"]),
            outcome=item["outcome"],
            target_id=item.get("target_id"),
            source_refs=item.get("source_refs") or {},
            raw_row=item.get("raw_row") or {"error_details": [], "warnings": [], "unmatched_refs": []},
            created_by=operator,
        ))
    session.flush()
    return batch


def committed_at(batch: ImportBatch, when: dt.datetime | None = None) -> None:
    batch.status = "committed"
    batch.updated_at = when or utcnow()
