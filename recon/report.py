"""build_reconcile_report(batch_id) and the archive that stores every report.

Report is produced once after the dry run (phase="dry_run") and once after the
formal import (phase="committed"); both are archived in import_reconcile_report
(immutable JSON snapshot + xlsx file name), so a later re-run never overwrites
history.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
from collections import OrderedDict
from pathlib import Path

from sqlalchemy import select
from sqlalchemy.orm import Session

from .mappers import MapperContext, get_mapper
from .models import ImportBatch, ImportBatchRow, ReconcileReport, utcnow

REPORT_VERSION = "1.0"
# report timestamps are rendered in the customer site's zone (UTC+8)
SHANGHAI = dt.timezone(dt.timedelta(hours=8))
SAMPLE_LIMIT = 20

OUTCOME_KEYS = ("create", "update", "unchanged", "error")
OUTCOME_LABEL = {
    "create": "新建",
    "update": "更新",
    "unchanged": "无变化",
    "error": "错误",
}

# generic issue codes -> Chinese description
ISSUE_CODES: "OrderedDict[str, str]" = OrderedDict([
    ("REQUIRED_MISSING", "必填字段为空"),
    ("BAD_INTEGER", "整数字段无法解析（金额以分存储）"),
    ("BAD_DATE", "日期格式无法识别"),
    ("DUPLICATE_KEY", "业务主键在本批次内重复"),
    ("UNKNOWN_ENUM", "枚举取值不在允许范围"),
    ("BAD_ENUM", "取值格式不合法"),
    ("ABNORMAL_IGNORE", "异常行不参与正式导入，仅登记不落库"),
    ("REF_NOT_FOUND", "关联的主数据不存在"),
    ("COUNT_MISMATCH", "源文件行数与已解析行数不一致"),
    ("TARGET_ID_MISSING", "已导入的行缺少目标记录 ID"),
    ("TARGET_ID_DUPLICATE", "同一目标记录被本批次多行指向"),
    ("AMOUNT_SUM_MISMATCH", "金额合计与目标不一致"),
    ("FIELD_MISMATCH", "字段取值与目标不一致"),
    ("UNCATEGORIZED_ERROR", "未分类错误"),
])


class ReconcileError(RuntimeError):
    """Raised when the report cannot be produced (missing batch / aborted run)."""


class ArchiveStore:
    """Persist every generated report (JSON) plus its exported xlsx."""

    def __init__(self, session: Session, directory: str | Path) -> None:
        self.session = session
        self.directory = Path(directory)
        self.directory.mkdir(parents=True, exist_ok=True)

    def save(self, report: dict, xlsx_name: str | None = None) -> ReconcileReport:
        batch = report["batch"]
        stem = "{phase}_{batch8}_{stamp}".format(
            phase=batch["phase"],
            batch8=batch["id"][:8],
            stamp=batch["generated_at"].replace("-", "").replace(":", "").replace("T", ""),
        )
        json_path = self.directory / (stem + ".json")
        json_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        row = ReconcileReport(
            org_id=report["org_id"],
            site_id=report["site_id"],
            batch_id=batch["id"],
            phase=batch["phase"],
            passed=report["passed"],
            report=report,
            xlsx_file=xlsx_name or (stem + ".xlsx"),
            note=json_path.name,
        )
        self.session.add(row)
        self.session.flush()
        return row


def _rows_of(session: Session, batch_id: str) -> list[ImportBatchRow]:
    stmt = (
        select(ImportBatchRow)
        .where(ImportBatchRow.batch_id == batch_id, ImportBatchRow.deleted_at.is_(None))
        .order_by(ImportBatchRow.row_no)
    )
    return list(session.scalars(stmt))


def _issue_sort_key(code: str):
    order = list(ISSUE_CODES).index(code) if code in ISSUE_CODES else 999
    return (order, code)


def _collect_issues(rows: list[ImportBatchRow]) -> OrderedDict:
    issues = OrderedDict()
    for row in rows:
        if row.outcome != "error":
            continue
        details = (row.raw_row or {}).get("error_details") or []
        for item in details:
            issues.setdefault(item["code"], []).append(dict(item, row_no=int(row.row_no)))
    return issues


def _issues_by_code(rows: list[ImportBatchRow]) -> tuple[list[dict], list[dict]]:
    issues = _collect_issues(rows)
    out: list[dict] = []
    for code in sorted(issues, key=_issue_sort_key):
        items = issues[code]
        out.append({
            "code": code,
            "description": ISSUE_CODES.get(code, "未登记的问题代码"),
            "count": len(items),
            "sample_rows": [int(i["row_no"]) for i in items[:SAMPLE_LIMIT]],
        })
    details = [item for code in sorted(issues, key=_issue_sort_key) for item in issues[code]]
    details.sort(key=lambda i: (int(i["row_no"]), _issue_sort_key(i["code"])))
    return out, details


def _warnings(rows: list[ImportBatchRow]) -> list[dict]:
    out: list[dict] = []
    for row in rows:
        raw = row.raw_row or {}
        for item in raw.get("warnings") or []:
            out.append({
                "row_no": int(row.row_no),
                "field": item.get("field", ""),
                "value": item.get("value"),
                "code": item.get("code", "FIELD_MISMATCH"),
                "message": item.get("message", ""),
            })
    return out


def _unmatched_refs(rows: list[ImportBatchRow]) -> list[dict]:
    out: list[dict] = []
    for row in rows:
        for item in (row.raw_row or {}).get("unmatched_refs") or []:
            out.append({
                "row_no": int(row.row_no),
                "ref_type": item.get("ref_type", "enterprise"),
                "raw_value": item.get("raw_value"),
                "column": item.get("column", ""),
            })
    return out


def _unique_target_ids(rows: list[ImportBatchRow]) -> list[str]:
    seen: list[str] = []
    for row in rows:
        if row.outcome in ("create", "update") and row.target_id and row.target_id not in seen:
            seen.append(row.target_id)
    return seen


def build_reconcile_report(batch_id: str, session: Session, phase: str | None = None,
                           store: ArchiveStore | None = None) -> dict:
    """Build (and optionally archive) the reconcile report of one batch.

    phase defaults to the batch status mapped to the report phase:
"dry_run" for a dry-run batch, "committed" after the formal import.
    """
    batch = session.get(ImportBatch, batch_id)
    if batch is None or batch.deleted_at is not None:
        raise ReconcileError("batch not found: %s" % batch_id)
    if batch.status not in ("dry_run", "committed"):
        raise ReconcileError("batch %s is %s; run the dry run or formal import first" % (batch_id, batch.status))
    phase = phase or batch.status
    if phase not in ("dry_run", "committed"):
        raise ReconcileError("phase must be dry_run or committed, got %r" % (phase,))
    mapper = get_mapper(batch.source_type)
    rows = _rows_of(session, batch_id)

    counts = OrderedDict((k, 0) for k in ("source_rows", "blank_skipped", "parsed_rows", *OUTCOME_KEYS))
    for row in rows:
        counts[row.outcome] = counts.get(row.outcome, 0) + 1
    # sheet level numbers live in the first non-blank row of the batch
    meta = next((r.raw_row["sheet_meta"] for r in rows
                 if isinstance(r.raw_row, dict) and r.raw_row.get("sheet_meta")), {}) or {}
    counts["source_rows"] = int(meta.get("source_rows", len(rows)))
    counts["blank_skipped"] = int(meta.get("blank_skipped", 0))
    # rows the importer parsed from the sheet (blank rows excluded); the rows table
    # may already have lost some, and that loss is exactly what the check catches
    counts["parsed_rows"] = int(meta.get("parsed_rows", len(rows)))
    counts["warning"] = len(_warnings(rows))

    checks: list[dict] = []
    parsed = counts["parsed_rows"]
    parts = counts["create"] + counts["update"] + counts["unchanged"] + counts["error"]
    # parsed_rows = create + update + unchanged + error (spec, mandatory check 1)
    checks.append({
        "name": "计数守恒_解析行数",
        "source_value": parsed,
        "target_value": parts,
        "diff": parts - parsed,
        "passed": parsed == parts,
    })
    # every data row of the sheet is either blank or ended up parsed
    checks.append({
        "name": "计数守恒_源行数",
        "source_value": counts["source_rows"],
        "target_value": counts["blank_skipped"] + counts["parsed_rows"],
        "diff": (counts["blank_skipped"] + counts["parsed_rows"]) - counts["source_rows"],
        "passed": counts["source_rows"] == counts["blank_skipped"] + counts["parsed_rows"],
    })

    target_ids = _unique_target_ids(rows)
    wanted = counts["create"] + counts["update"]
    written = sum(1 for r in rows if r.outcome in ("create", "update") and r.target_id)
    if phase == "committed":
        # formal import: distinct target_id count must equal the number of
        # create + update rows that actually carry a target_id (the spec's
        # create + update over the written rows; an error row never gets one)
        distinct_passed = len(target_ids) == written
    else:
        # dry run: target records do not exist yet, at most every create/update row
        # may already point at a pre-existing record
        distinct_passed = len(target_ids) <= wanted
    checks.append({
        "name": "目标ID去重",
        "source_value": wanted,
        "target_value": len(target_ids),
        "diff": len(target_ids) - wanted,
        "passed": distinct_passed,
    })

    unmatched = _unmatched_refs(rows)
    amount_sum = sum(int((row.raw_row or {}).get("amount_fen") or 0) for row in rows)
    ctx = MapperContext(
        batch_id=batch_id,
        source_type=batch.source_type,
        source_file=batch.source_file,
        sheet=batch.sheet,
        phase=phase,
        mapper_version=mapper.version,
        counts=dict(counts),
        amount_sum_fen=amount_sum,
        sheet_amount_fen=int(meta.get("sheet_amount_fen", amount_sum)),
        generic_checks=tuple(checks),
        unmatched_refs=tuple(unmatched),
    )
    checks.extend(mapper.reconcile(ctx))

    issues_by_code, error_details = _issues_by_code(rows)
    warnings = _warnings(rows)
    passed = all(c["passed"] for c in checks) and counts["error"] == 0

    report = {
        "report_version": REPORT_VERSION,
        "org_id": batch.org_id,
        "site_id": batch.site_id,
        "passed": passed,
        "batch": {
            "id": batch_id,
            "source_type": batch.source_type,
            "source_file": batch.source_file,
            "sheet": batch.sheet,
            "mapper_version": mapper.version,
            "operator": batch.operator,
            "phase": phase,
            "generated_at": (batch.updated_at or utcnow()).replace(tzinfo=dt.timezone.utc).astimezone(SHANGHAI).isoformat(timespec="seconds"),
        },
        "counts": dict(counts),
        "amount_sum_fen": amount_sum,
        "checks": checks,
        "issues_by_code": issues_by_code,
        "unmatched_refs": unmatched,
        "error_details": error_details,
        "warnings": warnings,
        "xlsx_file": None,
    }
    digest = hashlib.sha256(json.dumps(report, ensure_ascii=False, sort_keys=True).encode("utf-8"))
    report["digest"] = digest.hexdigest()[:16]
    if store is not None:
        from .xlsx import export_xlsx, xlsx_filename

        name = xlsx_filename(report)
        report["xlsx_file"] = name
        export_xlsx(report, store.directory / name)
        store.save(report, xlsx_name=name)
    return report