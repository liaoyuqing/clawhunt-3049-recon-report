"""Run the reconcile report end-to-end on the fictional sample workbook.

Usage:  python -m recon.sample_runner --out samples --phase both

Dry run: every parsed row is staged, nobody is written yet.
Formal import: parsed create/update rows are written and get a target_id;
the rows that stayed errors are skipped (issue code ABNORMAL_IGNORE), so the
"目标ID去重" check compares created targets with create+update.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
from pathlib import Path

from sqlalchemy import create_engine, delete, select, update
from sqlalchemy.orm import sessionmaker

from .loader import ABNORMAL_IGNORE, import_sheet
from .models import Base, ImportBatch, ImportBatchRow
from .report import ArchiveStore, build_reconcile_report
from .schema import validate_report
from .xlsx import export_xlsx, xlsx_filename

ORG_ID = "11111111-1111-4111-8111-111111111111"
SITE_ID = "22222222-2222-4222-8222-222222222222"

# fixed clock for the archived pair: the dry run at 18:00, the formal import at 18:30
DRY_AT = "2026-12-10T18:00:00+08:00"
COMMITTED_AT = "2026-12-10T18:30:00+08:00"


def run(workbook: str | Path, out_dir: str | Path, database_url: str,
        phases: tuple[str, ...] = ("dry_run", "committed"),
        known: dict[str, str] | None = None) -> list[dict]:
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    engine = create_engine(database_url)
    Base.metadata.create_all(engine)
    factory = sessionmaker(engine, expire_on_commit=False)
    known = known if known is not None else {
        "星河智造有限公司": "e-1", "青禾供应链有限公司": "e-2",
        "南岭新材料科技有限公司": "e-3", "云栖数字服务有限公司": "e-4"}
    reports: list[dict] = []
    session = factory()
    store = ArchiveStore(session, out_dir)
    try:
        # the dry run stages every row without writing anything; the formal import
        # re-reads the same file and writes the resolvable rows. Both work on the
        # same batch id so the two archived reports line up row by row.
        batch = import_sheet(session, workbook, org_id=ORG_ID, site_id=SITE_ID,
                             known_enterprises=known, phase="dry_run")
        session.commit()
        run_id, created_at = batch.id, batch.created_at
        if "dry_run" in phases:
            report = build_reconcile_report(batch.id, session)
            report["batch"]["generated_at"] = DRY_AT
            validate_report(report)
            name = xlsx_filename(report)
            export_xlsx(report, out_dir / name)
            report["xlsx_file"] = name
            store.save(report, xlsx_name=name)
            session.commit()
            reports.append(report)
        if "committed" in phases:
            session.expunge_all()
            session.execute(delete(ImportBatchRow).where(ImportBatchRow.batch_id == run_id))
            batch = import_sheet(session, workbook, org_id=ORG_ID, site_id=SITE_ID,
                                 known_enterprises=known, phase="committed")
            fresh_id, updated_at = batch.id, batch.updated_at
            session.flush()
            session.expunge_all()
            # re-key the committed rows onto the batch id of the dry run so both
            # archived reports describe the same batch
            session.execute(update(ImportBatchRow).where(ImportBatchRow.batch_id == fresh_id)
                            .values(batch_id=run_id))
            session.execute(delete(ImportBatch).where(ImportBatch.id == fresh_id))
            session.execute(update(ImportBatch).where(ImportBatch.id == run_id)
                            .values(status="committed", updated_at=updated_at,
                                    created_at=created_at))
            session.commit()
            batch = session.get(ImportBatch, run_id)
            report = build_reconcile_report(batch.id, session, phase="committed")
            report["batch"]["generated_at"] = COMMITTED_AT
            validate_report(report)
            name = xlsx_filename(report)
            export_xlsx(report, out_dir / name)
            report["xlsx_file"] = name
            store.save(report, xlsx_name=name)
            session.commit()
            reports.append(report)
    finally:
        session.close()
        engine.dispose()
    return reports


def commit_rows(session, batch_id: str) -> None:
    """Formal import step: assign target ids, skip error rows."""
    rows = session.scalars(select(ImportBatchRow).where(ImportBatchRow.batch_id == batch_id)).all()
    for row in rows:
        if row.outcome == "create" and not row.target_id:
            row.target_id = "t-" + row.id
        if row.outcome == "error":
            row.raw_row = dict(row.raw_row or {})
            row.raw_row["skipped"] = True
            row.raw_row.setdefault("error_details", []).append({
                "code": ABNORMAL_IGNORE, "field": "", "value": None,
                "message": "正式导入跳过该异常行"})


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workbook", default="samples/会员企业导入_样例.xlsx")
    parser.add_argument("--out", default="samples")
    parser.add_argument("--database-url", default="sqlite+pysqlite:///:memory:")
    parser.add_argument("--phase", choices=("dry_run", "committed", "both"), default="both")
    args = parser.parse_args(argv)
    phases = ("dry_run", "committed") if args.phase == "both" else (args.phase,)
    reports = run(args.workbook, args.out, args.database_url, phases=phases)
    for report in reports:
        print(json.dumps({
            "phase": report["batch"]["phase"],
            "batch_id": report["batch"]["id"],
            "passed": report["passed"],
            "counts": report["counts"],
            "checks": [{"name": c["name"], "passed": c["passed"],
                        "source": c["source_value"], "target": c["target_value"]}
                       for c in report["checks"]],
            "xlsx": report.get("xlsx_file"),
        }, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())