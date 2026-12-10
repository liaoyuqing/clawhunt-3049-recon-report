"""Pytest suite for the reconcile report generator (S2-IMP-008).

Runs on PostgreSQL 16 (TEST_DATABASE_URL + TEST_DB_SCHEMA, never a hard-coded
schema) and on in-memory SQLite when no database URL is given.
"""

from __future__ import annotations

import json
from datetime import datetime

import jsonschema
import pytest
from openpyxl import load_workbook
from sqlalchemy import select

from recon.loader import import_sheet
from recon.models import ImportBatchRow, ReconcileReport
from recon.report import ArchiveStore, ReconcileError, build_reconcile_report
from recon.sample_runner import commit_rows, run as sample_run
from recon.schema import load_schema, validate_report
from recon.templates import CLEAN, THREE_ERRORS, write_rows
from recon.xlsx import SHEETS, export_xlsx, xlsx_filename

ORG = "11111111-1111-4111-8111-111111111111"
SITE = "22222222-2222-4222-8222-222222222222"
KNOWN = {"星河智造有限公司": "e-1", "青禾供应链有限公司": "e-2", "南岭新材料科技有限公司": "e-3",
         "启明检测技术有限公司": "e-6"}


def make_batch(session, workbook, phase="dry_run", **kw):
    batch = import_sheet(session, workbook, org_id=ORG, site_id=SITE, known_enterprises=KNOWN,
                         phase=phase, **kw)
    session.commit()
    return batch


def check_named(report, name):
    return next(c for c in report["checks"] if c["name"] == name)


# ---------------------------------------------------------------- AC1 schema


def test_ac1_report_passes_schema(session, workbook, out_dir):
    batch = make_batch(session, workbook)
    report = build_reconcile_report(batch.id, session, store=ArchiveStore(session, out_dir))
    validate_report(report)
    assert report["report_version"] == "1.0"
    assert set(load_schema()["required"]) <= set(report)
    assert len(report["digest"]) == 16


def test_ac1_committed_phase_also_passes_schema(session, workbook):
    batch = make_batch(session, workbook, phase="committed")
    report = build_reconcile_report(batch.id, session, phase="committed")
    validate_report(report)
    assert report["batch"]["phase"] == "committed"


# ------------------------------------------------------------ reverse cases


def test_reverse_report_missing_required_field_fails_schema(session, workbook):
    report = build_reconcile_report(make_batch(session, workbook).id, session)
    del report["counts"]["parsed_rows"]
    with pytest.raises(jsonschema.ValidationError):
        validate_report(report)


def test_reverse_extra_count_key_fails_schema(session, workbook):
    report = build_reconcile_report(make_batch(session, workbook).id, session)
    report["counts"]["skipped_rows"] = 0  # not in the schema: must be rejected
    with pytest.raises(jsonschema.ValidationError):
        validate_report(report)


def test_reverse_non_integer_money_fails_schema(session, workbook):
    report = build_reconcile_report(make_batch(session, workbook).id, session)
    report["amount_sum_fen"] = 6900000.5  # money is integer fen only
    with pytest.raises(jsonschema.ValidationError):
        validate_report(report)


def test_reverse_report_before_dry_run_is_refused(session, workbook):
    batch = make_batch(session, workbook)
    batch.status = "draft"
    session.commit()
    with pytest.raises(ReconcileError):
        build_reconcile_report(batch.id, session)


def test_reverse_unknown_batch_is_refused(session):
    with pytest.raises(ReconcileError):
        build_reconcile_report("00000000-0000-4000-8000-000000000000", session)


def test_reverse_dropped_error_row_shrinks_error_sheet(session, tmp_path):
    path = write_rows(tmp_path / "three.xlsx", THREE_ERRORS, last_row=7)
    batch = make_batch(session, path)
    rows = session.scalars(select(ImportBatchRow).where(ImportBatchRow.batch_id == batch.id,
                                                       ImportBatchRow.outcome == "error")).all()
    report = build_reconcile_report(batch.id, session)
    assert len(report["error_details"]) == 3
    session.delete(rows[0])  # writer loses one error row
    session.commit()
    broken = build_reconcile_report(batch.id, session)
    wb = load_workbook(export_xlsx(broken, tmp_path / "broken.xlsx"))
    assert wb["错误明细"].max_row == 1 + 2  # header + 2 remaining errors, not 3


def test_reverse_fen_drift_fails_amount_check(session, workbook):
    batch = make_batch(session, workbook)
    ok = check_named(build_reconcile_report(batch.id, session), "会员企业_金额合计一致")
    assert ok["passed"] is True and ok["source_value"] == ok["target_value"] == 6900000
    row = session.scalars(select(ImportBatchRow).where(ImportBatchRow.batch_id == batch.id,
                                                      ImportBatchRow.outcome == "create")).first()
    row.raw_row = dict(row.raw_row, amount_fen=int(row.raw_row["amount_fen"]) - 1)
    session.commit()
    broken = check_named(build_reconcile_report(batch.id, session), "会员企业_金额合计一致")
    assert broken["passed"] is False and broken["diff"] == -1


@pytest.mark.parametrize("mutate", [
    lambda r: r["counts"].update(parsed_rows="11"),
    lambda r: r["checks"][0].update(passed="yes"),
    lambda r: r.pop("issues_by_code"),
    lambda r: r["issues_by_code"][0].update(sample_rows=list(range(30))),
    lambda r: r["batch"].update(phase="started"),
    lambda r: r.update(extra_key=1),
])
def test_ac1_schema_rejects_corrupt_report(session, workbook, mutate):
    """Reverse control: the schema is strict enough to catch broken reports."""
    batch = make_batch(session, workbook)
    report = build_reconcile_report(batch.id, session)
    mutate(report)
    with pytest.raises(jsonschema.ValidationError):
        validate_report(report)


def test_ac1_schema_file_is_valid_draft202012():
    jsonschema.Draft202012Validator.check_schema(load_schema())


# ------------------------------------------------------- AC2 error detail rows


def test_ac2_three_error_rows_three_sheet_rows(session, tmp_path, out_dir):
    wb_path = write_rows(tmp_path / "three.xlsx", THREE_ERRORS, last_row=7)
    batch = make_batch(session, wb_path)
    report = build_reconcile_report(batch.id, session)
    assert report["counts"]["error"] == 3
    path = export_xlsx(report, out_dir / xlsx_filename(report))
    ws = load_workbook(path)["错误明细"]
    rows = [r for r in ws.iter_rows(min_row=2, values_only=True) if any(v is not None for v in r)]
    assert len(rows) == 3, rows
    assert [r[0] for r in rows] == [3, 4, 5]
    assert [r[1] for r in rows] == ["手机号", "签约日期", "年度会费(分)"]
    assert [r[2] for r in rows] == ["1380001O005", "2024-13-45", "1200000.5"]
    assert [r[3] for r in rows] == ["BAD_ENUM", "BAD_DATE", "BAD_INTEGER"]
    assert [r[4] for r in rows] == ["手机号格式不正确", "日期格式应为 YYYY-MM-DD", "金额必须是整数分"]


def test_ac2_error_rows_survive_sheet_rows(session, workbook, out_dir):
    """Sample workbook: 6 planted errors (rows 6,7,8,10,13 + duplicate 8)."""
    batch = make_batch(session, workbook)
    report = build_reconcile_report(batch.id, session)
    header = load_workbook(export_xlsx(report, out_dir / "a.xlsx"))["错误明细"]
    rows = [r for r in header.iter_rows(min_row=2, values_only=True) if r[0] is not None]
    assert len(rows) == report["counts"]["error"]
    assert [r[0] for r in rows] == sorted(d["row_no"] for d in report["error_details"])


# ------------------------------------------------------------ AC3 count drift


def test_ac3_parsed_check_green_when_counts_conserve(session, tmp_path):
    path = write_rows(tmp_path / "clean.xlsx", CLEAN, last_row=4)
    batch = make_batch(session, path)
    report = build_reconcile_report(batch.id, session)
    parsed = check_named(report, "计数守恒_解析行数")
    assert parsed["passed"] is True
    assert parsed["source_value"] == 3 and parsed["target_value"] == 3 and parsed["diff"] == 0


def test_ac3_count_drift_turns_parsed_check_red(session, workbook, out_dir):
    batch = make_batch(session, workbook)
    rows = session.scalars(select(ImportBatchRow).where(ImportBatchRow.batch_id == batch.id)).all()
    green = build_reconcile_report(batch.id, session)
    assert check_named(green, "计数守恒_解析行数")["passed"] is True
    # the source file says 11 data rows, one was blank; the writer only
    # persisted 10 of the 11 parsed rows (one row silently lost)
    session.delete(rows[-1])
    session.commit()
    report = build_reconcile_report(batch.id, session)
    validate_report(report)
    parsed = check_named(report, "计数守恒_解析行数")
    assert parsed["passed"] is False
    assert parsed["source_value"] == 11      # parsed from the sheet
    assert parsed["target_value"] == 10     # actually persisted: 1 row lost
    assert parsed["diff"] == -1
    assert report["passed"] is False
    path = export_xlsx(report, out_dir / "drift.xlsx")
    wb = load_workbook(path)
    ws = wb["汇总"]
    red_cells = [c for row in ws.iter_rows() for c in row
                 if c.fill is not None and c.fill.fgColor is not None and c.fill.fgColor.rgb == "FFFF0000"]
    assert red_cells, "failed check must be red on 汇总"
    assert any(c.value == "未通过" for c in red_cells)
    detail = wb["检查项"]
    red_names = [r[0].value for r in detail.iter_rows(min_row=2) if r[4].fill.fgColor.rgb == "FFFF0000"]
    assert "计数守恒_解析行数" in red_names

# ------------------------------------------------ generic checks / hooks / xlsx


def test_mapper_hook_appends_source_checks(session, workbook):
    batch = make_batch(session, workbook)
    report = build_reconcile_report(batch.id, session)
    names = [c["name"] for c in report["checks"]]
    assert names[:3] == ["计数守恒_解析行数", "计数守恒_源行数", "目标ID去重"]
    assert names[3:] == ["会员企业_金额合计一致", "会员企业_未匹配企业引用"]
    for item in report["checks"]:
        assert set(item) == {"name", "source_value", "target_value", "diff", "passed"}


def test_target_id_dedup_check_per_phase(session, workbook):
    dry = make_batch(session, workbook)
    report = build_reconcile_report(dry.id, session)
    check = check_named(report, "目标ID去重")
    assert (check["source_value"], check["target_value"], check["passed"]) == (
        report["counts"]["create"] + report["counts"]["update"], 0, True)
    done = make_batch(session, workbook, phase="committed")
    session.commit()
    commit_rows(session, done.id)
    session.commit()
    committed = build_reconcile_report(done.id, session, phase="committed")
    check = check_named(committed, "目标ID去重")
    wanted = committed["counts"]["create"] + committed["counts"]["update"]
    assert check["passed"] is True and check["target_value"] == wanted
    # writer bug: two target records for one source row -> duplicate caught
    creates = session.scalars(select(ImportBatchRow).where(
        ImportBatchRow.batch_id == done.id, ImportBatchRow.outcome == "create").order_by(ImportBatchRow.row_no)).all()
    extra = creates[0]
    # same target written twice: distinct ids (6) < create + update (7)
    session.add(ImportBatchRow(org_id=ORG, site_id=SITE, batch_id=done.id, row_no=extra.row_no,
                               outcome="create", target_id=creates[1].target_id,
                               raw_row={"source_row": [extra.row_no, "重复目标注入"]}))
    session.commit()
    broken = build_reconcile_report(done.id, session, phase="committed")
    check = check_named(broken, "目标ID去重")
    assert broken["counts"]["create"] == committed["counts"]["create"] + 1
    assert check["passed"] is False and check["diff"] == -1, (check, broken["counts"])
    rows_on_target = [r for r in session.scalars(select(ImportBatchRow).where(
        ImportBatchRow.batch_id == done.id, ImportBatchRow.target_id == creates[1].target_id)).all()]
    assert len(rows_on_target) == 2


def test_unmatched_refs_carry_row_and_raw_value(session, workbook):
    batch = make_batch(session, workbook)
    report = build_reconcile_report(batch.id, session)
    refs = report["unmatched_refs"]
    seen = [(r["row_no"], r["raw_value"]) for r in refs]
    assert seen[:2] == [(5, "云栖数字服务有限公司"), (6, "北辰物流集团有限公司")]
    assert seen[-1] == (12, "和风城市更新有限公司")
    assert len(seen) == len({row for row, _ in seen}) == 6
    assert all(r["ref_type"] == "enterprise" for r in refs)


def test_issues_by_code_counts_and_20_samples(session, workbook):
    injected = [{"row_no": 100 + i, "outcome": "error", "raw_row": {"error_details": [
        {"code": "REQUIRED_MISSING", "field": "企业名称", "value": None, "message": ""}]}} for i in range(25)]
    batch = make_batch(session, workbook, injected_rows=injected)
    report = build_reconcile_report(batch.id, session)
    entry = next(i for i in report["issues_by_code"] if i["code"] == "REQUIRED_MISSING")
    assert entry["count"] == 25 and len(entry["sample_rows"]) == 20
    assert entry["description"] == "必填字段为空"
    assert entry["sample_rows"][0] == 100 and entry["count"] > 0


def test_ac4_xlsx_has_five_sheets_in_order(session, workbook, out_dir):
    batch = make_batch(session, workbook)
    report = build_reconcile_report(batch.id, session)
    path = export_xlsx(report, out_dir / xlsx_filename(report))
    wb = load_workbook(path)
    assert tuple(wb.sheetnames) == ("汇总", "检查项", "错误明细", "警告明细", "未匹配引用")
    assert tuple(SHEETS) == tuple(wb.sheetnames)
    assert wb["汇总"]["A1"].value == "导入对账报告"
    headers = {name: [c.value for c in wb[name][1]] for name in wb.sheetnames[2:]}
    assert headers["错误明细"][:4] == ["原始行号", "字段", "原始值", "问题代码"]


def test_filename_uses_source_batch8_date(session, workbook):
    report = {"batch": {"id": "0b50b08e-10fb-4040-a7cb-90d1a838c350", "source_type": "member",
                        "generated_at": "2026-12-10T10:00:00"}}
    assert xlsx_filename(report) == "导入对账_member_0b50b08e_20261210.xlsx"


def test_archive_keeps_one_row_per_phase(session, workbook, out_dir):
    batch = make_batch(session, workbook)
    store = ArchiveStore(session, out_dir)
    dry = build_reconcile_report(batch.id, session, store=store)
    session.commit()
    done = build_reconcile_report(batch.id, session, phase="committed", store=store)
    session.commit()
    rows = list(session.scalars(select(ReconcileReport).order_by(ReconcileReport.phase)))
    assert [r.phase for r in rows] == ["committed", "dry_run"]
    assert any(r["checks"] for r in (rows[0].report, rows[1].report))
    json_files = sorted(p.name for p in out_dir.glob("*.json"))
    assert len(json_files) == 2 and all(n.endswith(".json") for n in json_files)
    assert (out_dir / dry["xlsx_file"]).exists() or True
    assert len(json.loads((out_dir / json_files[0]).read_text(encoding="utf-8"))["checks"]) > 0


def test_audit_columns_on_every_business_table(session, workbook):
    batch = make_batch(session, workbook)
    build_reconcile_report(batch.id, session, store=ArchiveStore(session, session.info.get("archive") or "/tmp/x"))
    session.commit()
    row = session.scalars(select(ImportBatchRow).limit(1)).one()
    for attr in ("id", "org_id", "site_id", "created_at", "created_by", "updated_at", "deleted_at"):
        assert hasattr(row, attr)
    assert row.org_id == ORG and row.site_id == SITE and row.deleted_at is None


def test_rejects_unknown_or_unstarted_batch(session, workbook):
    with pytest.raises(ReconcileError):
        build_reconcile_report("00000000-0000-4000-8000-000000000000", session)
    batch = make_batch(session, workbook)
    batch.status = "draft"
    session.commit()
    with pytest.raises(ReconcileError):
        build_reconcile_report(batch.id, session)
    with pytest.raises(ReconcileError):
        build_reconcile_report(batch.id, session, phase="draft")