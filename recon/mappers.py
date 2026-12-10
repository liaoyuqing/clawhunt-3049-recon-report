"""Source mappers: the per-source extension point of the reconcile report.

`reconcile(ctx)` receives a :class:`MapperContext` carrying the evaluated
statements of the generic checks (so a source check can decide its `passed`
flag from real numbers) plus every source reference the batch rows could not
resolve. Whatever the mapper returns is appended verbatim to the report
`checks` array and rendered on the "检查项" sheet after the generic checks.

registered source types: member (会员企业), contact (联系人).
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Callable, Sequence


@dataclass(frozen=True)
class MapperContext:
    """Everything a source-specific check may need."""

    batch_id: str
    source_type: str
    source_file: str
    sheet: str
    phase: str
    mapper_version: str
    counts: dict
    amount_sum_fen: int
    sheet_amount_fen: int
    generic_checks: Sequence[dict]
    unmatched_refs: Sequence[dict]

    def check(self, name: str) -> dict | None:
        for item in self.generic_checks:
            if item["name"] == name:
                return item
        return None

    def passed(self, name: str) -> bool:
        item = self.check(name)
        return bool(item and item["passed"])


def _no_checks(ctx: MapperContext) -> list[dict]:
    return []


@dataclass(frozen=True)
class Mapper:
    """Registry entry: version tag + reconcile hook."""

    source_type: str
    version: str
    reconcile: Callable[[MapperContext], list[dict]] = _no_checks
    description: str = ""


REGISTRY: dict[str, Mapper] = {}


def register(mapper: Mapper) -> Mapper:
    REGISTRY[mapper.source_type] = mapper
    return mapper


def get_mapper(source_type: str) -> Mapper:
    return REGISTRY.get(source_type) or Mapper(source_type=source_type, version="0.0.0")


def _diff(source_value, target_value):
    if source_value is None or target_value is None:
        return None
    if isinstance(source_value, bool) or isinstance(target_value, bool):
        return None
    if isinstance(source_value, (int, float)) and isinstance(target_value, (int, float)):
        return target_value - source_value
    return None


def make_check(name: str, source_value, target_value, passed: bool) -> dict:
    return {
        "name": name,
        "source_value": source_value,
        "target_value": target_value,
        "diff": _diff(source_value, target_value),
        "passed": bool(passed),
    }


def member_reconcile(ctx: MapperContext) -> list[dict]:
    """会员企业: amount sum (integer fen) plus unmatched enterprise references."""
    checks: list[dict] = []
    # integer fen only: the sheet total (source) is compared with the sum the
    # importer re-read from every stored row (target); 1 fen of drift is a fail.
    total = int(ctx.amount_sum_fen)
    checks.append(make_check("会员企业_金额合计一致", ctx.sheet_amount_fen, total,
                             ctx.sheet_amount_fen == total))
    missing = [r for r in ctx.unmatched_refs if r["ref_type"] == "enterprise"]
    checks.append(make_check("会员企业_未匹配企业引用", len(missing), 0, not missing))
    return checks


def contact_reconcile(ctx: MapperContext) -> list[dict]:
    """联系人: phone mirror plus unmatched contact references."""
    checks: list[dict] = []
    phone = ctx.check("联系人_手机号一致")
    checks.append(phone if phone else make_check("联系人_手机号一致", None, None, False))
    missing = [r for r in ctx.unmatched_refs if r["ref_type"] == "contact"]
    checks.append(make_check("联系人_未匹配联系人引用", len(missing), 0, not missing))
    return checks


register(Mapper("member", "member-mapper@1.2.0", member_reconcile, "会员企业导入映射器"))
register(Mapper("contact", "contact-mapper@1.0.3", contact_reconcile, "联系人导入映射器"))
