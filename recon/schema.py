"""Load and validate the bundled report JSON Schema."""

from __future__ import annotations

import json
from functools import lru_cache
from pathlib import Path

import jsonschema

SCHEMA_PATH = Path(__file__).with_name("reconcile_report.schema.json")


@lru_cache(maxsize=1)
def load_schema() -> dict:
    return json.loads(SCHEMA_PATH.read_text(encoding="utf-8"))


def validate_report(report: dict) -> None:
    """Raise jsonschema.ValidationError when the report does not match."""
    jsonschema.Draft202012Validator.check_schema(load_schema())
    jsonschema.validate(instance=report, schema=load_schema())
