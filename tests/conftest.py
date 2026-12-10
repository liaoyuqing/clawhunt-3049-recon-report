"""Test fixtures: isolate every test in its own schema / metadata space."""

from __future__ import annotations

import os
import sys
from pathlib import Path

import pytest
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from recon.fixtures import build  # noqa: E402
from recon.models import Base  # noqa: E402


def _database_url() -> str:
    """TEST_DATABASE_URL wins; TEST_DB_SCHEMA isolates the run on PostgreSQL.

    Never a hard-coded schema: whatever TEST_DB_SCHEMA says is used, and when it
    is unset a unique throw-away schema name is generated per run.
    """
    url = os.environ.get("TEST_DATABASE_URL")
    if not url or url.startswith("sqlite"):
        return "sqlite+pysqlite:///:memory:"
    schema = os.environ.get("TEST_DB_SCHEMA")
    if not schema:
        import uuid

        schema = "test_" + uuid.uuid4().hex[:12]
        os.environ["TEST_DB_SCHEMA"] = schema
    return url


@pytest.fixture(scope="session")
def schema_name() -> str | None:
    url = _database_url()
    if url.startswith("sqlite"):
        return None
    return os.environ["TEST_DB_SCHEMA"]


@pytest.fixture(scope="session")
def engine(schema_name):
    url = _database_url()
    if schema_name is None:
        eng = create_engine(url)
    else:
        admin = create_engine(url, isolation_level="AUTOCOMMIT")
        with admin.connect() as conn:
            conn.exec_driver_sql(f'CREATE SCHEMA IF NOT EXISTS "{schema_name}"')
        admin.dispose()
        eng = create_engine(url, connect_args={"options": f"-csearch_path={schema_name}"})
    Base.metadata.create_all(eng)
    yield eng
    Base.metadata.drop_all(eng)
    eng.dispose()
    if schema_name is not None:
        admin = create_engine(url, isolation_level="AUTOCOMMIT")
        with admin.connect() as conn:
            conn.exec_driver_sql(f'DROP SCHEMA IF EXISTS "{schema_name}" CASCADE')
        admin.dispose()


@pytest.fixture()
def session(engine):
    factory = sessionmaker(engine, expire_on_commit=False)
    with factory() as s:
        yield s
        s.rollback()


@pytest.fixture()
def workbook(tmp_path):
    return build(tmp_path / "会员企业导入_样例.xlsx")

@pytest.fixture()
def out_dir(tmp_path):
    d = tmp_path / "archive"
    d.mkdir()
    return d
