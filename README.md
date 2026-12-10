# recon-report · 导入对账报告生成器（S2-IMP-008）

通用导入框架的对账报告生成器与 xlsx 导出。业务表带 `id/org_id/site_id/created_at/created_by/updated_at/deleted_at`，
金额一律整数分，租户隔离，示例数据全部虚构。

## 目录

- `recon/report.py` —— `build_reconcile_report(batch_id, session, phase, store)`：生成 JSON 报告并可归档（`ArchiveStore`）；通用必检 + 问题代码字典 + 未匹配引用。
- `recon/mappers.py` —— 各来源映射器注册表；`reconcile(ctx)` 钩子追加来源专属检查。
- `recon/xlsx.py` —— `export_xlsx(report, path)` / `xlsx_filename(report)`：五页 xlsx（汇总/检查项/错误明细/警告明细/未匹配引用），未通过项标红。
- `recon/reconcile_report.schema.json` —— 报告 JSON Schema（Draft 2020-12）。
- `recon/loader.py` —— 读取虚构源工作簿、产生批次行（预演 / 正式导入两阶段）。
- `recon/sample_runner.py` —— 端到端生成样例报告（预演 + 正式导入）。
- `samples/` —— 虚构样例：源工作簿、两份报告 JSON、两份报告 xlsx。
- `evidence/` —— 真实运行日志与汇总页截图。

## 环境准备

需要 Python ≥ 3.11（见 `pyproject.toml` 的 `requires-python`）。仓库不带 `requirements.txt`，运行依赖与测试依赖都声明在 `pyproject.toml` 的 `[project].dependencies` / `[project.optional-dependencies].test`。

```bash
python -m venv .venv
# Windows: .venv\Scripts\activate   POSIX: source .venv/bin/activate
pip install -e '.[test]'      # 运行依赖 + pytest；只跑 CLI 用 pip install -e .
```

装完 `.[test]` 后即可运行 `python -m pytest -vv`。**不设任何数据库环境变量**时测试走内存 SQLite 退化路径（29 例全绿），无需准备数据库；要复跑 PostgreSQL 16 版本再按下文的 `TEST_DATABASE_URL` / `TEST_DB_SCHEMA` 两步设置。

## 运行

```bash
python -m recon.fixtures samples/会员企业导入_样例.xlsx
python -m recon.sample_runner --out samples

# 验收判据：读 samples/ 下两份 JSON 过 Schema，再用改坏的副本验一次会被拒收
python ac1_check.py

# 默认 SQLite 跑全量测试
python -m pytest -vv

# PostgreSQL 16，独立 schema（不写死 schema）
set TEST_DATABASE_URL=postgresql+psycopg://<user>:<pwd>@<host>:<port>/<db>
set TEST_DB_SCHEMA=recon_3049_ci
python -m pytest -vv
```

`TEST_DB_SCHEMA` 为空时自动生成 `test_<12位hex>` 并在结束时 `DROP SCHEMA ... CASCADE`；非空时使用给定 schema，同样在建表前 `CREATE SCHEMA IF NOT EXISTS`。

## 报告结构（要点）

```json
{"report_version":"1.0","org_id":"...","site_id":"...","passed":false,
 "batch":{"id":"...","source_type":"member","source_file":"会员企业导入_样例.xlsx","sheet":"会员企业",
          "mapper_version":"member-mapper@1.2.0","operator":"importer-01","phase":"committed",
          "generated_at":"2026-12-10T18:30:00+08:00"},
 "counts":{"source_rows":11,"blank_skipped":1,"parsed_rows":11,"create":7,"update":0,"unchanged":0,"error":4,"warning":7},
 "amount_sum_fen":6900000,
 "checks":[{"name":"计数守恒_解析行数","source_value":11,"target_value":11,"diff":0,"passed":true}],
 "issues_by_code":[{"code":"BAD_DATE","description":"日期格式无法识别","count":1,"sample_rows":[10]}],
 "unmatched_refs":[{"row_no":5,"ref_type":"enterprise","raw_value":"云栖数字服务有限公司","column":"企业名称"}],
 "error_details":[...],"warnings":[...],"digest":"16位hex","xlsx_file":"导入对账_member_bb5083a1_20261210.xlsx"}
```

报告在预演后与正式导入后各生成一份并归档到 `import_reconcile_report`（每阶段一行，历史不被覆盖）。

## 通用必检

1. `计数守恒_解析行数`：`parsed_rows == create + update + unchanged + error`。
2. `计数守恒_源行数`：`source_rows == blank_skipped + parsed_rows`。
3. `目标ID去重`：正式导入后本批次 `target_id` 去重数 == 已写入（create+update 且带 target_id）行数；预演阶段去重数不得多于 create+update。

来源专属检查经 `Mapper.reconcile(ctx)` 追加，例如会员企业映射器的「金额合计一致」「未匹配企业引用」。

## 测试

`tests/test_recon.py` 共 29 例，覆盖 4 条验收标准，并包含故意改坏的反例（删必填字段、多加计数键、金额出现浮点、删错误行、金额漂移 1 分、批次未预演）。
