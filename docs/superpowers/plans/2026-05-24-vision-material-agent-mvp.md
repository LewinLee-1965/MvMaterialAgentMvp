# Vision Material Agent MVP Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a local web chat Agent that indexes vision BOM Excel files, answers material/project queries, previews completed cost sheets, exports standard Excel files, and records confirmed material knowledge updates.

**Architecture:** A Python 3.11 FastAPI service owns ingestion, SQLite persistence, matching, export, and chat orchestration. A vanilla HTML/CSS/JS frontend calls JSON APIs for chat, knowledge refresh, pending confirmations, table preview, and export. The LLM layer is an interface with a deterministic rule-based fallback and an OpenAI-compatible configurable adapter.

**Tech Stack:** Python 3.11, FastAPI, Uvicorn, SQLite, OpenPyXL, RapidFuzz, HTTPX, Pydantic Settings, Pytest, vanilla browser UI.

---

## Source Spec

Primary design document:

`docs/superpowers/specs/2026-05-24-vision-material-agent-design.md`

## Planned File Structure

```text
pyproject.toml
.env.example
README.md
src/vision_agent/
  __init__.py
  config.py
  db.py
  web_app.py
  agent/
    __init__.py
    service.py
    intent.py
    schemas.py
  excel/
    __init__.py
    reader.py
    exporter.py
    template.py
  ingest/
    __init__.py
    classifier.py
    importer.py
    normalize.py
  knowledge/
    __init__.py
    pending.py
  llm/
    __init__.py
    base.py
    openai_compatible.py
    rule_based.py
  matching/
    __init__.py
    matcher.py
  static/
    index.html
    styles.css
    app.js
tests/
  conftest.py
  fixtures/
    sample_pool.xlsx
    sample_bom_template.xlsx
  test_db.py
  test_ingest.py
  test_matching.py
  test_agent_service.py
  test_exporter.py
  test_pending_knowledge.py
  test_web_api.py
```

Responsibilities:

- `config.py`: central paths, model config, export directory, resource directories.
- `db.py`: SQLite schema creation, connection management, small query helpers.
- `excel/reader.py`: parse `.xlsx` workbooks into row dictionaries with source metadata.
- `ingest/classifier.py`: classify source files and sheets as project BOM, price pool, supplier pool, SAP, inventory, lead time, or unsupported.
- `ingest/importer.py`: refresh SQLite indexes from `Pool` and `Resources`.
- `matching/matcher.py`: deterministic material matching and BOM row completion.
- `excel/exporter.py`: copy the standard template and write completed BOM rows.
- `knowledge/pending.py`: extract, store, confirm, and version pending user-provided knowledge.
- `llm/*`: replaceable LLM interface, deterministic fallback, OpenAI-compatible adapter.
- `agent/service.py`: chat intent routing, query responses, BOM completion orchestration.
- `web_app.py`: FastAPI app and JSON endpoints.
- `static/*`: local browser UI.

## Task 1: Project Scaffold And Configuration

**Files:**
- Create: `pyproject.toml`
- Create: `.env.example`
- Create: `README.md`
- Create: `src/vision_agent/__init__.py`
- Create: `src/vision_agent/config.py`
- Create: `tests/conftest.py`

- [ ] **Step 1: Create dependency and tool config**

Create `pyproject.toml`:

```toml
[project]
name = "vision-material-agent"
version = "0.1.0"
description = "Local web AI Agent for vision material management and BOM cost calculation"
requires-python = ">=3.11"
dependencies = [
  "fastapi>=0.115.0",
  "uvicorn[standard]>=0.30.0",
  "openpyxl>=3.1.0",
  "rapidfuzz>=3.9.0",
  "httpx>=0.27.0",
  "pydantic>=2.8.0",
  "pydantic-settings>=2.4.0"
]

[dependency-groups]
dev = [
  "pytest>=8.2.0",
  "pytest-cov>=5.0.0"
]

[tool.pytest.ini_options]
testpaths = ["tests"]
pythonpath = ["src"]
addopts = "-q"

[tool.ruff]
line-length = 100
target-version = "py311"
```

- [ ] **Step 2: Create environment example**

Create `.env.example`:

```dotenv
VISION_AGENT_DB_PATH=data/vision_agent.sqlite3
VISION_AGENT_POOL_DIR=Pool
VISION_AGENT_RESOURCES_DIR=Resources
VISION_AGENT_EXPORT_DIR=Exports
VISION_AGENT_TEMPLATE_PATH=Resources/视觉BOM清单模板.xlsx
VISION_AGENT_LLM_PROVIDER=rule_based
VISION_AGENT_LLM_BASE_URL=
VISION_AGENT_LLM_API_KEY=
VISION_AGENT_LLM_MODEL=
```

- [ ] **Step 3: Create package marker**

Create `src/vision_agent/__init__.py`:

```python
"""Vision material management and BOM cost calculation Agent."""
```

- [ ] **Step 4: Write configuration module**

Create `src/vision_agent/config.py`:

```python
from functools import lru_cache
from pathlib import Path

from pydantic_settings import BaseSettings, SettingsConfigDict


class Settings(BaseSettings):
    db_path: Path = Path("data/vision_agent.sqlite3")
    pool_dir: Path = Path("Pool")
    resources_dir: Path = Path("Resources")
    export_dir: Path = Path("Exports")
    template_path: Path = Path("Resources/视觉BOM清单模板.xlsx")
    llm_provider: str = "rule_based"
    llm_base_url: str = ""
    llm_api_key: str = ""
    llm_model: str = ""

    model_config = SettingsConfigDict(
        env_file=".env",
        env_prefix="VISION_AGENT_",
        extra="ignore",
    )


@lru_cache
def get_settings() -> Settings:
    return Settings()
```

- [ ] **Step 5: Create shared test fixtures**

Create `tests/conftest.py`:

```python
from pathlib import Path

import pytest

from vision_agent.config import Settings


@pytest.fixture
def temp_settings(tmp_path: Path) -> Settings:
    pool = tmp_path / "Pool"
    resources = tmp_path / "Resources"
    exports = tmp_path / "Exports"
    data = tmp_path / "data"
    pool.mkdir()
    resources.mkdir()
    exports.mkdir()
    data.mkdir()
    return Settings(
        db_path=data / "test.sqlite3",
        pool_dir=pool,
        resources_dir=resources,
        export_dir=exports,
        template_path=resources / "视觉BOM清单模板.xlsx",
        llm_provider="rule_based",
    )
```

- [ ] **Step 6: Add basic README**

Create `README.md`:

```markdown
# 视觉物料管理和成本核算 AI Agent

本项目提供本地网页聊天入口，用于索引 `Pool` 和 `Resources` 中的视觉 BOM、物料价格、供应商、SAP、库存和货期资料。

## 开发命令

```powershell
uv --cache-dir .uv-cache sync --dev
uv --cache-dir .uv-cache run pytest
uv --cache-dir .uv-cache run uvicorn vision_agent.web_app:create_app --factory --reload --host 127.0.0.1 --port 8000
```

## 使用目录

- `Pool`: 价格池、供应商资源池、SAP 主数据、库存、货期表。
- `Resources`: 历史项目 BOM、成本核算表、标准模板。
- `Exports`: 导出的标准成本核算清单。
```

- [ ] **Step 7: Install dependencies**

Run:

```powershell
uv --cache-dir .uv-cache sync --dev
```

Expected: command exits with code `0` and creates `.venv`.

- [ ] **Step 8: Run the empty test suite**

Run:

```powershell
uv --cache-dir .uv-cache run pytest
```

Expected: exits with code `5` if no tests are collected, or code `0` after later test files exist.

- [ ] **Step 9: Commit**

```powershell
git add pyproject.toml .env.example README.md src tests
git commit -m "chore: scaffold vision material agent"
```

If the workspace is not a git repository, record this in the handoff and continue without committing.

## Task 2: SQLite Schema And Database Helpers

**Files:**
- Create: `src/vision_agent/db.py`
- Test: `tests/test_db.py`

- [ ] **Step 1: Write failing schema test**

Create `tests/test_db.py`:

```python
import sqlite3

from vision_agent.db import connect, init_db


def test_init_db_creates_required_tables(temp_settings):
    init_db(temp_settings)

    with sqlite3.connect(temp_settings.db_path) as conn:
        rows = conn.execute(
            "select name from sqlite_master where type = 'table' order by name"
        ).fetchall()

    table_names = {row[0] for row in rows}
    assert "source_files" in table_names
    assert "project_sheets" in table_names
    assert "bom_items" in table_names
    assert "material_prices" in table_names
    assert "supplier_contacts" in table_names
    assert "sap_materials" in table_names
    assert "inventory_items" in table_names
    assert "lead_time_items" in table_names
    assert "material_updates" in table_names
    assert "material_revision_history" in table_names
    assert "material_knowledge_sources" in table_names
    assert "material_knowledge_entries" in table_names
    assert "material_knowledge_reviews" in table_names
    assert "material_knowledge_attachments" in table_names
    assert "agent_exports" in table_names


def test_connect_returns_row_mappings(temp_settings):
    init_db(temp_settings)

    with connect(temp_settings) as conn:
        conn.execute(
            "insert into source_files(path, file_type, modified_at, status) values (?, ?, ?, ?)",
            ("Pool/a.xlsx", "xlsx", "2026-05-24T00:00:00", "imported"),
        )
        row = conn.execute("select path, status from source_files").fetchone()

    assert row["path"] == "Pool/a.xlsx"
    assert row["status"] == "imported"
```

- [ ] **Step 2: Run test to verify failure**

Run:

```powershell
uv --cache-dir .uv-cache run pytest tests/test_db.py -q
```

Expected: FAIL with `ModuleNotFoundError` for `vision_agent.db`.

- [ ] **Step 3: Implement database module**

Create `src/vision_agent/db.py`:

```python
from collections.abc import Iterator
from contextlib import contextmanager
from pathlib import Path
import sqlite3

from vision_agent.config import Settings


SCHEMA = """
pragma foreign_keys = on;

create table if not exists source_files (
    id integer primary key autoincrement,
    path text not null unique,
    file_type text not null,
    modified_at text not null,
    status text not null,
    error_message text default '',
    imported_at text default current_timestamp
);

create table if not exists project_sheets (
    id integer primary key autoincrement,
    source_file_id integer not null references source_files(id),
    sheet_name text not null,
    customer_name text default '',
    project_name text default '',
    project_code text default '',
    project_type text default '',
    customer_manager text default '',
    project_manager text default '',
    created_date text default '',
    currency text default '',
    unique(source_file_id, sheet_name)
);

create table if not exists bom_items (
    id integer primary key autoincrement,
    project_sheet_id integer references project_sheets(id),
    material_name text default '',
    brand text default '',
    model text default '',
    quantity real,
    unit_price real,
    cost_total real,
    sales_total real,
    note text default '',
    source_file_id integer not null references source_files(id),
    sheet_name text not null,
    row_number integer not null
);

create table if not exists material_prices (
    id integer primary key autoincrement,
    material_name text default '',
    brand text default '',
    model text default '',
    parameters text default '',
    price real,
    supplier text default '',
    quote_date text default '',
    source_file_id integer not null references source_files(id),
    sheet_name text not null,
    row_number integer not null
);

create table if not exists supplier_contacts (
    id integer primary key autoincrement,
    brand text default '',
    product_scope text default '',
    agent_name text default '',
    contact_name text default '',
    contact_method text default '',
    agent_business text default '',
    note text default '',
    source_file_id integer not null references source_files(id),
    sheet_name text not null,
    row_number integer not null
);

create table if not exists sap_materials (
    id integer primary key autoincrement,
    material_code text not null,
    material_name text default '',
    brand text default '',
    model text default '',
    description text default '',
    source_file_id integer not null references source_files(id),
    row_number integer not null
);

create table if not exists inventory_items (
    id integer primary key autoincrement,
    material_code text default '',
    material_name text default '',
    brand text default '',
    model text default '',
    quantity real,
    location text default '',
    source_file_id integer not null references source_files(id),
    row_number integer not null
);

create table if not exists lead_time_items (
    id integer primary key autoincrement,
    material_name text default '',
    brand text default '',
    model text default '',
    supplier text default '',
    lead_time text default '',
    source_file_id integer not null references source_files(id),
    row_number integer not null
);

create table if not exists material_updates (
    id integer primary key autoincrement,
    status text not null default 'pending',
    payload_json text not null,
    source_text text default '',
    created_at text default current_timestamp,
    confirmed_at text default ''
);

create table if not exists material_revision_history (
    id integer primary key autoincrement,
    entity_type text not null,
    entity_key text not null,
    field_name text not null,
    old_value text default '',
    new_value text default '',
    source text default '',
    confirmed_by text default '',
    confirmed_at text default current_timestamp
);

create table if not exists material_knowledge_sources (
    id integer primary key autoincrement,
    material_key text not null,
    source_type text not null,
    source_ref text default '',
    status text not null default 'pending',
    created_at text default current_timestamp
);

create table if not exists material_knowledge_entries (
    id integer primary key autoincrement,
    source_id integer references material_knowledge_sources(id),
    material_key text not null,
    entry_type text not null,
    title text default '',
    content text not null,
    status text not null default 'pending',
    created_at text default current_timestamp
);

create table if not exists material_knowledge_reviews (
    id integer primary key autoincrement,
    entry_id integer not null references material_knowledge_entries(id),
    status text not null,
    reviewer text default '',
    review_note text default '',
    reviewed_at text default current_timestamp
);

create table if not exists material_knowledge_attachments (
    id integer primary key autoincrement,
    source_id integer references material_knowledge_sources(id),
    file_path text not null,
    file_type text default '',
    created_at text default current_timestamp
);

create table if not exists agent_exports (
    id integer primary key autoincrement,
    input_summary text default '',
    output_path text not null,
    created_at text default current_timestamp
);

create index if not exists idx_bom_model on bom_items(model);
create index if not exists idx_bom_brand_model on bom_items(brand, model);
create index if not exists idx_price_brand_model on material_prices(brand, model);
create index if not exists idx_sap_brand_model on sap_materials(brand, model);
create index if not exists idx_inventory_code on inventory_items(material_code);
"""


def init_db(settings: Settings) -> None:
    settings.db_path.parent.mkdir(parents=True, exist_ok=True)
    with sqlite3.connect(settings.db_path) as conn:
        conn.executescript(SCHEMA)


@contextmanager
def connect(settings: Settings) -> Iterator[sqlite3.Connection]:
    settings.db_path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(settings.db_path)
    conn.row_factory = sqlite3.Row
    conn.execute("pragma foreign_keys = on")
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def upsert_source_file(
    conn: sqlite3.Connection,
    path: Path,
    file_type: str,
    modified_at: str,
    status: str,
    error_message: str = "",
) -> int:
    conn.execute(
        """
        insert into source_files(path, file_type, modified_at, status, error_message)
        values (?, ?, ?, ?, ?)
        on conflict(path) do update set
            file_type = excluded.file_type,
            modified_at = excluded.modified_at,
            status = excluded.status,
            error_message = excluded.error_message,
            imported_at = current_timestamp
        """,
        (str(path), file_type, modified_at, status, error_message),
    )
    row = conn.execute("select id from source_files where path = ?", (str(path),)).fetchone()
    return int(row["id"])
```

- [ ] **Step 4: Run schema tests**

Run:

```powershell
uv --cache-dir .uv-cache run pytest tests/test_db.py -q
```

Expected: PASS.

- [ ] **Step 5: Commit**

```powershell
git add src/vision_agent/db.py tests/test_db.py
git commit -m "feat: add sqlite schema"
```

## Task 3: Excel Fixture Builder And Workbook Reader

**Files:**
- Create: `src/vision_agent/excel/__init__.py`
- Create: `src/vision_agent/excel/reader.py`
- Create: `tests/fixtures.py`
- Test: `tests/test_ingest.py`

- [ ] **Step 1: Create Excel fixture helpers**

Create `tests/fixtures.py`:

```python
from pathlib import Path

from openpyxl import Workbook


def create_sample_price_pool(path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Vieworks"
    ws.append(["名称", "型号", "参数", "价格", "供应商", "询价日期"])
    ws.append(["TDI256线扫", "VT-4K5X-H200A-256", "CXP接口", 15800, "上海志强", "2025-01-01"])
    wb.save(path)
    return path


def create_sample_bom(path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "BOM"
    ws.append(["评估项目物料清单"])
    ws.append(["项目背景"])
    ws.append(["客户名称", "江西德虹", "", "", "项目名称", "TGV玻璃镀膜后AOI"])
    ws.append(["项目单号", "P-001", "", "", "项目类型", "整机"])
    ws.append(["客户经理", "王海飞", "", "", "项目经理", "王鑫"])
    ws.append(["制单日期", "2026-05-24", "", "", "商务条款", ""])
    ws.append(["销售税组", "", "", "", "销售币种", "CNY"])
    ws.append(["核算清单"])
    ws.append(["序号", "物资名称", "品牌", "规格型号", "数量", "单价（元）含税", "成本总价", "销售总价", "备注"])
    ws.append([1, "16K线扫相机", "埃科", "PR16KCXP10-200KM", 5, 18200, 91000, "", "主检"])
    wb.save(path)
    return path
```

- [ ] **Step 2: Write failing reader test**

Create `tests/test_ingest.py`:

```python
from tests.fixtures import create_sample_bom
from vision_agent.excel.reader import read_workbook


def test_read_workbook_returns_rows_with_source_metadata(tmp_path):
    workbook = create_sample_bom(tmp_path / "sample.xlsx")

    sheets = read_workbook(workbook)

    assert len(sheets) == 1
    assert sheets[0].name == "BOM"
    assert sheets[0].rows[2].values[0] == "客户名称"
    assert sheets[0].rows[8].values[3] == "规格型号"
    assert sheets[0].rows[9].row_number == 10
```

- [ ] **Step 3: Run test to verify failure**

Run:

```powershell
uv --cache-dir .uv-cache run pytest tests/test_ingest.py::test_read_workbook_returns_rows_with_source_metadata -q
```

Expected: FAIL with `ModuleNotFoundError` for `vision_agent.excel.reader`.

- [ ] **Step 4: Implement workbook reader**

Create `src/vision_agent/excel/__init__.py`:

```python
"""Excel parsing and export helpers."""
```

Create `src/vision_agent/excel/reader.py`:

```python
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from openpyxl import load_workbook


@dataclass(frozen=True)
class SheetRow:
    row_number: int
    values: list[Any]


@dataclass(frozen=True)
class WorkbookSheet:
    name: str
    rows: list[SheetRow]


def _clean_cell(value: Any) -> Any:
    if isinstance(value, str):
        return value.strip()
    return value


def read_workbook(path: Path) -> list[WorkbookSheet]:
    workbook = load_workbook(path, data_only=True, read_only=True)
    sheets: list[WorkbookSheet] = []
    try:
        for worksheet in workbook.worksheets:
            rows: list[SheetRow] = []
            for row in worksheet.iter_rows():
                values = [_clean_cell(cell.value) for cell in row]
                while values and values[-1] is None:
                    values.pop()
                if any(value not in (None, "") for value in values):
                    rows.append(SheetRow(row_number=row[0].row, values=values))
            sheets.append(WorkbookSheet(name=worksheet.title, rows=rows))
        return sheets
    finally:
        workbook.close()
```

- [ ] **Step 5: Run reader test**

Run:

```powershell
uv --cache-dir .uv-cache run pytest tests/test_ingest.py::test_read_workbook_returns_rows_with_source_metadata -q
```

Expected: PASS.

- [ ] **Step 6: Commit**

```powershell
git add src/vision_agent/excel tests/fixtures.py tests/test_ingest.py
git commit -m "feat: read xlsx workbooks"
```

## Task 4: Sheet Classification And Project BOM Import

**Files:**
- Create: `src/vision_agent/ingest/__init__.py`
- Create: `src/vision_agent/ingest/normalize.py`
- Create: `src/vision_agent/ingest/classifier.py`
- Create: `src/vision_agent/ingest/importer.py`
- Modify: `tests/test_ingest.py`

- [ ] **Step 1: Add failing tests for classifier and project import**

Append to `tests/test_ingest.py`:

```python
from vision_agent.db import connect, init_db
from vision_agent.ingest.classifier import classify_sheet
from vision_agent.ingest.importer import refresh_knowledge_base


def test_classify_sheet_detects_project_bom(tmp_path):
    workbook = create_sample_bom(tmp_path / "bom.xlsx")
    sheet = read_workbook(workbook)[0]

    assert classify_sheet(workbook, sheet) == "project_bom"


def test_refresh_imports_project_background_and_bom_items(temp_settings):
    create_sample_bom(temp_settings.resources_dir / "视觉BOM清单模板.xlsx")
    init_db(temp_settings)

    result = refresh_knowledge_base(temp_settings)

    assert result.imported_files == 1
    assert result.failed_files == 0
    with connect(temp_settings) as conn:
        project = conn.execute("select * from project_sheets").fetchone()
        item = conn.execute("select * from bom_items").fetchone()

    assert project["customer_name"] == "江西德虹"
    assert project["project_name"] == "TGV玻璃镀膜后AOI"
    assert item["material_name"] == "16K线扫相机"
    assert item["brand"] == "埃科"
    assert item["model"] == "PR16KCXP10-200KM"
    assert item["quantity"] == 5
```

- [ ] **Step 2: Run tests to verify failure**

Run:

```powershell
uv --cache-dir .uv-cache run pytest tests/test_ingest.py -q
```

Expected: FAIL with `ModuleNotFoundError` for `vision_agent.ingest.classifier`.

- [ ] **Step 3: Create ingest package and normalization helpers**

Create `src/vision_agent/ingest/__init__.py`:

```python
"""Excel ingestion pipeline."""
```

Create `src/vision_agent/ingest/normalize.py`:

```python
from typing import Any


def text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def number(value: Any) -> float | None:
    if value in (None, ""):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    try:
        return float(str(value).replace(",", "").strip())
    except ValueError:
        return None


def compact_key(*parts: Any) -> str:
    return "|".join(text(part).lower().replace(" ", "") for part in parts if text(part))
```

- [ ] **Step 4: Implement sheet classifier**

Create `src/vision_agent/ingest/classifier.py`:

```python
from pathlib import Path

from vision_agent.excel.reader import WorkbookSheet


def _row_text(sheet: WorkbookSheet) -> str:
    values: list[str] = []
    for row in sheet.rows[:12]:
        values.extend(str(value) for value in row.values if value not in (None, ""))
    return " ".join(values)


def classify_sheet(path: Path, sheet: WorkbookSheet) -> str:
    name = path.name
    content = _row_text(sheet)
    if "SAP物料主数据" in name:
        return "sap_materials"
    if "库存" in name:
        return "inventory"
    if "供应商货期" in name:
        return "lead_time"
    if "品牌" in content and "代理商" in content and "联系人" in content:
        return "supplier_contacts"
    if "价格" in content and ("型号" in content or "产品型号" in content):
        return "price_pool"
    if "评估项目物料清单" in content or ("核算清单" in content and "物资名称" in content):
        return "project_bom"
    return "unknown"
```

- [ ] **Step 5: Implement project BOM importer**

Create `src/vision_agent/ingest/importer.py`:

```python
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
import sqlite3

from vision_agent.config import Settings
from vision_agent.db import connect, upsert_source_file
from vision_agent.excel.reader import SheetRow, WorkbookSheet, read_workbook
from vision_agent.ingest.classifier import classify_sheet
from vision_agent.ingest.normalize import number, text


@dataclass(frozen=True)
class ImportResult:
    imported_files: int
    failed_files: int
    skipped_files: int
    errors: list[str]


def refresh_knowledge_base(settings: Settings) -> ImportResult:
    imported = 0
    failed = 0
    skipped = 0
    errors: list[str] = []
    files = list(_iter_excel_files(settings.pool_dir)) + list(_iter_excel_files(settings.resources_dir))
    with connect(settings) as conn:
        _clear_imported_rows(conn)
        for path in files:
            try:
                if path.suffix.lower() == ".xls":
                    _record_unsupported_xls(conn, path)
                    skipped += 1
                    continue
                source_file_id = _record_source(conn, path, "importing")
                for sheet in read_workbook(path):
                    sheet_type = classify_sheet(path, sheet)
                    if sheet_type == "project_bom":
                        _import_project_bom(conn, source_file_id, sheet)
                conn.execute("update source_files set status = 'imported' where id = ?", (source_file_id,))
                imported += 1
            except Exception as exc:
                failed += 1
                errors.append(f"{path}: {exc}")
                _record_failed(conn, path, exc)
    return ImportResult(imported, failed, skipped, errors)


def _iter_excel_files(root: Path):
    if not root.exists():
        return
    yield from sorted(path for path in root.rglob("*") if path.suffix.lower() in {".xlsx", ".xls"})


def _record_source(conn: sqlite3.Connection, path: Path, status: str) -> int:
    modified_at = datetime.fromtimestamp(path.stat().st_mtime).isoformat(timespec="seconds")
    return upsert_source_file(conn, path, path.suffix.lower().lstrip("."), modified_at, status)


def _record_failed(conn: sqlite3.Connection, path: Path, exc: Exception) -> None:
    modified_at = datetime.fromtimestamp(path.stat().st_mtime).isoformat(timespec="seconds")
    upsert_source_file(conn, path, path.suffix.lower().lstrip("."), modified_at, "failed", str(exc))


def _record_unsupported_xls(conn: sqlite3.Connection, path: Path) -> None:
    modified_at = datetime.fromtimestamp(path.stat().st_mtime).isoformat(timespec="seconds")
    upsert_source_file(
        conn,
        path,
        "xls",
        modified_at,
        "unsupported",
        "旧版 .xls 第一版记录来源但不解析明细",
    )


def _clear_imported_rows(conn: sqlite3.Connection) -> None:
    for table in (
        "bom_items",
        "project_sheets",
        "material_prices",
        "supplier_contacts",
        "sap_materials",
        "inventory_items",
        "lead_time_items",
        "source_files",
    ):
        conn.execute(f"delete from {table}")


def _import_project_bom(conn: sqlite3.Connection, source_file_id: int, sheet: WorkbookSheet) -> None:
    background = _extract_background(sheet)
    conn.execute(
        """
        insert into project_sheets(
            source_file_id, sheet_name, customer_name, project_name, project_code,
            project_type, customer_manager, project_manager, created_date, currency
        ) values (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            source_file_id,
            sheet.name,
            background["customer_name"],
            background["project_name"],
            background["project_code"],
            background["project_type"],
            background["customer_manager"],
            background["project_manager"],
            background["created_date"],
            background["currency"],
        ),
    )
    project_sheet_id = conn.execute("select last_insert_rowid()").fetchone()[0]
    header_index = _find_header_index(sheet)
    if header_index is None:
        return
    header = [text(value) for value in sheet.rows[header_index].values]
    for row in sheet.rows[header_index + 1 :]:
        item = _row_to_bom_item(header, row)
        if not item["material_name"] and not item["model"]:
            continue
        conn.execute(
            """
            insert into bom_items(
                project_sheet_id, material_name, brand, model, quantity, unit_price,
                cost_total, sales_total, note, source_file_id, sheet_name, row_number
            ) values (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                project_sheet_id,
                item["material_name"],
                item["brand"],
                item["model"],
                item["quantity"],
                item["unit_price"],
                item["cost_total"],
                item["sales_total"],
                item["note"],
                source_file_id,
                sheet.name,
                row.row_number,
            ),
        )


def _extract_background(sheet: WorkbookSheet) -> dict[str, str]:
    result = {
        "customer_name": "",
        "project_name": "",
        "project_code": "",
        "project_type": "",
        "customer_manager": "",
        "project_manager": "",
        "created_date": "",
        "currency": "",
    }
    for row in sheet.rows[:8]:
        values = [text(value) for value in row.values]
        for index, value in enumerate(values):
            next_value = values[index + 1] if index + 1 < len(values) else ""
            if value == "客户名称":
                result["customer_name"] = next_value
            elif value == "项目名称":
                result["project_name"] = next_value
            elif value == "项目单号":
                result["project_code"] = next_value
            elif value == "项目类型":
                result["project_type"] = next_value
            elif value == "客户经理":
                result["customer_manager"] = next_value
            elif value in {"项目经理", "产品经理", "售前经理"}:
                result["project_manager"] = next_value
            elif value == "制单日期":
                result["created_date"] = next_value
            elif value == "销售币种":
                result["currency"] = next_value
    return result


def _find_header_index(sheet: WorkbookSheet) -> int | None:
    for index, row in enumerate(sheet.rows):
        values = [text(value) for value in row.values]
        if "物资名称" in values and any(value in values for value in ("规格型号", "型号")):
            return index
    return None


def _row_to_bom_item(header: list[str], row: SheetRow) -> dict[str, object]:
    values = list(row.values)
    data = {name: values[index] if index < len(values) else None for index, name in enumerate(header)}
    return {
        "material_name": text(data.get("物资名称")),
        "brand": text(data.get("品牌")),
        "model": text(data.get("规格型号") or data.get("型号")),
        "quantity": number(data.get("数量")),
        "unit_price": number(data.get("单价（元）含税") or data.get("单价")),
        "cost_total": number(data.get("成本总价") or data.get("总价")),
        "sales_total": number(data.get("销售总价")),
        "note": text(data.get("备注")),
    }
```

- [ ] **Step 6: Run ingest tests**

Run:

```powershell
uv --cache-dir .uv-cache run pytest tests/test_ingest.py -q
```

Expected: PASS.

- [ ] **Step 7: Commit**

```powershell
git add src/vision_agent/ingest tests/test_ingest.py
git commit -m "feat: import project bom sheets"
```

## Task 5: Import Price Pool, Supplier, SAP, Inventory, And Lead Time Sheets

**Files:**
- Modify: `tests/fixtures.py`
- Modify: `tests/test_ingest.py`
- Modify: `src/vision_agent/ingest/importer.py`
- Modify: `src/vision_agent/ingest/classifier.py`

- [ ] **Step 1: Add fixture builders for resource pools**

Append to `tests/fixtures.py`:

```python
def create_sample_supplier_pool(path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "相机"
    ws.append(["品牌", "产品及核心业务", "代理商", "联系人", "联系方式", "代理商业务", "备注"])
    ws.append(["海康", "2D面阵、2D线阵", "胜得瑞", "徐伟雄", "13771663355", "系统集成", ""])
    wb.save(path)
    return path


def create_sample_sap(path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "SAP"
    ws.append(["物料号", "物料名称", "品牌", "规格型号", "描述"])
    ws.append(["100001", "16K线扫相机", "埃科", "PR16KCXP10-200KM", "CXP线扫"])
    wb.save(path)
    return path


def create_sample_inventory(path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "库存"
    ws.append(["物料号", "物料名称", "品牌", "规格型号", "库存数量", "库位"])
    ws.append(["100001", "16K线扫相机", "埃科", "PR16KCXP10-200KM", 2, "A01"])
    wb.save(path)
    return path


def create_sample_lead_time(path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "货期"
    ws.append(["物料名称", "品牌", "规格型号", "供应商", "货期时间"])
    ws.append(["16K线扫相机", "埃科", "PR16KCXP10-200KM", "埃科代理", "2周"])
    wb.save(path)
    return path
```

- [ ] **Step 2: Add failing import tests**

Append to `tests/test_ingest.py` imports:

```python
from tests.fixtures import (
    create_sample_inventory,
    create_sample_lead_time,
    create_sample_price_pool,
    create_sample_sap,
    create_sample_supplier_pool,
)
```

Append tests:

```python
def test_refresh_imports_all_pool_types(temp_settings):
    create_sample_price_pool(temp_settings.pool_dir / "视觉硬件选型参考价格.xlsx")
    create_sample_supplier_pool(temp_settings.pool_dir / "视觉物料品牌及供应商资源池.xlsx")
    create_sample_sap(temp_settings.pool_dir / "SAP物料主数据-test.xlsx")
    create_sample_inventory(temp_settings.pool_dir / "库存-test.xlsx")
    create_sample_lead_time(temp_settings.pool_dir / "供应商货期-test.xlsx")
    init_db(temp_settings)

    result = refresh_knowledge_base(temp_settings)

    assert result.imported_files == 5
    with connect(temp_settings) as conn:
        price = conn.execute("select * from material_prices").fetchone()
        supplier = conn.execute("select * from supplier_contacts").fetchone()
        sap = conn.execute("select * from sap_materials").fetchone()
        inventory = conn.execute("select * from inventory_items").fetchone()
        lead_time = conn.execute("select * from lead_time_items").fetchone()

    assert price["model"] == "VT-4K5X-H200A-256"
    assert price["price"] == 15800
    assert supplier["brand"] == "海康"
    assert sap["material_code"] == "100001"
    assert inventory["quantity"] == 2
    assert lead_time["lead_time"] == "2周"
```

- [ ] **Step 3: Run tests to verify failure**

Run:

```powershell
uv --cache-dir .uv-cache run pytest tests/test_ingest.py::test_refresh_imports_all_pool_types -q
```

Expected: FAIL because only project BOM import exists.

- [ ] **Step 4: Extend importer dispatch**

Modify the loop in `refresh_knowledge_base` in `src/vision_agent/ingest/importer.py`:

```python
                for sheet in read_workbook(path):
                    sheet_type = classify_sheet(path, sheet)
                    if sheet_type == "project_bom":
                        _import_project_bom(conn, source_file_id, sheet)
                    elif sheet_type == "price_pool":
                        _import_price_pool(conn, source_file_id, sheet)
                    elif sheet_type == "supplier_contacts":
                        _import_supplier_contacts(conn, source_file_id, sheet)
                    elif sheet_type == "sap_materials":
                        _import_sap_materials(conn, source_file_id, sheet)
                    elif sheet_type == "inventory":
                        _import_inventory(conn, source_file_id, sheet)
                    elif sheet_type == "lead_time":
                        _import_lead_time(conn, source_file_id, sheet)
```

- [ ] **Step 5: Add generic header helpers**

Append to `src/vision_agent/ingest/importer.py`:

```python
def _find_header_by_names(sheet: WorkbookSheet, required_names: set[str]) -> int | None:
    for index, row in enumerate(sheet.rows):
        values = {text(value) for value in row.values}
        if required_names.issubset(values):
            return index
    return None


def _dict_rows(sheet: WorkbookSheet, header_index: int):
    header = [text(value) for value in sheet.rows[header_index].values]
    for row in sheet.rows[header_index + 1 :]:
        values = list(row.values)
        yield row, {name: values[index] if index < len(values) else None for index, name in enumerate(header)}
```

- [ ] **Step 6: Add pool import functions**

Append to `src/vision_agent/ingest/importer.py`:

```python
def _import_price_pool(conn: sqlite3.Connection, source_file_id: int, sheet: WorkbookSheet) -> None:
    header_index = _find_header_by_names(sheet, {"型号", "价格"}) or _find_header_by_names(
        sheet, {"产品型号", "含税表价（13%）"}
    )
    if header_index is None:
        return
    for row, data in _dict_rows(sheet, header_index):
        model = text(data.get("型号") or data.get("产品型号"))
        material_name = text(data.get("名称") or data.get("产品名称"))
        if not model and not material_name:
            continue
        conn.execute(
            """
            insert into material_prices(
                material_name, brand, model, parameters, price, supplier, quote_date,
                source_file_id, sheet_name, row_number
            ) values (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                material_name,
                sheet.name,
                model,
                text(data.get("参数")),
                number(data.get("价格") or data.get("含税表价（13%）") or data.get("采购价60%")),
                text(data.get("供应商")),
                text(data.get("询价日期")),
                source_file_id,
                sheet.name,
                row.row_number,
            ),
        )


def _import_supplier_contacts(conn: sqlite3.Connection, source_file_id: int, sheet: WorkbookSheet) -> None:
    header_index = _find_header_by_names(sheet, {"品牌", "代理商"})
    if header_index is None:
        return
    for row, data in _dict_rows(sheet, header_index):
        brand = text(data.get("品牌"))
        if not brand:
            continue
        conn.execute(
            """
            insert into supplier_contacts(
                brand, product_scope, agent_name, contact_name, contact_method,
                agent_business, note, source_file_id, sheet_name, row_number
            ) values (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                brand,
                text(data.get("产品及核心业务")),
                text(data.get("代理商")),
                text(data.get("联系人")),
                text(data.get("联系方式")),
                text(data.get("代理商业务")),
                text(data.get("备注")),
                source_file_id,
                sheet.name,
                row.row_number,
            ),
        )


def _import_sap_materials(conn: sqlite3.Connection, source_file_id: int, sheet: WorkbookSheet) -> None:
    header_index = _find_header_by_names(sheet, {"物料号"})
    if header_index is None:
        return
    for row, data in _dict_rows(sheet, header_index):
        material_code = text(data.get("物料号"))
        if not material_code:
            continue
        conn.execute(
            """
            insert into sap_materials(
                material_code, material_name, brand, model, description, source_file_id, row_number
            ) values (?, ?, ?, ?, ?, ?, ?)
            """,
            (
                material_code,
                text(data.get("物料名称") or data.get("物资名称")),
                text(data.get("品牌")),
                text(data.get("规格型号") or data.get("型号")),
                text(data.get("描述") or data.get("备注")),
                source_file_id,
                row.row_number,
            ),
        )


def _import_inventory(conn: sqlite3.Connection, source_file_id: int, sheet: WorkbookSheet) -> None:
    header_index = _find_header_by_names(sheet, {"库存数量"}) or _find_header_by_names(sheet, {"数量", "库位"})
    if header_index is None:
        return
    for row, data in _dict_rows(sheet, header_index):
        model = text(data.get("规格型号") or data.get("型号"))
        material_code = text(data.get("物料号"))
        if not model and not material_code:
            continue
        conn.execute(
            """
            insert into inventory_items(
                material_code, material_name, brand, model, quantity, location, source_file_id, row_number
            ) values (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                material_code,
                text(data.get("物料名称") or data.get("物资名称")),
                text(data.get("品牌")),
                model,
                number(data.get("库存数量") or data.get("数量")),
                text(data.get("库位")),
                source_file_id,
                row.row_number,
            ),
        )


def _import_lead_time(conn: sqlite3.Connection, source_file_id: int, sheet: WorkbookSheet) -> None:
    header_index = _find_header_by_names(sheet, {"货期时间"}) or _find_header_by_names(sheet, {"货期"})
    if header_index is None:
        return
    for row, data in _dict_rows(sheet, header_index):
        model = text(data.get("规格型号") or data.get("型号"))
        material_name = text(data.get("物料名称") or data.get("物资名称"))
        if not model and not material_name:
            continue
        conn.execute(
            """
            insert into lead_time_items(
                material_name, brand, model, supplier, lead_time, source_file_id, row_number
            ) values (?, ?, ?, ?, ?, ?, ?)
            """,
            (
                material_name,
                text(data.get("品牌")),
                model,
                text(data.get("供应商")),
                text(data.get("货期时间") or data.get("货期")),
                source_file_id,
                row.row_number,
            ),
        )
```

- [ ] **Step 7: Run full ingest tests**

Run:

```powershell
uv --cache-dir .uv-cache run pytest tests/test_ingest.py -q
```

Expected: PASS.

- [ ] **Step 8: Commit**

```powershell
git add src/vision_agent/ingest tests/fixtures.py tests/test_ingest.py
git commit -m "feat: import resource pool sheets"
```

## Task 6: Material Matching And BOM Completion

**Files:**
- Create: `src/vision_agent/matching/__init__.py`
- Create: `src/vision_agent/matching/matcher.py`
- Test: `tests/test_matching.py`

- [ ] **Step 1: Write failing matcher tests**

Create `tests/test_matching.py`:

```python
from vision_agent.db import connect, init_db
from vision_agent.ingest.importer import refresh_knowledge_base
from vision_agent.matching.matcher import complete_bom_rows, find_material
from tests.fixtures import (
    create_sample_bom,
    create_sample_inventory,
    create_sample_lead_time,
    create_sample_price_pool,
    create_sample_sap,
)


def test_find_material_returns_exact_brand_model_match(temp_settings):
    create_sample_price_pool(temp_settings.pool_dir / "视觉硬件选型参考价格.xlsx")
    init_db(temp_settings)
    refresh_knowledge_base(temp_settings)

    result = find_material(temp_settings, brand="Vieworks", model="VT-4K5X-H200A-256")

    assert result["model"] == "VT-4K5X-H200A-256"
    assert result["unit_price"] == 15800
    assert result["match_type"] == "exact_brand_model"


def test_complete_bom_row_uses_inventory_then_sap_then_lead_time(temp_settings):
    create_sample_bom(temp_settings.resources_dir / "sample.xlsx")
    create_sample_sap(temp_settings.pool_dir / "SAP物料主数据-test.xlsx")
    create_sample_inventory(temp_settings.pool_dir / "库存-test.xlsx")
    create_sample_lead_time(temp_settings.pool_dir / "供应商货期-test.xlsx")
    init_db(temp_settings)
    refresh_knowledge_base(temp_settings)

    rows = complete_bom_rows(
        temp_settings,
        [
            {
                "material_name": "16K线扫相机",
                "brand": "埃科",
                "model": "PR16KCXP10-200KM",
                "quantity": 5,
                "unit_price": 18200,
            }
        ],
    )

    assert rows[0]["material_code"] == "100001"
    assert rows[0]["material_source"] == "使用库存"
    assert rows[0]["lead_time"] == "2周"
    assert rows[0]["cost_total"] == 91000
```

- [ ] **Step 2: Run tests to verify failure**

Run:

```powershell
uv --cache-dir .uv-cache run pytest tests/test_matching.py -q
```

Expected: FAIL with `ModuleNotFoundError` for `vision_agent.matching.matcher`.

- [ ] **Step 3: Implement matcher**

Create `src/vision_agent/matching/__init__.py`:

```python
"""Material matching and BOM completion."""
```

Create `src/vision_agent/matching/matcher.py`:

```python
from typing import Any

from rapidfuzz import fuzz

from vision_agent.config import Settings
from vision_agent.db import connect
from vision_agent.ingest.normalize import number, text


def find_material(settings: Settings, brand: str = "", model: str = "", name: str = "") -> dict[str, Any] | None:
    brand = text(brand)
    model = text(model)
    name = text(name)
    with connect(settings) as conn:
        if brand and model:
            row = conn.execute(
                """
                select * from material_prices
                where lower(brand) = lower(?) and lower(model) = lower(?)
                order by quote_date desc, id desc
                limit 1
                """,
                (brand, model),
            ).fetchone()
            if row:
                return _price_row(row, "exact_brand_model")
        if model:
            rows = conn.execute(
                "select * from material_prices where lower(model) = lower(?) order by id desc",
                (model,),
            ).fetchall()
            if len(rows) == 1:
                return _price_row(rows[0], "unique_model")
            if len(rows) > 1:
                return {"match_type": "multiple_candidates", "candidates": [_price_row(row, "model") for row in rows]}
        if name:
            rows = conn.execute("select * from material_prices").fetchall()
            scored = []
            for row in rows:
                score = fuzz.partial_ratio(name.lower(), text(row["material_name"]).lower())
                if brand:
                    score += 15 if brand.lower() == text(row["brand"]).lower() else 0
                if score >= 75:
                    scored.append((score, row))
            if scored:
                scored.sort(key=lambda item: item[0], reverse=True)
                return _price_row(scored[0][1], "fuzzy_name_brand")
    return None


def complete_bom_rows(settings: Settings, rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    completed: list[dict[str, Any]] = []
    for index, row in enumerate(rows, start=1):
        item = dict(row)
        item.setdefault("seq", index)
        item["material_name"] = text(item.get("material_name"))
        item["brand"] = text(item.get("brand"))
        item["model"] = text(item.get("model"))
        item["quantity"] = number(item.get("quantity")) or 0
        price_match = find_material(
            settings,
            brand=item["brand"],
            model=item["model"],
            name=item["material_name"],
        )
        if item.get("unit_price") in (None, "") and price_match and price_match.get("unit_price") is not None:
            item["unit_price"] = price_match["unit_price"]
        item["unit_price"] = number(item.get("unit_price"))
        item["cost_total"] = number(item.get("cost_total"))
        if item["cost_total"] is None and item["unit_price"] is not None:
            item["cost_total"] = item["quantity"] * item["unit_price"]
        enrich = _lookup_supply_fields(settings, item["brand"], item["model"], item["material_name"])
        item.update(enrich)
        if price_match and "match_type" in price_match:
            item["price_match_type"] = price_match["match_type"]
            item["price_source"] = price_match.get("source")
        completed.append(item)
    return completed


def _lookup_supply_fields(settings: Settings, brand: str, model: str, name: str) -> dict[str, Any]:
    result = {"material_code": "", "material_source": "", "lead_time": ""}
    with connect(settings) as conn:
        sap = conn.execute(
            """
            select * from sap_materials
            where lower(brand) = lower(?) and lower(model) = lower(?)
            order by id desc limit 1
            """,
            (brand, model),
        ).fetchone()
        inventory = None
        if sap:
            result["material_code"] = sap["material_code"]
            inventory = conn.execute(
                """
                select * from inventory_items
                where material_code = ? and coalesce(quantity, 0) > 0
                order by id desc limit 1
                """,
                (sap["material_code"],),
            ).fetchone()
        lead_time = conn.execute(
            """
            select * from lead_time_items
            where lower(brand) = lower(?) and lower(model) = lower(?)
            order by id desc limit 1
            """,
            (brand, model),
        ).fetchone()
        if inventory:
            result["material_source"] = "使用库存"
        elif sap:
            result["material_source"] = "有物料号新购"
        elif _has_price(settings, brand, model, name):
            result["material_source"] = "无物料号新购"
        if lead_time:
            result["lead_time"] = lead_time["lead_time"]
    return result


def _has_price(settings: Settings, brand: str, model: str, name: str) -> bool:
    return find_material(settings, brand=brand, model=model, name=name) is not None


def _price_row(row: Any, match_type: str) -> dict[str, Any]:
    return {
        "material_name": row["material_name"],
        "brand": row["brand"],
        "model": row["model"],
        "unit_price": row["price"],
        "supplier": row["supplier"],
        "match_type": match_type,
        "source": f"{row['sheet_name']}:{row['row_number']}",
    }
```

- [ ] **Step 4: Run matcher tests**

Run:

```powershell
uv --cache-dir .uv-cache run pytest tests/test_matching.py -q
```

Expected: PASS.

- [ ] **Step 5: Commit**

```powershell
git add src/vision_agent/matching tests/test_matching.py
git commit -m "feat: complete bom rows from indexed materials"
```

## Task 7: Agent Intent Routing And Chat Service

**Files:**
- Create: `src/vision_agent/agent/__init__.py`
- Create: `src/vision_agent/agent/schemas.py`
- Create: `src/vision_agent/agent/intent.py`
- Create: `src/vision_agent/agent/service.py`
- Test: `tests/test_agent_service.py`

- [ ] **Step 1: Write failing agent tests**

Create `tests/test_agent_service.py`:

```python
from vision_agent.agent.service import handle_chat
from vision_agent.db import init_db
from vision_agent.ingest.importer import refresh_knowledge_base
from tests.fixtures import create_sample_bom, create_sample_sap


def test_handle_chat_queries_material(temp_settings):
    create_sample_bom(temp_settings.resources_dir / "sample.xlsx")
    init_db(temp_settings)
    refresh_knowledge_base(temp_settings)

    response = handle_chat(temp_settings, "查一下 PR16KCXP10-200KM")

    assert response.intent == "query_material"
    assert "PR16KCXP10-200KM" in response.answer
    assert response.rows


def test_handle_chat_completes_inline_bom(temp_settings):
    create_sample_sap(temp_settings.pool_dir / "SAP物料主数据-test.xlsx")
    init_db(temp_settings)
    refresh_knowledge_base(temp_settings)

    message = "补全BOM：16K线扫相机, 埃科, PR16KCXP10-200KM, 5, 18200"
    response = handle_chat(temp_settings, message)

    assert response.intent == "complete_bom"
    assert response.preview_rows[0]["material_code"] == "100001"
    assert "已生成预览" in response.answer
```

- [ ] **Step 2: Run tests to verify failure**

Run:

```powershell
uv --cache-dir .uv-cache run pytest tests/test_agent_service.py -q
```

Expected: FAIL with `ModuleNotFoundError` for `vision_agent.agent.service`.

- [ ] **Step 3: Create agent schemas**

Create `src/vision_agent/agent/__init__.py`:

```python
"""Chat Agent orchestration."""
```

Create `src/vision_agent/agent/schemas.py`:

```python
from pydantic import BaseModel, Field


class ChatResponse(BaseModel):
    intent: str
    answer: str
    rows: list[dict] = Field(default_factory=list)
    preview_rows: list[dict] = Field(default_factory=list)
    pending_updates: list[dict] = Field(default_factory=list)
```

- [ ] **Step 4: Create deterministic intent parser**

Create `src/vision_agent/agent/intent.py`:

```python
import re


MODEL_RE = re.compile(r"[A-Za-z]{1,8}[-_A-Za-z0-9]{3,}")


def detect_intent(message: str) -> str:
    lowered = message.lower()
    if "补全" in message and "bom" in lowered:
        return "complete_bom"
    if "新增" in message or "更新" in message or "补充" in message:
        return "capture_update"
    if "项目" in message:
        return "query_project"
    return "query_material"


def extract_first_model(message: str) -> str:
    match = MODEL_RE.search(message)
    return match.group(0) if match else ""
```

- [ ] **Step 5: Implement chat service**

Create `src/vision_agent/agent/service.py`:

```python
from vision_agent.agent.intent import detect_intent, extract_first_model
from vision_agent.agent.schemas import ChatResponse
from vision_agent.config import Settings
from vision_agent.db import connect
from vision_agent.matching.matcher import complete_bom_rows


def handle_chat(settings: Settings, message: str) -> ChatResponse:
    intent = detect_intent(message)
    if intent == "complete_bom":
        rows = _parse_inline_bom(message)
        preview = complete_bom_rows(settings, rows)
        return ChatResponse(intent=intent, answer="已生成预览，请在表格区确认后导出。", preview_rows=preview)
    if intent == "capture_update":
        return ChatResponse(intent=intent, answer="已识别到知识补充信息，请在待确认知识区确认后写入。")
    if intent == "query_project":
        rows = _query_projects(settings, message)
        return ChatResponse(intent=intent, answer=f"找到 {len(rows)} 条相关项目记录。", rows=rows)
    rows = _query_materials(settings, message)
    model = extract_first_model(message)
    answer = f"找到 {len(rows)} 条与 {model or '该物料'} 相关的记录。"
    return ChatResponse(intent=intent, answer=answer, rows=rows)


def _query_materials(settings: Settings, message: str) -> list[dict]:
    model = extract_first_model(message)
    with connect(settings) as conn:
        if model:
            rows = conn.execute(
                """
                select material_name, brand, model, quantity, unit_price, cost_total, note, sheet_name, row_number
                from bom_items
                where model like ?
                order by id desc limit 20
                """,
                (f"%{model}%",),
            ).fetchall()
        else:
            rows = conn.execute(
                """
                select material_name, brand, model, quantity, unit_price, cost_total, note, sheet_name, row_number
                from bom_items
                order by id desc limit 20
                """
            ).fetchall()
    return [dict(row) for row in rows]


def _query_projects(settings: Settings, message: str) -> list[dict]:
    keyword = message.replace("项目", "").replace("查询", "").strip()
    with connect(settings) as conn:
        rows = conn.execute(
            """
            select customer_name, project_name, project_type, created_date, sheet_name
            from project_sheets
            where project_name like ? or customer_name like ?
            order by id desc limit 20
            """,
            (f"%{keyword}%", f"%{keyword}%"),
        ).fetchall()
    return [dict(row) for row in rows]


def _parse_inline_bom(message: str) -> list[dict]:
    payload = message.split("：", 1)[-1] if "：" in message else message.split(":", 1)[-1]
    parts = [part.strip() for part in payload.split(",")]
    return [
        {
            "material_name": parts[0] if len(parts) > 0 else "",
            "brand": parts[1] if len(parts) > 1 else "",
            "model": parts[2] if len(parts) > 2 else "",
            "quantity": parts[3] if len(parts) > 3 else "",
            "unit_price": parts[4] if len(parts) > 4 else "",
        }
    ]
```

- [ ] **Step 6: Run agent tests**

Run:

```powershell
uv --cache-dir .uv-cache run pytest tests/test_agent_service.py -q
```

Expected: PASS.

- [ ] **Step 7: Commit**

```powershell
git add src/vision_agent/agent tests/test_agent_service.py
git commit -m "feat: route basic chat intents"
```

## Task 8: Pending Material Updates And Knowledge Confirmation

**Files:**
- Create: `src/vision_agent/knowledge/__init__.py`
- Create: `src/vision_agent/knowledge/pending.py`
- Test: `tests/test_pending_knowledge.py`

- [ ] **Step 1: Write failing pending knowledge tests**

Create `tests/test_pending_knowledge.py`:

```python
from vision_agent.db import connect, init_db
from vision_agent.knowledge.pending import confirm_update, create_pending_update


def test_create_pending_update_stores_payload(temp_settings):
    init_db(temp_settings)

    pending = create_pending_update(
        temp_settings,
        source_text="新增物料：海康 MV-CS050-10GM 单价 1200",
        payload={
            "material_name": "相机",
            "brand": "海康",
            "model": "MV-CS050-10GM",
            "unit_price": 1200,
        },
    )

    assert pending["status"] == "pending"
    assert pending["payload"]["model"] == "MV-CS050-10GM"


def test_confirm_update_records_revision_history(temp_settings):
    init_db(temp_settings)
    pending = create_pending_update(
        temp_settings,
        source_text="更新货期：PR16KCXP10-200KM 2周",
        payload={"brand": "埃科", "model": "PR16KCXP10-200KM", "lead_time": "2周"},
    )

    confirmed = confirm_update(temp_settings, pending["id"], confirmed_by="tester")

    assert confirmed["status"] == "confirmed"
    with connect(temp_settings) as conn:
        history = conn.execute("select * from material_revision_history").fetchone()
    assert history["entity_key"] == "埃科|PR16KCXP10-200KM"
    assert history["field_name"] == "lead_time"
    assert history["new_value"] == "2周"
```

- [ ] **Step 2: Run tests to verify failure**

Run:

```powershell
uv --cache-dir .uv-cache run pytest tests/test_pending_knowledge.py -q
```

Expected: FAIL with `ModuleNotFoundError` for `vision_agent.knowledge.pending`.

- [ ] **Step 3: Implement pending knowledge module**

Create `src/vision_agent/knowledge/__init__.py`:

```python
"""Confirmed and pending material knowledge."""
```

Create `src/vision_agent/knowledge/pending.py`:

```python
import json
from typing import Any

from vision_agent.config import Settings
from vision_agent.db import connect
from vision_agent.ingest.normalize import text


def create_pending_update(settings: Settings, source_text: str, payload: dict[str, Any]) -> dict[str, Any]:
    payload_json = json.dumps(payload, ensure_ascii=False)
    with connect(settings) as conn:
        conn.execute(
            "insert into material_updates(status, payload_json, source_text) values ('pending', ?, ?)",
            (payload_json, source_text),
        )
        update_id = conn.execute("select last_insert_rowid()").fetchone()[0]
    return {"id": update_id, "status": "pending", "payload": payload, "source_text": source_text}


def list_pending_updates(settings: Settings) -> list[dict[str, Any]]:
    with connect(settings) as conn:
        rows = conn.execute(
            "select id, status, payload_json, source_text, created_at from material_updates where status = 'pending'"
        ).fetchall()
    return [_decode_update(row) for row in rows]


def confirm_update(settings: Settings, update_id: int, confirmed_by: str = "user") -> dict[str, Any]:
    with connect(settings) as conn:
        row = conn.execute("select * from material_updates where id = ?", (update_id,)).fetchone()
        if row is None:
            raise ValueError(f"pending update not found: {update_id}")
        payload = json.loads(row["payload_json"])
        entity_key = _entity_key(payload)
        for field_name, new_value in payload.items():
            if field_name in {"brand", "model", "material_name"}:
                continue
            conn.execute(
                """
                insert into material_revision_history(
                    entity_type, entity_key, field_name, old_value, new_value, source, confirmed_by
                ) values (?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    "material",
                    entity_key,
                    field_name,
                    "",
                    text(new_value),
                    row["source_text"],
                    confirmed_by,
                ),
            )
        conn.execute(
            "update material_updates set status = 'confirmed', confirmed_at = current_timestamp where id = ?",
            (update_id,),
        )
    return {"id": update_id, "status": "confirmed", "payload": payload}


def _decode_update(row: Any) -> dict[str, Any]:
    return {
        "id": row["id"],
        "status": row["status"],
        "payload": json.loads(row["payload_json"]),
        "source_text": row["source_text"],
        "created_at": row["created_at"],
    }


def _entity_key(payload: dict[str, Any]) -> str:
    brand = text(payload.get("brand"))
    model = text(payload.get("model"))
    material_name = text(payload.get("material_name"))
    return f"{brand}|{model}" if brand or model else material_name
```

- [ ] **Step 4: Run pending knowledge tests**

Run:

```powershell
uv --cache-dir .uv-cache run pytest tests/test_pending_knowledge.py -q
```

Expected: PASS.

- [ ] **Step 5: Commit**

```powershell
git add src/vision_agent/knowledge tests/test_pending_knowledge.py
git commit -m "feat: confirm material knowledge updates"
```

## Task 9: Excel Exporter Using Standard Template

**Files:**
- Create: `src/vision_agent/excel/template.py`
- Create: `src/vision_agent/excel/exporter.py`
- Test: `tests/test_exporter.py`

- [ ] **Step 1: Write failing exporter test**

Create `tests/test_exporter.py`:

```python
from openpyxl import load_workbook

from tests.fixtures import create_sample_bom
from vision_agent.excel.exporter import export_cost_sheet


def test_export_cost_sheet_writes_standard_columns(temp_settings):
    create_sample_bom(temp_settings.template_path)

    output = export_cost_sheet(
        temp_settings,
        project={
            "customer_name": "江西德虹",
            "project_name": "TGV玻璃镀膜后AOI",
            "project_type": "整机",
        },
        rows=[
            {
                "seq": 1,
                "material_name": "16K线扫相机",
                "brand": "埃科",
                "model": "PR16KCXP10-200KM",
                "quantity": 5,
                "unit_price": 18200,
                "cost_total": 91000,
                "material_source": "使用库存",
                "lead_time": "2周",
                "material_code": "100001",
                "sales_total": "",
                "note": "主检",
            }
        ],
    )

    wb = load_workbook(output, data_only=True)
    ws = wb.active
    headers = [ws.cell(row=9, column=col).value for col in range(1, 13)]
    assert headers == [
        "序号",
        "物资名称",
        "品牌",
        "规格型号",
        "数量",
        "单价（元）含税",
        "成本总价",
        "物料来源",
        "货期时间",
        "物料号",
        "销售总价",
        "备注",
    ]
    assert ws.cell(row=10, column=8).value == "使用库存"
    assert ws.cell(row=10, column=10).value == "100001"
    wb.close()
```

- [ ] **Step 2: Run exporter test to verify failure**

Run:

```powershell
uv --cache-dir .uv-cache run pytest tests/test_exporter.py -q
```

Expected: FAIL with `ModuleNotFoundError` for `vision_agent.excel.exporter`.

- [ ] **Step 3: Implement template helpers**

Create `src/vision_agent/excel/template.py`:

```python
from openpyxl.worksheet.worksheet import Worksheet


STANDARD_HEADERS = [
    "序号",
    "物资名称",
    "品牌",
    "规格型号",
    "数量",
    "单价（元）含税",
    "成本总价",
    "物料来源",
    "货期时间",
    "物料号",
    "销售总价",
    "备注",
]


def write_project_background(ws: Worksheet, project: dict) -> None:
    ws["B3"] = project.get("customer_name", "")
    ws["F3"] = project.get("project_name", "")
    ws["F4"] = project.get("project_type", "")


def write_standard_header(ws: Worksheet, row_number: int = 9) -> None:
    for index, header in enumerate(STANDARD_HEADERS, start=1):
        ws.cell(row=row_number, column=index, value=header)
```

- [ ] **Step 4: Implement exporter**

Create `src/vision_agent/excel/exporter.py`:

```python
from datetime import datetime
from pathlib import Path
import re
import shutil

from openpyxl import load_workbook

from vision_agent.config import Settings
from vision_agent.excel.template import write_project_background, write_standard_header


def export_cost_sheet(settings: Settings, project: dict, rows: list[dict]) -> Path:
    settings.export_dir.mkdir(parents=True, exist_ok=True)
    output = settings.export_dir / _filename(project)
    shutil.copyfile(settings.template_path, output)
    workbook = load_workbook(output)
    try:
        worksheet = workbook.active
        write_project_background(worksheet, project)
        write_standard_header(worksheet, 9)
        start_row = 10
        for offset, row in enumerate(rows):
            excel_row = start_row + offset
            values = [
                row.get("seq", offset + 1),
                row.get("material_name", ""),
                row.get("brand", ""),
                row.get("model", ""),
                row.get("quantity", ""),
                row.get("unit_price", ""),
                row.get("cost_total", ""),
                row.get("material_source", ""),
                row.get("lead_time", ""),
                row.get("material_code", ""),
                row.get("sales_total", ""),
                row.get("note", ""),
            ]
            for col, value in enumerate(values, start=1):
                worksheet.cell(row=excel_row, column=col, value=value)
        workbook.save(output)
    finally:
        workbook.close()
    return output


def _filename(project: dict) -> str:
    customer = _safe(project.get("customer_name", "客户"))
    project_name = _safe(project.get("project_name", "项目"))
    timestamp = datetime.now().strftime("%Y%m%d_%H%M")
    return f"{customer}_{project_name}_视觉成本核算_{timestamp}.xlsx"


def _safe(value: str) -> str:
    value = str(value).strip() or "未命名"
    return re.sub(r'[\\\\/:*?"<>|\\s]+', "_", value)
```

- [ ] **Step 5: Run exporter tests**

Run:

```powershell
uv --cache-dir .uv-cache run pytest tests/test_exporter.py -q
```

Expected: PASS.

- [ ] **Step 6: Commit**

```powershell
git add src/vision_agent/excel tests/test_exporter.py
git commit -m "feat: export standard cost workbook"
```

## Task 10: FastAPI JSON API

**Files:**
- Create: `src/vision_agent/web_app.py`
- Test: `tests/test_web_api.py`

- [ ] **Step 1: Write failing API tests**

Create `tests/test_web_api.py`:

```python
from fastapi.testclient import TestClient

from tests.fixtures import create_sample_bom
from vision_agent.web_app import create_app


def test_health_endpoint(temp_settings):
    app = create_app(temp_settings)
    client = TestClient(app)

    response = client.get("/api/health")

    assert response.status_code == 200
    assert response.json()["status"] == "ok"


def test_refresh_and_chat_endpoints(temp_settings):
    create_sample_bom(temp_settings.resources_dir / "sample.xlsx")
    app = create_app(temp_settings)
    client = TestClient(app)

    refresh = client.post("/api/knowledge/refresh")
    chat = client.post("/api/chat", json={"message": "查一下 PR16KCXP10-200KM"})

    assert refresh.status_code == 200
    assert refresh.json()["imported_files"] == 1
    assert chat.status_code == 200
    assert chat.json()["intent"] == "query_material"
```

- [ ] **Step 2: Run API tests to verify failure**

Run:

```powershell
uv --cache-dir .uv-cache run pytest tests/test_web_api.py -q
```

Expected: FAIL with `ModuleNotFoundError` for `vision_agent.web_app`.

- [ ] **Step 3: Implement FastAPI app**

Create `src/vision_agent/web_app.py`:

```python
from pathlib import Path
from typing import Annotated

from fastapi import Body, FastAPI
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

from vision_agent.agent.service import handle_chat
from vision_agent.config import Settings, get_settings
from vision_agent.db import init_db
from vision_agent.excel.exporter import export_cost_sheet
from vision_agent.ingest.importer import refresh_knowledge_base
from vision_agent.knowledge.pending import confirm_update, list_pending_updates


class ChatRequest(BaseModel):
    message: str


class ExportRequest(BaseModel):
    project: dict
    rows: list[dict]


def create_app(settings: Settings | None = None) -> FastAPI:
    settings = settings or get_settings()
    init_db(settings)
    app = FastAPI(title="Vision Material Agent")

    @app.get("/api/health")
    def health():
        return {"status": "ok"}

    @app.post("/api/knowledge/refresh")
    def refresh():
        return refresh_knowledge_base(settings).__dict__

    @app.post("/api/chat")
    def chat(request: ChatRequest):
        return handle_chat(settings, request.message).model_dump()

    @app.get("/api/pending")
    def pending():
        return {"items": list_pending_updates(settings)}

    @app.post("/api/pending/{update_id}/confirm")
    def confirm(update_id: int, confirmed_by: Annotated[str, Body()] = "user"):
        return confirm_update(settings, update_id, confirmed_by=confirmed_by)

    @app.post("/api/export")
    def export(request: ExportRequest):
        output = export_cost_sheet(settings, request.project, request.rows)
        return {"path": str(output)}

    static_dir = Path(__file__).parent / "static"
    if static_dir.exists():
        app.mount("/", StaticFiles(directory=static_dir, html=True), name="static")
    else:
        @app.get("/")
        def index():
            return {"message": "Vision Material Agent"}

    return app


app = create_app()
```

- [ ] **Step 4: Run API tests**

Run:

```powershell
uv --cache-dir .uv-cache run pytest tests/test_web_api.py -q
```

Expected: PASS.

- [ ] **Step 5: Commit**

```powershell
git add src/vision_agent/web_app.py tests/test_web_api.py
git commit -m "feat: expose local agent api"
```

## Task 11: Local Web UI

**Files:**
- Create: `src/vision_agent/static/index.html`
- Create: `src/vision_agent/static/styles.css`
- Create: `src/vision_agent/static/app.js`
- Modify: `tests/test_web_api.py`

- [ ] **Step 1: Add static UI smoke test**

Append to `tests/test_web_api.py`:

```python
def test_static_index_loads(temp_settings):
    app = create_app(temp_settings)
    client = TestClient(app)

    response = client.get("/")

    assert response.status_code == 200
    assert "视觉物料管理" in response.text
```

- [ ] **Step 2: Run smoke test to verify failure**

Run:

```powershell
uv --cache-dir .uv-cache run pytest tests/test_web_api.py::test_static_index_loads -q
```

Expected: FAIL because no static UI exists.

- [ ] **Step 3: Create HTML shell**

Create `src/vision_agent/static/index.html`:

```html
<!doctype html>
<html lang="zh-CN">
  <head>
    <meta charset="utf-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <title>视觉物料管理和成本核算 AI Agent</title>
    <link rel="stylesheet" href="/styles.css" />
  </head>
  <body>
    <main class="app-shell">
      <section class="topbar">
        <div>
          <h1>视觉物料管理</h1>
          <p>查询物料、补全 BOM、确认知识、导出成本核算清单</p>
        </div>
        <button id="refreshBtn" type="button">刷新知识库</button>
      </section>

      <section class="workspace">
        <section class="panel chat-panel">
          <div id="messages" class="messages"></div>
          <form id="chatForm" class="chat-form">
            <textarea id="messageInput" rows="3" placeholder="输入查询、BOM 草稿或物料知识补充"></textarea>
            <button type="submit">发送</button>
          </form>
        </section>

        <section class="panel">
          <div class="panel-title">成本清单预览</div>
          <div class="table-wrap">
            <table id="previewTable">
              <thead>
                <tr>
                  <th>序号</th><th>物资名称</th><th>品牌</th><th>规格型号</th><th>数量</th>
                  <th>单价</th><th>成本总价</th><th>物料来源</th><th>货期时间</th><th>物料号</th><th>备注</th>
                </tr>
              </thead>
              <tbody></tbody>
            </table>
          </div>
          <button id="exportBtn" type="button">导出 Excel</button>
        </section>

        <section class="panel">
          <div class="panel-title">待确认知识</div>
          <div id="pendingList" class="pending-list"></div>
        </section>
      </section>
    </main>
    <script src="/app.js"></script>
  </body>
</html>
```

- [ ] **Step 4: Create CSS**

Create `src/vision_agent/static/styles.css`:

```css
:root {
  color: #172026;
  background: #f5f7f8;
  font-family: "Microsoft YaHei", "Segoe UI", sans-serif;
}

body {
  margin: 0;
}

.app-shell {
  min-height: 100vh;
}

.topbar {
  align-items: center;
  background: #ffffff;
  border-bottom: 1px solid #d9e0e4;
  display: flex;
  justify-content: space-between;
  padding: 16px 24px;
}

h1 {
  font-size: 22px;
  margin: 0 0 4px;
}

p {
  color: #5b6870;
  margin: 0;
}

button {
  background: #176f75;
  border: 0;
  border-radius: 6px;
  color: white;
  cursor: pointer;
  font-weight: 600;
  padding: 9px 14px;
}

.workspace {
  display: grid;
  gap: 16px;
  grid-template-columns: minmax(320px, 0.9fr) minmax(420px, 1.4fr);
  padding: 16px;
}

.panel {
  background: #ffffff;
  border: 1px solid #d9e0e4;
  border-radius: 8px;
  min-width: 0;
  padding: 14px;
}

.chat-panel {
  display: flex;
  flex-direction: column;
  min-height: 520px;
}

.messages {
  flex: 1;
  overflow: auto;
}

.message {
  border-bottom: 1px solid #edf1f3;
  padding: 10px 0;
  white-space: pre-wrap;
}

.chat-form {
  display: grid;
  gap: 8px;
}

textarea {
  border: 1px solid #c9d3d8;
  border-radius: 6px;
  box-sizing: border-box;
  font: inherit;
  resize: vertical;
  width: 100%;
}

.panel-title {
  font-size: 16px;
  font-weight: 700;
  margin-bottom: 10px;
}

.table-wrap {
  overflow: auto;
}

table {
  border-collapse: collapse;
  font-size: 13px;
  min-width: 980px;
  width: 100%;
}

th,
td {
  border: 1px solid #d9e0e4;
  padding: 7px 8px;
  text-align: left;
}

th {
  background: #eef4f4;
}

.pending-list {
  display: grid;
  gap: 8px;
}

.pending-item {
  border: 1px solid #d9e0e4;
  border-radius: 6px;
  padding: 10px;
}

@media (max-width: 900px) {
  .workspace {
    grid-template-columns: 1fr;
  }
}
```

- [ ] **Step 5: Create browser JavaScript**

Create `src/vision_agent/static/app.js`:

```javascript
let previewRows = [];

const messages = document.querySelector("#messages");
const form = document.querySelector("#chatForm");
const input = document.querySelector("#messageInput");
const tableBody = document.querySelector("#previewTable tbody");
const refreshBtn = document.querySelector("#refreshBtn");
const exportBtn = document.querySelector("#exportBtn");
const pendingList = document.querySelector("#pendingList");

function addMessage(role, text) {
  const node = document.createElement("div");
  node.className = "message";
  node.textContent = `${role}: ${text}`;
  messages.appendChild(node);
  messages.scrollTop = messages.scrollHeight;
}

function renderPreview(rows) {
  previewRows = rows || [];
  tableBody.innerHTML = "";
  for (const row of previewRows) {
    const tr = document.createElement("tr");
    const cells = [
      row.seq,
      row.material_name,
      row.brand,
      row.model,
      row.quantity,
      row.unit_price,
      row.cost_total,
      row.material_source,
      row.lead_time,
      row.material_code,
      row.note
    ];
    for (const cell of cells) {
      const td = document.createElement("td");
      td.textContent = cell ?? "";
      tr.appendChild(td);
    }
    tableBody.appendChild(tr);
  }
}

async function loadPending() {
  const res = await fetch("/api/pending");
  const data = await res.json();
  pendingList.innerHTML = "";
  for (const item of data.items || []) {
    const node = document.createElement("div");
    node.className = "pending-item";
    node.textContent = JSON.stringify(item.payload, null, 2);
    const button = document.createElement("button");
    button.type = "button";
    button.textContent = "确认写入";
    button.addEventListener("click", async () => {
      await fetch(`/api/pending/${item.id}/confirm`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify("user")
      });
      await loadPending();
    });
    node.appendChild(button);
    pendingList.appendChild(node);
  }
}

form.addEventListener("submit", async (event) => {
  event.preventDefault();
  const message = input.value.trim();
  if (!message) return;
  addMessage("用户", message);
  input.value = "";
  const res = await fetch("/api/chat", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ message })
  });
  const data = await res.json();
  addMessage("Agent", data.answer);
  if (data.preview_rows?.length) renderPreview(data.preview_rows);
  await loadPending();
});

refreshBtn.addEventListener("click", async () => {
  const res = await fetch("/api/knowledge/refresh", { method: "POST" });
  const data = await res.json();
  addMessage("系统", `导入 ${data.imported_files} 个文件，跳过 ${data.skipped_files} 个文件，失败 ${data.failed_files} 个文件。`);
});

exportBtn.addEventListener("click", async () => {
  if (!previewRows.length) {
    addMessage("系统", "当前没有可导出的预览表。");
    return;
  }
  const res = await fetch("/api/export", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      project: { customer_name: "客户", project_name: "项目", project_type: "视觉系统集成" },
      rows: previewRows
    })
  });
  const data = await res.json();
  addMessage("系统", `已导出：${data.path}`);
});

loadPending();
```

- [ ] **Step 6: Run UI smoke test**

Run:

```powershell
uv --cache-dir .uv-cache run pytest tests/test_web_api.py::test_static_index_loads -q
```

Expected: PASS.

- [ ] **Step 7: Commit**

```powershell
git add src/vision_agent/static tests/test_web_api.py
git commit -m "feat: add local web ui"
```

## Task 12: LLM Adapter Interface

**Files:**
- Create: `src/vision_agent/llm/__init__.py`
- Create: `src/vision_agent/llm/base.py`
- Create: `src/vision_agent/llm/rule_based.py`
- Create: `src/vision_agent/llm/openai_compatible.py`
- Test: `tests/test_agent_service.py`

- [ ] **Step 1: Add LLM adapter smoke test**

Append to `tests/test_agent_service.py`:

```python
from vision_agent.llm.rule_based import RuleBasedLLM


def test_rule_based_llm_returns_structured_response():
    llm = RuleBasedLLM()

    result = llm.complete("查一下相机价格")

    assert result.text
    assert result.metadata["provider"] == "rule_based"
```

- [ ] **Step 2: Run test to verify failure**

Run:

```powershell
uv --cache-dir .uv-cache run pytest tests/test_agent_service.py::test_rule_based_llm_returns_structured_response -q
```

Expected: FAIL with `ModuleNotFoundError` for `vision_agent.llm.rule_based`.

- [ ] **Step 3: Implement LLM base and rule-based adapter**

Create `src/vision_agent/llm/__init__.py`:

```python
"""Replaceable language model adapters."""
```

Create `src/vision_agent/llm/base.py`:

```python
from dataclasses import dataclass, field
from typing import Protocol


@dataclass(frozen=True)
class LLMResult:
    text: str
    metadata: dict = field(default_factory=dict)


class LLMClient(Protocol):
    def complete(self, prompt: str) -> LLMResult:
        raise NotImplementedError
```

Create `src/vision_agent/llm/rule_based.py`:

```python
from vision_agent.llm.base import LLMResult


class RuleBasedLLM:
    def complete(self, prompt: str) -> LLMResult:
        text = "我会优先使用本地知识库中的可追溯数据回答，并把缺失字段留空或标记待确认。"
        return LLMResult(text=text, metadata={"provider": "rule_based", "prompt_length": len(prompt)})
```

- [ ] **Step 4: Implement OpenAI-compatible adapter**

Create `src/vision_agent/llm/openai_compatible.py`:

```python
import httpx

from vision_agent.config import Settings
from vision_agent.llm.base import LLMResult


class OpenAICompatibleLLM:
    def __init__(self, settings: Settings):
        self.settings = settings

    def complete(self, prompt: str) -> LLMResult:
        if not self.settings.llm_base_url or not self.settings.llm_api_key or not self.settings.llm_model:
            raise ValueError("LLM base URL, API key, and model are required for openai_compatible provider")
        response = httpx.post(
            f"{self.settings.llm_base_url.rstrip('/')}/chat/completions",
            headers={"Authorization": f"Bearer {self.settings.llm_api_key}"},
            json={
                "model": self.settings.llm_model,
                "messages": [{"role": "user", "content": prompt}],
                "temperature": 0.1,
            },
            timeout=30,
        )
        response.raise_for_status()
        data = response.json()
        text = data["choices"][0]["message"]["content"]
        return LLMResult(text=text, metadata={"provider": "openai_compatible"})
```

- [ ] **Step 5: Run LLM tests**

Run:

```powershell
uv --cache-dir .uv-cache run pytest tests/test_agent_service.py::test_rule_based_llm_returns_structured_response -q
```

Expected: PASS.

- [ ] **Step 6: Commit**

```powershell
git add src/vision_agent/llm tests/test_agent_service.py
git commit -m "feat: add replaceable llm adapter"
```

## Task 13: End-To-End Verification With Current Workspace Data

**Files:**
- Modify: `README.md`

- [ ] **Step 1: Run all automated tests**

Run:

```powershell
uv --cache-dir .uv-cache run pytest
```

Expected: PASS for all test files.

- [ ] **Step 2: Refresh the real knowledge base**

Run:

```powershell
uv --cache-dir .uv-cache run python -c "from vision_agent.config import get_settings; from vision_agent.db import init_db; from vision_agent.ingest.importer import refresh_knowledge_base; s=get_settings(); init_db(s); print(refresh_knowledge_base(s))"
```

Expected: imports `.xlsx` files from `Pool` and `Resources`, records `.xls` files as unsupported, and exits with code `0`.

- [ ] **Step 3: Start the local web server**

Run:

```powershell
uv --cache-dir .uv-cache run uvicorn vision_agent.web_app:create_app --factory --host 127.0.0.1 --port 8000
```

Expected: Uvicorn reports it is running at `http://127.0.0.1:8000`.

- [ ] **Step 4: Manually test core flows in the browser**

Open:

```text
http://127.0.0.1:8000
```

Test messages:

```text
查一下 PR16KCXP10-200KM
补全BOM：16K线扫相机, 埃科, PR16KCXP10-200KM, 5, 18200
```

Expected:

- First message returns historical BOM rows if indexed.
- Second message fills the preview table.
- Export button creates an `.xlsx` file in `Exports`.

- [ ] **Step 5: Document the run commands**

Append to `README.md`:

```markdown
## 本地运行

```powershell
uv --cache-dir .uv-cache sync --dev
uv --cache-dir .uv-cache run pytest
uv --cache-dir .uv-cache run python -c "from vision_agent.config import get_settings; from vision_agent.db import init_db; from vision_agent.ingest.importer import refresh_knowledge_base; s=get_settings(); init_db(s); print(refresh_knowledge_base(s))"
uv --cache-dir .uv-cache run uvicorn vision_agent.web_app:create_app --factory --host 127.0.0.1 --port 8000
```

浏览器访问 `http://127.0.0.1:8000`。
```

- [ ] **Step 6: Commit**

```powershell
git add README.md
git commit -m "docs: add local run instructions"
```

## Plan Self-Review

Spec coverage:

- Excel source folders and refresh flow: Tasks 3, 4, 5, 13.
- SQLite schema and traceable source fields: Task 2.
- BOM query and completion: Tasks 6, 7.
- Standard Excel export with added columns: Task 9.
- Local web chat entry: Tasks 10, 11.
- Pending chat knowledge confirmation and version history: Task 8.
- Replaceable LLM interface: Task 12.
- `.xls` behavior as recorded unsupported input: Task 4.
- End-to-end verification on current workspace: Task 13.

Known first-pass limits captured by the design:

- Supplier URL/manual parsing is represented by the knowledge tables and confirmation flow. Actual PDF/URL text extraction is a follow-up feature after the core Agent is running.
- DingTalk bot is not included in this MVP plan; the FastAPI service is structured so that a bot adapter can call the same endpoints.
- SAP direct connection is not included; SAP matching uses Excel files in `Pool`.

Placeholder scan result:

- No placeholder markers or undefined task references remain in the plan.

Type consistency result:

- `Settings`, `ChatResponse`, `ImportResult`, and row dictionaries use the same field names across tests and implementation snippets.
