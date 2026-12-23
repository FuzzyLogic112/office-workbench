# OfficeWorkbench Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build OfficeWorkbench (`office-workbench`), a 100% local, offline, non-AI Office automation suite (Word, PPT, Excel) featuring a shared Python core, a zero-CDN local Web workbench, a matching Click CLI, and declarative multi-step YAML/JSON workflow pipelines.

**Architecture:** All document logic lives in a stateless Python core (`src/office_workbench/core/`) decoupled from FastAPI and Click, reading user inputs strictly read-only and writing every run to an isolated `runs/<run_id>/` sandbox with a `run_report.json` audit log. Twelve whitelisted actions expose unified Pydantic parameter models and UI schemas consumed identically by the Excel/Template/Docs modules, the declarative Pipeline engine, the Click CLI, and a zero-build Vanilla JS frontend served by FastAPI.

**Tech Stack:** Python 3.11+ (verified 3.13), `openpyxl`, `pandas`, `python-docx`, `docxtpl`, `python-pptx`, `matplotlib`, `pypdfium2`, `Pillow`, `pypdf`, `fastapi`, `uvicorn`, `click`, `pydantic`, `pyyaml`, optional local LibreOffice (`soffice --headless`), `pytest` + `httpx`.

**Spec:** `docs/superpowers/specs/2026-12-23-office-workbench-design.md`

## Global Constraints

- Zero AI / LLM / OCR / cloud API calls anywhere in backend, frontend, or dependencies.
- Never modify, overwrite, or delete original user input files; every task writes exclusively to `runs/<YYYYMMDD_HHMMSS>_<shortid>/outputs/` and records `run_report.json`.
- Zero external CDN links and zero Node build chain in Web UI; all HTML/CSS/JS/SVG assets are self-hosted in `src/office_workbench/web/static/`.
- Permissive/compatible open-source stack only: use `pypdfium2` (Apache-2.0/BSD-3) for PDF rendering; do NOT import AGPL `PyMuPDF`/`fitz`; use `docxtpl` strictly via unmodified `import`.
- Core modules (`src/office_workbench/core/`) must NEVER import `fastapi` or `click`.
- Web mode binds `127.0.0.1` by default, enforces extension whitelist (`.xlsx/.docx/.pptx/.doc/.xls/.ppt/.png/.jpg/.jpeg/.zip/.yaml/.json`), sanitizes filenames, blocks path traversal / Zip Slip, and restricts image resolution strictly to run-sandbox uploaded assets.
- Batch actions tolerate single-file corruption (`FileResult(status="failed")`) and surface `partial_success` instead of crashing the entire batch.
- All user-visible labels, errors, sample data, and default sheet names are clear Chinese.

## Review Focus

1. **Dirty real-world Excel inputs** (`header_row > 1`, duplicate column names like two `备注`, trailing blank rows, duplicate keys in `diff`): disambiguate duplicate columns (`备注_2`) with a warning, drop blank rows, and fail `diff` explicitly listing duplicate keys — pinned in Task 2.
2. **XML Run splitting in Word & PPT** (`{{部门}}` split across multiple `<w:r>`/`<a:r>` runs, plus headers/footers, nested tables, grouped shapes, speaker notes): match full paragraph text, inject replacement into the start run preserving styling, and clear remaining slices cleanly — pinned in Tasks 4, 5, and 6.
3. **Host path & Zip-Slip escape via Excel image cells or asset ZIPs**: reject `../`, drive letters, absolute paths in Web sandbox mode and unsafe zip entries without leaking files or crashing valid rows — pinned in Tasks 1, 4, and 5.
4. **Windows LibreOffice lock contention & missing LibreOffice environments**: always pass isolated `-env:UserInstallation=file:///...` under an app lock; when LibreOffice is missing, degrade gracefully (`libreoffice_available=False`) and skip pipeline steps marked `optional_if_no_libreoffice: true` — pinned in Tasks 3 and 7.
5. **Corrupted file mixed into a batch & CJK typography/filenames**: Windows illegal characters (`\ / : * ? " < > |`) sanitized deterministically with collision numbering, corrupted files isolated to `FileResult(status="failed")` (`partial_success`), and CJK matplotlib charts render with a detected CJK font — pinned in Tasks 1, 2, 5, and 6.

---

### Task 1: Project Scaffolding, Pydantic Models, Config, Sandbox & CJK Fonts

**Files:**
- Create: `pyproject.toml`
- Create: `.gitignore`
- Create: `src/office_workbench/__init__.py`
- Create: `src/office_workbench/config.py`
- Create: `src/office_workbench/models/__init__.py`
- Create: `src/office_workbench/models/common.py`
- Create: `src/office_workbench/models/excel.py`
- Create: `src/office_workbench/models/template.py`
- Create: `src/office_workbench/models/docs.py`
- Create: `src/office_workbench/models/pipeline.py`
- Create: `src/office_workbench/core/__init__.py`
- Create: `src/office_workbench/core/sandbox.py`
- Create: `src/office_workbench/core/fonts.py`
- Test: `tests/test_sandbox_and_models.py`

**Interfaces:**
- Consumes: none (foundation task)
- Produces:
  - `AppConfig` (`runs_dir`, `recipes_dir`, `user_recipes_dir`, `max_upload_bytes`, `max_zip_files`, `soffice_path`) & `get_config() -> AppConfig`
  - `RunReport`, `FileResult`, `WarningItem`, `PreflightResult`, `PptTargetInventory` in `models/common.py`
  - Parameter models: `ExcelMergeParams`, `ExcelSplitParams`, `ExcelCleanParams`, `ExcelDiffParams`, `ExcelAggregateParams`, `AggregationSpec` in `models/excel.py`
  - `WordRenderParams`, `PptRenderParams`, `TableBinding`, `ChartBinding`, `ImageColumnSpec` in `models/template.py`
  - `WordExtractTablesParams`, `ReplaceRule`, `BatchReplaceParams`, `MergeWordParams`, `MergePptParams`, `ConvertParams` in `models/docs.py`
  - `RecipeSpec`, `RecipeInputSpec`, `RecipeStepSpec`, `PipelineRunRequest` in `models/pipeline.py`
  - `RunSandbox`: `create(base_dir, action, run_id=None)`, `sanitize_filename(name, default="unnamed") -> str`, `unique_output_path(filename, subdir="") -> Path`, `stage_upload(filename, data) -> Path`, `extract_assets_zip(zip_path) -> list[Path]`, `resolve_asset_image(cell_value, assets_dir=None, allow_local_image_paths=False) -> Path | None`, `create_zip_bundle(files, zip_name="outputs.zip") -> Path`, `save_report(report) -> Path`
  - `detect_cjk_font() -> str | None`, `configure_matplotlib_cjk() -> str | None` in `core/fonts.py`

- [ ] **Step 1: Initialize git repo and create `pyproject.toml`, `.gitignore`, and package skeleton**

Initialize `git init` in `d:\Downloads\Antigravity--project\office-workbench`, write `pyproject.toml` with setuptools src-layout (`office_workbench`), runtime dependencies from spec Section 3 (excluding `PyMuPDF`), `[project.scripts] officewb = "office_workbench.cli.main:cli"`, and `.gitignore` ignoring `runs/`, `user_recipes/`, `__pycache__/`, `.pytest_cache/`, `*.egg-info/`, `demo_data/`. Install editable (`pip install -e . --no-build-isolation --no-deps`).

- [ ] **Step 2: Write the failing tests in `tests/test_sandbox_and_models.py`**

```python
def test_sanitize_filename_strips_illegal_chars_and_traversal():
    assert RunSandbox.sanitize_filename('../../销售:2026/12*汇报?.xlsx') == '销售_2026_12_汇报_.xlsx'
    assert RunSandbox.sanitize_filename('   ') == 'unnamed'

def test_unique_output_path_avoids_collision(tmp_path):
    sb = RunSandbox.create(tmp_path, 'test.action')
    p1 = sb.unique_output_path('报告.docx')
    p1.write_bytes(b'a')
    p2 = sb.unique_output_path('报告.docx')
    assert p1.name == '报告.docx'
    assert p2.name == '报告_2.docx'

def test_extract_assets_zip_blocks_zip_slip(tmp_path):
    # create a zip containing '../escape.png' and 'nested/ok.png'
    # assert unsafe entry raises ValueError or is rejected & never written outside assets_dir
    ...

def test_resolve_asset_image_blocks_host_path_in_sandbox_mode(tmp_path):
    sb = RunSandbox.create(tmp_path, 'template.render_word')
    host_img = tmp_path / 'secret.png'
    host_img.write_bytes(b'\x89PNG')
    assert sb.resolve_asset_image(str(host_img), allow_local_image_paths=False) is None
    staged = sb.assets_dir / 'photo.png'
    staged.write_bytes(b'\x89PNG')
    assert sb.resolve_asset_image('photo.png', allow_local_image_paths=False) == staged
    assert sb.resolve_asset_image('../secret.png', allow_local_image_paths=False) is None

def test_detect_cjk_font_returns_usable_font_on_windows():
    font = configure_matplotlib_cjk()
    assert font is None or isinstance(font, str)
```

- [ ] **Step 3: Run tests to verify they fail**

Run: `pytest tests/test_sandbox_and_models.py -v`
Expected: FAIL (`ModuleNotFoundError` / `ImportError`).

- [ ] **Step 4: Implement `config.py`, all `models/*.py`, `core/sandbox.py`, and `core/fonts.py`**

Implement `ALLOWED_EXTENSIONS = {'.xlsx', '.docx', '.pptx', '.doc', '.xls', '.ppt', '.png', '.jpg', '.jpeg', '.zip', '.yaml', '.json'}`, strict Zip Slip check (`(assets_dir / basename).resolve().is_relative_to(assets_dir.resolve())`, reject `..` / absolute paths inside zip, enforce `max_zip_files=500` & unpacked size limit), `RunReport` JSON persistence, and `matplotlib.font_manager` CJK probe preferring `Microsoft YaHei`, `SimHei`, `SimSun`, `Noto Sans CJK SC`, `PingFang SC`.

- [ ] **Step 5: Run tests to verify pass and commit**

Run: `pytest tests/test_sandbox_and_models.py -v`
Expected: PASS (all tests green).

```bash
git add pyproject.toml .gitignore docs/ src/office_workbench/ tests/test_sandbox_and_models.py
git commit -m "feat: scaffold project, Pydantic models, run sandbox, and CJK font loader"
```

---

### Task 2: Excel Batch Engine (`excel_ops.py`)

**Files:**
- Create: `src/office_workbench/core/excel_ops.py`
- Test: `tests/test_excel_ops.py`

**Interfaces:**
- Consumes: `RunSandbox`, `RunReport`, `FileResult`, `WarningItem`, `Excel*Params` (Task 1)
- Produces:
  - `merge_excels(files: list[Path], params: ExcelMergeParams, sandbox: RunSandbox) -> RunReport`
  - `split_excel(file: Path, params: ExcelSplitParams, sandbox: RunSandbox) -> RunReport`
  - `clean_excel(file: Path, params: ExcelCleanParams, sandbox: RunSandbox) -> RunReport`
  - `diff_excels(old_file: Path, new_file: Path, params: ExcelDiffParams, sandbox: RunSandbox) -> RunReport`
  - `aggregate_excel(file: Path, params: ExcelAggregateParams, sandbox: RunSandbox) -> RunReport`
  - `preview_excel(file: Path, sheet_name: str | None = None, max_rows: int = 5) -> dict`

- [ ] **Step 1: Write failing tests in `tests/test_excel_ops.py`**

Cover:
- `test_merge_excels_union_disambiguates_duplicate_columns_and_skips_corrupt_file`: merges 2 valid workbooks (one with `header_row=2` and duplicate `备注` columns, plus trailing blank row) + 1 corrupted `.xlsx` -> `report.status == "partial_success"`, output has `备注`, `备注_2`, `_来源文件`, `_来源工作表`, warning recorded for duplicate column & failed file.
- `test_split_excel_preserves_header_style_and_sanitizes_filenames`: splits by `部门` containing `研发/一组`, `财务*部`, and empty cell -> produces `研发_一组.xlsx`, `财务_部.xlsx`, `未分类.xlsx`, `split_summary.xlsx`, `all_split.zip`; verifies header fill/font preserved from source sheet.
- `test_clean_excel_keeps_or_drops_invalid_rows_and_reports_anomalies`: tests whitespace trim, dedup, `¥1,200.50` numeric parse, date format `%Y-%m-%d`, unparseable date `"无效日期"`, missing required field -> asserts `drop_invalid_rows=False` keeps row with raw `"无效日期"` AND writes `校验异常行` with `metrics["anomaly_count"] > 0`; `drop_invalid_rows=True` removes invalid row from `清洗后数据`.
- `test_diff_excels_highlights_changes_and_rejects_duplicate_keys`: tests added/modified/deleted rows + float tolerance `1e-9` -> verifies 4 sheets (`汇总统计`, `全量对比视图`, `字段变更明细`, `仅新增与删除`) and `旧值 → 新值` text; separately verifies duplicate key in `old.xlsx` returns `status == "failed"` with duplicate key values listed.
- `test_aggregate_excel_groups_with_total_row_and_chart`: groups by `部门`, computes `sum` + `mean`, asserts `总计` row values and `len(ws._charts) == 1` when `add_bar_chart=True`.

- [ ] **Step 2: Run tests to verify failure**

Run: `pytest tests/test_excel_ops.py -v`
Expected: FAIL (`ModuleNotFoundError`).

- [ ] **Step 3: Implement `src/office_workbench/core/excel_ops.py`**

Implement shared openpyxl styling helpers (auto CJK column width `cn*2 + ascii`, freeze panes `A2`, header fill `#E8EEF5`, diff fills green `#E2F0D9` / yellow `#FFF2CC` / red `#FCE4D6`) and all 5 actions + `preview_excel`. Never mutate input files; save `run_report.json` via `sandbox.save_report`.

- [ ] **Step 4: Run tests to verify pass and commit**

Run: `pytest tests/test_excel_ops.py -v`
Expected: PASS.

```bash
git add src/office_workbench/core/excel_ops.py tests/test_excel_ops.py
git commit -m "feat: implement Excel batch engine (merge, split, clean, diff, aggregate)"
```

---

### Task 3: Offline Converter & PDF/Image Renderer (`converter.py`)

**Files:**
- Create: `src/office_workbench/core/converter.py`
- Test: `tests/test_converter.py`

**Interfaces:**
- Consumes: `AppConfig`, `RunSandbox`, `RunReport`, `ConvertParams` (Task 1)
- Produces:
  - `detect_libreoffice(configured_path: str | None = None) -> Path | None`
  - `get_capabilities(config: AppConfig | None = None) -> dict` (`libreoffice_available`, `libreoffice_path`, `cjk_font`, `supported_formats`)
  - `convert_to_pdf_via_libreoffice(src: Path, out_dir: Path, soffice_path: Path | None = None) -> Path`
  - `render_pdf_to_pngs(pdf_path: Path, out_dir: Path, dpi: int = 200, stitch_long_image: bool = False) -> list[Path]`
  - `convert_documents(files: list[Path], params: ConvertParams, sandbox: RunSandbox, soffice_override: Path | None = None) -> RunReport`

- [ ] **Step 1: Write failing tests in `tests/test_converter.py`**

Cover:
- `test_libreoffice_command_uses_isolated_user_profile` (monkeypatch `subprocess.run` and verify `-env:UserInstallation=file:///` + `--headless` + `--convert-to` are passed).
- `test_convert_gracefully_fails_when_libreoffice_missing` (monkeypatch `detect_libreoffice` -> `None`, verify `docx -> pdf` returns `report.status == "failed"` with clear Chinese LibreOffice installation guidance without unhandled exception).
- `test_real_docx_to_pdf_and_png_and_long_image` (if local LibreOffice present: creates a 2-page `.docx`, converts to `.pdf`, renders 2 `.png` files via `pypdfium2`, stitches `long_image.png` via `Pillow`, verifies PDF page count via `pypdf` and PNG dimensions > 0).

- [ ] **Step 2: Run tests to verify failure**

Run: `pytest tests/test_converter.py -v`
Expected: FAIL.

- [ ] **Step 3: Implement `src/office_workbench/core/converter.py`**

Use a module-level `threading.Lock()` around `soffice` subprocess invocations with a per-call `tempfile.TemporaryDirectory()` passed via `-env:UserInstallation=file:///<posix_path>` (handling Windows drive paths `file:///C:/...` correctly) and a 120s timeout. Use `pypdfium2.PdfDocument` at `scale = dpi / 72` to render PNGs and `PIL.Image` to stitch vertical long images.

- [ ] **Step 4: Run tests to verify pass and commit**

Run: `pytest tests/test_converter.py -v`
Expected: PASS.

```bash
git add src/office_workbench/core/converter.py tests/test_converter.py
git commit -m "feat: add isolated LibreOffice converter and pypdfium2 PNG/long-image renderer"
```

---

### Task 4: Word Template Engine (`word_template.py`)

**Files:**
- Create: `src/office_workbench/core/word_template.py`
- Test: `tests/test_word_template.py`

**Interfaces:**
- Consumes: `RunSandbox`, `RunReport`, `PreflightResult`, `WordRenderParams` (Task 1); `convert_to_pdf_via_libreoffice` (Task 3)
- Produces:
  - `inspect_word_template(template_path: Path, excel_path: Path, sheet_name: str | None = None, column_mapping: dict[str, str] | None = None, filename_pattern: str = "{_row_index}") -> PreflightResult`
  - `render_word_batch(template_path: Path, excel_path: Path, params: WordRenderParams, sandbox: RunSandbox, assets_dir: Path | None = None, allow_local_image_paths: bool = False) -> RunReport`

- [ ] **Step 1: Write failing tests in `tests/test_word_template.py`**

Cover:
- `test_inspect_word_template_reports_matched_missing_and_empty_cells`: template with `{{姓名}}`, `{{部门}}`, `{{缺失字段}}` in body + header -> verifies `matched_vars`, `missing_vars == ["缺失字段"]`, `empty_cell_warnings`, and `estimated_outputs`.
- `test_render_word_per_row_with_mapping_and_sandboxed_image`: renders 2 rows using `filename_pattern="{部门}_{姓名}_通知"`, embeds staged sandbox PNG via `image_columns`, rejects a host-disk path in row 2 with a warning while still generating the `.docx`, verifies generated `.docx` text & embedded inline shapes.
- `test_render_word_grouped_mode_renders_table_loop_and_summary`: renders `mode="grouped"` with `group_column="部门"` (and `_all_`), verifies `{%tr for r in rows %}` populates rows and `summary` values in output `.docx`.

- [ ] **Step 2: Run tests to verify failure**

Run: `pytest tests/test_word_template.py -v`
Expected: FAIL.

- [ ] **Step 3: Implement `src/office_workbench/core/word_template.py`**

Use `docxtpl.DocxTemplate` (`get_undeclared_template_variables()` for inspect; `InlineImage` with `Mm(width_mm)` for image columns resolved strictly through `sandbox.resolve_asset_image`). Apply `empty_value_fallback`, optional numeric/date formatting, `extra_context`, optional `export_pdf` (degrading to warning if LibreOffice unavailable) and `bundle_zip`.

- [ ] **Step 4: Run tests to verify pass and commit**

Run: `pytest tests/test_word_template.py -v`
Expected: PASS.

```bash
git add src/office_workbench/core/word_template.py tests/test_word_template.py
git commit -m "feat: implement Word template preflight and batch per-row/grouped generator"
```

---

### Task 5: PPT Template & Dashboard Refresh Engine (`ppt_template.py`)

**Files:**
- Create: `src/office_workbench/core/ppt_template.py`
- Test: `tests/test_ppt_template.py`

**Interfaces:**
- Consumes: `RunSandbox`, `RunReport`, `PreflightResult`, `PptRenderParams`, `TableBinding`, `ChartBinding` (Task 1); `configure_matplotlib_cjk` (Task 1); `convert_to_pdf_via_libreoffice`, `render_pdf_to_pngs` (Task 3)
- Produces:
  - `replace_runs_preserve_style(runs: list, pattern_or_replacements: list[tuple[re.Pattern, Callable]]) -> int` (reusable cross-run helper for PPT & Word)
  - `inspect_ppt_template(template_path: Path, excel_path: Path, sheet_name: str | None = None, column_mapping: dict[str, str] | None = None) -> PreflightResult`
  - `render_ppt_batch(template_path: Path, excel_path: Path, params: PptRenderParams, sandbox: RunSandbox, assets_dir: Path | None = None, allow_local_image_paths: bool = False) -> RunReport`

- [ ] **Step 1: Write failing tests in `tests/test_ppt_template.py`**

Cover:
- `test_split_run_replacement_preserves_font_size_color_and_bold`: builds a `.pptx` where `{{姓名}}` is deliberately split across 3 runs (`{{`, `姓名`, `}}`) with bold 24pt `#1F4E79` on run 0 -> after render, text equals `"张三"` AND run 0 keeps bold/24pt/`#1F4E79` with zero stray braces.
- `test_inspect_ppt_detects_vars_img_chart_native_table_and_native_chart`: verifies `PreflightResult` lists `{{指标}}`, `{{img:照片}}`, `{{chart:dept_sales}}`, native table inventory, and native chart inventory.
- `test_render_ppt_per_row_slides_clones_template_and_fits_images_aspect_ratio`: generates 3-slide single `.pptx` from 3 Excel rows with `{{img:徽章}}` (non-square PNG inside square box) -> asserts 3 slides, replaced text on every slide, image width/height preserves original aspect ratio within placeholder bounds, host-disk image path rejected in sandbox mode.
- `test_render_ppt_dashboard_refresh_updates_scalars_table_native_and_placeholder_charts`: tests `mode="dashboard_refresh"` with `extra_context`, `KPI` sheet, `table_bindings` (`include_header=False` preserving row 0 header text & fill, adding rows when data exceeds template rows), `native_chart` `replace_data`, and `placeholder_chart` (`chart_type="bar"` with Chinese labels) -> verifies updated text, table cell values, chart XML categories/values, and inserted chart picture.

- [ ] **Step 2: Run tests to verify failure**

Run: `pytest tests/test_ppt_template.py -v`
Expected: FAIL.

- [ ] **Step 3: Implement `src/office_workbench/core/ppt_template.py`**

Implement:
- Cross-run range mapper (`replace_runs_preserve_style`): builds character-offset map `[(run_idx, start, end)]`, iterates regex matches right-to-left (or builds span edits) so indices never shift, places replacement text at the start run slice and clears spanned tail slices.
- Slide cloning (`_clone_slide_within_prs`) duplicating non-placeholder/all shapes XML and copying image relationships (`rId` remapping).
- Aspect-ratio contain image insertion (`_replace_shape_with_fitted_image`) computing `scale = min(box_w / img_w, box_h / img_h)`, centering inside `(left, top, width, height)`, then removing the placeholder XML element.
- Dashboard scalar resolution in exact spec Section 5.2.3 priority order, `table_bindings` XML row cloning (`copy.deepcopy(last_tr)`), `CategoryChartData` native chart refresh, and 300 DPI `matplotlib` CJK chart rendering (`bar`/`line`/`pie`).

- [ ] **Step 4: Run tests to verify pass and commit**

Run: `pytest tests/test_ppt_template.py -v`
Expected: PASS.

```bash
git add src/office_workbench/core/ppt_template.py tests/test_ppt_template.py
git commit -m "feat: implement PPT template engine, cross-run replacement, and dashboard refresh"
```

---

### Task 6: Word & PPT Batch Toolbox (`doc_tools.py`)

**Files:**
- Create: `src/office_workbench/core/doc_tools.py`
- Test: `tests/test_doc_tools.py`

**Interfaces:**
- Consumes: `RunSandbox`, `RunReport`, `FileResult`, `WordExtractTablesParams`, `BatchReplaceParams`, `MergeWordParams`, `MergePptParams` (Task 1); cross-run helper (Task 5)
- Produces:
  - `extract_word_tables(files: list[Path], params: WordExtractTablesParams, sandbox: RunSandbox) -> RunReport`
  - `batch_replace_docs(files: list[Path], params: BatchReplaceParams, sandbox: RunSandbox) -> RunReport`
  - `merge_word_docs(files: list[Path], params: MergeWordParams, sandbox: RunSandbox) -> RunReport`
  - `merge_ppt_decks(files: list[Path], params: MergePptParams, sandbox: RunSandbox) -> RunReport`

- [ ] **Step 1: Write failing tests in `tests/test_doc_tools.py`**

Cover:
- `test_extract_word_tables_kv_form_and_missing_required_fields`: 2 Word registration forms (one missing `联系电话`) + 1 corrupted `.docx` -> outputs Excel with `汇总数据` (2 rows + `_来源文件`) and `缺漏汇总` listing the missing field; `report.status == "partial_success"`.
- `test_extract_word_tables_row_table_mode`: extracts multi-row tables from 2 `.docx` files into unified Excel table with `_来源文件`.
- `test_batch_replace_docs_dry_run_and_apply_word_header_table_and_ppt_notes`: verifies `dry_run=True` writes zero modified docs while returning exact hit counts + snippets across Word body/table/header/footer (including split runs) and PPT textbox/table/notes; `dry_run=False` applies regex + exact rules preserving styles.
- `test_merge_word_docs_preserves_paragraphs_tables_images_with_page_break`: merges 2 `.docx` files (with table and inline image) and verifies merged doc contains both texts, table cells, and image blip.
- `test_merge_ppt_decks_merges_slides_and_warns_on_aspect_mismatch`: merges a 16:9 deck and a 4:3 deck -> verifies total slide count equals sum AND warning recorded for aspect ratio mismatch.

- [ ] **Step 2: Run tests to verify failure**

Run: `pytest tests/test_doc_tools.py -v`
Expected: FAIL.

- [ ] **Step 3: Implement `src/office_workbench/core/doc_tools.py`**

Implement all 4 actions cleanly, reusing the cross-run style-preserving replacement logic across Word body/nested tables/section headers & footers and PPT shapes/grouped shapes/tables/notes slides.

- [ ] **Step 4: Run tests to verify pass and commit**

Run: `pytest tests/test_doc_tools.py -v`
Expected: PASS.

```bash
git add src/office_workbench/core/doc_tools.py tests/test_doc_tools.py
git commit -m "feat: implement Word/PPT batch toolbox (reverse extract, replace, merge)"
```

---

### Task 7: Declarative Pipeline Engine, Action Registry, Built-in Recipes & Sample Generator

**Files:**
- Create: `src/office_workbench/core/action_registry.py`
- Create: `src/office_workbench/core/pipeline_engine.py`
- Create: `recipes/monthly_report_flow.yaml`
- Create: `recipes/hr_batch_docs_flow.yaml`
- Create: `recipes/form_collect_flow.yaml`
- Create: `samples/generate_samples.py`
- Test: `tests/test_pipeline_e2e.py`

**Interfaces:**
- Consumes: all 12 actions from Tasks 2–6; `RecipeSpec`, `RunSandbox`, `RunReport` (Task 1)
- Produces:
  - `ACTION_REGISTRY: dict[str, ActionDescriptor]` (exactly the 12 whitelisted actions)
  - `get_action_schemas() -> list[dict]` (drives Web `GET /api/actions/schema` and shared schema form renderer)
  - `load_recipe(path: Path) -> RecipeSpec`, `validate_recipe(spec: RecipeSpec) -> list[str]` (checks whitelisted actions, valid `${inputs.*}`/`${steps.*}` refs, acyclic order)
  - `list_recipes(config: AppConfig) -> list[dict]`, `save_user_recipe(spec: RecipeSpec, config: AppConfig) -> Path`, `delete_user_recipe(recipe_id: str, config: AppConfig) -> bool`
  - `run_pipeline(spec: RecipeSpec, inputs: dict[str, Any], sandbox: RunSandbox, assets_dir: Path | None = None, allow_local_image_paths: bool = False) -> RunReport`
  - `generate_all_samples(out_dir: Path) -> dict[str, list[Path]]` in `samples/generate_samples.py`

- [ ] **Step 1: Write failing tests in `tests/test_pipeline_e2e.py`**

Cover:
- `test_validate_recipe_rejects_unknown_action_and_forward_step_ref`: ensures non-whitelisted action or reference to undefined/future step fails validation before execution.
- `test_pipeline_halts_on_partial_success_and_validation_gate`: verifies default `on_partial_success="stop"` stops downstream steps; `fail_on_anomalies=True` stops after `excel.clean` anomalies with `status == "blocked_by_validation"`.
- `test_pipeline_skips_optional_libreoffice_step_when_unavailable`: monkeypatches `detect_libreoffice -> None` and verifies step with `optional_if_no_libreoffice=True` is skipped with warning while pipeline succeeds.
- `test_e2e_monthly_report_flow_recipe`: generates sample dept Excels + Word template + PPT template -> executes `recipes/monthly_report_flow.yaml` -> asserts merged Excel, aggregated Excel, rendered Word report (contains Chinese dept totals), rendered PPT deck (updated KPI text, table rows, and bar chart image), and PDFs (when LibreOffice present).
- `test_e2e_hr_batch_docs_flow_recipe`: generates HR roster (with 1 intentionally invalid row + valid rows + badge PNG) -> executes `recipes/hr_batch_docs_flow.yaml` -> asserts valid rows produce Word notices & multi-slide PPT certificates while invalid row is quarantined in `校验异常行`.
- `test_e2e_form_collect_flow_recipe`: generates 3 Chinese Word registration forms (1 missing required phone) -> executes `recipes/form_collect_flow.yaml` -> asserts Excel ledger + `缺漏汇总` sheet.

- [ ] **Step 2: Run tests to verify failure**

Run: `pytest tests/test_pipeline_e2e.py -v`
Expected: FAIL.

- [ ] **Step 3: Implement `action_registry.py`, `pipeline_engine.py`, the 3 YAML recipes, and `samples/generate_samples.py`**

Make sure `samples/generate_samples.py` builds clean, attractive, realistic Chinese `.xlsx`, `.docx`, `.pptx`, and `.png` demo files purely programmatically using `openpyxl`, `python-docx`, `python-pptx`, and `Pillow` (so zero binary bloat needs to be hand-crafted, and `officewb init-samples` works offline anywhere).

- [ ] **Step 4: Run tests to verify pass and commit**

Run: `pytest tests/test_pipeline_e2e.py -v`
Expected: PASS (all 3 end-to-end recipes verified against real generated Office outputs).

```bash
git add src/office_workbench/core/action_registry.py src/office_workbench/core/pipeline_engine.py recipes/ samples/ tests/test_pipeline_e2e.py
git commit -m "feat: add declarative pipeline engine, 12-action registry, 3 starter recipes, and sample generator"
```

---

### Task 8: Click CLI Engine, Startup Launchers & Documentation

**Files:**
- Create: `src/office_workbench/cli/__init__.py`
- Create: `src/office_workbench/cli/main.py`
- Create: `start.bat`
- Create: `start.sh`
- Create: `README.md`
- Test: `tests/test_cli.py`

**Interfaces:**
- Consumes: all core engines & registry (Tasks 1–7); `create_app` (Task 9, lazy-imported inside `serve` command so CLI commands work independently)
- Produces:
  - Click root group `cli` registered as `officewb` with subcommands:
    - `serve [--host 127.0.0.1] [--port 8765] [--no-browser]`
    - `doctor [--json]`
    - `init-samples --out <dir>`
    - `excel merge|split|clean|diff|aggregate`
    - `template inspect|render-word|render-ppt`
    - `docs extract-tables|replace|merge-word|merge-ppt|convert`
    - `pipeline list|validate|run`

- [ ] **Step 1: Write failing tests in `tests/test_cli.py`**

Use `click.testing.CliRunner` to verify:
- `officewb doctor --json` outputs valid JSON with `libreoffice_available`, `cjk_font`, `python_version`.
- `officewb init-samples --out <tmp>` creates all 3 scenario sample folders.
- `officewb excel merge ... --json`, `officewb template inspect ... --json`, `officewb docs replace --dry-run ... --json`, and `officewb pipeline run recipes/form_collect_flow.yaml --input ... --json` return exit code 0 and valid `RunReport` JSON.
- `officewb serve --host 0.0.0.0` prints an explicit LAN security notice (tested via monkeypatched `uvicorn.run`).

- [ ] **Step 2: Run tests to verify failure**

Run: `pytest tests/test_cli.py -v`
Expected: FAIL.

- [ ] **Step 3: Implement `cli/main.py`, `start.bat`, `start.sh`, and `README.md`**

Ensure every CLI command supports `--json`, `--out-dir` (optional override for runs base dir), explicit `--assets-dir` and `--allow-local-image-paths` for template commands, and clear Chinese help text. Document open-source reused libraries and their licenses clearly in `README.md` (including `docxtpl` LGPL-2.1 attribution and `pypdfium2` Apache-2.0/BSD-3).

- [ ] **Step 4: Run tests to verify pass and commit**

Run: `pytest tests/test_cli.py -v`
Expected: PASS.

```bash
git add src/office_workbench/cli/ start.bat start.sh README.md tests/test_cli.py
git commit -m "feat: implement Click CLI, launcher scripts, and project README"
```

---

### Task 9: FastAPI Local Web Backend & Zero-CDN Offline Vanilla JS Workbench UI

**Files:**
- Create: `src/office_workbench/web/__init__.py`
- Create: `src/office_workbench/web/jobs.py`
- Create: `src/office_workbench/web/app.py`
- Create: `src/office_workbench/web/api_excel.py`
- Create: `src/office_workbench/web/api_template.py`
- Create: `src/office_workbench/web/api_docs.py`
- Create: `src/office_workbench/web/api_pipeline.py`
- Create: `src/office_workbench/web/api_runs.py`
- Create: `src/office_workbench/web/static/index.html`
- Create: `src/office_workbench/web/static/css/app.css`
- Create: `src/office_workbench/web/static/js/api.js`
- Create: `src/office_workbench/web/static/js/state.js`
- Create: `src/office_workbench/web/static/js/schema_form.js`
- Create: `src/office_workbench/web/static/js/app.js`
- Create: `src/office_workbench/web/static/js/views/overview.js`
- Create: `src/office_workbench/web/static/js/views/excel.js`
- Create: `src/office_workbench/web/static/js/views/template.js`
- Create: `src/office_workbench/web/static/js/views/docs.js`
- Create: `src/office_workbench/web/static/js/views/pipeline.js`
- Create: `src/office_workbench/web/static/js/views/history.js`
- Test: `tests/test_web_api.py`

**Interfaces:**
- Consumes: all core modules, `ACTION_REGISTRY`, `get_action_schemas`, `pipeline_engine`, `RunSandbox`, `get_capabilities`, `generate_all_samples` (Tasks 1–7)
- Produces:
  - `JobManager` in `web/jobs.py` (`ThreadPoolExecutor(max_workers=2)`, tracks live status `queued|running|completed|failed`, scans `runs/*/run_report.json` on startup for persistence across restarts)
  - `create_app(config: AppConfig | None = None) -> FastAPI` in `web/app.py` exposing:
    - `GET /api/system/capabilities`, `GET /api/actions/schema`, `POST /api/samples/load/{recipe_id}` (one-click sample runner helper)
    - `POST /api/excel/preview`, `POST /api/excel/{merge|split|clean|diff|aggregate}`
    - `POST /api/template/inspect`, `POST /api/template/render-word`, `POST /api/template/render-ppt` (multipart file upload + optional image files / image `.zip` bundle, ALWAYS `allow_local_image_paths=False`)
    - `POST /api/docs/{extract-tables|replace|merge-word|merge-ppt|convert}`
    - `GET/POST /api/pipelines`, `GET/PUT/DELETE /api/pipelines/{recipe_id}`, `POST /api/pipelines/validate`, `POST /api/pipelines/{recipe_id}/run`
    - `GET /api/runs`, `GET /api/runs/{run_id}`, `GET /api/runs/{run_id}/download/{filename}`, `GET /api/runs/{run_id}/bundle.zip`, `DELETE /api/runs/{run_id}`

- [ ] **Step 1: Write failing API & security tests in `tests/test_web_api.py`**

Use FastAPI `TestClient`:
- `test_capabilities_and_action_schema_endpoints`: asserts 12 actions returned in `/api/actions/schema` and valid capabilities JSON.
- `test_upload_rejects_disallowed_extension_and_path_traversal`: uploading `.exe` returns 400; download path with `../` returns 400/404.
- `test_excel_merge_async_job_poll_and_zip_download`: uploads 2 `.xlsx` files to `/api/excel/merge`, polls `/api/runs/{run_id}` until terminal status, downloads output file and `bundle.zip` (valid zip).
- `test_template_inspect_and_render_word_with_zip_images`: tests `/api/template/inspect` + `/api/template/render-word` with uploaded image ZIP and verifies host path cell is blocked.
- `test_pipeline_crud_validate_and_run_builtin_recipe`: creates a user recipe via `POST /api/pipelines`, fetches it, runs built-in `form_collect_flow` via multipart upload, deletes the test user recipe.
- `test_static_frontend_has_zero_external_cdn_links`: reads `index.html`, `app.css`, and all `js/*.js` and asserts zero `http://` / `https://` external script/stylesheet/font URLs.

- [ ] **Step 2: Run tests to verify failure**

Run: `pytest tests/test_web_api.py -v`
Expected: FAIL.

- [ ] **Step 3: Implement FastAPI backend (`web/*.py`) and offline Vanilla JS Workbench UI (`web/static/*`)**

Build a restrained, light paper-office UI (`#F7F8FA` surface, `#FFFFFF` cards, `#1E3A5F` slate-navy primary accent, clear tabular numerals, crisp Chinese labels, zero AI jargon/purple gradients). Implement `schema_form.js` once to render all 10 schema field types (`file_or_ref`, `file_list_or_ref`, `string`, `boolean`, `select`, `string_list`, `kv_pairs`, `agg_list`, `replace_rules`, `bindings`) for both the visual Pipeline Step Editor (with YAML source toggle & import/export) and module panels. Include one-click sample trial cards on Overview so users can run all 3 built-in flows immediately.

- [ ] **Step 4: Run full test suite and live browser smoke test, then commit**

Run:
1. `pytest -v` (all unit, integration, E2E recipe, CLI, and Web API tests must pass).
2. Start `officewb serve --port 8765 --no-browser` and inspect live UI in browser: verify zero console errors, zero external network requests, test Excel preview/merge + one-click built-in recipe run + artifact download.

```bash
git add src/office_workbench/web/ tests/test_web_api.py
git commit -m "feat: implement FastAPI local workbench backend and zero-CDN offline Web UI"
```
