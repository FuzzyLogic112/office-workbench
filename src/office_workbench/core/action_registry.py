from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any, Callable

from office_workbench.core.converter import convert_documents
from office_workbench.core.doc_tools import (
    batch_replace_docs,
    extract_word_tables,
    merge_ppt_decks,
    merge_word_docs,
)
from office_workbench.core.excel_ops import (
    aggregate_excel,
    clean_excel,
    diff_excels,
    merge_excels,
    split_excel,
)
from office_workbench.core.ppt_template import render_ppt_batch
from office_workbench.core.sandbox import RunSandbox
from office_workbench.core.word_template import render_word_batch
from office_workbench.models.common import RunReport
from office_workbench.models.docs import (
    BatchReplaceParams,
    ConvertParams,
    MergePptParams,
    MergeWordParams,
    WordExtractTablesParams,
)
from office_workbench.models.excel import (
    ExcelAggregateParams,
    ExcelCleanParams,
    ExcelDiffParams,
    ExcelMergeParams,
    ExcelSplitParams,
)
from office_workbench.models.template import PptRenderParams, WordRenderParams


@dataclass(frozen=True)
class ActionDescriptor:
    action: str
    category: str
    label: str
    description: str
    fields: list[dict[str, Any]]
    handler: Callable[[dict[str, Any], RunSandbox, Path | None, bool, Path | None], RunReport]


def _check_sandbox_path(path: Path, allowed_root: Path | None) -> Path:
    resolved = path.resolve()
    if allowed_root is not None:
        root_resolved = allowed_root.resolve()
        if not resolved.is_relative_to(root_resolved):
            raise ValueError(f"安全拦截：禁止在沙箱模式下读取沙箱外宿主机路径（{path.name}）")
    return resolved


def _as_paths(val: Any, allowed_root: Path | None = None) -> list[Path]:
    if val is None:
        return []
    if isinstance(val, (str, Path)):
        return [_check_sandbox_path(Path(val), allowed_root)]
    if isinstance(val, list):
        out: list[Path] = []
        for item in val:
            if isinstance(item, list):
                out.extend(_check_sandbox_path(Path(x), allowed_root) for x in item if x)
            elif item:
                out.append(_check_sandbox_path(Path(item), allowed_root))
        return out
    raise ValueError(f"无法将参数解析为文件列表：{val!r}")


def _as_path(val: Any, name: str, allowed_root: Path | None = None) -> Path:
    if isinstance(val, list) and val:
        val = val[0]
    if not val:
        raise ValueError(f"缺少必填文件参数：{name}")
    return _check_sandbox_path(Path(val), allowed_root)


def _run_excel_merge(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    files = _as_paths(raw.get("files"), root)
    params = ExcelMergeParams(**{k: v for k, v in raw.items() if k != "files"})
    return merge_excels(files, params, sb)


def _run_excel_split(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    f = _as_path(raw.get("file"), "file", root)
    params = ExcelSplitParams(**{k: v for k, v in raw.items() if k != "file"})
    return split_excel(f, params, sb)


def _run_excel_clean(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    f = _as_path(raw.get("file"), "file", root)
    params = ExcelCleanParams(**{k: v for k, v in raw.items() if k != "file"})
    return clean_excel(f, params, sb)


def _run_excel_diff(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    old_f = _as_path(raw.get("old_file"), "old_file", root)
    new_f = _as_path(raw.get("new_file"), "new_file", root)
    params = ExcelDiffParams(**{k: v for k, v in raw.items() if k not in {"old_file", "new_file"}})
    return diff_excels(old_f, new_f, params, sb)


def _run_excel_aggregate(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    f = _as_path(raw.get("file"), "file", root)
    params = ExcelAggregateParams(**{k: v for k, v in raw.items() if k != "file"})
    return aggregate_excel(f, params, sb)


def _run_render_word(raw: dict[str, Any], sb: RunSandbox, assets: Path | None, local: bool, root: Path | None = None) -> RunReport:
    tpl = _as_path(raw.get("template"), "template", root)
    xlsx = _as_path(raw.get("excel_file"), "excel_file", root)
    params = WordRenderParams(**{k: v for k, v in raw.items() if k not in {"template", "excel_file"}})
    return render_word_batch(tpl, xlsx, params, sb, assets_dir=assets, allow_local_image_paths=local)


def _run_render_ppt(raw: dict[str, Any], sb: RunSandbox, assets: Path | None, local: bool, root: Path | None = None) -> RunReport:
    tpl = _as_path(raw.get("template"), "template", root)
    xlsx = _as_path(raw.get("excel_file"), "excel_file", root)
    params = PptRenderParams(**{k: v for k, v in raw.items() if k not in {"template", "excel_file"}})
    return render_ppt_batch(tpl, xlsx, params, sb, assets_dir=assets, allow_local_image_paths=local)


def _run_extract_word_tables(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    files = _as_paths(raw.get("files"), root)
    params = WordExtractTablesParams(**{k: v for k, v in raw.items() if k != "files"})
    return extract_word_tables(files, params, sb)


def _run_batch_replace(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    files = _as_paths(raw.get("files"), root)
    params = BatchReplaceParams(**{k: v for k, v in raw.items() if k != "files"})
    return batch_replace_docs(files, params, sb)


def _run_merge_word(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    files = _as_paths(raw.get("files"), root)
    params = MergeWordParams(**{k: v for k, v in raw.items() if k != "files"})
    return merge_word_docs(files, params, sb)


def _run_merge_ppt(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    files = _as_paths(raw.get("files"), root)
    params = MergePptParams(**{k: v for k, v in raw.items() if k != "files"})
    return merge_ppt_decks(files, params, sb)


def _run_convert(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    files = _as_paths(raw.get("files"), root)
    params = ConvertParams(**{k: v for k, v in raw.items() if k != "files"})
    return convert_documents(files, params, sb)


ACTION_REGISTRY: dict[str, ActionDescriptor] = {
    "excel.merge": ActionDescriptor(
        action="excel.merge",
        category="excel",
        label="Excel 多表合并",
        description="合并多个 .xlsx 表格，支持按列名并集/交集对齐并追加来源文件列。",
        fields=[
            {"name": "files", "label": "Excel 文件列表", "type": "file_list_or_ref", "required": True},
            {"name": "sheet_mode", "label": "工作表模式", "type": "select", "options": ["first", "all", "named"], "default": "first"},
            {"name": "sheet_name", "label": "指定工作表名", "type": "string", "default": ""},
            {"name": "header_row", "label": "表头行号", "type": "string", "default": "1"},
            {"name": "align", "label": "列对齐策略", "type": "select", "options": ["union", "intersection"], "default": "union"},
            {"name": "add_source_cols", "label": "追加来源文件列", "type": "boolean", "default": True},
            {"name": "output_name", "label": "输出文件名", "type": "string", "default": "merged.xlsx"},
        ],
        handler=_run_excel_merge,
    ),
    "excel.split": ActionDescriptor(
        action="excel.split",
        category="excel",
        label="Excel 按列拆表",
        description="按指定列把总表拆分为多个保留表头样式的独立表格。",
        fields=[
            {"name": "file", "label": "源 Excel 文件", "type": "file_or_ref", "required": True},
            {"name": "split_column", "label": "拆分依据列", "type": "string", "required": True},
            {"name": "empty_group_name", "label": "空值分组名", "type": "string", "default": "未分类"},
            {"name": "filename_pattern", "label": "命名模板", "type": "string", "default": "{group}.xlsx"},
            {"name": "bundle_zip", "label": "打包 ZIP", "type": "boolean", "default": True},
        ],
        handler=_run_excel_split,
    ),
    "excel.clean": ActionDescriptor(
        action="excel.clean",
        category="excel",
        label="Excel 规则清洗与校验",
        description="去空格、按列去重、统一日期/数值格式并输出校验异常行清单。",
        fields=[
            {"name": "file", "label": "源 Excel 文件", "type": "file_or_ref", "required": True},
            {"name": "trim_whitespace", "label": "去除首尾及不可见空格", "type": "boolean", "default": True},
            {"name": "dedup_columns", "label": "去重依据列", "type": "string_list", "default": []},
            {"name": "date_columns", "label": "日期规范列", "type": "string_list", "default": []},
            {"name": "date_format", "label": "目标日期格式", "type": "string", "default": "%Y-%m-%d"},
            {"name": "numeric_columns", "label": "数值清洗列", "type": "string_list", "default": []},
            {"name": "required_columns", "label": "必填非空列", "type": "string_list", "default": []},
            {"name": "drop_invalid_rows", "label": "隔离移出异常行", "type": "boolean", "default": False},
            {"name": "output_name", "label": "输出文件名", "type": "string", "default": "cleaned.xlsx"},
        ],
        handler=_run_excel_clean,
    ),
    "excel.diff": ActionDescriptor(
        action="excel.diff",
        category="excel",
        label="Excel 双表差异对比",
        description="按主键列对比旧表与新表，标红增删改并导出四页差异报告。",
        fields=[
            {"name": "old_file", "label": "旧版 Excel", "type": "file_or_ref", "required": True},
            {"name": "new_file", "label": "新版 Excel", "type": "file_or_ref", "required": True},
            {"name": "key_columns", "label": "主键列", "type": "string_list", "required": True, "default": []},
            {"name": "compare_columns", "label": "对比列（留空全对比）", "type": "string_list", "default": []},
            {"name": "ignore_whitespace", "label": "忽略首尾空格", "type": "boolean", "default": True},
            {"name": "output_name", "label": "输出文件名", "type": "string", "default": "diff_report.xlsx"},
        ],
        handler=_run_excel_diff,
    ),
    "excel.aggregate": ActionDescriptor(
        action="excel.aggregate",
        category="excel",
        label="Excel 分组汇总统计",
        description="按维度列聚合统计，支持总计行与原生柱状图。",
        fields=[
            {"name": "file", "label": "源 Excel 文件", "type": "file_or_ref", "required": True},
            {"name": "group_by", "label": "分组维度列", "type": "string_list", "required": True, "default": []},
            {"name": "aggregations", "label": "聚合规则列表", "type": "agg_list", "required": True, "default": []},
            {"name": "include_total_row", "label": "添加总计行", "type": "boolean", "default": True},
            {"name": "add_bar_chart", "label": "附带柱状图", "type": "boolean", "default": False},
            {"name": "output_name", "label": "输出文件名", "type": "string", "default": "aggregated.xlsx"},
        ],
        handler=_run_excel_aggregate,
    ),
    "template.render_word": ActionDescriptor(
        action="template.render_word",
        category="template",
        label="Excel → Word 模板批量套打",
        description="按 Word Jinja2 模板逐行或分组生成合同、通知书与汇总报告。",
        fields=[
            {"name": "template", "label": "Word 模板 (.docx)", "type": "file_or_ref", "required": True},
            {"name": "excel_file", "label": "数据源 Excel", "type": "file_or_ref", "required": True},
            {"name": "mode", "label": "渲染模式", "type": "select", "options": ["per_row", "grouped"], "default": "per_row"},
            {"name": "group_column", "label": "分组列（grouped 模式可用 _all_）", "type": "string", "default": ""},
            {"name": "filename_pattern", "label": "命名模板", "type": "string", "default": "{_row_index}"},
            {"name": "column_mapping", "label": "变量列映射", "type": "kv_pairs", "default": {}},
            {"name": "extra_context", "label": "全局附加字段", "type": "kv_pairs", "default": {}},
            {"name": "empty_value_fallback", "label": "空值默认填充", "type": "string", "default": ""},
            {"name": "export_pdf", "label": "联动导出 PDF", "type": "boolean", "default": False},
            {"name": "bundle_zip", "label": "打包 ZIP", "type": "boolean", "default": True},
        ],
        handler=_run_render_word,
    ),
    "template.render_ppt": ActionDescriptor(
        action="template.render_ppt",
        category="template",
        label="Excel → PPT 模板生成与看板刷新",
        description="支持逐行独立 PPT、单份多页合集与数据看板（表格/图表）刷新。",
        fields=[
            {"name": "template", "label": "PPT 模板 (.pptx)", "type": "file_or_ref", "required": True},
            {"name": "excel_file", "label": "数据源 Excel", "type": "file_or_ref", "required": True},
            {"name": "mode", "label": "生成模式", "type": "select", "options": ["per_row_files", "per_row_slides", "dashboard_refresh"], "default": "per_row_files"},
            {"name": "output_name", "label": "输出文件名", "type": "string", "default": "generated_deck.pptx"},
            {"name": "filename_pattern", "label": "逐行命名模板", "type": "string", "default": "{_row_index}"},
            {"name": "column_mapping", "label": "变量列映射", "type": "kv_pairs", "default": {}},
            {"name": "extra_context", "label": "全局附加字段", "type": "kv_pairs", "default": {}},
            {"name": "table_bindings", "label": "看板表格绑定", "type": "bindings", "default": []},
            {"name": "chart_bindings", "label": "看板图表绑定", "type": "bindings", "default": []},
            {"name": "export_pdf", "label": "联动导出 PDF", "type": "boolean", "default": False},
            {"name": "export_images", "label": "联动导出图片", "type": "boolean", "default": False},
            {"name": "bundle_zip", "label": "打包 ZIP", "type": "boolean", "default": True},
        ],
        handler=_run_render_ppt,
    ),
    "docs.extract_word_tables": ActionDescriptor(
        action="docs.extract_word_tables",
        category="docs",
        label="Word 登记表反向提取到 Excel",
        description="批量抽取多份 Word 键值表或明细表为统一 Excel 台账，并检查必填漏项。",
        fields=[
            {"name": "files", "label": "Word 文件列表", "type": "file_list_or_ref", "required": True},
            {"name": "mode", "label": "提取模式", "type": "select", "options": ["kv_form", "row_table"], "default": "kv_form"},
            {"name": "field_labels", "label": "表单字段标签（留空自动识别）", "type": "string_list", "default": []},
            {"name": "label_direction", "label": "取值方向", "type": "select", "options": ["right", "below"], "default": "right"},
            {"name": "required_fields", "label": "必填校验字段", "type": "string_list", "default": []},
            {"name": "output_name", "label": "输出台账文件名", "type": "string", "default": "extracted_tables.xlsx"},
        ],
        handler=_run_extract_word_tables,
    ),
    "docs.batch_replace": ActionDescriptor(
        action="docs.batch_replace",
        category="docs",
        label="Word / PPT 跨文档批量查找替换",
        description="跨正文、表格、页眉页脚与 PPT 备注保真替换，支持干跑预检。",
        fields=[
            {"name": "files", "label": "Word / PPT 文件列表", "type": "file_list_or_ref", "required": True},
            {"name": "rules", "label": "替换规则列表", "type": "replace_rules", "required": True, "default": []},
            {"name": "dry_run", "label": "仅预检命中次数（不生成文件）", "type": "boolean", "default": False},
            {"name": "bundle_zip", "label": "打包 ZIP", "type": "boolean", "default": True},
        ],
        handler=_run_batch_replace,
    ),
    "docs.merge_word": ActionDescriptor(
        action="docs.merge_word",
        category="docs",
        label="Word 文档批量合并",
        description="按顺序合并多份 .docx，保留段落、表格与内嵌图片。",
        fields=[
            {"name": "files", "label": "Word 文件列表", "type": "file_list_or_ref", "required": True},
            {"name": "page_break_between", "label": "文档间插入分页符", "type": "boolean", "default": True},
            {"name": "output_name", "label": "输出文件名", "type": "string", "default": "merged_word.docx"},
        ],
        handler=_run_merge_word,
    ),
    "docs.merge_ppt": ActionDescriptor(
        action="docs.merge_ppt",
        category="docs",
        label="PPT 演示文稿批量合并",
        description="以首份 PPT 尺寸为基准顺序合并多份幻灯片并检测宽高比差异。",
        fields=[
            {"name": "files", "label": "PPT 文件列表", "type": "file_list_or_ref", "required": True},
            {"name": "output_name", "label": "输出文件名", "type": "string", "default": "merged_ppt.pptx"},
        ],
        handler=_run_merge_ppt,
    ),
    "docs.convert": ActionDescriptor(
        action="docs.convert",
        category="docs",
        label="离线格式转换与长图导出",
        description="基于本机 LibreOffice 与 pypdfium2 批量转 PDF / 现代 OOXML / 逐页 PNG / 纵向长图。",
        fields=[
            {"name": "files", "label": "待转换文件列表", "type": "file_list_or_ref", "required": True},
            {"name": "target_format", "label": "目标格式", "type": "select", "options": ["pdf", "docx", "xlsx", "pptx", "png", "long_png"], "default": "pdf"},
            {"name": "dpi", "label": "图片分辨率 DPI", "type": "string", "default": "200"},
            {"name": "bundle_zip", "label": "打包 ZIP", "type": "boolean", "default": True},
        ],
        handler=_run_convert,
    ),
}


def get_action_schemas() -> list[dict[str, Any]]:
    return [
        {
            "action": desc.action,
            "category": desc.category,
            "label": desc.label,
            "description": desc.description,
            "fields": desc.fields,
        }
        for desc in ACTION_REGISTRY.values()
    ]
