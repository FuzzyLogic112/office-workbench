# OfficeWorkbench（织办工作台）

纯本地、**零 AI**、确定性、面向真实办公痛点的 **Word / PPT / Excel** 自动化工作台（本地 Web 界面 + CLI 双引擎）。

## 核心特性

- **100% 离线确定性**：不调用任何 AI / LLM / 云端 API，前端零外部 CDN，企业内网断网可用。
- **原文件只读保护**：每次任务输出至独立 `runs/<timestamp>_<id>/outputs/` 沙箱目录，附完整 `run_report.json` 审计日志，绝不修改或覆盖用户原始文档。
- **四大核心模块**：
  1. **Excel 批处理中心**：多表合并（支持并集/交集、重复列自动消歧、来源追溯）、按列拆表（保留表头样式）、规则清洗与校验（支持隔离或保留异常行）、双表差异对比（4 页差异报告、重复主键显式报错）、分组汇总统计（含总计行与柱状图）。
  2. **模板批量生成引擎（Excel → Word / PPT）**：先预检占位符与字段映射，再批量生成；Word 支持逐行套打与 `{%tr for %}` 分组明细循环及沙箱插图；PPT 支持跨 Run 样式保真替换、逐行独立文件、单页克隆合集，以及数据看板（标量指标 + 保留原表头填充表格 + 原生图表换数 + 300 DPI 中文图表渲染）。
  3. **Word & PPT 批量工具箱**：Word 登记表反向批量提取到 Excel 台账（含必填漏项质检）、跨文档查找替换（覆盖正文/表格/页眉页脚/PPT 备注，支持干跑预检）、Word/PPT 批量合并、基于本机 LibreOffice 与 `pypdfium2` 的离线格式转换（PDF / 现代 OOXML / PNG / 纵向长图）。
  4. **声明式工作流「配方」引擎**：12 个白名单动作自由串联（YAML/JSON），支持可视化步骤编辑器与一键重跑；内置 3 套即开即用的办公示例流水线。

## 快速开始

### 1. 安装（本地开发模式）

```bash
pip install -e .
```

### 2. 启动本地 Web 工作台

Windows 直接双击 `start.bat`，或在终端执行：

```bash
officewb serve --host 127.0.0.1 --port 8765
```

浏览器将自动打开 `http://127.0.0.1:8765`。

### 3. 命令行（CLI）常用示例

```bash
# 环境自检（Python、LibreOffice、中文字体）
officewb doctor

# 一键生成 3 套完整中文示例数据
officewb init-samples --out ./demo_data

# 合并多张 Excel
officewb excel merge a.xlsx b.xlsx --json

# 运行内置工作流配方
officewb pipeline run recipes/form_collect_flow.yaml --input word_forms=demo_data/03_登记表反向汇总/王磊_登记表.docx
```

## 开源组件复用与许可证说明

本项目采用“组件拼装”路线复用成熟开源引擎，未引入 AGPL 或商用受限核心模块：

- `openpyxl`（MIT）、`pandas`（BSD-3）— Excel 读写与数据处理
- `python-docx`（MIT）、`docxtpl`（LGPL-2.1，仅作为未修改标准依赖库调用）— Word 解析与模板渲染
- `python-pptx`（MIT）、`matplotlib`（PSF）— PPT 操作与高清中文图表生成
- `pypdfium2`（Apache-2.0 / BSD-3）、`Pillow`（MIT-CMU）、`pypdf`（BSD-3）— PDF 渲染与长图拼接
- `FastAPI`（MIT）、`Uvicorn`（BSD-3）、`Click`（BSD-3）、`Pydantic`（MIT）、`PyYAML`（MIT）— Web 与 CLI 框架
- 可选外部工具：本机 **LibreOffice**（MPL-2.0，独立子进程隔离配置调用；未安装时仅禁用转 PDF / 旧格式转换，其余全部功能正常使用）
