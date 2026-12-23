# OfficeWorkbench（织办工作台）设计文档

> **状态**：已完成 Builder Check 评审修订，待用户最终确认  
> **目标目录**：`d:\Downloads\Antigravity--project\office-workbench`（批准后创建）  
> **定位**：纯本地、零 AI、确定性、面向真实办公痛点的 Word / PPT / Excel 自动化工作台（本地 Web + CLI 双引擎）

---

## 1. 背景与核心意图（Intent & Why）

日常办公（财务、人事、行政、运营、项目汇报、教务等）中，大量消耗人力的工作并不是“需要灵感写作”，而是**高频、机械、容错率为零的文档与表格流转**：月底合并几十份部门 Excel、核对新旧账表差异、按名单批量套打上百份合同/通知书/证书、从几十份 Word 登记表里手工抄数据回 Excel、每周/每月按同一套公司母版刷新 PPT 汇报数据并导出 PDF。

这类工作有三个刚性诉求，恰好是**不接入 AI** 时的核心优势：
1. **100% 确定性，零幻觉**：数字、日期、金额、法律条款、指标排名必须完全按规则与源数据生成，不能被模型“改写”或“编造”。
2. **数据绝对离线安全**：人事名单、薪酬、财务报表、合同台账全部只在本机内存与磁盘流转，零云端上传、零外网依赖（企业内网可直接使用）。
3. **可复用、可审计、不依赖商业 Office 授权**：配好一次规则，下周/下月拖入新文件一键重跑；无需安装 Microsoft Office，不触发昂贵商业组件许可风险。

---

## 2. 目标、非目标与反目标

### 2.1 目标（Goals）
- **覆盖三件套 + 跨件联动**：以统一纯 Python 内核提供 Excel 批处理、Excel→Word/PPT 模板批量生成、Word/PPT 批量工具箱、可复用多步工作流配方（Pipeline）四大模块。
- **双端同核**：非技术办公人员可通过本地浏览器工作台（`http://127.0.0.1:<port>`）拖拽操作、预览字段映射、查看进度与下载结果；技术用户或定时任务可通过同等能力的 `officewb` CLI 无人值守运行。
- **预检防错与原文件不可变**：所有写操作均写入独立任务输出目录，**绝不修改原始文件**；模板套打与批量替换执行前均支持干跑预检（Dry-Run），提前暴露缺列、未匹配占位符、空值行与命中统计。
- **开箱即用**：内置 3 套典型办公场景的示例配方与可运行样例数据，首次打开即可一键体验完整流程。

### 2.2 非目标（Non-Goals）
- **不接入任何 AI / LLM / OCR / 云端翻译服务**。
- **不做在线富文本/表格/幻灯片交互编辑器**（如 WPS / Univer / OnlyOffice 式的所见即所得手动编辑）；复杂母版设计仍在用户熟悉的办公软件中完成，本程序专注**批量处理、数据注入、规则转换与流水线编排**。
- **不强制支持遗留二进制格式（`.doc`/`.xls`/`.ppt`）的直接原地编辑**：核心读写围绕标准 OOXML（`.docx`/`.xlsx`/`.pptx`）；对旧格式仅在系统安装 LibreOffice 时提供“批量转换为现代格式/PDF”能力。
- **不做多租户登录鉴权、云端对象存储或企业审批流系统**（定位为个人/局域网单机工作台）。
- **不支持在配方中嵌入任意 Python/Shell 代码执行**（防止配置注入与安全失控，只允许声明式组合白名单步骤）。

### 2.3 反目标（Anti-Goals — 即使技术跑通也算失败的情况）
- 覆盖、破坏或静默改写用户原始办公文件。
- 因模板中文字符、跨 XML Run 拆分（Word/PPT 常见 `{{` 与 `变量}}` 被拆到多个 `<w:t>`/`<a:t>`）导致占位符漏替或丢失原有字号/颜色/字体。
- 生成中文图表时出现方块乱码（豆腐块）。
- 批处理中遇到 1 个损坏/加密文件导致整批任务崩溃且不提示哪个文件出错。
- Web 前端依赖外部 CDN（导致内网/断网打不开页面或样式错乱）。
- 引入 AGPL 或商用受限核心依赖（如 `PyMuPDF`、`Carbone`、收费版 `docxtemplater` 模块）。

---

## 3. 架构路线对比与选型结论（Approaches）

在动手前已对同类开源项目与三种产品形态做了对比，用户已明确选择 **方案 A**：

| 方案 | 形态描述 | 主要取舍 | 结论 |
| :--- | :--- | :--- | :--- |
| **方案 A：本地 Web 工作台 + CLI 双引擎** | FastAPI 托管离线本地单页前端 + Click CLI，共用一套纯 Python 业务内核 | 界面现代、表格预览与字段映射/流水线编排体验最好；兼顾不懂代码的办公人群与定时脚本；唯一取舍是入口在本地浏览器而非系统原生窗体 | **已选定** |
| 方案 B：纯桌面原生窗口（Tkinter / PySide6） | 传统单机窗体工具箱 | Tkinter 复杂表格与流水线交互体验粗糙；PySide6 体积重、维护成本高且不便于团队内网共享 | 放弃 |
| 方案 C：纯 CLI + 文件夹监听 | 无图形界面，YAML 配置驱动自动批处理 | 对非技术办公人员门槛过高，字段映射与排错不直观 | 放弃（CLI 与配方能力已吸收进方案 A） |

### 开源组件拼装与许可证合规决策
基于先查现成方案调研（已核验 GitHub 元数据与 README，详见前期调研），采用**组件拼装**策略而非从零重写文档解析器：
- **Excel 引擎**：`openpyxl`（MIT）+ `pandas`（BSD-3）
- **Word 引擎**：`python-docx`（MIT）+ `docxtpl`（LGPL-2.1，仅作为未修改第三方库通过标准 Python `import` 调用，不拷贝源码魔改）
- **PPT 引擎**：`python-pptx`（MIT）+ `matplotlib`（PSF，用于按需生成高清中文数据图）
- **PDF / 图片交付引擎**：本机 **LibreOffice**（MPL-2.0，以独立子进程 `soffice --headless` 调用，可选依赖，缺失时仅降级禁用格式转换项）+ `pypdfium2`（Apache-2.0 / BSD-3，用于将 PDF 渲染为高清 PNG，避开 AGPL-3.0 的 `PyMuPDF`）+ `Pillow`（MIT-CMU，用于长图拼接）+ `pypdf`（BSD-3，用于 PDF 合并/页数核验）
- **Web 与 CLI 框架**：`fastapi`（MIT）+ `uvicorn`（BSD-3）+ `click`（BSD-3）+ `pyyaml`（MIT）+ `pydantic`（MIT）
- **前端界面**：纯原生 HTML5 + CSS3 + ES Modules（Vanilla JS），由 FastAPI 静态目录直接提供，**零外部 CDN、零 Node 构建链**，Python 环境直接启动即可运行。

> **注**：上述全部 Python 库与 LibreOffice（26.8.0.3）均已在当前开发机核验就绪。

---

## 4. 系统总体架构

### 4.1 目录与分层结构

```text
office-workbench/
├── pyproject.toml                   # 依赖声明、officewb CLI 入口点
├── start.bat / start.sh             # 双击/一键启动本地 Web 工作台并自动打开浏览器
├── README.md                        # 安装、离线使用、配方语法与许可证说明
├── docs/superpowers/specs/          # 归档本设计文档
├── src/office_workbench/
│   ├── __init__.py
│   ├── config.py                    # 路径配置、运行目录、LibreOffice 探测、字体回退链
│   ├── models/                      # Pydantic 请求/结果/预检/任务审计模型
│   │   ├── common.py                # RunReport, FileResult, WarningItem, PreflightResult
│   │   ├── excel.py
│   │   ├── template.py
│   │   ├── docs.py
│   │   └── pipeline.py
│   ├── core/                        # 纯 Python 无状态业务内核（零 Web/CLI 依赖）
│   │   ├── sandbox.py               # 安全运行目录管理、文件名清洗、防路径穿越、ZIP 打包
│   │   ├── fonts.py                 # 中文字体探测（微软雅黑/黑体/宋体/Noto Sans CJK）
│   │   ├── converter.py             # LibreOffice 隔离配置无头转换 + pypdfium2 渲染 PNG/长图
│   │   ├── excel_ops.py             # 合并、拆表、清洗校验、双表 Diff、分组汇总
│   │   ├── word_template.py         # Word 模板扫描、Dry-Run 预检、逐行/分组套打（含图片）
│   │   ├── ppt_template.py          # PPT 模板扫描、跨 Run 占位符替换、表格/图表数据刷新
│   │   ├── doc_tools.py             # Word 表格反向提取、Word/PPT 批量替换、文档/幻灯片合并
│   │   └── pipeline_engine.py       # 声明式 YAML/JSON 配方解析、依赖引用解析与顺序执行
│   ├── cli/                         # Click 命令行入口（薄包装调用 core）
│   │   └── main.py
│   └── web/                         # FastAPI 本地服务 + 静态前端（薄包装调用 core）
│       ├── app.py                   # 路由注册、静态文件、启动打开浏览器、健康检查
│       ├── api_excel.py
│       ├── api_template.py
│       ├── api_docs.py
│       ├── api_pipeline.py
│       ├── api_runs.py              # 运行历史查询、产物下载、单文件/ZIP 导出
│       └── static/                  # 零外链纯本地前端（HTML/CSS/JS 模块）
│           ├── index.html
│           ├── css/app.css
│           └── js/
│               ├── api.js
│               ├── state.js
│               └── views/           # overview, excel, template, docs, pipeline, history
├── recipes/                         # 内置 3 套标准办公示例配方（YAML）
│   ├── monthly_report_flow.yaml
│   ├── hr_batch_docs_flow.yaml
│   └── form_collect_flow.yaml
├── samples/                         # 生成可运行示例数据的构建脚本与样例文件
│   └── generate_samples.py
└── tests/                           # 单元、集成、API、CLI 与端到端流水线测试
```

### 4.2 关键边界原则
- **核心与入口彻底解耦**：`core/` 不得导入 `fastapi` 或 `click`；所有操作接收本地 `Path` + 强类型 Pydantic 参数对象，返回统一 `RunReport`。
- **原文件只读契约**：Web 上传的文件先落盘至本次任务专属目录 `runs/<YYYYMMDD_HHMMSS>_<shortid>/inputs/`；CLI 传入的文件路径只读访问；所有产物写入 `runs/<run_id>/outputs/`，审计日志写入 `runs/<run_id>/run_report.json`。
- **任务与文件级容错**：批量处理多文件时，单文件损坏、密码加密或格式非法记录为 `FileResult(status="failed", error="...")` 并继续处理其余文件；整批状态为 `success` / `partial_success` / `failed`。

---

## 5. 四大核心模块详细规格

### 5.1 模块一：Excel 批处理中心 (`excel_ops.py`)

| 子功能 | 输入 | 核心规则与参数 | 输出产物 | 边界/异常约定 |
| :--- | :--- | :--- | :--- | :--- |
| **1. 多表合并 (`merge`)** | 多个 `.xlsx` | `sheet_mode`: `first`（默认）/ `all` / 指定名称；`header_row`（1-based，默认 1）；`align`: `union`（并集保留全列，默认）/ `intersection`（仅公共列）；`add_source_cols`: 是否追加 `_来源文件`、`_来源工作表` 列 | `merged.xlsx`（自动冻结首行、自适应列宽、基础表头样式） | 忽略全空行；遇到重复列名自动加 `_2` 后缀并记录警告；单个文件缺指定 sheet 记警告并跳过 |
| **2. 按列拆表 (`split`)** | 单个 `.xlsx` | `sheet_name`（默认首个）；`split_column`（拆分依据列）；`empty_group_name`（默认 `未分类`）；`filename_pattern`（默认 `{group}.xlsx`） | 按分组生成的多个 `.xlsx` + 汇总清单 `split_summary.xlsx` + `all_split.zip` | **保留原表首行表头字体/填充/边框与列宽**；非法文件名字符（`\ / : * ? " < > \|`）清洗为 `_`；超长文件名截断并防碰撞加编号 |
| **3. 规则清洗与校验 (`clean`)** | 单个 `.xlsx` | 规则清单（勾选组合）：`trim_whitespace`（去首尾与多余不可见空格）、`dedup_columns`（按指定列去重，保留 `first`/`last`）、`date_columns` + `date_format`（默认 `%Y-%m-%d`）、`numeric_columns`（剥离 `¥/$ , %` 转数值）、`required_columns`（必填非空检查）；`drop_invalid_rows`（默认 `false`：异常行保留在 `清洗后数据` 中并原样保留无法解析的值，同时全量抄送 `校验异常行`；设为 `true` 时将异常行隔离移出 `清洗后数据`，仅放行合格行进入下游套打） | `cleaned.xlsx`（包含 `清洗后数据` 与 `校验异常行` 两个 Sheet，标注原行号、列名与错误原因；`RunReport.metrics.anomaly_count` 记录异常行数） | 无法解析的日期/数字永不静默置空；当 `drop_invalid_rows=false` 时保留原值并标注异常，当 `drop_invalid_rows=true` 时隔离到 `校验异常行` 并在汇总日志中醒目提示 |
| **4. 双表差异对比 (`diff`)** | `old.xlsx` + `new.xlsx` | `key_columns`（1 个或多个主键列）；`compare_columns`（默认全部非主键公共列）；`ignore_whitespace`（默认 true）；`numeric_tolerance`（默认 `1e-9`，避免浮点误差误报） | `diff_report.xlsx` 包含 4 个 Sheet：`汇总统计`、`全量对比视图`（新增绿底、修改黄底并显示 `旧值 → 新值`、删除红底）、`字段变更明细`（主键/列名/旧值/新值）、`仅新增与删除` | **若单表内存在重复主键，直接返回明确错误并列出重复主键值**（拒绝静默错配）；缺失主键列提前报错 |
| **5. 分组汇总 (`aggregate`)** | 单个 `.xlsx` | `group_by`（1 个或多个分组列）；`aggregations`（列表：`{column, func}`，`func ∈ {sum, mean, count, min, max}`）；`sort_by` + `descending`；`include_total_row`（默认 true）；`add_bar_chart`（可选在右侧插入 openpyxl 原生柱状图） | `aggregated.xlsx`（表头着色、千分位/两位小数格式、总计行加粗） | 非数值列应用 `sum`/`mean` 时先尝试安全转型，失败行计入警告 |

---

### 5.2 模块二：模板批量生成引擎 (`word_template.py` / `ppt_template.py`)

核心设计哲学：**先扫描预检，再批量执行**。

#### 5.2.1 模板预检（`inspect` / Dry-Run）
- **Word `.docx` 扫描**：调用 `docxtpl.DocxTemplate.get_undeclared_template_variables()` 自动提取模板中所有 Jinja2 变量（含正文、表格、页眉页脚）。
- **PPT `.pptx` 扫描**：遍历每页幻灯片中所有形状（文本框、组合形状递归、表格单元格、备注页）合并 Run 文本后用正则提取三类占位符：`{{变量名}}`（文本变量）、`{{img:字段名}}`（图片占位框）、`{{chart:名称}}`（图表占位框）；同时返回每页已有的原生表格清单（`slide_index`, `shape_index`, `shape_name`, `rows`, `cols`）与原生图表清单（`slide_index`, `shape_index`, `shape_name`, `chart_type`），供前端 Step ② 直接下拉绑定。
- **Excel 预检对照**：读取数据表所有 Sheet 名称、选中 Sheet 列头与前 5 行样例，结合用户可选的 `column_mapping`（`模板变量 -> Excel 列名`，默认同名自动匹配），返回 `PreflightResult`：
  - `matched_vars`：已自动匹配的变量
  - `missing_vars`：模板需要但 Excel 中缺失的字段（醒目提示）
  - `empty_cell_warnings`：各列存在空值的行号统计
  - `ppt_targets`（仅 PPT）：扫描到的 `img_placeholders`、`chart_placeholders`、`native_tables`、`native_charts` 清单
  - `total_rows` / `estimated_outputs`：预计生成份数与前 3 条输出文件名预览

#### 5.2.2 Excel → Word 批量生成 (`render-word`)
- **两种模式**：
  1. `per_row`（逐行套打）：Excel 每行生成 1 份 `.docx`（合同、Offer、通知书、成绩单）。支持自定义 `filename_pattern`（如 `{部门}_{姓名}_通知书`，缺失值替换为空或 `未命名`，重名自动追加 `_2`）。
  2. `grouped`（主从/分组汇总）：按 `group_column` 聚合同组多行（若 `group_column == "_all_"` 则整张表归为 1 组），把分组键、首行公共字段及 `extra_context` 作为顶层变量，同组全部行列表作为 `rows`（以及汇总统计 `summary`，含 `count` 及各数值列 `sum`/`mean`/`min`/`max`）注入 Word 模板，支持 Word 表格 `{%tr for r in rows %}` 行循环渲染部门月报/对账单。
- **图片占位符与安全解析策略（设计拍板）**：
  - 通过 `image_columns` 指定哪些列存有图片文件名及目标宽高（单位 mm），使用 `docxtpl.InlineImage` 插入，图片缺失时记录警告而非中断整批。
  - **Web 模式严格沙箱**：绝不读取宿主机任意磁盘路径！用户通过界面图片槽位上传多张图片或单个图片 `.zip` 包（自动防 Zip Slip 解压到本次任务 `inputs/assets/` 目录），Excel 单元格仅按**纯文件名（basename）**匹配该沙箱内图片；出现路径穿越或绝对路径直接拒读并记录安全警告。
  - **CLI 模式本地显式授权**：通过 `--assets-dir <dir>` 指定允许的图片目录（同样限制在该目录内）；仅在 CLI 未指定 `--assets-dir` 且显式传入 `--allow-local-image-paths` 时才允许解析本机路径。
- **格式控制与空值处理**：`empty_value_fallback`（默认空字符串，可设为 `/` 或 `无`）；数字列支持可选千分位/日期格式化配置（不破坏原 Excel 值）。
- **联动导出**：可选 `export_pdf: bool`（通过 `converter.py` 转 PDF）及 `bundle_zip: bool`（打包全部产物）。

#### 5.2.3 Excel → PPT 批量生成 (`render-ppt`)
- **跨 Run 格式保真替换算法**（关键质量要求）：
  - PowerPoint XML 经常把 `{{部门}}` 拆成 `{{`、`部门`、`}}` 三个 Run。替换时对每个段落拼接完整文本定位占位符区间，**把替换后的新文本写入该占位符起始 Run（完整继承原字号、字体、颜色、加粗），清空该占位符跨过的后续 Run 的对应字符片断**，不重设整段文本导致排版丢失。
- **图片占位框统一契约（`{{img:字段名}}`）**：
  - **全部 3 种 PPT 模式均支持** `{{img:字段名}}`（`per_row_files` / `per_row_slides` 取当行对应列文件名，`dashboard_refresh` 取标量上下文或指定图片文件名）；遵循与 5.2.2 相同的沙箱图片解析安全规则。
  - 替换时按**等比缩放居中（aspect-ratio contain）**精准适配原占位形状矩形区域（绝不拉伸变形），插入图片后移除原占位文本框。
- **三种工作模式与绑定契约**：
  1. `per_row_files`（逐行生成多份独立 `.pptx`）：每行复制原模板并替换全部 `{{变量}}` 与 `{{img:字段名}}`（适用于个人汇报、定制方案、客户资料）。
  2. `per_row_slides`（单份多页合集 `.pptx`）：把模板指定页（默认第 1 页）按数据行克隆为多页合并入同一份 PPT（适用于批量生成荣誉证书、员工展示页、门店战报合集）——基于同文件内同 Layout 复制 shapes XML 节点并迁移图片 relationship，确保母版主题与背景完整一致。
  3. `dashboard_refresh`（数据看板/周期汇报刷新，单份 Excel 刷新 1 份汇报 PPT），三大目标采用明确绑定契约：
     - **标量 `{{指标名}}` 确定性合并顺序**（高优先级覆盖低优先级）：
       1. `extra_context` 显式键值（如 `汇报月份: "2026年12月"`）；
       2. 若 Excel 存在名为 `KPI` / `指标` / `summary` 的两列键值表（列 1 键、列 2 值），自动读入全部键值；
       3. 主数据表自动计算的统计指标：`总行数`、以及每个数值列的 `<列名>_合计`、`<列名>_均值`、`<列名>_最大`、`<列名>_最小`（若主表含 `总计`/`合计` 汇总行或仅 1 行数据，亦将其各列值以 `<列名>` 注入）。
     - **表格绑定 `table_bindings`**：显式列表 `[{slide_index, shape_name_or_index, sheet_name, include_header: false, max_rows: null}]`。默认 `include_header: false`，**保留 PPT 原表第 0 行设计的表头配色与字体**，将 Excel 数据行写入第 `1..N` 行（行数超出时克隆末行样式自动增行，不足时清空多余旧行文本）。
     - **图表绑定 `chart_bindings`**：支持两种 `target_type`：
       - `native_chart`：`{target_type: "native_chart", slide_index, shape_name_or_index, sheet_name, category_column, series_columns}` — 通过 `chart.replace_data(CategoryChartData)` 原地换数，保留 PPT 原生配色与样式；
       - `placeholder_chart`：`{target_type: "placeholder_chart", placeholder_name, sheet_name, category_column, series_columns, chart_type: "bar"|"line"|"pie", title}` — 对文本/名称匹配 `{{chart:<placeholder_name>}}` 的占位形状，用 `matplotlib` 配合本地中文字体渲染 300 DPI 高清 PNG 并按等比居中替换。
- **联动导出**：可选 `export_pdf: bool`、`export_images: bool`（逐页 PNG 或纵向拼接长图）。

---

### 5.3 模块三：Word & PPT 批量工具箱 (`doc_tools.py` & `converter.py`)

1. **Word 登记表反向提取到 Excel (`word-extract-tables`)**
   - 支持两种表单结构模式：
     - `kv_form`（键值登记表，如简历表/申请表/人员信息表）：用户填写要提取的标签名列表（如 `["姓名", "部门", "入职日期", "联系电话"]`，或留空自动识别“偶数列标签-值”对），程序扫描文档内所有表格，匹配到标签单元格后自动取右侧相邻非空/非合并单元格值（若标签在表头行则支持配置取下方单元格），每份 Word 汇总为 Excel 中的 1 行。
     - `row_table`（明细清单表）：提取指定表格索引（或按首行表头匹配）的所有数据行，追加 `_来源文件` 列汇总成一张总表。
   - 内置**漏填校验**：用户指定 `required_fields`，自动在输出 Excel 中增加 `缺漏汇总` Sheet，列出每个文件漏填了哪些字段。
2. **Word / PPT 跨文档批量查找替换 (`batch-replace`)**
   - 接收多个 `.docx` 和/或 `.pptx` 文件 + 替换规则列表 `[{find, replace, use_regex, case_sensitive}]`。
   - **Word 覆盖范围**：正文段落、嵌套表格单元格、各节页眉与页脚；采用与 PPT 一致的跨 Run 区间替换算法，尽量保留原字体颜色样式。
   - **PPT 覆盖范围**：普通文本框、组合形状、表格单元格、演讲者备注页。
   - **支持 Dry-Run 预检**：执行前返回每个文件每条规则的命中次数及上下文片段，确认后再生成替换后的新文件。
3. **文档 / 幻灯片批量合并 (`merge-word` / `merge-ppt`)**
   - `merge-word`：按指定顺序合并多份 `.docx`，可选 `page_break_between: bool`（默认 true），复制正文段落、表格及嵌入图片关系，并保留基础加粗/字号/对齐属性；对复杂分节/页眉差异在审计日志给出提示。
   - `merge-ppt`：以首份 PPT 为基准尺寸和母版，按顺序追加后续 PPT 的幻灯片（复制 shapes 与图片/媒体关系）；若发现后续文件幻灯片宽高比不一致，在警告中明确标注。
4. **统一离线格式转换 (`convert`)**
   - 探测本机 LibreOffice（优先环境变量 `OFFICEWB_SOFFICE_PATH`，其次 `PATH` 中 `soffice`，其次 Windows 常见安装目录 `C:\Program Files\LibreOffice\program\soffice.com`）。
   - **关键 Windows 并发与锁隔离**：每次调用必须传入独立临时用户目录 `-env:UserInstallation=file:///<temp_profile>` 并通过应用级互斥锁串行化调用，彻底避免“用户电脑正开着 LibreOffice 导致无头转换无响应/失败”的经典坑。
   - 支持：`docx/xlsx/pptx/doc/xls/ppt → pdf`、`doc/xls/ppt → docx/xlsx/pptx`、`pdf/docx/pptx → 逐页 PNG`（由 `pypdfium2` 在 200 DPI 渲染，可选通过 `Pillow` 纵向拼成长图 `long_image.png`）。
   - 未检测到 LibreOffice 时，`/api/system/capabilities` 返回 `libreoffice_available: false`，前端置灰相关转换选项并提示安装路径说明，**其余全部 Excel/Word/PPT 自动化功能完全正常**。

---

### 5.4 模块四：可复用工作流「配方」引擎 (`pipeline_engine.py`)

#### 5.4.1 声明式 YAML/JSON 配方结构

```yaml
version: "1.0"
id: monthly_report_flow
name: "月度经营汇报一键流水线"
description: "合并多部门 Excel → 分组汇总 → 渲染 Word 月报与 PPT 看板 → 导出 PDF"
inputs:
  dept_excels:
    type: file_list          # file | file_list | string
    accept: [".xlsx"]
    label: "各部门数据表（可多选）"
  word_template:
    type: file
    accept: [".docx"]
    label: "Word 月报模板"
  ppt_template:
    type: file
    accept: [".pptx"]
    label: "PPT 汇报母版"
  report_month:
    type: string
    default: "2026年12月"
    label: "汇报月份"
steps:
  - id: merge_depts
    action: excel.merge
    params:
      files: "${inputs.dept_excels}"
      align: "union"
      add_source_cols: true
  - id: agg_summary
    action: excel.aggregate
    params:
      file: "${steps.merge_depts.primary_output}"
      group_by: ["部门"]
      aggregations:
        - { column: "销售额", func: "sum" }
        - { column: "完成率", func: "mean" }
  - id: make_word
    action: template.render_word
    params:
      template: "${inputs.word_template}"
      excel_file: "${steps.agg_summary.primary_output}"
      mode: "grouped"
      group_column: "_all_"
      extra_context:
        汇报月份: "${inputs.report_month}"
  - id: make_ppt
    action: template.render_ppt
    params:
      template: "${inputs.ppt_template}"
      excel_file: "${steps.agg_summary.primary_output}"
      mode: "dashboard_refresh"
      extra_context:
        汇报月份: "${inputs.report_month}"
      table_bindings:
        - slide_index: 2
          shape_name_or_index: 0
          include_header: false
      chart_bindings:
        - target_type: "placeholder_chart"
          placeholder_name: "dept_sales"
          category_column: "部门"
          series_columns: ["销售额_sum"]
          chart_type: "bar"
          title: "各部门销售额汇总"
  - id: export_pdf
    action: docs.convert
    optional_if_no_libreoffice: true
    params:
      files:
        - "${steps.make_word.primary_output}"
        - "${steps.make_ppt.primary_output}"
      target_format: "pdf"
```

#### 5.4.2 配方安全与执行语义
- **白名单动作表**：仅允许执行已注册的 12 个确定性核心动作（`excel.merge/split/clean/diff/aggregate`、`template.render_word/render_ppt`、`docs.extract_word_tables/batch_replace/merge_word/merge_ppt/convert`），严禁 `eval`/shell 执行。
- **引用解析**：仅支持 `${inputs.<name>}` 与 `${steps.<step_id>.primary_output}` / `${steps.<step_id>.outputs}`，启动前静态检查有向无环依赖与必填输入，发现断链立即报错不执行。
- **异常与部分失败门禁策略（设计拍板）**：
  - 每个步骤支持声明 `on_partial_success: "continue" | "stop"`（默认 `"stop"`，确保多表合并等上游出现损坏文件时不会静默产出错漏报表）与 `fail_on_anomalies: bool`（默认 `false`；设为 `true` 时，若步骤产生校验异常行或模板缺失必填变量，则立即阻断后续步骤并将流水线状态标为 `blocked_by_validation`）。
  - 在内置 `hr_batch_docs_flow.yaml` 中，`excel.clean` 默认启用 `drop_invalid_rows: true`，合格员工继续自动生成 Word 通知与 PPT 证书，异常行被隔离至 `校验异常行` Sheet 并在运行报告首页高亮提示人工复核。
- **用户自定义配方存储**：保存在工作目录 `user_recipes/*.yaml`，支持 Web 界面可视化新建/编辑步骤、导入导出 YAML、一键重跑以及用 `officewb pipeline run` 命令行定时调度。
- **内置 3 套示例配方**（附带由 `samples/generate_samples.py` 生成的中文演示 Excel/Word/PPT 样例文件）：
  1. `monthly_report_flow.yaml`（月度经营汇报流）
  2. `hr_batch_docs_flow.yaml`（人事/行政批量发函制证流：清洗隔离异常名单 → 批量套打 Word 通知 + PPT 证书 → 导 PDF）
  3. `form_collect_flow.yaml`（Word 登记表反向汇总流：批量提取多份 Word 登记表 → 生成 Excel 台账与漏填清单）

---

## 6. 本地 Web 工作台与 CLI 交互设计

### 6.1 本地 Web 工作台（视觉与交互方向）
- **视觉定调**：克制的浅色“纸面办公工具台”风格（白底微灰功能分区 + 清晰的蓝灰功能强调色 + 等宽数字排版），无任何 AI 营销装饰、无紫蓝渐变、无冗余动画；中文优先，信息密度适中。
- **左侧固定导航（6 个区域）**：
  1. **工作台首页**：环境自检状态卡（Python 核心引擎 / LibreOffice 可用性 / 中文字体状态）、3 套内置场景一键加载体验入口、最近运行记录。
  2. **Excel 批处理**：5 个子页签（多表合并 / 按列拆表 / 清洗校验 / 双表对比 / 分组汇总）。
  3. **模板批量生成**：统一“① 上传 Excel + Word/PPT 模板（可选附带图片或图片 ZIP 包）→ ② 自动扫描占位符/表格/图表目标并完成字段映射与看板绑定预检 → ③ 命名与导出选项 → ④ 执行并打包下载”四步流。
  4. **Word & PPT 工具箱**：Word 表格反向提取 / 跨文档批量替换（带命中预检）/ 批量合并 / 格式转换与长图生成。
  5. **工作流配方**：查看内置与自定义配方、**基于统一 Schema 驱动的可视化步骤编排编辑器**（后端通过 `GET /api/actions/schema` 提供 12 个动作的轻量参数表单定义，前端复用同一套 Vanilla JS 动态表单组件，实现下拉引用 `${inputs.*}`/`${steps.*}` 与嵌套列表增删，让不懂代码的办公人员无需手写 YAML；同时右上角提供“YAML 源码模式 / 导入导出”开关供进阶用户使用）、一键上传文件运行流水线并逐步骤展示状态。
  6. **运行历史与日志**：按时间查看历史任务、展开逐文件处理状态/警告明细、重新下载单文件或整包 ZIP、一键清理过期历史。
- **离线自包含**：所有 CSS/JS/SVG 图标均存放在 `src/office_workbench/web/static/`，断网环境下 100% 正常渲染。

### 6.2 CLI 命令行接口（与 Web 共享同一内核）
- 启动 Web 工作台：`officewb serve [--host 127.0.0.1] [--port 8765] [--no-browser]`
- 环境自检：`officewb doctor`（检查核心库版本、LibreOffice 路径、可用中文字体）
- 样例生成：`officewb init-samples --out ./demo_data`（一键生成完整中文示例文件，便于试用与回归验证）
- Excel 子命令：`officewb excel merge|split|clean|diff|aggregate ...`
- 模板子命令：`officewb template inspect|render-word|render-ppt ...`
- 文档子命令：`officewb docs extract-tables|replace|merge-word|merge-ppt|convert ...`
- 流水线子命令：`officewb pipeline list|validate|run <recipe.yaml> --input k=v ...`
- 全部 CLI 命令支持 `--json` 输出结构化 `RunReport`，便于被 Windows 任务计划或外部脚本集成。

---

## 7. 安全、性能与质量验收标准

### 7.1 安全与稳健性边界
- **默认仅监听回环地址 `127.0.0.1`**（不暴露公网；若用户手动指定 `--host 0.0.0.0` 供局域网使用，控制台输出醒目安全提示）。
- **上传与路径安全**：严格校验扩展名白名单（`.xlsx/.docx/.pptx/.doc/.xls/.ppt/.png/.jpg/.jpeg/.zip/.yaml/.json`，其中 `.zip` 仅限图片素材槽位且解压时执行严格 Zip Slip 路径检查与单包大小/文件数上限控制）；所有用户传入文件名经过 basename 清洗与规范化，禁止路径穿越（`..` 或盘符跳转）；单文件上传大小默认上限 100MB（可通过配置调整）。
- **并发任务处理**：Web 端大批量任务（如 100 份套打 + LibreOffice 转 PDF）通过后台线程池执行，前端轮询任务状态与进度（`GET /api/runs/{run_id}`），避免 HTTP 请求超时阻塞。

### 7.2 验收标准（Verification Criteria）
实现完成后须通过以下真实自动化测试（`pytest` + 真实生成文件校验，不只测 mock）：
1. **单元测试与内核测试**：覆盖全部 12 个核心动作的正常路径与边界异常（重复主键报错、跨 Run 占位符保真替换、非法文件名清洗、损坏文件容错、缺失列预检告警、中文字体图表无乱码、Word 表格反向提取含缺失校验）。
2. **端到端配方验证**：真实运行内置全部 3 套示例配方（基于 `samples/generate_samples.py` 产出的中文 Excel/Word/PPT），反读生成的 `.xlsx`/`.docx`/`.pptx`/`.pdf`/`.png` 验证内容正确性与文件非空。
3. **API 与 CLI 联调验证**：用 `httpx` / `TestClient` 覆盖所有 Web API（上传、预检、执行、轮询、下载 ZIP、配方 CRUD、运行历史）以及 `Click` `CliRunner` 覆盖核心 CLI 子命令。
4. **本地浏览器实测**：真实启动 `officewb serve`，在浏览器中核验界面离线无报错（无外部 CDN 请求、无 JS console error），实际走通至少两条典型办公操作与下载。

---

## 8. 留给实现阶段自主决定的细节（Left to Builder）

以下工程细节无需再次向用户确认，实现者在编写计划与代码时可直接按最佳实践拍板：
- FastAPI 内部异步任务管理器采用标准库 `concurrent.futures.ThreadPoolExecutor` + 内存/磁盘 `run_report.json` 状态持久化（重启后历史记录仍可从 `runs/` 目录自动扫描恢复，无需额外数据库）。
- 前端 CSS 变量色板、具体组件交互微调（如拖拽区提示文案、空态卡片布局、步骤折叠样式）。
- 表格自动列宽估算算法（中文字符按 2 单位宽度、英文按 1 单位宽度并设上下限）。
- 打包辅助脚本 `start.bat`（Windows 一键检测 Python 环境、启动 `officewb serve` 并打开默认浏览器）与 `.gitignore` 配置。
- `pyproject.toml` 中的依赖版本下界与开发测试依赖分组。
