# OfficeWorkbench（织办工作台）

![OfficeWorkbench 织办工作台封面预览](assets/readme-cover.png)

纯本地、**零 AI**、确定性、面向真实办公痛点的 **Word / PPT / Excel** 自动化工作台（本地 Web 界面 + CLI 双引擎，支持 **Windows / macOS / Linux** 多端免安装运行）。

## 多端安装包下载（开箱即用，无需懂技术）

前往 [GitHub Releases](https://github.com/FuzzyLogic112/office-workbench/releases) 直接下载对应平台安装包，无需安装 Python 或 Microsoft Office：

| 平台 | 推荐安装包 | 使用方式 |
| --- | --- | --- |
| **Windows x64（全内置免安装）** | `OfficeWorkbench-v1.0.0-Windows-x64-Full-Portable.zip` | **最推荐**：已集成 Python 3.13 + 全部依赖 + 便携 LibreOffice，解压后双击 `织办工作台.exe` 即用（离线转 PDF 开箱即用） |
| **Windows x64（标准安装向导）** | `OfficeWorkbench-v1.0.0-Windows-x64-Setup.exe` | 双击下一步安装，自动创建开始菜单与桌面快捷方式 |
| **Windows x64（精简便携版）** | `OfficeWorkbench-v1.0.0-Windows-x64-Lite-Portable.zip` | 不含 LibreOffice，体积更小，Word / PPT / Excel 核心自动化全可用 |
| **macOS Apple Silicon (M1–M4)** | `OfficeWorkbench-v1.0.0-macOS-arm64.dmg` | 打开 `.dmg` 将 `OfficeWorkbench.app` 拖入「应用程序」双击启动 |
| **macOS Intel (x86_64)** | `OfficeWorkbench-v1.0.0-macOS-x64.dmg` | 打开 `.dmg` 将 `OfficeWorkbench.app` 拖入「应用程序」双击启动 |
| **Ubuntu / Debian Linux** | `office-workbench_1.0.0_amd64.deb` | `sudo apt install ./office-workbench_1.0.0_amd64.deb` 后从应用菜单启动 |
| **通用 Linux x64** | `OfficeWorkbench-v1.0.0-Linux-x64.tar.gz` | 解压后运行 `./start.sh` 启动 |

> 首次打开若触发系统安全提示：Windows 点击「更多信息 → 仍要运行」；macOS 右键应用点击「打开」（或执行 `xattr -cr /Applications/OfficeWorkbench.app`）。

## 核心特性

- **100% 离线确定性**：不调用任何 AI / LLM / 云端 API，前端零外部 CDN，企业内网断网可用。
- **苹果旗舰「丝滑冰雾」界面 + 自定义配色工坊**：内置 6 套浅/暗色冰雾玻璃主题预设，支持实时自调主强调色、画布底色、冰雾氛围色、玻璃通透度/模糊度、圆角与动效，自带 WCAG 对比度检测、自定义配色保存及 JSON 团队共享导入导出。
- **原文件只读保护**：每次任务输出至独立 `runs/<timestamp>_<id>/outputs/` 沙箱目录，附完整 `run_report.json` 审计日志，绝不修改或覆盖用户原始文档；生成表格支持浏览器内直接预览，图片支持缩略图灯箱放大。
- **四大核心模块**：
  1. **Excel & CSV 批处理中心**：原生支持 `.xlsx` 与 `.csv`（自动识别 UTF-8 / UTF-8-BOM / GB18030 中文编码），支持拖拽排序多表合并（自动填充数据区合并单元格、检测未缓存公式告警、重复列自动消歧）、按列拆表（保留表头样式）、规则清洗与校验、双表差异对比（4 页差异报告、币种/前导零精确判异、重复主键显式报错）、分组汇总统计（千分位格式 + 总计行 + 柱状图）。
  2. **模板批量生成引擎（Excel / CSV → Word / PPT）**：先预检占位符与目标元素，再批量生成；Word 支持逐行套打与 `{%tr for %}` 分组明细循环及沙箱插图；PPT 支持跨 Run 样式保真替换、逐行独立文件、单页克隆合集，以及免写 JSON 的可视化数据看板（标量指标 + 保留原表头填充表格 + 原生图表换数 + 300 DPI 中文图表渲染）。
  3. **Word & PPT 批量工具箱**：Word 登记表反向批量提取到 Excel 台账（含不规则表格防护与必填漏项质检）、跨文档查找替换（覆盖正文/超链接/表格/页眉页脚/PPT 备注，支持干跑预检）、拖拽排序 Word/PPT 批量合并（跨包媒体自动去重隔离）、基于本机 LibreOffice 与 `pypdfium2` 的离线格式转换（PDF / 现代 OOXML / PNG / 纵向长图）。
  4. **声明式工作流「配方」引擎**：12 个白名单动作自由串联（YAML/JSON），支持可视化步骤编辑器与一键重跑；内置 3 套即开即用的办公示例流水线。

## 快速开始

### 方式一：全内置免安装绿色版（推荐给非技术同事，双击即用）

无需安装 Python、无需 `pip`、无需安装 Microsoft Office 或 LibreOffice：

1. 直接分发构建好的 `dist/织办工作台/` 文件夹（或压缩包 `dist/织办工作台_全内置免安装版.zip` 解压到任意目录）。
2. 双击目录里的 **`织办工作台.exe`**，弹出轻量本地控制卡后会自动打开浏览器工作台。
3. 所有 Python 运行时、三件套文档引擎与便携 LibreOffice 均已集成在目录内；不使用时点击控制卡上的「安全退出」即可彻底关闭本地服务。

> 如需在开发机上重新打包分发包，运行：
> ```bash
> # 全内置免安装版（含便携 LibreOffice，支持全离线转 PDF / 旧格式转换）+ 自动输出 .zip
> python scripts/build_portable.py --zip
>
> # 精简免安装版（不含 LibreOffice，体积更小，核心三件套功能全可用）
> python scripts/build_portable.py --lite --zip
> ```

### 方式二：源码开发模式

#### 1. 安装

```bash
pip install -e .
```

#### 2. 启动本地 Web 工作台

Windows 直接双击 `start.bat`，或在终端执行：

```bash
officewb serve --host 127.0.0.1 --port 8765
```

浏览器将自动打开 `http://127.0.0.1:8765`。

#### 3. 命令行（CLI）常用示例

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
