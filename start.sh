#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"
echo "正在启动 OfficeWorkbench（织办工作台）纯离线本地服务..."
python3 -m office_workbench.cli.main serve --host 127.0.0.1 --port 8765
