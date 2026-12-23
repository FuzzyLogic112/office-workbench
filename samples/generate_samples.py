from __future__ import annotations

import sys
from pathlib import Path

from office_workbench.samples import generate_all_samples

__all__ = ["generate_all_samples"]

if __name__ == "__main__":
    target = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("demo_data")
    result = generate_all_samples(target)
    total = sum(len(v) for v in result.values())
    print(f"已在 {target.resolve()} 生成 {total} 项演示样例文件/目录。")
