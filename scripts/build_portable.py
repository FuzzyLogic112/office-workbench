from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
sys.path.insert(0, str(ROOT / "packaging"))

from make_icon import generate_app_icon  # noqa: E402
from office_workbench.core.converter import detect_libreoffice  # noqa: E402

USER_GUIDE_TXT = """========================================
  织办工作台 · OfficeWorkbench 免安装便携版
========================================

【零安装，双击即用】
1. 直接双击本目录下的「织办工作台.exe」。
2. 稍等 2-3 秒，浏览器将自动打开工作台界面（完全本地离线运行，无需联网、无需安装 Python、无需安装 Microsoft Office）。
3. 如果不小心关掉了浏览器页面，在弹出的小状态窗点击「在浏览器中打开工作台」即可重新打开；不用时点击「安全退出」即可停止本地服务。

【文件安全承诺】
- 纯本地规则运行，不接入任何 AI，数据绝不上传网络。
- 所有处理结果保存在本目录的 runs/ 文件夹中，绝不修改或覆盖你的原始办公文件。

【首次上手推荐】
- 打开工作台首页后，可以直接点击「一键试跑样例」体验：
  1) 月度经营汇报一键流水线（多表合并 -> 汇总 -> Word 月报 + PPT 看板 -> PDF）
  2) 人事/行政批量发函制证流（名单清洗 -> Word 通知书 + PPT 荣誉证书）
  3) Word 登记表反向汇总台账（多份 Word 表格 -> Excel 台账 + 漏填清单）
- 点击页面右上角「丝滑冰雾 · 冰川蓝」按钮，可自由切换 6 套浅/暗色苹果冰雾主题或自定义配色方案。
"""


def _copy_portable_libreoffice(target_lo_dir: Path) -> Path | None:
    soffice = detect_libreoffice()
    if soffice is None:
        print("[跳过] 未检测到本机 LibreOffice，未内置 LibreOffice 便携引擎。")
        return None
    lo_root = soffice.resolve().parents[1]  # .../LibreOffice
    if not (lo_root / "program").is_dir():
        print(f"[跳过] 异常 LibreOffice 路径：{lo_root}")
        return None

    if target_lo_dir.exists():
        shutil.rmtree(target_lo_dir)
    target_lo_dir.mkdir(parents=True, exist_ok=True)

    # Copy core runtime folders; omit bulky help/readmes/gallery/wizards to save space safely
    for folder in ("program", "share", "presets"):
        src_sub = lo_root / folder
        if not src_sub.is_dir():
            continue
        dst_sub = target_lo_dir / folder
        if folder == "share":
            ignore = shutil.ignore_patterns("gallery", "wizards", "extensions", "autocorr", "template")
            shutil.copytree(src_sub, dst_sub, ignore=ignore)
        else:
            shutil.copytree(src_sub, dst_sub)

    print(f"[完成] 已集成便携 LibreOffice 至：{target_lo_dir}")
    return target_lo_dir


def _create_zip_archive(out_dir: Path, lite: bool) -> Path:
    # Remove any local test runs/logs before packaging a clean distribution zip
    for junk_name in ("runs", "user_recipes", "workbench.log"):
        junk = out_dir / junk_name
        if junk.is_dir():
            shutil.rmtree(junk, ignore_errors=True)
        elif junk.is_file():
            junk.unlink(missing_ok=True)

    suffix = "精简免安装版" if lite else "全内置免安装版"
    zip_path = ROOT / "dist" / f"织办工作台_{suffix}.zip"
    if zip_path.exists():
        zip_path.unlink()
    seven_zip = shutil.which("7z") or r"C:\Program Files\7-Zip\7z.exe"
    if Path(seven_zip).is_file():
        subprocess.run(
            [str(seven_zip), "a", "-tzip", "-mx=5", str(zip_path), str(out_dir)],
            check=True,
        )
    else:
        shutil.make_archive(str(zip_path.with_suffix("")), "zip", root_dir=str(ROOT / "dist"), base_dir="织办工作台")
    print(f"[完成] 分发压缩包：{zip_path}（约 {zip_path.stat().st_size / (1024 * 1024):.1f} MB）")
    return zip_path


def main() -> int:
    parser = argparse.ArgumentParser(description="构建免安装便携版 织办工作台.exe")
    parser.add_argument("--lite", action="store_true", help="不内置 LibreOffice（体积更小，约 200MB）")
    parser.add_argument("--zip", dest="make_zip", action="store_true", help="构建完成后额外打包单文件 .zip 便于分发")
    parser.add_argument("--zip-only", action="store_true", help="跳过重新编译，清理测试残留后直接压缩现有 dist/织办工作台")
    args = parser.parse_args()

    out_dir = ROOT / "dist" / "织办工作台"
    if args.zip_only:
        if not (out_dir / "织办工作台.exe").is_file():
            print(f"[错误] 未找到已构建目录：{out_dir}")
            return 1
        _create_zip_archive(out_dir, lite=args.lite)
        return 0

    print("[1/4] 生成应用图标 packaging/app.ico ...")
    generate_app_icon(ROOT / "packaging" / "app.ico")

    print("[2/4] 调用 PyInstaller 打包全量 Python 离线运行环境 ...")
    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        str(ROOT / "packaging" / "office_workbench.spec"),
    ]
    proc = subprocess.run(cmd, cwd=str(ROOT), check=False)
    if proc.returncode != 0:
        print(f"[错误] PyInstaller 构建失败，退出码 {proc.returncode}")
        return proc.returncode

    exe_path = out_dir / "织办工作台.exe"
    if not exe_path.is_file():
        print(f"[错误] 未找到输出可执行文件：{exe_path}")
        return 1

    print("[3/4] 写入免安装使用说明与便携转换引擎 ...")
    (out_dir / "双击使用说明.txt").write_text(USER_GUIDE_TXT.strip() + "\n", encoding="utf-8")

    if not args.lite:
        _copy_portable_libreoffice(out_dir / "runtime" / "LibreOffice")

    # Compute total size
    total_bytes = sum(f.stat().st_size for f in out_dir.rglob("*") if f.is_file())
    print(f"[统计] 便携版目录：{out_dir}（约 {total_bytes / (1024 * 1024):.1f} MB）")

    if args.make_zip:
        print("[4/4] 压缩便携分发包 (.zip) ...")
        _create_zip_archive(out_dir, lite=args.lite)
    else:
        print("[4/4] 跳过压缩步骤（如需生成单文件 .zip 请加 --zip）。")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
