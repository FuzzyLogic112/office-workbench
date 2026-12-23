from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from pathlib import Path
from typing import Any

import pypdfium2 as pdfium
from PIL import Image

from office_workbench import runtime
from office_workbench.config import AppConfig, get_config
from office_workbench.core.fonts import detect_cjk_font
from office_workbench.core.sandbox import RunSandbox
from office_workbench.models.common import FileResult, RunReport, WarningItem, utc_now_iso
from office_workbench.models.docs import ConvertParams

_SOFFICE_LOCK = threading.Lock()

_WINDOWS_SOFFICE_CANDIDATES: tuple[Path, ...] = (
    Path(r"C:\Program Files\LibreOffice\program\soffice.com"),
    Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
    Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.com"),
    Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
)

_MACOS_SOFFICE_CANDIDATES: tuple[Path, ...] = (
    Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
    Path("/opt/homebrew/bin/soffice"),
    Path("/usr/local/bin/soffice"),
)

_LINUX_SOFFICE_CANDIDATES: tuple[Path, ...] = (
    Path("/usr/bin/soffice"),
    Path("/usr/bin/libreoffice"),
    Path("/snap/bin/libreoffice"),
)


def detect_libreoffice(configured_path: str | None = None) -> Path | None:
    if configured_path:
        p = Path(configured_path)
        if p.is_file():
            return p
    env_p = os.environ.get("OFFICEWB_SOFFICE_PATH")
    if env_p and Path(env_p).is_file():
        return Path(env_p)
    # Prioritize bundled portable LibreOffice inside the standalone release folder
    for cand in runtime.get_bundled_libreoffice_candidates():
        if cand.is_file():
            return cand
    for cmd in ("soffice.com", "soffice", "libreoffice"):
        found = shutil.which(cmd)
        if found:
            return Path(found)
    if sys.platform.startswith("win"):
        platform_candidates = _WINDOWS_SOFFICE_CANDIDATES
    elif sys.platform == "darwin":
        platform_candidates = _MACOS_SOFFICE_CANDIDATES
    else:
        platform_candidates = _LINUX_SOFFICE_CANDIDATES
    for cand in platform_candidates:
        if cand.is_file():
            return cand
    return None


def _is_bundled_libreoffice(soffice: Path | None) -> bool:
    if soffice is None:
        return False
    resolved = soffice.resolve()
    return any(cand.resolve() == resolved for cand in runtime.get_bundled_libreoffice_candidates())


def get_capabilities(config: AppConfig | None = None) -> dict[str, Any]:
    cfg = config or get_config()
    soffice = detect_libreoffice(cfg.soffice_path)
    cjk_font = detect_cjk_font()
    return {
        "python_version": sys.version.split()[0],
        "libreoffice_available": soffice is not None,
        "libreoffice_bundled": _is_bundled_libreoffice(soffice),
        "libreoffice_path": str(soffice) if soffice else None,
        "cjk_font": cjk_font,
        "pdf_renderer": "pypdfium2",
        "ai_enabled": False,
        "offline_mode": True,
        "standalone_bundle": runtime.is_frozen(),
        "supported_formats": ["xlsx", "csv", "docx", "pptx", "pdf", "png"]
        + (["doc", "xls", "ppt"] if soffice else []),
    }


def _path_to_file_uri(path: Path) -> str:
    return path.resolve().as_uri()


def convert_via_libreoffice(
    src: Path,
    out_dir: Path,
    target_format: str = "pdf",
    soffice_path: Path | None = None,
    timeout_seconds: int = 120,
) -> Path:
    src = Path(src).resolve()
    out_dir = Path(out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    soffice = soffice_path or detect_libreoffice()
    if soffice is None:
        raise RuntimeError(
            "未检测到本机 LibreOffice（soffice），无法执行 Office 格式转换。"
            "请安装 LibreOffice 或设置环境变量 OFFICEWB_SOFFICE_PATH。"
        )

    with _SOFFICE_LOCK:
        with tempfile.TemporaryDirectory(prefix="officewb_lo_") as prof_dir:
            profile_uri = _path_to_file_uri(Path(prof_dir))
            cmd = [
                str(soffice),
                f"-env:UserInstallation={profile_uri}",
                "--headless",
                "--norestore",
                "--nofirststartwizard",
                "--convert-to",
                target_format,
                "--outdir",
                str(out_dir),
                str(src),
            ]
            run_kwargs: dict[str, Any] = {
                "capture_output": True,
                "text": True,
                "timeout": timeout_seconds,
                "check": False,
            }
            no_window = getattr(subprocess, "CREATE_NO_WINDOW", 0)
            if no_window:
                run_kwargs["creationflags"] = no_window
            proc = subprocess.run(cmd, **run_kwargs)
            if proc.returncode != 0:
                err_msg = (proc.stderr or proc.stdout or "").strip()
                raise RuntimeError(f"LibreOffice 转换失败（退出码 {proc.returncode}）：{err_msg}")

    expected = out_dir / f"{src.stem}.{target_format}"
    if expected.is_file():
        return expected
    # Fallback: locate newly produced file with matching extension
    matches = sorted(out_dir.glob(f"{src.stem}*.{target_format}"), key=lambda p: p.stat().st_mtime, reverse=True)
    if matches:
        return matches[0]
    raise RuntimeError(f"LibreOffice 执行完成但未找到输出文件：{expected.name}")


def convert_to_pdf_via_libreoffice(
    src: Path,
    out_dir: Path,
    soffice_path: Path | None = None,
) -> Path:
    return convert_via_libreoffice(src, out_dir, target_format="pdf", soffice_path=soffice_path)


def render_pdf_to_pngs(
    pdf_path: Path,
    out_dir: Path,
    *,
    dpi: int = 200,
    stitch_long_image: bool = False,
    prefix: str | None = None,
) -> list[Path]:
    pdf_path = Path(pdf_path).resolve()
    out_dir = Path(out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    stem = prefix or pdf_path.stem
    scale = dpi / 72.0

    doc = pdfium.PdfDocument(str(pdf_path))
    rendered_paths: list[Path] = []
    pil_images: list[Image.Image] = []
    try:
        page_count = len(doc)
        for i in range(page_count):
            page = doc[i]
            bitmap = page.render(scale=scale)
            pil_img = bitmap.to_pil().convert("RGB")
            page_path = out_dir / f"{stem}_page_{i + 1:03d}.png"
            pil_img.save(page_path, format="PNG")
            rendered_paths.append(page_path)
            if stitch_long_image:
                pil_images.append(pil_img)
            else:
                pil_img.close()
            page.close()
    finally:
        doc.close()

    if stitch_long_image and pil_images:
        max_w = max(im.width for im in pil_images)
        total_h = sum(im.height for im in pil_images)
        canvas = Image.new("RGB", (max_w, total_h), color=(255, 255, 255))
        y_offset = 0
        for im in pil_images:
            x_offset = (max_w - im.width) // 2
            canvas.paste(im, (x_offset, y_offset))
            y_offset += im.height
            im.close()
        long_path = out_dir / f"{stem}_long_image.png"
        canvas.save(long_path, format="PNG")
        canvas.close()
        rendered_paths.append(long_path)

    return rendered_paths


def convert_documents(
    files: list[Path],
    params: ConvertParams,
    sandbox: RunSandbox,
    soffice_override: Path | None = None,
) -> RunReport:
    t0 = time.perf_counter()
    soffice = soffice_override or detect_libreoffice()
    warnings: list[WarningItem] = []
    file_results: list[FileResult] = []
    outputs: list[Path] = []

    needs_lo = any(
        Path(f).suffix.lower() != ".pdf" or params.target_format in {"docx", "xlsx", "pptx"}
        for f in files
    )
    if needs_lo and soffice is None:
        msg = "当前环境未检测到 LibreOffice，无法执行 Office 文档转换（PDF 转 PNG 仍可直接使用）。"
        report = RunReport(
            run_id=sandbox.run_id,
            action="docs.convert",
            status="failed",
            finished_at=utc_now_iso(),
            duration_ms=int((time.perf_counter() - t0) * 1000),
            params=params.model_dump(),
            error=msg,
        )
        sandbox.save_report(report)
        return report

    used_prefixes: set[str] = set()

    for fpath in files:
        fpath = Path(fpath)
        ext = fpath.suffix.lower()
        try:
            if params.target_format in {"png", "long_png"}:
                if ext == ".pdf":
                    pdf_src = fpath
                else:
                    pdf_src = convert_to_pdf_via_libreoffice(fpath, sandbox.temp_dir, soffice_path=soffice)
                stitch = params.target_format == "long_png"
                base_prefix = RunSandbox.sanitize_filename(fpath.stem, default="doc")
                prefix = base_prefix
                if prefix in used_prefixes:
                    ext_tag = ext.lstrip(".") or "file"
                    prefix = f"{base_prefix}_{ext_tag}"
                    idx_p = 2
                    while prefix in used_prefixes:
                        prefix = f"{base_prefix}_{ext_tag}_{idx_p}"
                        idx_p += 1
                used_prefixes.add(prefix)
                imgs = render_pdf_to_pngs(
                    pdf_src,
                    sandbox.outputs_dir,
                    dpi=params.dpi,
                    stitch_long_image=stitch,
                    prefix=prefix,
                )
                if stitch and imgs:
                    long_file = imgs[-1]
                    outputs.append(long_file)
                    # Also keep individual pages in outputs list after primary
                    outputs.extend(imgs[:-1])
                    file_results.append(
                        FileResult(
                            input_name=fpath.name,
                            status="success",
                            output_path=str(long_file),
                            meta={"pages": len(imgs) - 1},
                        )
                    )
                else:
                    outputs.extend(imgs)
                    file_results.append(
                        FileResult(
                            input_name=fpath.name,
                            status="success",
                            output_path=str(imgs[0]) if imgs else None,
                            meta={"pages": len(imgs)},
                        )
                    )
            else:
                converted = convert_via_libreoffice(
                    fpath,
                    sandbox.temp_dir,
                    target_format=params.target_format,
                    soffice_path=soffice,
                )
                final_dest = sandbox.unique_output_path(converted.name)
                shutil.move(str(converted), str(final_dest))
                outputs.append(final_dest)
                file_results.append(FileResult(input_name=fpath.name, status="success", output_path=str(final_dest)))
        except Exception as exc:
            file_results.append(FileResult(input_name=fpath.name, status="failed", error=str(exc)))
            warnings.append(WarningItem(code="CONVERT_FAILED", message=f"文件 {fpath.name} 转换失败：{exc}", file=fpath.name))

    success_cnt = sum(1 for fr in file_results if fr.status == "success")
    failed_cnt = sum(1 for fr in file_results if fr.status == "failed")
    if success_cnt == 0:
        status = "failed"
    elif failed_cnt > 0:
        status = "partial_success"
    else:
        status = "success"

    primary: Path | None = outputs[0] if outputs else None
    if params.bundle_zip and len(outputs) > 1:
        bundle = sandbox.create_zip_bundle(outputs, zip_name="converted_outputs.zip")
        outputs.append(bundle)
        primary = bundle

    report = RunReport(
        run_id=sandbox.run_id,
        action="docs.convert",
        status=status,
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(),
        primary_output=str(primary) if primary else None,
        outputs=[str(p) for p in outputs],
        files=file_results,
        warnings=warnings,
        metrics={"converted_files": success_cnt, "failed_files": failed_cnt},
        error=None if success_cnt > 0 else "所有输入文件均转换失败",
    )
    sandbox.save_report(report)
    return report
