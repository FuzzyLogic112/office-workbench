from __future__ import annotations

import os
from dataclasses import dataclass, field
from pathlib import Path

from office_workbench import runtime

ALLOWED_EXTENSIONS: frozenset[str] = frozenset(
    {
        ".xlsx",
        ".xlsm",
        ".csv",
        ".docx",
        ".pptx",
        ".doc",
        ".xls",
        ".ppt",
        ".pdf",
        ".png",
        ".jpg",
        ".jpeg",
        ".zip",
        ".yaml",
        ".yml",
        ".json",
    }
)

IMAGE_EXTENSIONS: frozenset[str] = frozenset({".png", ".jpg", ".jpeg"})


@dataclass
class AppConfig:
    base_dir: Path | None = None
    runs_dir: Path | None = None
    recipes_dir: Path | None = None
    user_recipes_dir: Path | None = None
    max_upload_bytes: int = 100 * 1024 * 1024  # 100 MB
    max_zip_files: int = 500
    max_zip_unpacked_bytes: int = 200 * 1024 * 1024  # 200 MB
    soffice_path: str | None = field(default_factory=lambda: os.environ.get("OFFICEWB_SOFFICE_PATH"))

    def __post_init__(self) -> None:
        explicit_base = self.base_dir is not None
        if explicit_base:
            self.base_dir = Path(self.base_dir).resolve()
            data_root = self.base_dir
            bundle_root = self.base_dir
        else:
            bundle_root = runtime.get_bundle_dir()
            data_root = runtime.get_writable_data_dir(runtime.get_app_dir()) if runtime.is_frozen() else bundle_root
            self.base_dir = data_root

        if self.runs_dir is None:
            env_runs = os.environ.get("OFFICEWB_RUNS_DIR")
            self.runs_dir = Path(env_runs).resolve() if env_runs else (data_root / "runs")
        else:
            self.runs_dir = Path(self.runs_dir).resolve()

        if self.recipes_dir is None:
            self.recipes_dir = bundle_root / "recipes"
        else:
            self.recipes_dir = Path(self.recipes_dir).resolve()

        if self.user_recipes_dir is None:
            env_ur = os.environ.get("OFFICEWB_USER_RECIPES_DIR")
            self.user_recipes_dir = Path(env_ur).resolve() if env_ur else (data_root / "user_recipes")
        else:
            self.user_recipes_dir = Path(self.user_recipes_dir).resolve()


def get_config(base_dir: Path | None = None) -> AppConfig:
    if base_dir is not None:
        return AppConfig(base_dir=base_dir)
    return AppConfig()
