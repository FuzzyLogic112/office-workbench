from __future__ import annotations

from functools import lru_cache

CJK_FONT_CANDIDATES: tuple[str, ...] = (
    "Microsoft YaHei",
    "SimHei",
    "SimSun",
    "DengXian",
    "Noto Sans CJK SC",
    "Source Han Sans SC",
    "PingFang SC",
    "WenQuanYi Zen Hei",
    "AR PL UMing CN",
)


@lru_cache(maxsize=1)
def detect_cjk_font() -> str | None:
    try:
        from matplotlib import font_manager

        available = {f.name for f in font_manager.fontManager.ttflist}
        for name in CJK_FONT_CANDIDATES:
            if name in available:
                return name
        for name in available:
            lower = name.lower()
            if any(tag in lower for tag in ("yahei", "simhei", "simsun", "noto sans cjk", "pingfang", "han sans")):
                return name
    except Exception:
        return None
    return None


def configure_matplotlib_cjk() -> str | None:
    font = detect_cjk_font()
    try:
        import matplotlib

        matplotlib.use("Agg", force=False)
        import matplotlib.pyplot as plt

        if font:
            plt.rcParams["font.sans-serif"] = [font, "DejaVu Sans"]
        plt.rcParams["axes.unicode_minus"] = False
    except Exception:
        return font
    return font
