from __future__ import annotations

from pathlib import Path

from PIL import Image, ImageDraw


def _render_brand_image(size: int = 512) -> Image.Image:
    """Render crisp Apple Ice-Mist sapphire brand mark at requested resolution."""
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    s = size / 256.0

    # Rounded sapphire squircle background
    draw.rounded_rectangle([12 * s, 12 * s, size - 12 * s, size - 12 * s], radius=58 * s, fill=(0, 113, 227, 255))
    # Subtle top optical highlight rim
    draw.rounded_rectangle(
        [16 * s, 16 * s, size - 16 * s, size - 16 * s],
        radius=54 * s,
        outline=(180, 220, 255, 115),
        width=max(2, int(round(4 * s))),
    )

    # Four-pane precision grid symbol (white)
    stroke = (255, 255, 255, 245)
    w = max(4, int(round(14 * s)))
    draw.rounded_rectangle([54 * s, 54 * s, 118 * s, 118 * s], radius=16 * s, outline=stroke, width=w)
    draw.rounded_rectangle([138 * s, 54 * s, 202 * s, 118 * s], radius=16 * s, outline=stroke, width=w)
    draw.rounded_rectangle([54 * s, 138 * s, 118 * s, 202 * s], radius=16 * s, outline=stroke, width=w)
    # Plus mark in bottom-right quadrant
    draw.rounded_rectangle([140 * s, 163 * s, 200 * s, 177 * s], radius=7 * s, fill=stroke)
    draw.rounded_rectangle([163 * s, 140 * s, 177 * s, 200 * s], radius=7 * s, fill=stroke)
    return img


def generate_app_icon(out_path: Path) -> Path:
    """Create multi-resolution Windows .ico (plus sibling .png and macOS .icns)."""
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    img512 = _render_brand_image(512)
    img256 = img512.resize((256, 256), Image.Resampling.LANCZOS)

    img256.save(
        out_path,
        format="ICO",
        sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)],
    )
    png_path = out_path.with_suffix(".png")
    img256.save(png_path, format="PNG")

    icns_path = out_path.with_suffix(".icns")
    try:
        img512.save(icns_path, format="ICNS")
    except Exception:
        pass
    return out_path


if __name__ == "__main__":
    p = generate_app_icon(Path(__file__).resolve().parent / "app.ico")
    print(f"Generated icons in: {p.parent}")
