from __future__ import annotations

from pathlib import Path

from PIL import Image, ImageDraw


def generate_app_icon(out_path: Path) -> Path:
    """Create a crisp multi-resolution Windows .ico matching the Apple Ice-Mist sapphire brand mark."""
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    size = 256
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)

    # Rounded sapphire squircle background
    draw.rounded_rectangle([12, 12, size - 12, size - 12], radius=58, fill=(0, 113, 227, 255))
    # Subtle top optical highlight rim
    draw.rounded_rectangle([16, 16, size - 16, size - 16], radius=54, outline=(180, 220, 255, 110), width=4)

    # Four-pane precision grid symbol (white)
    stroke = (255, 255, 255, 245)
    w = 14
    draw.rounded_rectangle([54, 54, 118, 118], radius=16, outline=stroke, width=w)
    draw.rounded_rectangle([138, 54, 202, 118], radius=16, outline=stroke, width=w)
    draw.rounded_rectangle([54, 138, 118, 202], radius=16, outline=stroke, width=w)
    # Plus mark in bottom-right quadrant
    draw.rounded_rectangle([140, 163, 200, 177], radius=7, fill=stroke)
    draw.rounded_rectangle([163, 140, 177, 200], radius=7, fill=stroke)

    img.save(
        out_path,
        format="ICO",
        sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)],
    )
    return out_path


if __name__ == "__main__":
    p = generate_app_icon(Path(__file__).resolve().parent / "app.ico")
    print(f"Generated icon: {p}")
