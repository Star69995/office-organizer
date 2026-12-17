"""Draw assets/icon.ico (same mark as the logo in the UI header)."""

from pathlib import Path

from PIL import Image, ImageDraw

S = 512
img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
d = ImageDraw.Draw(img)
blue, white = (43, 111, 220, 255), (255, 255, 255, 255)
d.rounded_rectangle((0, 0, S - 1, S - 1), radius=S * 0.25, fill=blue)
u = S / 40
d.polygon([(12 * u, 9 * u), (24 * u, 9 * u), (30 * u, 15 * u), (30 * u, 32 * u), (11 * u, 32 * u), (11 * u, 10 * u)], fill=white)
d.polygon([(24 * u, 9 * u), (24 * u, 15 * u), (30 * u, 15 * u)], fill=(200, 218, 248, 255))
for y, x2 in ((20, 27), (24, 27), (28, 22)):
    d.line([(15 * u, y * u), (x2 * u, y * u)], fill=blue, width=int(1.8 * u))
out = Path(__file__).resolve().parent.parent / "assets"
out.mkdir(exist_ok=True)
img.save(out / "icon.ico", sizes=[(16, 16), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
print(out / "icon.ico")
