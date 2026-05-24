"""Generate Teams app icons: color.png (192x192) and outline.png (32x32)"""
from PIL import Image, ImageDraw, ImageFont
from pathlib import Path

HERE = Path(__file__).resolve().parent
PURPLE = (75, 83, 188, 255)   # Teams brand purple
WHITE = (255, 255, 255, 255)

# Color icon — 192x192, white envelope on Teams purple
img = Image.new("RGBA", (192, 192), PURPLE)
d = ImageDraw.Draw(img)
# Rounded rect background already (just solid). Draw an envelope shape.
# Envelope body
d.rounded_rectangle((36, 60, 156, 138), radius=10, fill=WHITE)
# Envelope flap (triangle)
d.polygon([(36, 66), (96, 110), (156, 66)], fill=PURPLE)
d.polygon([(36, 66), (96, 110), (156, 66)], outline=WHITE, width=2)
# Inner outline
d.rounded_rectangle((36, 60, 156, 138), radius=10, outline=PURPLE, width=2)
img.save(HERE / "color.png")

# Outline icon — 32x32, transparent bg, white-only envelope (Teams masks it)
img = Image.new("RGBA", (32, 32), (0, 0, 0, 0))
d = ImageDraw.Draw(img)
d.rounded_rectangle((4, 9, 28, 25), radius=2, outline=WHITE, width=2)
d.line([(4, 11), (16, 19), (28, 11)], fill=WHITE, width=2)
img.save(HERE / "outline.png")

print("Wrote color.png and outline.png to", HERE)
