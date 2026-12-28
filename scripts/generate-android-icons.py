from PIL import Image, ImageDraw
from pathlib import Path

ROOT = Path("android/app/src/main/res")
NAVY = "#081A3A"
GOLD = "#F5BD36"
BLUE = "#75B8F2"

def draw_mark(size, background):
    scale = size / 512
    im = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    if background:
        # Rounded navy tile with a clean, high-contrast warehouse mark.
        r = int(104 * scale)
        d.rounded_rectangle((0, 0, size-1, size-1), radius=r, fill=NAVY)
    def pts(a):
        return [(int(x*scale), int(y*scale)) for x,y in a]
    width = max(3, int(20*scale))
    # Warehouse roof and frame.
    d.line(pts([(82,208),(256,86),(430,208)]), fill=GOLD, width=width, joint="curve")
    d.line(pts([(112,194),(112,420),(400,420),(400,194)]), fill=GOLD, width=width, joint="curve")
    # Shelving / warehouse shutter.
    d.line(pts([(150,255),(362,255)]), fill=BLUE, width=max(3,int(13*scale)))
    d.line(pts([(150,310),(362,310)]), fill=BLUE, width=max(3,int(13*scale)))
    d.line(pts([(150,365),(362,365)]), fill=BLUE, width=max(3,int(13*scale)))
    # Bold W-shaped warehouse mark.
    d.line(pts([(156,226),(207,390),(256,290),(305,390),(356,226)]), fill=GOLD, width=max(4,int(22*scale)), joint="curve")
    return im

# Legacy launcher icons for pre-adaptive Android launchers.
for density, px in [("mdpi",48),("hdpi",72),("xhdpi",96),("xxhdpi",144),("xxxhdpi",192)]:
    folder = ROOT / f"mipmap-{density}"
    folder.mkdir(parents=True, exist_ok=True)
    draw_mark(512, True).resize((px,px), Image.Resampling.LANCZOS).save(folder / "ic_launcher.png")

# Adaptive icon foreground uses transparent background and Android's safe center region.
draw_mark(512, False).save(ROOT / "drawable-nodpi" / "ic_launcher_foreground.png") if (ROOT / "drawable-nodpi").mkdir(parents=True, exist_ok=True) is None else None

values = ROOT / "values"
values.mkdir(parents=True, exist_ok=True)
(values / "ic_launcher_background.xml").write_text("""<resources><color name="ic_launcher_background">#081A3A</color></resources>""", encoding="utf-8")
adaptive = """<adaptive-icon xmlns:android="http://schemas.android.com/apk/res/android"><background android:drawable="@color/ic_launcher_background"/><foreground android:drawable="@drawable/ic_launcher_foreground"/></adaptive-icon>"""
adaptive_dir = ROOT / "mipmap-anydpi-v26"
adaptive_dir.mkdir(parents=True, exist_ok=True)
(adaptive_dir / "ic_launcher.xml").write_text(adaptive, encoding="utf-8")
(adaptive_dir / "ic_launcher_round.xml").write_text(adaptive, encoding="utf-8")
