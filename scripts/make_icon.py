"""Generate the WordGit app icon (assets/icon.png + assets/icon.ico)."""
from pathlib import Path
from PIL import Image, ImageDraw, ImageFilter

ROOT = Path(__file__).resolve().parent.parent
ASSETS = ROOT / "assets"
ASSETS.mkdir(exist_ok=True)
S = 1024


def lerp(a, b, t):
    return int(round(a + (b - a) * t))


def main():
    # Background gradient masked to a rounded square.
    bg = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    grad = Image.new("RGBA", (S, S), (0, 0, 0, 255))
    gpx = grad.load()
    for y in range(S):
        for x in range(S):
            t = max(0.0, min(1.0, (x * 0.35 + y * 0.65) / S))
            gpx[x, y] = (
                lerp(56, 25, t),
                lerp(104, 43, t),
                lerp(80, 34, t),
                255,
            )
    mask = Image.new("L", (S, S), 0)
    md = ImageDraw.Draw(mask)
    md.rounded_rectangle((52, 52, S - 52, S - 52), radius=210, fill=255)
    bg.paste(grad, (0, 0), mask)

    # Soft inner highlight border.
    d = ImageDraw.Draw(bg)
    d.rounded_rectangle((56, 56, S - 56, S - 56), radius=206, outline=(255, 255, 255, 38), width=8)

    # Document sheet with soft drop shadow.
    shadow = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    sd = ImageDraw.Draw(shadow)
    sd.rounded_rectangle((248, 190, 678, 862), radius=54, fill=(0, 0, 0, 110))
    shadow = shadow.filter(ImageFilter.GaussianBlur(26))
    bg.alpha_composite(shadow)

    d = ImageDraw.Draw(bg)
    d.rounded_rectangle((236, 166, 666, 838), radius=54, fill=(246, 241, 228, 255))
    # folded-looking top corner accent
    d.rounded_rectangle((236, 166, 666, 238), radius=54, fill=(238, 231, 213, 255))
    d.rectangle((236, 220, 666, 238), fill=(238, 231, 213, 255))

    # Text lines on the sheet.
    ink = (32, 72, 54, 255)
    d.rounded_rectangle((316, 296, 586, 332), radius=18, fill=ink)
    d.rounded_rectangle((316, 384, 586, 414), radius=15, fill=(148, 166, 152, 255))
    d.rounded_rectangle((316, 456, 512, 486), radius=15, fill=(148, 166, 152, 255))
    d.rounded_rectangle((316, 528, 556, 558), radius=15, fill=(148, 166, 152, 255))
    # green changed line + red removed line (diff hint)
    d.rounded_rectangle((316, 622, 540, 656), radius=17, fill=(106, 188, 141, 255))
    d.rounded_rectangle((316, 706, 482, 740), radius=17, fill=(228, 150, 140, 255))

    # Git branch path on the right.
    branch = (151, 218, 177, 255)
    path = [(648, 700), (816, 700), (816, 360)]
    d.line(path, fill=branch, width=44, joint="curve")
    for p in path:
        d.ellipse((p[0] - 22, p[1] - 22, p[0] + 22, p[1] + 22), fill=branch)

    def node(cx, cy, r, fill, outline=(25, 42, 34, 255), ow=16):
        d.ellipse((cx - r, cy - r, cx + r, cy + r), fill=outline)
        d.ellipse((cx - r + ow, cy - r + ow, cx + r - ow, cy + r - ow), fill=fill)

    node(816, 332, 66, (246, 241, 228, 255))
    node(648, 700, 66, (151, 218, 177, 255))
    # small center dot to make the top node read as a commit
    d.ellipse((816 - 18, 332 - 18, 816 + 18, 332 + 18), fill=(47, 107, 79, 255))

    icon = bg.resize((512, 512), Image.LANCZOS)
    icon.save(ASSETS / "icon.png")
    bg.save(ASSETS / "icon.ico", sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
    print("icons written to", ASSETS)


if __name__ == "__main__":
    main()