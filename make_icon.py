"""Draws assets/course_file.ico and .png (run once; the files are shipped with the app)."""

from pathlib import Path

from PIL import Image, ImageDraw

HERE = Path(__file__).resolve().parent / "assets"


def draw(size: int = 1024) -> Image.Image:
    s = size / 256
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle([8 * s, 8 * s, 248 * s, 248 * s], radius=52 * s, fill="#16324F")
    # folder
    d.rounded_rectangle([44 * s, 74 * s, 120 * s, 110 * s], radius=12 * s, fill="#F5B841")
    d.rounded_rectangle([44 * s, 92 * s, 212 * s, 194 * s], radius=16 * s, fill="#FFC94D")
    # tick
    d.ellipse([140 * s, 136 * s, 228 * s, 224 * s], fill="#0F7B8A", outline="#16324F", width=int(7 * s))
    d.line([(160 * s, 181 * s), (178 * s, 199 * s), (209 * s, 160 * s)], fill="#FFFFFF", width=int(13 * s), joint="curve")
    return img


if __name__ == "__main__":
    HERE.mkdir(exist_ok=True)
    big = draw()
    big.resize((256, 256), Image.LANCZOS).save(
        HERE / "course_file.ico", sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
    )
    big.resize((128, 128), Image.LANCZOS).save(HERE / "course_file.png")
    print("Saved", HERE / "course_file.ico", "and", HERE / "course_file.png")
