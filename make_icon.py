"""Draws assets/course_file.ico and .png (run once; the files are shipped with the app)."""

from pathlib import Path

from PIL import Image, ImageDraw

HERE = Path(__file__).resolve().parent / "assets"


def draw(size: int = 1024) -> Image.Image:
    s = size / 256
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle([8 * s, 8 * s, 248 * s, 248 * s], radius=52 * s, fill="#16324F")
    # folder: tab and front
    d.rounded_rectangle([40 * s, 62 * s, 120 * s, 96 * s], radius=12 * s, fill="#F5B841")
    d.rounded_rectangle([40 * s, 80 * s, 216 * s, 208 * s], radius=16 * s, fill="#FFC94D")
    # checklist sheet with two ticked lines
    d.rounded_rectangle([72 * s, 104 * s, 184 * s, 188 * s], radius=8 * s, fill="#FFFFFF")
    for y in (126, 160):
        d.line([(84 * s, (y) * s), (92 * s, (y + 8) * s), (106 * s, (y - 8) * s)], fill="#0F7B8A", width=int(8 * s), joint="curve")
    d.rounded_rectangle([116 * s, 122 * s, 172 * s, 131 * s], radius=4.5 * s, fill="#16324F")
    d.rounded_rectangle([116 * s, 156 * s, 162 * s, 165 * s], radius=4.5 * s, fill="#16324F")
    return img


if __name__ == "__main__":
    HERE.mkdir(exist_ok=True)
    big = draw()
    big.resize((256, 256), Image.LANCZOS).save(
        HERE / "course_file.ico", sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
    )
    big.resize((128, 128), Image.LANCZOS).save(HERE / "course_file.png")
    print("Saved", HERE / "course_file.ico", "and", HERE / "course_file.png")
