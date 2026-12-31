from __future__ import annotations

import re
import textwrap
from pathlib import Path
from typing import Iterable, List, Optional, Tuple

from PIL import Image, ImageDraw, ImageFont


BASE_DIR = Path(__file__).resolve().parent
ASSET_DIR = BASE_DIR / "assets"
DOCS = [
    BASE_DIR / "USER_WORKFLOW.md",
    BASE_DIR / "SOFTWARE_CLASSES_DEPENDENCIES.md",
]

PAGE_W = 1240
PAGE_H = 1754
MARGIN_X = 92
MARGIN_Y = 86
LINE_COLOR = (30, 39, 46)
MUTED_COLOR = (93, 107, 120)
ACCENT = (23, 113, 137)
BG = (255, 255, 255)
CODE_BG = (244, 247, 249)


def font_path(name: str) -> Optional[str]:
    candidates = [
        Path("C:/Windows/Fonts") / name,
        Path("/usr/share/fonts/truetype/dejavu") / name,
        Path("/Library/Fonts") / name,
    ]
    for candidate in candidates:
        if candidate.exists():
            return str(candidate)
    return None


FONT_REG = font_path("arial.ttf") or font_path("DejaVuSans.ttf")
FONT_BOLD = font_path("arialbd.ttf") or font_path("DejaVuSans-Bold.ttf") or FONT_REG
FONT_MONO = font_path("consola.ttf") or font_path("DejaVuSansMono.ttf") or FONT_REG


def load_font(size: int, bold: bool = False, mono: bool = False) -> ImageFont.FreeTypeFont:
    path = FONT_MONO if mono else (FONT_BOLD if bold else FONT_REG)
    if path:
        return ImageFont.truetype(path, size=size)
    return ImageFont.load_default()


FONTS = {
    "h1": load_font(34, bold=True),
    "h2": load_font(25, bold=True),
    "h3": load_font(20, bold=True),
    "body": load_font(16),
    "bold": load_font(16, bold=True),
    "small": load_font(13),
    "code": load_font(14, mono=True),
}


def text_width(draw: ImageDraw.ImageDraw, text: str, font: ImageFont.ImageFont) -> int:
    box = draw.textbbox((0, 0), text, font=font)
    return box[2] - box[0]


def wrap_to_width(draw: ImageDraw.ImageDraw, text: str, font: ImageFont.ImageFont, max_width: int) -> List[str]:
    if not text.strip():
        return [""]

    words = text.split()
    lines: List[str] = []
    current = ""
    for word in words:
        trial = word if not current else f"{current} {word}"
        if text_width(draw, trial, font) <= max_width:
            current = trial
            continue

        if current:
            lines.append(current)
            current = word
        else:
            chunks = textwrap.wrap(word, width=42, break_long_words=True, break_on_hyphens=False)
            lines.extend(chunks[:-1])
            current = chunks[-1] if chunks else ""

    if current:
        lines.append(current)
    return lines


class PdfRenderer:
    def __init__(self) -> None:
        self.pages: List[Image.Image] = []
        self.page = self._new_page()
        self.draw = ImageDraw.Draw(self.page)
        self.x = MARGIN_X
        self.y = MARGIN_Y
        self.in_code = False

    def _new_page(self) -> Image.Image:
        return Image.new("RGB", (PAGE_W, PAGE_H), BG)

    def page_break(self) -> None:
        self.pages.append(self.page)
        self.page = self._new_page()
        self.draw = ImageDraw.Draw(self.page)
        self.x = MARGIN_X
        self.y = MARGIN_Y

    def ensure(self, height: int) -> None:
        if self.y + height > PAGE_H - MARGIN_Y:
            self.page_break()

    def add_spacer(self, height: int) -> None:
        self.ensure(height)
        self.y += height

    def add_text(
        self,
        text: str,
        font: ImageFont.ImageFont,
        fill: Tuple[int, int, int] = LINE_COLOR,
        indent: int = 0,
        gap: int = 8,
        bullet: Optional[str] = None,
        code: bool = False,
    ) -> None:
        max_width = PAGE_W - MARGIN_X * 2 - indent
        prefix = "" if bullet is None else f"{bullet} "
        prefix_w = text_width(self.draw, prefix, font) if prefix else 0
        wrapped = wrap_to_width(self.draw, text, font, max_width - prefix_w)
        line_h = int(font.size * 1.45)
        total_h = max(line_h, line_h * len(wrapped)) + gap
        self.ensure(total_h)

        if code:
            pad = 10
            box_h = line_h * len(wrapped) + pad * 2
            self.draw.rounded_rectangle(
                [MARGIN_X + indent - 4, self.y - 2, PAGE_W - MARGIN_X, self.y + box_h],
                radius=8,
                fill=CODE_BG,
            )
            start_y = self.y + pad
        else:
            start_y = self.y

        for idx, line in enumerate(wrapped):
            x = MARGIN_X + indent
            if idx == 0 and prefix:
                self.draw.text((x, start_y), prefix, font=font, fill=fill)
                x += prefix_w
            elif prefix:
                x += prefix_w
            self.draw.text((x, start_y), line, font=font, fill=fill)
            start_y += line_h

        self.y += total_h if not code else box_h + gap

    def add_heading(self, text: str, level: int) -> None:
        if level == 1:
            font = FONTS["h1"]
            self.ensure(62)
            self.draw.text((MARGIN_X, self.y), text, font=font, fill=ACCENT)
            self.y += 52
            self.draw.line((MARGIN_X, self.y, PAGE_W - MARGIN_X, self.y), fill=(217, 226, 232), width=2)
            self.y += 24
        elif level == 2:
            self.add_spacer(8)
            self.add_text(text, FONTS["h2"], fill=(20, 75, 90), gap=10)
        else:
            self.add_text(text, FONTS["h3"], fill=(35, 61, 70), gap=8)

    def add_image(self, image_path: Path, caption: str) -> None:
        if not image_path.exists():
            self.add_text(f"Image missing: {image_path}", FONTS["body"], fill=(160, 50, 50))
            return
        img = Image.open(image_path).convert("RGB")
        max_w = PAGE_W - MARGIN_X * 2
        max_h = 620
        scale = min(max_w / img.width, max_h / img.height, 1.0)
        new_size = (int(img.width * scale), int(img.height * scale))
        img = img.resize(new_size, Image.LANCZOS)
        self.ensure(img.height + 54)
        x = MARGIN_X + (max_w - img.width) // 2
        self.page.paste(img, (x, self.y))
        self.y += img.height + 10
        self.add_text(caption, FONTS["small"], fill=MUTED_COLOR, gap=14)

    def finish(self, out_path: Path) -> None:
        self.pages.append(self.page)
        first, rest = self.pages[0], self.pages[1:]
        first.save(out_path, "PDF", resolution=150, save_all=True, append_images=rest)


def strip_markdown_inline(text: str) -> str:
    text = re.sub(r"`([^`]+)`", r"\1", text)
    text = re.sub(r"\*\*([^*]+)\*\*", r"\1", text)
    text = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", text)
    return text


def render_markdown(md_path: Path, pdf_path: Path) -> None:
    renderer = PdfRenderer()
    lines = md_path.read_text(encoding="utf-8").splitlines()
    in_code = False

    for raw in lines:
        line = raw.rstrip()

        if line.strip() == "<!-- pagebreak -->":
            renderer.page_break()
            continue

        if line.strip().startswith("```"):
            in_code = not in_code
            if not in_code:
                renderer.add_spacer(5)
            continue

        if in_code:
            renderer.add_text(line or " ", FONTS["code"], code=True, gap=5)
            continue

        image_match = re.match(r"!\[([^\]]*)\]\(([^)]+)\)", line.strip())
        if image_match:
            caption, rel_path = image_match.groups()
            renderer.add_image((md_path.parent / rel_path).resolve(), caption)
            continue

        if not line.strip():
            renderer.add_spacer(8)
            continue

        heading = re.match(r"^(#{1,3})\s+(.+)$", line)
        if heading:
            renderer.add_heading(strip_markdown_inline(heading.group(2)), len(heading.group(1)))
            continue

        bullet = re.match(r"^\s*[-*]\s+(.+)$", line)
        if bullet:
            renderer.add_text(strip_markdown_inline(bullet.group(1)), FONTS["body"], indent=28, bullet="-")
            continue

        numbered = re.match(r"^\s*\d+\.\s+(.+)$", line)
        if numbered:
            renderer.add_text(strip_markdown_inline(numbered.group(1)), FONTS["body"], indent=28, bullet="*")
            continue

        if line.strip().startswith("|"):
            renderer.add_text(line, FONTS["code"], code=True, gap=5)
            continue

        renderer.add_text(strip_markdown_inline(line), FONTS["body"])

    renderer.finish(pdf_path)


def draw_gui_picture(out_path: Path) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    w, h = 1180, 760
    img = Image.new("RGB", (w, h), (236, 242, 244))
    d = ImageDraw.Draw(img)

    title = load_font(34, bold=True)
    hfont = load_font(20, bold=True)
    body = load_font(16)
    small = load_font(13)

    d.rounded_rectangle([24, 24, w - 24, h - 24], radius=18, fill=(248, 251, 252), outline=(195, 210, 217), width=2)
    d.rectangle([24, 24, w - 24, 118], fill=(28, 58, 66))
    d.text((58, 55), "DocTranslator", fill=(255, 255, 255), font=title)
    d.text((58, 94), "Document translation workflow", fill=(197, 221, 227), font=small)

    def card(x1: int, y1: int, x2: int, y2: int, heading: str) -> None:
        d.rounded_rectangle([x1, y1, x2, y2], radius=10, fill=(255, 255, 255), outline=(203, 216, 222), width=2)
        d.text((x1 + 18, y1 + 16), heading, fill=(23, 78, 92), font=hfont)

    def button(x1: int, y1: int, x2: int, y2: int, text: str, accent: bool = False) -> None:
        fill = (28, 132, 158) if accent else (235, 241, 244)
        outline = (28, 132, 158) if accent else (192, 205, 211)
        color = (255, 255, 255) if accent else (38, 50, 56)
        d.rounded_rectangle([x1, y1, x2, y2], radius=7, fill=fill, outline=outline, width=2)
        tw = d.textbbox((0, 0), text, font=body)[2]
        d.text((x1 + (x2 - x1 - tw) / 2, y1 + 10), text, fill=color, font=body)

    def field(x1: int, y1: int, x2: int, y2: int, text: str) -> None:
        d.rounded_rectangle([x1, y1, x2, y2], radius=6, fill=(246, 249, 250), outline=(204, 216, 222))
        d.text((x1 + 12, y1 + 10), text, fill=(88, 101, 108), font=body)

    card(58, 150, 556, 360, "Files")
    d.text((80, 205), "Input Files", fill=LINE_COLOR, font=body)
    button(184, 194, 302, 238, "Choose", accent=True)
    field(80, 248, 530, 292, "3 files selected: DOCX, DOCM, JSON")
    d.text((80, 315), "[x] Auto-clean artifacts", fill=LINE_COLOR, font=body)

    card(624, 150, 1122, 520, "Language and Glossary")
    d.text((646, 205), "Source", fill=LINE_COLOR, font=body)
    field(740, 194, 1068, 238, "German")
    d.text((646, 258), "Targets", fill=LINE_COLOR, font=body)
    for idx, lang in enumerate(["English (British)", "French", "Italian", "Spanish", "Turkish"]):
        y = 292 + idx * 33
        fill = (227, 244, 248) if idx in (0, 1, 3) else (250, 252, 253)
        d.rounded_rectangle([740, y, 1068, y + 27], radius=5, fill=fill, outline=(209, 222, 228))
        mark = "[x]" if idx in (0, 1, 3) else "[ ]"
        d.text((754, y + 5), f"{mark} {lang}", fill=LINE_COLOR, font=small)
    d.text((646, 470), "Glossary:  (x) None   ( ) Technical   ( ) Custom", fill=LINE_COLOR, font=body)

    card(58, 390, 556, 570, "Utilities")
    button(82, 450, 280, 496, "Count Characters")
    d.text((82, 520), "Use before translation to estimate DeepL usage.", fill=MUTED_COLOR, font=body)

    card(58, 600, 1122, 704, "Progress")
    d.rounded_rectangle([84, 650, 832, 676], radius=13, fill=(222, 232, 236), outline=(190, 205, 212))
    d.rounded_rectangle([84, 650, 514, 676], radius=13, fill=(28, 132, 158))
    d.text((854, 649), "Status: sample.docx: Translating text", fill=LINE_COLOR, font=body)
    button(770, 708, 954, 752, "Start Translation", accent=True)
    button(970, 708, 1074, 752, "Stop")

    img.save(out_path)


def main() -> None:
    ASSET_DIR.mkdir(parents=True, exist_ok=True)
    draw_gui_picture(ASSET_DIR / "gui_overview.png")
    for md_path in DOCS:
        render_markdown(md_path, md_path.with_suffix(".pdf"))
        print(f"Wrote {md_path.with_suffix('.pdf')}")
    print(f"Wrote {ASSET_DIR / 'gui_overview.png'}")


if __name__ == "__main__":
    main()
