import argparse
import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Optional

import pdfplumber
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Emu, Pt


POINTS_PER_INCH = 72.0


@dataclass
class SlideScale:
    width_pts: float
    height_pts: float
    slide_width: Emu
    slide_height: Emu

    def x(self, x_pts: float) -> Emu:
        return Emu(int((x_pts / self.width_pts) * self.slide_width))

    def y(self, y_pts: float) -> Emu:
        return Emu(int((y_pts / self.height_pts) * self.slide_height))

    def w(self, w_pts: float) -> Emu:
        return Emu(int((w_pts / self.width_pts) * self.slide_width))

    def h(self, h_pts: float) -> Emu:
        return Emu(int((h_pts / self.height_pts) * self.slide_height))


def pdf_color_to_rgb(color: Optional[Iterable[float]]) -> Optional[RGBColor]:
    if not color:
        return None
    if isinstance(color, (int, float)):
        value = int(max(0, min(1, float(color))) * 255)
        return RGBColor(value, value, value)
    values = list(color)
    if len(values) >= 3:
        rgb = [int(max(0, min(1, float(c))) * 255) for c in values[:3]]
        return RGBColor(*rgb)
    return None


def set_line_color(line, color: Optional[RGBColor]) -> None:
    if color is None:
        return
    line.color.rgb = color


def group_chars_by_line(chars: list[dict], tolerance: float = 2.0) -> list[list[dict]]:
    if not chars:
        return []

    sorted_chars = sorted(chars, key=lambda c: (c["top"], c["x0"]))
    lines: list[list[dict]] = []
    current_line: list[dict] = [sorted_chars[0]]
    current_top = sorted_chars[0]["top"]

    for char in sorted_chars[1:]:
        if abs(char["top"] - current_top) <= tolerance:
            current_line.append(char)
        else:
            lines.append(current_line)
            current_line = [char]
            current_top = char["top"]

    lines.append(current_line)
    return lines


def build_text_lines(page: pdfplumber.page.Page) -> list[dict]:
    lines = []
    for line_chars in group_chars_by_line(page.chars):
        ordered = sorted(line_chars, key=lambda c: c["x0"])
        text = "".join(char["text"] for char in ordered).strip()
        if not text:
            continue
        x0 = min(char["x0"] for char in ordered)
        x1 = max(char["x1"] for char in ordered)
        top = min(char["top"] for char in ordered)
        bottom = max(char["bottom"] for char in ordered)
        first = ordered[0]
        lines.append(
            {
                "text": text,
                "x0": x0,
                "x1": x1,
                "top": top,
                "bottom": bottom,
                "fontname": first.get("fontname"),
                "size": first.get("size"),
            }
        )
    return lines


def add_text_boxes(slide, scale: SlideScale, lines: list[dict]) -> None:
    for line in lines:
        left = scale.x(line["x0"])
        top = scale.y(line["top"])
        width = max(scale.w(line["x1"] - line["x0"]), Emu(1))
        height = max(scale.h(line["bottom"] - line["top"]), Emu(1))
        textbox = slide.shapes.add_textbox(left, top, width, height)
        text_frame = textbox.text_frame
        text_frame.clear()
        paragraph = text_frame.paragraphs[0]
        run = paragraph.add_run()
        run.text = line["text"]
        font_size = line.get("size")
        if font_size:
            run.font.size = Pt(font_size)
        font_name = line.get("fontname")
        if font_name:
            run.font.name = font_name


def add_images(slide, page: pdfplumber.page.Page, scale: SlideScale, temp_dir: Path) -> None:
    for index, image in enumerate(page.images):
        try:
            extracted = page.extract_image(image["object_id"])
        except Exception:
            continue
        if not extracted:
            continue
        ext = extracted.get("ext", "png")
        image_bytes = extracted.get("image")
        if not image_bytes:
            continue
        image_path = temp_dir / f"page_{page.page_number}_image_{index}.{ext}"
        image_path.write_bytes(image_bytes)
        left = scale.x(image["x0"])
        top = scale.y(image["top"])
        width = scale.w(image["x1"] - image["x0"])
        height = scale.h(image["bottom"] - image["top"])
        slide.shapes.add_picture(str(image_path), left, top, width=width, height=height)


def add_rectangles(slide, page: pdfplumber.page.Page, scale: SlideScale) -> None:
    for rect in page.rects:
        left = scale.x(rect["x0"])
        top = scale.y(rect["top"])
        width = scale.w(rect["x1"] - rect["x0"])
        height = scale.h(rect["bottom"] - rect["top"])
        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
        shape.fill.solid()
        fill_color = pdf_color_to_rgb(rect.get("non_stroking_color"))
        if fill_color:
            shape.fill.fore_color.rgb = fill_color
        else:
            shape.fill.transparent = True
        line_color = pdf_color_to_rgb(rect.get("stroking_color"))
        set_line_color(shape.line, line_color)


def add_lines(slide, page: pdfplumber.page.Page, scale: SlideScale) -> None:
    for line in page.lines:
        left = scale.x(min(line["x0"], line["x1"]))
        top = scale.y(min(line["y0"], line["y1"]))
        width = scale.w(abs(line["x1"] - line["x0"]))
        height = scale.h(abs(line["y1"] - line["y0"]))
        shape = slide.shapes.add_shape(MSO_SHAPE.LINE, left, top, width, height)
        line_color = pdf_color_to_rgb(line.get("stroking_color"))
        set_line_color(shape.line, line_color)


def configure_presentation(presentation: Presentation, first_page: pdfplumber.page.Page) -> SlideScale:
    width_pts = float(first_page.width)
    height_pts = float(first_page.height)
    slide_width = Emu(int((width_pts / POINTS_PER_INCH) * 914400))
    slide_height = Emu(int((height_pts / POINTS_PER_INCH) * 914400))
    presentation.slide_width = slide_width
    presentation.slide_height = slide_height
    return SlideScale(width_pts=width_pts, height_pts=height_pts, slide_width=slide_width, slide_height=slide_height)


def pdf_to_pptx(input_path: Path, output_path: Path) -> None:
    presentation = Presentation()
    blank_layout = presentation.slide_layouts[6]

    with pdfplumber.open(str(input_path)) as pdf:
        if not pdf.pages:
            raise ValueError("PDF にページがありません。")

        scale = configure_presentation(presentation, pdf.pages[0])
        with tempfile.TemporaryDirectory() as temp_root:
            temp_dir = Path(temp_root)
            for page in pdf.pages:
                slide = presentation.slides.add_slide(blank_layout)
                lines = build_text_lines(page)
                add_text_boxes(slide, scale, lines)
                add_images(slide, page, scale, temp_dir)
                add_rectangles(slide, page, scale)
                add_lines(slide, page, scale)

    presentation.save(str(output_path))


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="PDF を PowerPoint に変換し、レイアウト・画像・図形を可能な限り再現します。",
    )
    parser.add_argument(
        "--input",
        required=True,
        type=Path,
        help="入力 PDF パス",
    )
    parser.add_argument(
        "--output",
        required=True,
        type=Path,
        help="出力 PPTX パス",
    )
    return parser


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()

    if not args.input.exists():
        raise FileNotFoundError(f"入力 PDF が見つかりません: {args.input}")

    output_path = args.output
    output_path.parent.mkdir(parents=True, exist_ok=True)

    pdf_to_pptx(args.input, output_path)


if __name__ == "__main__":
    main()
