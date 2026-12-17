import io
import math
from pathlib import Path

from PIL import Image, ImageOps
from pptx import Presentation
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.util import Pt

TEMPLATE = Path(__file__).parent / "template.pptx"

SLIDE_W, SLIDE_H = 9144000, 5143500
MARGIN, GAP = 270000, 160000
COL_W = 3744000
COL_X = SLIDE_W - MARGIN - COL_W
ONE_H, TWO_H = 3300000, 2200000
TITLE_BOX = (0, 267494, 4788024, 1100000)
TEXT_BOX = (0, 1419622, 4788024, 3550000)
ONE_PHOTO = [(COL_X, (SLIDE_H - ONE_H) // 2, COL_W, ONE_H)]
_y = (SLIDE_H - (2 * TWO_H + GAP)) // 2
TWO_PHOTOS = [(COL_X, _y, COL_W, TWO_H), (COL_X, _y + TWO_H + GAP, COL_W, TWO_H)]


def prepare_image(data: bytes) -> io.BytesIO:
    img = ImageOps.exif_transpose(Image.open(io.BytesIO(data)))
    img.thumbnail((1920, 1920))
    out = io.BytesIO()
    if img.mode in ("RGBA", "LA", "P"):
        img.convert("RGBA").save(out, "PNG")
    else:
        img.convert("RGB").save(out, "JPEG", quality=88)
    out.seek(0)
    return out


def add_picture(slide, stream, box):
    x, y, w, h = box
    iw, ih = Image.open(stream).size
    stream.seek(0)
    pic = slide.shapes.add_picture(stream, x, y, w, h)
    img_ratio, box_ratio = iw / ih, w / h
    if img_ratio > box_ratio:
        cut = 1 - box_ratio / img_ratio
        pic.crop_left = pic.crop_right = cut / 2
    else:
        cut = 1 - img_ratio / box_ratio
        pic.crop_top, pic.crop_bottom = cut * 0.35, cut * 0.65


def fit_size(lines, box, largest=20, smallest=11):
    width, height = box[2] / 12700 - 16, box[3] / 12700 - 10
    for size in range(largest, smallest, -1):
        per_line = width / (size * 0.52)
        rows = sum(max(1, math.ceil(len(s) / per_line)) for s in lines)
        if rows * size * 1.2 <= height:
            return size
    return smallest


def fill(shape, lines, box, size):
    shape.left, shape.top, shape.width, shape.height = box
    frame = shape.text_frame
    frame.word_wrap = True
    frame.text = "\n".join(lines)
    for paragraph in frame.paragraphs:
        paragraph.font.size = Pt(size)
        paragraph.font.color.theme_color = MSO_THEME_COLOR.TEXT_1


def build(title: str, author: str, slides: list, ending: str) -> bytes:
    prs = Presentation(TEMPLATE)
    title_layout = prs.slides[0].slide_layout
    end_layout = prs.slides[len(prs.slides) - 1].slide_layout

    for slide_id in list(prs.slides._sldIdLst):
        prs.part.drop_rel(slide_id.rId)
        prs.slides._sldIdLst.remove(slide_id)

    cover = prs.slides.add_slide(title_layout)
    heading, sub = cover.placeholders[0], cover.placeholders[1]
    photo = slides[0]
    width = 4788024 if photo["cover"] else prs.slide_width
    box = (0, 1100000, width, 1650000)
    fill(heading, [title], box, fit_size([title], box, 32, 18))
    if author:
        fill(sub, [author], (0, 2850000, width, 900000), 20)
    else:
        sub._element.getparent().remove(sub._element)
    if photo["cover"]:
        add_picture(cover, photo["cover"], ONE_PHOTO[0])

    for item in slides[1:]:
        slide = prs.slides.add_slide(title_layout)
        heading, body = slide.placeholders[0], slide.placeholders[1]
        photos = item["photos"]
        boxes = TWO_PHOTOS if len(photos) == 2 else ONE_PHOTO
        wide = 0 if photos else prs.slide_width - TEXT_BOX[2]
        t_box = (0, TITLE_BOX[1], TITLE_BOX[2] + wide, TITLE_BOX[3])
        b_box = (0, TEXT_BOX[1], TEXT_BOX[2] + wide, TEXT_BOX[3])
        fill(heading, [item["title"]], t_box, fit_size([item["title"]], t_box, 28, 18))
        if item["text"]:
            lines = ["• " + s.lstrip("•-– ") for s in item["text"]]
            fill(body, lines, b_box, fit_size(lines, b_box))
        else:
            body._element.getparent().remove(body._element)
        for stream, box in zip(photos, boxes):
            add_picture(slide, stream, box)

    if ending:
        last = prs.slides.add_slide(end_layout)
        fill(last.placeholders[0], [ending], (0, 2000000, prs.slide_width, 1150000),
             fit_size([ending], (0, 0, prs.slide_width, 1150000), 48, 24))

    out = io.BytesIO()
    prs.save(out)
    return out.getvalue()
