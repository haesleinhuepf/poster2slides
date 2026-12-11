"""Build presentations from a constrained model-generated outline."""

import io
import math
from pathlib import Path

import pymupdf
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_CONNECTOR
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Pt


def validate_outline(outline, figures):
    if not isinstance(outline, dict) or not isinstance(outline.get("slides"), list):
        raise ValueError("The model must return an object containing a slides list")
    slides = outline["slides"]
    if not 5 <= len(slides) <= 10:
        raise ValueError("The presentation outline must contain 5 to 10 slides")
    for index, slide in enumerate(slides):
        if not isinstance(slide, dict) or slide.get("layout") not in (1, 2, 3, 4):
            raise ValueError(f"Slide {index + 1} has an invalid layout")
        if index == 0 and slide["layout"] != 1:
            raise ValueError("The first slide must use the title layout")
        if not isinstance(slide.get("title"), str):
            raise ValueError(f"Slide {index + 1} must have a title")
        if not isinstance(slide.get("bullets", []), list) or not all(
            isinstance(item, str) for item in slide.get("bullets", [])
        ):
            raise ValueError(f"Slide {index + 1} bullets must be a list of strings")
        figure = slide.get("figure")
        if figure is not None and (not isinstance(figure, str) or figure not in figures):
            raise ValueError(f"Slide {index + 1} refers to an unknown figure")
        if slide["layout"] == 3 and not figure:
            raise ValueError(f"Slide {index + 1} needs a figure for layout 3")
        if not isinstance(slide.get("shapes", []), list):
            raise ValueError(f"Slide {index + 1} shapes must be a list")
        for shape in slide.get("shapes", []):
            if not isinstance(shape, dict) or shape.get("type") not in ("box", "arrow", "image"):
                raise ValueError(f"Slide {index + 1} has an invalid shape")
            for key in ("x", "y", "w", "h"):
                value = shape.get(key)
                if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value) or not 0 <= value <= 1:
                    raise ValueError(f"Slide {index + 1} shape has invalid {key}")
            if shape["x"] + shape["w"] > 1 or shape["y"] + shape["h"] > 1:
                raise ValueError(f"Slide {index + 1} shape extends beyond the slide")
            if shape["type"] == "image" and shape.get("figure") not in figures:
                raise ValueError(f"Slide {index + 1} shape refers to an unknown figure")
            if not isinstance(shape.get("text", ""), str):
                raise ValueError(f"Slide {index + 1} shape text must be a string")
    return slides


def image_stream(path):
    if Path(path).suffix.lower() == ".svg":
        with pymupdf.open(path) as document:
            return io.BytesIO(document[0].get_pixmap(alpha=False).tobytes("png"))
    return str(path)


def add_picture(slide, path, x, y, width, height):
    image = image_stream(path)
    with Image.open(image) as picture:
        ratio = picture.width / picture.height
    if hasattr(image, "seek"):
        image.seek(0)
    if width / height > ratio:
        actual_width, actual_height = int(height * ratio), height
    else:
        actual_width, actual_height = width, int(width / ratio)
    slide.shapes.add_picture(image, int(x + (width - actual_width) / 2),
                             int(y + (height - actual_height) / 2),
                             width=int(actual_width), height=int(actual_height))


def add_text(slide, text, x, y, width, height, size):
    frame = slide.shapes.add_textbox(int(x), int(y), int(width), int(height)).text_frame
    frame.word_wrap = True
    for index, line in enumerate(text):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.text = line
        paragraph.font.size = Pt(size)


def build_presentation(template, outline, figures, output):
    slides = validate_outline(outline, figures)
    presentation = Presentation(template)
    layouts = presentation.slide_masters[0].slide_layouts
    if len(layouts) < 4:
        raise ValueError("The template's first master must have at least four slide layouts")
    for slide_id in list(presentation.slides._sldIdLst):
        presentation.part.drop_rel(slide_id.rId)
        presentation.slides._sldIdLst.remove(slide_id)
    width, height = presentation.slide_width, presentation.slide_height
    for spec in slides:
        slide = presentation.slides.add_slide(layouts[spec["layout"] - 1])
        title = slide.shapes.title
        if title:
            title.text = spec["title"]
        else:
            add_text(slide, [spec["title"]], width * .05, height * .04, width * .9, height * .12, 28)
        # Clear unused template placeholders to avoid displaying prompt text.
        for placeholder in slide.placeholders:
            if (title is None or placeholder.element is not title.element) and placeholder.has_text_frame:
                placeholder.text_frame.clear()
        bullets = spec.get("bullets", [])
        if bullets:
            body_width = .42 if spec["layout"] == 3 else .88
            add_text(slide, bullets, width * .06, height * .20, width * body_width, height * .72, 20)
        if spec["layout"] == 3:
            add_picture(slide, figures[spec["figure"]], width * .52, height * .2, width * .42, height * .7)
        if spec["layout"] == 4:
            for shape in spec.get("shapes", []):
                x, y = width * shape["x"], height * shape["y"]
                w, h = width * shape["w"], height * shape["h"]
                if shape["type"] == "image":
                    if not w or not h:
                        raise ValueError("Image shapes must have nonzero width and height")
                    add_picture(slide, figures[shape["figure"]], x, y, w, h)
                elif shape["type"] == "box":
                    box = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, int(x), int(y), int(w), int(h))
                    box.text = shape.get("text", "")
                else:
                    connector = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, int(x), int(y), int(x + w), int(y + h))
                    end = OxmlElement("a:tailEnd")
                    end.set("type", "triangle")
                    connector._element.spPr.get_or_add_ln().append(end)
    presentation.save(output)
