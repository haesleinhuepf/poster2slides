"""Extract text, figures, and visual previews from poster documents."""

import base64
import copy
import io
import re
import subprocess
import tempfile
from pathlib import Path
from xml.etree import ElementTree as ET

import pymupdf
from defusedxml import ElementTree as SafeET
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


def render_pdf(path, destination):
    images = []
    with pymupdf.open(path) as document:
        for index, page in enumerate(document):
            image = destination / f"page-{index + 1}.png"
            page.get_pixmap(matrix=pymupdf.Matrix(1.5, 1.5), alpha=False).save(image)
            images.append(image)
    return images


def render_pptx(path, destination):
    with tempfile.TemporaryDirectory() as temp:
        try:
            result = subprocess.run(
                ["libreoffice", "-env:UserInstallation=" + (Path(temp) / "profile").as_uri(),
                 "--headless", "--convert-to", "pdf", "--outdir", temp, str(Path(path).resolve())],
                capture_output=True, text=True, timeout=120, check=False,
            )
        except FileNotFoundError as exc:
            raise RuntimeError("LibreOffice is required to render PowerPoint files for visual review.") from exc
        pdf = Path(temp) / (Path(path).stem + ".pdf")
        if result.returncode or not pdf.exists():
            raise RuntimeError(f"LibreOffice could not render {path}: {result.stderr or result.stdout}")
        return render_pdf(pdf, destination)


def save_image(blob, figures):
    with Image.open(io.BytesIO(blob)) as image:
        image.load()
        path = figures / f"figure-{len(list(figures.glob('figure-*.png'))) + 1}.png"
        image.save(path, format="PNG")
    return path


def extract_pdf(path, figures):
    text, paths = [], []
    with pymupdf.open(path) as document:
        for page in document:
            text.append(page.get_text())
            for block in page.get_text("dict")["blocks"]:
                if block["type"] == 1:
                    paths.append(save_image(block["image"], figures))
    return "\n".join(text), paths


def extract_pptx(path, figures):
    text, paths = [], []

    def visit(shapes):
        for shape in shapes:
            if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                visit(shape.shapes)
            elif shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                paths.append(save_image(shape.image.blob, figures))
            elif shape.has_text_frame:
                text.append(shape.text_frame.text)
            elif shape.has_table:
                text.extend(cell.text for row in shape.table.rows for cell in row.cells)

    for slide in Presentation(path).slides:
        visit(slide.shapes)
    return "\n".join(text), paths


def extract_svg(path, figures):
    root = SafeET.parse(path).getroot()
    text = [" ".join(element.itertext()) for element in root.iter()
            if element.tag.rsplit("}", 1)[-1] == "text"]
    paths = []
    for element in root.iter():
        if element.tag.rsplit("}", 1)[-1] != "image":
            continue
        href = element.get("href") or element.get("{http://www.w3.org/1999/xlink}href", "")
        match = re.fullmatch(r"data:image/[^;,]+;base64,(.*)", href, re.DOTALL)
        if match:
            paths.append(save_image(base64.b64decode(match.group(1), validate=True), figures))

    # Preserve vector groups as SVG, including their document definitions and coordinates.
    for group in root:
        if group.tag.rsplit("}", 1)[-1] != "g":
            continue
        if not any(node.tag.rsplit("}", 1)[-1] in {"path", "rect", "circle", "ellipse", "polygon", "polyline", "line"}
                   for node in group.iter()):
            continue
        svg = ET.Element(root.tag, root.attrib)
        for child in root:
            if child.tag.rsplit("}", 1)[-1] in {"defs", "style"}:
                svg.append(copy.deepcopy(child))
        svg.append(copy.deepcopy(group))
        target = figures / f"figure-{len(paths) + 1}.svg"
        ET.ElementTree(svg).write(target, encoding="utf-8", xml_declaration=True)
        paths.append(target)
    return "\n".join(text), paths


def extract_poster(path, figures):
    figures.mkdir(parents=True, exist_ok=True)
    suffix = path.suffix.lower()
    if suffix == ".pdf":
        return extract_pdf(path, figures)
    if suffix == ".pptx":
        return extract_pptx(path, figures)
    if suffix == ".svg":
        return extract_svg(path, figures)
    raise ValueError("Poster must be a PDF, PPTX, or SVG file")


def render_poster(path, destination):
    if path.suffix.lower() == ".pdf":
        return render_pdf(path, destination)
    if path.suffix.lower() == ".pptx":
        return render_pptx(path, destination)
    with pymupdf.open(path) as document:
        target = destination / "page-1.png"
        document[0].get_pixmap(matrix=pymupdf.Matrix(1.5, 1.5), alpha=False).save(target)
        return [target]
