import argparse
import base64
import io
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import pymupdf
import yaml
from PIL import Image
from pptx import Presentation
from pptx.util import Inches

from poster2slides.cli import extract_visual_figures, run
from poster2slides.extract import extract_poster
from poster2slides.presentation import build_presentation, validate_outline


def image_bytes():
    stream = io.BytesIO()
    Image.new("RGB", (20, 10), "red").save(stream, "PNG")
    return stream.getvalue()


def outline():
    return {"slides": [
        {"layout": 1, "title": "Title"},
        {"layout": 2, "title": "Introduction", "bullets": ["Background"]},
        {"layout": 3, "title": "Results", "figure": "figure-1", "bullets": ["Finding"]},
        {"layout": 4, "title": "Method", "shapes": [
            {"type": "box", "text": "Sample", "x": .1, "y": .3, "w": .3, "h": .2},
            {"type": "arrow", "x": .4, "y": .4, "w": .2, "h": 0},
            {"type": "image", "figure": "figure-1", "x": .6, "y": .3, "w": .3, "h": .2},
        ]},
        {"layout": 2, "title": "Conclusion", "bullets": ["Result"]},
    ]}


class WorkflowTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.addCleanup(self.tmp.cleanup)
        self.image = self.root / "image.png"
        self.image.write_bytes(image_bytes())

    def test_extract_pdf_pptx_and_svg(self):
        pdf = self.root / "poster.pdf"
        with pymupdf.open() as document:
            page = document.new_page()
            page.insert_text((50, 50), "Introduction")
            page.insert_image(pymupdf.Rect(20, 80, 120, 130), filename=str(self.image))
            document.save(pdf)
        pptx = self.root / "poster.pptx"
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        slide.shapes.add_textbox(Inches(1), Inches(1), Inches(2), Inches(1)).text = "Methods"
        slide.shapes.add_picture(str(self.image), Inches(1), Inches(2))
        presentation.save(pptx)
        svg = self.root / "poster.svg"
        data = base64.b64encode(image_bytes()).decode()
        svg.write_text(f'<svg xmlns="http://www.w3.org/2000/svg" width="100" height="100">'
                       f'<text x="1" y="12">Results</text><image href="data:image/png;base64,{data}"/>'
                       '<g><rect x="1" y="20" width="30" height="30"/></g></svg>')
        for path, expected, count in [(pdf, "Introduction", 1), (pptx, "Methods", 1), (svg, "Results", 2)]:
            text, figures = extract_poster(path, self.root / (path.suffix[1:] + "-figures"))
            self.assertIn(expected, text)
            self.assertEqual(len(figures), count)
            self.assertTrue(all(figure.is_file() for figure in figures))

    def test_build_and_validate(self):
        template = self.root / "template.pptx"
        Presentation().save(template)
        target = self.root / "result.pptx"
        build_presentation(template, outline(), {"figure-1": self.image}, target)
        slides = Presentation(target).slides
        self.assertEqual(len(slides), 5)
        self.assertEqual(slides[0].shapes.title.text, "Title")
        self.assertTrue(any(shape.shape_type == 13 for shape in slides[2].shapes))
        self.assertTrue(any("Sample" in shape.text for shape in slides[3].shapes if shape.has_text_frame))
        bad = outline()
        bad["slides"][2]["figure"] = "../../unknown"
        with self.assertRaises(ValueError):
            validate_outline(bad, {"figure-1": self.image})

    def test_extract_visual_regions(self):
        class FakeModel:
            def ask(self, prompt, images):
                return {"figures": [{"x": .1, "y": .2, "w": .5, "h": .5}]}

        figures = self.root / "figures"
        figures.mkdir()
        paths = []
        extract_visual_figures(FakeModel(), [self.image], figures, paths)
        self.assertEqual(len(paths), 1)
        with Image.open(paths[0]) as cropped:
            self.assertEqual(cropped.size, (10, 5))

    def test_workflow_uses_slide_images_and_revises_deck(self):
        poster = self.root / "poster.svg"
        data = base64.b64encode(image_bytes()).decode()
        poster.write_text(f'<svg xmlns="http://www.w3.org/2000/svg"><text>Results</text>'
                          f'<image href="data:image/png;base64,{data}"/></svg>')
        template = self.root / "template.pptx"
        Presentation().save(template)
        original = outline()
        revised = outline()
        revised["slides"][-1]["bullets"] = ["Recovered finding"]

        class FakeModel:
            def __init__(self, *args):
                self.image_calls = 0

            def ask(self, prompt, images=()):
                if images:
                    self.image_calls += 1
                    return {"title": "reviewed slide"}
                if prompt.startswith("Extract scientific"):
                    return {"title": "Poster", "scientific_domain": "biology", "sections": {"results": "finding"}}
                if prompt.startswith("Create"):
                    return original
                return {"missing_aspects": ["finding"], "revised_outline": revised}

        def fake_render(path, destination):
            self.assertEqual(len(Presentation(path).slides), 5)
            return [self.image] * 5

        args = argparse.Namespace(poster=poster, template=template, output_dir=self.root / "out",
                                  base_url="http://localhost:11434/v1", model="test", poster_vision=False)
        with patch("poster2slides.cli.Model", FakeModel), patch("poster2slides.cli.render_pptx", fake_render), \
                patch("poster2slides.cli.shutil.which", return_value="/usr/bin/libreoffice"):
            run(args)
        result = Presentation(args.output_dir / "presentation.pptx")
        self.assertTrue(any("Recovered finding" in s.text for s in result.slides[-1].shapes if s.has_text_frame))
        self.assertEqual(len(yaml.safe_load((args.output_dir / "slides.yml").read_text())["slides"]), 5)
        self.assertEqual(yaml.safe_load((args.output_dir / "comparison.yml").read_text())["missing_aspects"], ["finding"])


if __name__ == "__main__":
    unittest.main()
