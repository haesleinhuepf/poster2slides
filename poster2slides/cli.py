"""Command-line entry point and model orchestration."""

import argparse
import base64
import io
import json
import math
import shutil
import sys
import tempfile
from pathlib import Path

import yaml
from openai import OpenAI
from PIL import Image

from .extract import extract_poster, render_poster, render_pptx
from .presentation import build_presentation, image_stream


OUTLINE_FORMAT = """Return JSON: {"slides":[{"layout":1, "title":"...",
"bullets":["..."], "figure":"figure-1 or null", "shapes":[]}]}. Use 5-10 slides,
first layout 1 (title), layout 2 (text), layout 3 (text and figure), layout 4
(free-form). Layout 3 must reference an available figure ID. For layout 4, shapes
may contain {"type":"box|arrow|image","x":0.1,"y":0.2,"w":0.3,"h":0.1,
"text":"...", "figure":"figure-1"}, coordinates are fractions of slide size
between 0 and 1, and shapes must fit within the slide. Use only supplied figure IDs.
Make the slides concise and appropriate for scientists in the poster's domain."""


class Model:
    def __init__(self, base_url, model):
        self.client = OpenAI(base_url=base_url, api_key="ollama")
        self.model = model

    def ask(self, prompt, images=()):
        content = [{"type": "text", "text": prompt}]
        for image in images:
            encoded = base64.b64encode(Path(image).read_bytes()).decode("ascii")
            content.append({"type": "image_url", "image_url": {"url": "data:image/png;base64," + encoded}})
        response = self.client.chat.completions.create(
            model=self.model, messages=[{"role": "user", "content": content}],
            response_format={"type": "json_object"}, temperature=0,
        )
        try:
            data = json.loads(response.choices[0].message.content)
        except (ValueError, TypeError, IndexError) as exc:
            raise ValueError("The model returned invalid JSON") from exc
        if not isinstance(data, dict):
            raise ValueError("The model response must be a JSON object")
        return data


def write_yaml(path, data):
    path.write_text(yaml.safe_dump(data, sort_keys=False, allow_unicode=True), encoding="utf-8")


def review_slides(model, pptx, destination):
    reviews = []
    for number, preview in enumerate(render_pptx(pptx, destination), 1):
        reviews.append(model.ask(
            f"Extract key scientific information from slide {number} as JSON, including "
            "title, target_audience, scientific_domain, sections and visible figures. "
            "Only report what is visible.", [preview],
        ))
    return {"slides": reviews}


def extract_visual_figures(model, previews, figures_dir, paths):
    for preview in previews:
        response = model.ask(
            'Locate distinct scientific figures, charts, diagrams, and pictures in this poster page. '
            'Return JSON {"figures":[{"x":0.1,"y":0.2,"w":0.3,"h":0.4}]}, '
            'using normalized image coordinates from 0 to 1. Include the whole figure and '
            'avoid text-only sections and decorative backgrounds. Return an empty list if none.',
            [preview],
        )
        regions = response.get("figures", [])
        if not isinstance(regions, list):
            raise ValueError("The model returned invalid figure regions")
        with Image.open(preview) as page:
            for region in regions:
                if not isinstance(region, dict):
                    raise ValueError("The model returned an invalid figure region")
                values = [region.get(key) for key in ("x", "y", "w", "h")]
                if any(isinstance(v, bool) or not isinstance(v, (int, float)) or
                       not math.isfinite(v) or not 0 <= v <= 1 for v in values):
                    raise ValueError("The model returned invalid figure coordinates")
                x, y, w, h = values
                if not w or not h or x + w > 1 or y + h > 1:
                    raise ValueError("The model returned an out-of-bounds figure")
                box = (int(x * page.width), int(y * page.height),
                       int((x + w) * page.width), int((y + h) * page.height))
                if box[0] == box[2] or box[1] == box[3]:
                    continue
                target = figures_dir / f"figure-{len(paths) + 1}.png"
                page.crop(box).save(target)
                paths.append(target)


def run(args):
    poster, template, output = args.poster.resolve(), args.template.resolve(), args.output_dir.resolve()
    if not poster.is_file() or not template.is_file():
        raise ValueError("Poster and template must be existing files")
    if poster.suffix.lower() not in (".pdf", ".pptx", ".svg"):
        raise ValueError("Poster must be a PDF, PPTX, or SVG file")
    if not shutil.which("libreoffice"):
        raise RuntimeError("LibreOffice is required to render PowerPoint files for visual review.")
    if output.exists() and any(output.iterdir()):
        raise ValueError("Output directory must be empty")
    output.mkdir(parents=True, exist_ok=True)
    figures_dir = output / "figures"
    text, paths = extract_poster(poster, figures_dir)
    model = Model(args.base_url, args.model)
    with tempfile.TemporaryDirectory() as temp:
        temp = Path(temp)
        previews = render_poster(poster, temp) if args.poster_vision else []
        if previews:
            extract_visual_figures(model, previews, figures_dir, paths)
        figures = {path.stem: path for path in paths}
        inventory = {}
        for key, path in figures.items():
            image = image_stream(path)
            if isinstance(image, io.BytesIO):
                image_path = temp / (key + ".png")
                image_path.write_bytes(image.getvalue())
            else:
                image_path = path
            description = model.ask(
                "Describe the visible scientific content of this figure as JSON with a "
                "description key. Do not invent details.", [image_path],
            )
            inventory[key] = {"path": str(path.relative_to(output)), "description": description}
        poster_data = model.ask(
            "Extract scientific poster information as JSON with title, target_audience, "
            "scientific_domain, and sections (introduction, materials, methods, results, "
            "discussion, conclusion). Preserve specific findings and do not invent facts. "
            "The following is directly extracted text; use the image too if supplied:\n" + text,
            previews,
        )
        poster_data["figures"] = inventory
        write_yaml(output / "poster.yml", poster_data)
        outline = model.ask("Create a presentation based on this poster:\n" +
                            json.dumps(poster_data, ensure_ascii=False) + "\n" + OUTLINE_FORMAT)
        write_yaml(output / "outline.yml", outline)
        draft = temp / "draft.pptx"
        build_presentation(template, outline, figures, draft)
        slide_data = review_slides(model, draft, temp)
        write_yaml(output / "draft-slides.yml", slide_data)
        comparison = model.ask(
            "Compare the poster and slide extractions. Identify missing or misrepresented "
            "scientific information. Return JSON with keys missing_aspects (a list) and "
            "revised_outline (the complete corrected outline). Keep 5-10 slides and do not "
            "invent information. You may modify existing slides or add slides.\n" +
            "Poster: " + json.dumps(poster_data, ensure_ascii=False) +
            "\nSlides: " + json.dumps(slide_data, ensure_ascii=False) +
            "\nOriginal outline: " + json.dumps(outline, ensure_ascii=False) +
            "\nThe revised_outline value must follow this format:\n" + OUTLINE_FORMAT +
            "\nReturn the comparison object with both missing_aspects and revised_outline at the top level."
        )
        write_yaml(output / "comparison.yml", comparison)
        revised = comparison.get("revised_outline")
        build_presentation(template, revised, figures, output / "presentation.pptx")
        write_yaml(output / "final-outline.yml", revised)
        write_yaml(output / "slides.yml", review_slides(model, output / "presentation.pptx", temp))


def main(argv=None):
    parser = argparse.ArgumentParser(description="Convert a scientific poster into a reviewed PowerPoint.")
    parser.add_argument("poster", type=Path, help="Poster PDF, PPTX or SVG")
    parser.add_argument("--template", type=Path, required=True, help="PowerPoint template with four layouts")
    parser.add_argument("--output-dir", type=Path, required=True, help="Empty directory for results")
    parser.add_argument("--model", default="llama3.2-vision", help="Ollama vision model")
    parser.add_argument("--base-url", default="http://localhost:11434/v1", help="Ollama OpenAI-compatible API URL")
    parser.add_argument("--poster-vision", action="store_true", help="Also inspect rendered poster pages with the vision model")
    args = parser.parse_args(argv)
    try:
        run(args)
    except Exception as exc:
        print(f"poster2slides: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
