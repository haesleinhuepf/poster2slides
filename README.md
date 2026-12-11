# poster2slides

Turn a scientific poster (PDF, PPTX, or SVG) into a short PowerPoint for scientists
in the same field. The CLI extracts text and figures, asks an Ollama vision model
to structure the poster and plan 5–10 slides, renders and reviews each draft slide,
then compares that review with the poster and builds a corrected presentation.
Model output should be checked by a scientist before use.

## Installation

Requires Python 3.10+, [LibreOffice](https://www.libreoffice.org/) (the
`libreoffice` executable must be on PATH), and a running
[Ollama](https://ollama.com/) server with a vision-capable model that supports
JSON output. LibreOffice renders the slides for visual review; it is also needed
to render PPTX posters when `--poster-vision` is enabled.

```bash
pip install poster2slides
ollama pull llama3.2-vision
```

For a checkout, use `pip install .` instead. Supply a `.pptx` template whose
**first slide master** has at least four layouts, in this order:

1. Title slide
2. Text-only slide
3. Text and figure side by side
4. Blank slide for generated boxes, arrows, and figures

The template's existing slides are removed; its masters, layouts and theme are
preserved. The generator populates the title placeholder when present and places
the other content itself, so use layouts without conflicting fixed decorations.

## Usage

```bash
poster2slides poster.pdf --template template.pptx --output-dir output \
  --model llama3.2-vision --poster-vision
```

`--output-dir` must be empty or not exist. `--base-url` defaults to
`http://localhost:11434/v1` and can be set to another Ollama OpenAI-compatible
endpoint. Without `--poster-vision`, poster structure is derived from directly
extracted text; extracted figures are still described by the vision model and
the draft and final slides are always reviewed visually. With `--poster-vision`,
the model also inspects rendered poster pages and proposes figure regions to
capture, which can recover vector charts and other artwork not embedded as
images. These crops can duplicate separately extracted images.

The output directory contains:

* `figures/`: extracted PNGs, SVG vector groups, and optional visual crops.
* `poster.yml`: poster structure, audience, scientific domain, and figure inventory.
* `outline.yml`, `draft-slides.yml`: initial outline and per-slide visual review.
* `comparison.yml`: identified omissions and the model's revised outline.
* `final-outline.yml`, `slides.yml`, `presentation.pptx`: corrected outline,
  per-slide visual review of the final deck, and final presentation.

PDF/PPTX extraction saves embedded raster pictures; SVG extraction saves embedded
raster images and top-level vector groups. Artwork represented by PDF drawing
commands, PowerPoint shapes, charts, grouped SVG artwork, or externally linked
images may not be individually recoverable by direct extraction. Vision-based
cropping is approximate and may miss or duplicate figures; inspect the inventory,
YAML files, and final deck. Some model responses may be invalid or incomplete;
the tool fails rather than silently accepting invalid slide layouts or figure IDs.
Input and figure data are sent to the configured model endpoint.

Run the focused tests with `python -m unittest discover -s tests -v`.