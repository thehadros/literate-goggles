"""
Command-line interface for the PowerPoint Creator.

Usage examples:

  # Build from a YAML file:
  python -m pptx_creator build presentation.yaml -o output.pptx

  # Build from a JSON file:
  python -m pptx_creator build presentation.json -o output.pptx

  # List available themes:
  python -m pptx_creator themes

  # Generate a demo presentation:
  python -m pptx_creator demo -o demo.pptx
"""

import json
import sys
from pathlib import Path

import click
import yaml

from .core import Theme, create_presentation


# ---------------------------------------------------------------------------
# CLI entry point
# ---------------------------------------------------------------------------

@click.group()
def cli():
    """PowerPoint Creator — generate .pptx files from YAML or JSON."""


# ---------------------------------------------------------------------------
# build command
# ---------------------------------------------------------------------------

@cli.command()
@click.argument("spec_file", type=click.Path(exists=True, dir_okay=False))
@click.option("-o", "--output", default="presentation.pptx",
              show_default=True, help="Output .pptx file path.")
@click.option("--theme", default=None,
              help="Theme preset name (default | dark | corporate | minimal | vibrant).")
@click.option("--title", default=None, help="Presentation title (overrides spec).")
@click.option("--author", default="", help="Author name stored in file properties.")
def build(spec_file: str, output: str, theme: str | None,
          title: str | None, author: str) -> None:
    """Build a presentation from a YAML or JSON spec file."""
    spec_path = Path(spec_file)
    raw = spec_path.read_text(encoding="utf-8")

    if spec_path.suffix.lower() in {".yaml", ".yml"}:
        data = yaml.safe_load(raw)
    elif spec_path.suffix.lower() == ".json":
        data = json.loads(raw)
    else:
        click.echo("Unsupported spec format. Use .yaml, .yml, or .json.", err=True)
        sys.exit(1)

    # Resolve theme
    theme_name = theme or data.get("theme", "default")
    if isinstance(theme_name, dict):
        resolved_theme = Theme.from_dict(theme_name)
    else:
        resolved_theme = Theme.preset(str(theme_name))

    # Top-level overrides from the spec
    prs_title = title or data.get("title", spec_path.stem)
    prs_author = author or data.get("author", "")
    slides = data.get("slides", [])

    if not slides:
        click.echo("No slides found in spec file.", err=True)
        sys.exit(1)

    out = create_presentation(
        slides=slides,
        output_path=output,
        theme=resolved_theme,
        title=prs_title,
        author=prs_author,
    )
    click.echo(f"Created: {out}")


# ---------------------------------------------------------------------------
# themes command
# ---------------------------------------------------------------------------

@cli.command()
def themes() -> None:
    """List available built-in theme presets."""
    presets = ["default", "dark", "corporate", "minimal", "vibrant"]
    click.echo("Available themes:")
    for name in presets:
        t = Theme.preset(name)
        click.echo(
            f"  {name:<12}  bg={t.background}  title={t.title_color}  "
            f"body={t.body_color}  accent={t.accent}"
        )


# ---------------------------------------------------------------------------
# demo command
# ---------------------------------------------------------------------------

@cli.command()
@click.option("-o", "--output", default="demo.pptx",
              show_default=True, help="Output .pptx file path.")
@click.option("--theme", default="default",
              show_default=True,
              help="Theme preset (default | dark | corporate | minimal | vibrant).")
def demo(output: str, theme: str) -> None:
    """Generate a demo presentation showcasing all slide layouts."""
    slides = [
        {
            "layout": "title",
            "title": "PowerPoint Creator Demo",
            "subtitle": "Generated with pptx_creator · All layouts showcased",
        },
        {
            "layout": "content",
            "title": "Content Slide with Bullets",
            "bullets": [
                "First bullet point — the main idea",
                "Second bullet point — supporting detail",
                "    Sub-bullet indented one level",
                "    Another sub-bullet",
                "Third top-level bullet",
            ],
        },
        {
            "layout": "content",
            "title": "Content Slide with Body Text",
            "body": (
                "This slide uses a free-form body text block instead of bullets.\n\n"
                "You can write multi-paragraph prose here, describe diagrams, "
                "add annotations, or include any narrative content that doesn't "
                "fit neatly into a bullet list."
            ),
        },
        {
            "layout": "two_column",
            "title": "Two-Column Comparison Slide",
            "left_title": "Option A",
            "left_bullets": [
                "Lower initial cost",
                "Faster to deploy",
                "Familiar technology",
                "Existing vendor support",
            ],
            "right_title": "Option B",
            "right_bullets": [
                "Better long-term scalability",
                "Modern architecture",
                "Lower operational overhead",
                "Built-in observability",
            ],
        },
        {
            "layout": "image",
            "title": "Image Slide",
            "image_path": "assets/sample.png",  # will show placeholder if missing
            "caption": "Figure 1 — replace image_path with your own file",
        },
        {
            "layout": "blank",
            "title": "Thank You",
            "body": "Questions? Reach out at hello@example.com",
        },
    ]

    resolved_theme = Theme.preset(theme)
    out = create_presentation(
        slides=slides,
        output_path=output,
        theme=resolved_theme,
        title="PowerPoint Creator Demo",
        author="pptx_creator",
    )
    click.echo(f"Demo presentation created: {out}")
    click.echo(f"Theme used: {theme}")
    click.echo(f"Slides: {len(slides)}")
