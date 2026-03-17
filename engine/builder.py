"""YAML brief parser and deck builder."""

import os
import yaml
from pptx import Presentation

from .brand import load_brand
from .layouts import LAYOUT_REGISTRY


def build_deck(brief_path: str, brand_config_path: str = "brand/config.json",
               output_path: str = None) -> str:
    """
    Load a YAML brief and brand config, generate a PPTX presentation.

    Args:
        brief_path: Path to the YAML brief file.
        brand_config_path: Path to brand/config.json.
        output_path: Optional output path. Derived from brief metadata if not given.

    Returns:
        The path to the saved PPTX file.
    """
    brand = load_brand(brand_config_path)

    with open(brief_path) as f:
        brief = yaml.safe_load(f)

    meta = brief.get("meta", {})
    slides_data = brief.get("slides", [])

    # Create presentation
    prs = Presentation()
    prs.slide_width = brand.slide_width
    prs.slide_height = brand.slide_height

    total = len(slides_data)

    for idx, slide_content in enumerate(slides_data):
        slide_type = slide_content.get("type", "")
        layout_fn = LAYOUT_REGISTRY.get(slide_type)

        if layout_fn is None:
            print(f"Warning: Unknown slide type '{slide_type}' at index {idx}, skipping.")
            continue

        layout_fn(prs, brand, slide_content, idx + 1, total)

    # Determine output path
    if output_path is None:
        filename = meta.get("output_filename", "presentation.pptx")
        project_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        output_dir = os.path.join(project_root, "output")
        os.makedirs(output_dir, exist_ok=True)
        output_path = os.path.join(output_dir, filename)

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    prs.save(output_path)
    print(f"Presentation saved to: {output_path}")
    print(f"Total slides: {len(prs.slides)}")
    return output_path
