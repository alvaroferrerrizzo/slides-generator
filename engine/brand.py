"""Brand configuration loader — reads brand/config.json into typed objects."""

import json
import os
from dataclasses import dataclass, field
from pptx.dml.color import RGBColor
from pptx.util import Inches


def _hex_to_rgb(hex_str: str) -> RGBColor:
    """Convert '#E82B23' to RGBColor."""
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


@dataclass
class BrandConfig:
    company: str
    colors: dict[str, RGBColor] = field(default_factory=dict)
    fonts: dict[str, str] = field(default_factory=dict)
    logo_path: str = ""
    logo_placement: str = "top-right"
    slide_width: int = 0  # EMU
    slide_height: int = 0  # EMU

    def color(self, role: str) -> RGBColor:
        """Get color by role name, with fallback to text color."""
        return self.colors.get(role, self.colors.get("text", RGBColor(0x24, 0x24, 0x26)))

    def font(self, role: str) -> str:
        """Get font by role name, with fallback to body."""
        return self.fonts.get(role, self.fonts.get("body", "Open Sans"))


def load_brand(config_path: str = "brand/config.json") -> BrandConfig:
    """Load brand config from JSON file."""
    # Resolve relative to project root if needed
    if not os.path.isabs(config_path):
        # Try relative to cwd first
        if not os.path.exists(config_path):
            # Try relative to this file's grandparent (project root)
            project_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
            config_path = os.path.join(project_root, config_path)

    with open(config_path) as f:
        data = json.load(f)

    colors = {k: _hex_to_rgb(v) for k, v in data.get("colors", {}).items()}
    fonts = data.get("fonts", {})

    logo = data.get("logo", {})
    slide = data.get("slide", {})

    width = Inches(slide.get("width_inches", 10))
    height = Inches(slide.get("height_inches", 5.625))

    return BrandConfig(
        company=data.get("company", ""),
        colors=colors,
        fonts=fonts,
        logo_path=logo.get("path", ""),
        logo_placement=logo.get("placement", "top-right"),
        slide_width=width,
        slide_height=height,
    )
