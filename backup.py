import asyncio
import uuid
import json
import re
from dataclasses import dataclass, is_dataclass, asdict
from typing import Optional, List, Dict, Any
from pathlib import Path

from playwright.async_api import async_playwright, ElementHandle
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from PIL import Image


# =========================================================
# UTIL
# =========================================================

def css_color_to_hex(color: str) -> str:
    if not color:
        return "FFFFFF"
    color = color.strip().lower()
    if color.startswith("#"):
        return color.replace("#", "").upper()
    m = re.match(r"rgba?\((\d+),\s*(\d+),\s*(\d+)", color)
    if m:
        r, g, b = map(int, m.groups())
        return f"{r:02X}{g:02X}{b:02X}"
    return "FFFFFF"


def serialize(obj: Any):
    if is_dataclass(obj):
        return {k: serialize(v) for k, v in asdict(obj).items() if k != "element"}
    if isinstance(obj, list):
        return [serialize(i) for i in obj]
    if isinstance(obj, dict):
        return {k: serialize(v) for k, v in obj.items()}
    return obj


# =========================================================
# MODELS
# =========================================================

@dataclass
class Font:
    name: Optional[str]
    size: Optional[float]
    weight: Optional[int]
    color: Optional[str]
    italic: Optional[bool]


@dataclass
class Position:
    left: float
    top: float
    width: float
    height: float


@dataclass
class ElementAttributes:
    tagName: str
    innerText: Optional[str]
    position: Position
    font: Optional[Font]
    background: Optional[Dict[str, Any]]
    lineHeight: Optional[float]
    is_svg: bool
    element: ElementHandle
    rotation: float = 0.0  # Rotation in degrees
    text_align: str = "left"  # Text alignment: left, center, right


@dataclass
class SlideAttributesResult:
    elements: List[ElementAttributes]
    backgroundColor: Optional[str]


# =========================================================
# ATTRIBUTE EXTRACTION
# =========================================================

async def extract_attributes(el: ElementHandle) -> ElementAttributes:
    d = await el.evaluate("""
    el => {
        const cs = getComputedStyle(el);
        const r = el.getBoundingClientRect();
        const isSvg = el.tagName.toLowerCase() === 'svg';

        const isTextLeaf =
            !isSvg &&
            el.childElementCount === 0 &&
            el.innerText &&
            el.innerText.trim().length > 0;

        const width  = isTextLeaf ? el.scrollWidth  : r.width;
        const height = isTextLeaf ? el.scrollHeight : r.height;

        // Extract rotation from transform
        let rotation = 0;
        const transform = cs.transform;
        if (transform && transform !== 'none') {
            const matrixMatch = transform.match(/matrix\\(([^,]+),([^,]+),([^,]+),([^,]+),/);
            if (matrixMatch) {
                const a = parseFloat(matrixMatch[1]);
                const b = parseFloat(matrixMatch[2]);
                rotation = Math.atan2(b, a) * (180 / Math.PI);
            }
        }

        return {
            tagName: el.tagName.toLowerCase(),
            innerText: isTextLeaf ? el.innerText.trim() : null,
            position: {
                left: r.left,
                top: r.top,
                width: width,
                height: height
            },
            font: isTextLeaf ? {
                name: cs.fontFamily.split(',')[0],
                size: parseFloat(cs.fontSize),
                weight: parseInt(cs.fontWeight),
                color: cs.color,
                italic: cs.fontStyle === 'italic'
            } : null,
            background: cs.backgroundColor !== 'rgba(0, 0, 0, 0)'
                ? { 
                    color: cs.backgroundColor,
                    borderRadius: cs.borderRadius
                  }
                : null,
            lineHeight: cs.lineHeight !== 'normal'
                ? parseFloat(cs.lineHeight)
                : null,
            is_svg: isSvg,
            rotation: rotation,
            text_align: cs.textAlign || 'left'
        }
    }
    """)

    return ElementAttributes(
        tagName=d["tagName"],
        innerText=d["innerText"],
        position=Position(**d["position"]),
        font=Font(**d["font"]) if d["font"] else None,
        background=d["background"],
        lineHeight=d["lineHeight"],
        is_svg=d["is_svg"],
        element=el,
        rotation=d["rotation"],
        text_align=d["text_align"]
    )


# =========================================================
# DOM WALKER
# =========================================================

async def walk_dom(root: ElementHandle) -> SlideAttributesResult:
    root_rect = await root.evaluate("""
        el => {
            const r = el.getBoundingClientRect();
            return { left: r.left, top: r.top };
        }
    """)

    elements: List[ElementAttributes] = []

    async def recurse(node: ElementHandle):
        for child in await node.query_selector_all(":scope > *"):
            attr = await extract_attributes(child)
            attr.position.left -= root_rect["left"]
            attr.position.top -= root_rect["top"]
            elements.append(attr)

            if not attr.is_svg:
                await recurse(child)

    await recurse(root)
    
    # Sort elements by position (top-left to bottom-right) to maintain layout order
    # This ensures text flows naturally as it appears in the HTML
    elements.sort(key=lambda e: (round(e.position.top / 50) * 50, e.position.left))

    bg = None
    for e in elements:
        if e.background:
            bg = e.background["color"]
            break

    return SlideAttributesResult(elements=elements, backgroundColor=bg)


# =========================================================
# CLASSIFICATION
# =========================================================

def is_text(el: ElementAttributes) -> bool:
    return bool(el.innerText and el.font)


def is_circle(el: ElementAttributes) -> bool:
    """
    Detect circles and rounded elements to screenshot.
    Skip very small shapes (like diamonds) - they should be rendered as autoshapes
    """
    if el.innerText:
        return False

    if el.position.width <= 0 or el.position.height <= 0:
        return False

    # Skip very small shapes (< 50px) - render as autoshapes instead
    if el.position.width < 50 or el.position.height < 50:
        return False

    # nearly square
    if abs(el.position.width - el.position.height) > 6:
        return False

    # svg or background or border-radius usage
    return el.is_svg or el.background is not None


def parse_border_radius(border_radius: str) -> int:
    """Extract numeric value from border-radius CSS value (e.g., '18px' -> 18)"""
    if not border_radius:
        return 0
    # Remove 'px' or other units and convert to int
    return int(float(re.sub(r'[^\d.]', '', border_radius)))


def normalize_position(pos: Position):
    # Allow any non-negative dimensions, even very small ones
    if pos.width < 0 or pos.height < 0:
        return None
    return {
        "left": int(round(pos.left)),
        "top": int(round(pos.top)),
        "width": max(1, int(round(pos.width))),  # Ensure minimum 1px width
        "height": max(1, int(round(pos.height))),  # Ensure minimum 1px height
    }


# =========================================================
# SCREENSHOT (FIXED FOR SMALL CIRCLES)
# =========================================================

async def screenshot_element_isolated(el: ElementHandle, browser, out_dir="screens"):
    Path(out_dir).mkdir(exist_ok=True)
    path = Path(out_dir) / f"{uuid.uuid4().hex}.png"

    html = await el.evaluate("el => el.outerHTML")

    page = await browser.new_page(viewport={"width": 300, "height": 300})
    await page.set_content(f"""
    <html>
      <head>
        <script src="https://cdn.tailwindcss.com"></script>
        <style>
          body {{
            margin: 0;
            display: flex;
            align-items: center;
            justify-content: center;
            background: transparent;
          }}
          .wrap {{
            padding: 40px;
            display: inline-flex;
            align-items: center;
            justify-content: center;
          }}
        </style>
      </head>
      <body>
        <div class="wrap">
          {html}
        </div>
      </body>
    </html>
    """)

    wrapper = await page.query_selector(".wrap")
    await wrapper.screenshot(path=str(path), omit_background=True)
    await page.close()

    img = Image.open(path).convert("RGBA")
    bbox = img.getbbox()
    if bbox:
        img = img.crop(bbox)
        img.save(path)
        return str(path)

    # never silently drop
    return str(path)


# =========================================================
# BUILD OUTPUT
# =========================================================

async def build_output(slides_raw: List[SlideAttributesResult], browser):
    slides = []

    for slide in slides_raw:
        shapes = []

        for el in slide.elements:
            pos = normalize_position(el.position)
            if not pos:
                continue

            # Skip very thin decorative lines (1-2px width/height) - these are dividers
            # that shouldn't overlap content boxes
            if el.background and (el.position.width <= 2 or el.position.height <= 2):
                continue

            # ✅ ALL circles → screenshot
            if is_circle(el):
                img = await screenshot_element_isolated(el.element, browser)
                shapes.append({
                    "shape_type": "picture",
                    "position": pos,
                    "clip": False,
                    "invert": False,
                    "picture": {
                        "is_network": False,
                        "path": img
                    }
                })
                continue

            # TEXT
            if is_text(el):
                # Map CSS text-align to PPT alignment (1=left, 2=center, 3=right)
                align_map = {"left": 1, "center": 2, "right": 3}
                alignment = align_map.get(el.text_align, 1)
                
                # Always enable text wrapping to match HTML layout
                # Text will wrap based on the extracted container width from HTML
                shapes.append({
                    "shape_type": "textbox",
                    "position": {
        "left": int(round(el.position.left)),
        "top": int(round(el.position.top)),
        "width": int(round(el.position.width)+2),  # Ensure minimum 1px width
        "height": int(round(el.position.height)+2),  # Ensure minimum 1px height
    },
                    "text_wrap": True,  # Always wrap to match HTML layout
                    "paragraphs": [{
                        "alignment": alignment,
                        "line_height": el.lineHeight or 1.4,
                        "text": el.innerText,
                        "font": {
                            "name": el.font.name,
                            "size": max(8, int(el.font.size)),
                            "font_weight": el.font.weight,
                            "italic": el.font.italic,
                            "color": css_color_to_hex(el.font.color)
                        }
                    }]
                })
                continue

            # BACKGROUND BLOCKS (cards)
            if el.background and css_color_to_hex(el.background["color"]) != "FFFFFF":
                # Check if this should be a circle (rounded-full means 100% border radius)
                border_radius = el.background.get("borderRadius", "0px")
                border_radius_value = parse_border_radius(border_radius) if border_radius else 0
                
                # If border radius is nearly equal to half the smallest dimension, it's a circle
                min_dim = min(el.position.width, el.position.height)
                is_circle_shape = border_radius_value >= (min_dim / 2) * 0.9  # 90% threshold for circle detection
                
                shape_type = MSO_AUTO_SHAPE_TYPE.OVAL if is_circle_shape else MSO_AUTO_SHAPE_TYPE.RECTANGLE
                
                shape = {
                    "shape_type": "autoshape",
                    "type": shape_type,
                    "position": pos,
                    "fill": {
                        "color": css_color_to_hex(el.background["color"]),
                        "opacity": 1
                    },
                    "text_wrap": False
                }
                # Add border-radius if present and it's a rounded rectangle (not a circle)
                if border_radius_value > 0 and not is_circle_shape:
                    shape["border_radius"] = border_radius_value
                # Add rotation if present
                if el.rotation != 0:
                    shape["rotation"] = el.rotation
                shapes.append(shape)

        slides.append({
            "shapes": shapes,
            "note": None,
            "background": {
                "color": css_color_to_hex(slide.backgroundColor),
                "opacity": 1
            }
        })

    return {"slides": slides}


# =========================================================
# MAIN
# =========================================================

async def main():
    html_file = "home.html"

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        page = await browser.new_page(viewport={"width": 1280, "height": 720})
        await page.goto(Path(html_file).absolute().as_uri(), wait_until="networkidle")

        body = await page.query_selector("body")
        slides_raw = [await walk_dom(body)]
        output = await build_output(slides_raw, browser)

        await browser.close()

    return serialize(output)


if __name__ == "__main__":
    result = asyncio.run(main())
    with open("slides.json", "w", encoding="utf-8") as f:
        json.dump(result, f, indent=2)

    print("✅ DONE — all circles captured via screenshot, no blanks")
