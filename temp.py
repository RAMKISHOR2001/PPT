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
        out = {}
        for k, v in asdict(obj).items():
            if k == "element":
                continue
            out[k] = serialize(v)
        return out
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


@dataclass
class SlideAttributesResult:
    elements: List[ElementAttributes]
    backgroundColor: Optional[str]


# =========================================================
# ATTRIBUTE EXTRACTION (ROBUST)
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

        return {
            tagName: el.tagName.toLowerCase(),
            innerText: isTextLeaf ? el.innerText.trim() : null,
            position: {
                left: r.left,
                top: r.top,
                width: width,
                height: height
            },
            font: {
                name: cs.fontFamily.split(',')[0],
                size: parseFloat(cs.fontSize),
                weight: parseInt(cs.fontWeight),
                color: cs.color,
                italic: cs.fontStyle === 'italic'
            },
            background: cs.backgroundColor !== 'rgba(0, 0, 0, 0)'
                ? { color: cs.backgroundColor }
                : null,
            lineHeight: cs.lineHeight !== 'normal'
                ? parseFloat(cs.lineHeight)
                : null,
            is_svg: isSvg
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
        element=el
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

    bg = None
    for e in elements:
        if e.background:
            bg = e.background["color"]
            break

    return SlideAttributesResult(elements=elements, backgroundColor=bg)


# =========================================================
# SVG HELPERS
# =========================================================

async def extract_svg_number(svg: ElementHandle) -> Optional[str]:
    return await svg.evaluate("""
        svg => {
            const t = svg.querySelector('text');
            return t ? t.textContent.trim() : null;
        }
    """)


async def screenshot_svg_isolated(svg: ElementHandle, browser, out_dir="screens"):
    Path(out_dir).mkdir(exist_ok=True)
    path = Path(out_dir) / f"{uuid.uuid4().hex}.png"

    svg_html = await svg.evaluate("el => el.outerHTML")

    page = await browser.new_page(viewport={"width": 400, "height": 400})
    await page.set_content(f"""
    <html>
      <body style="margin:0; display:flex; align-items:center; justify-content:center; background:white;">
        {svg_html}
      </body>
    </html>
    """)

    # REMOVE SVG TEXT (numbers will be re-added as PPT text)
    await page.evaluate("""
        () => {
            document.querySelectorAll('text, tspan, foreignObject')
                .forEach(n => n.remove());
        }
    """)

    svg_el = await page.query_selector("svg")
    await svg_el.screenshot(path=str(path), omit_background=True)
    await page.close()

    img = Image.open(path).convert("RGBA")
    if img.getbbox() is None:
        path.unlink()
        return None

    return str(path)


# =========================================================
# HELPERS
# =========================================================

def normalize_position(pos: Position):
    if pos.width <= 0 or pos.height <= 0:
        return None
    return {
        "left": int(round(pos.left)),
        "top": int(round(pos.top)),
        "width":  int(round(pos.width)),
        # "width": max(30, int(round(pos.width))),
        # "height": max(20, int(round(pos.height))),
        "height": int(round(pos.height)),
    }


def is_text(el: ElementAttributes):
    if el.is_svg:
        return False
    return bool(el.innerText and el.innerText.strip())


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

            # SVG → IMAGE + NUMBER
            if el.is_svg:
                number = await extract_svg_number(el.element)
                img = await screenshot_svg_isolated(el.element, browser)
                print(pos)
                if img:
                    shapes.append({
                        "shape_type": "picture",
                        "position": {
                                    "left": int(round(pos['left'])),
                                    "top": int(round(pos['top'])),
                                    "width": int(round(el.position.width)),
                                    "height": int(round(el.position.height)),
                                },
                        "clip": False,
                        "invert": False,
                        "picture": {
                            "is_network": False,
                            "path": img
                        }
                    })

                    if number:
                        shapes.append({
                            "shape_type": "textbox",
                            "position": pos,
                            "text_wrap": True,
                            "paragraphs": [{
                                "alignment": 1,
                                "line_height": 1.0,
                                "text": number,
                                "font": {
                                    "name": "Montserrat",
                                    "size": 16,
                                    "font_weight": 600,
                                    "italic": False,
                                    "color": "111827"
                                }
                            }]
                        })
                continue

            # TEXT → PPT
            if is_text(el) and el.font:
                shapes.append({
                    "shape_type": "textbox",
                    "position": {
                                    "left": int(round(pos['left'])),
                                    "top": int(round(pos['top'])),
                                    "width": int(round(el.position.width))+50,
                                    "height": int(round(el.position.height))+50,
                                },
                    "text_wrap": True,
                    "paragraphs": [{
                        "alignment": 1,
                        "line_height": el.lineHeight or 1.1,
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

            # BACKGROUND
            if el.background and css_color_to_hex(el.background["color"]) != "FFFFFF":
                shapes.append({
                    "shape_type": "autoshape",
                    "type": MSO_AUTO_SHAPE_TYPE.RECTANGLE,
                    "position": pos,
                    "fill": {
                        "color": css_color_to_hex(el.background["color"]),
                        "opacity": 1
                    },
                    "text_wrap": True
                })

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
    html_file = "test.html"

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

    print("✅ DONE — numbers + text now visible for ALL slides")
