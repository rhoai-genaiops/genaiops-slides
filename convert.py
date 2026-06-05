#!/usr/bin/env python3
"""
Hybrid PPTX → HTML converter.

Strategy:
  - Static slides → pixel-perfect PNG screenshot (from Keynote PDF export via pdftoppm)
  - Slides with GIFs → screenshot as base layer + animated GIF(s) overlaid at exact position

Prerequisites:
  1. pip install python-pptx lxml
  2. brew install poppler   (for pdftoppm)
  3. Run Step 1 from the README to export slide_images_hires/ and extract media/

Configure the paths below, then run:
  python3 convert.py
"""

import argparse
import re
import shutil
from pathlib import Path
from lxml import etree

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

parser = argparse.ArgumentParser(description="Convert a PPTX to an HTML slideshow.")
parser.add_argument("--slide", required=True, help="Path to the .pptx file")
parser.add_argument("--pdf", help="Path to a PDF export of the same deck (skips Keynote step)")
args = parser.parse_args()

PPTX_PATH        = Path(args.slide).resolve()
WORK_DIR         = PPTX_PATH.parent / PPTX_PATH.stem   # e.g. ./my-deck/
SLIDE_IMAGES_DIR = WORK_DIR / "slide_images_hires"
OUTPUT_HTML      = WORK_DIR / (PPTX_PATH.stem + ".html")
MEDIA_DIR        = WORK_DIR / "media"
EXTRACTED_MEDIA  = WORK_DIR / "extracted/pptx_contents/ppt/media"

WORK_DIR.mkdir(exist_ok=True)
SLIDE_IMAGES_DIR.mkdir(exist_ok=True)
MEDIA_DIR.mkdir(exist_ok=True)

# ── Generate slide PNGs from PDF ───────────────────────────────────────────────
existing_pngs = list(SLIDE_IMAGES_DIR.glob("slide-*.png"))
if existing_pngs:
    print(f"Found {len(existing_pngs)} existing PNGs in {SLIDE_IMAGES_DIR}, skipping pdftoppm")
else:
    pdf_path = Path(args.pdf).resolve() if args.pdf else None
    if pdf_path is None or not pdf_path.exists():
        print("ERROR: No slide PNGs found and no valid --pdf provided.")
        print("  Either run pdftoppm manually, or pass the PDF with --pdf /path/to/deck.pdf")
        raise SystemExit(1)
    import subprocess
    print(f"Converting PDF to PNGs at 192dpi...")
    result = subprocess.run(
        ["pdftoppm", "-r", "192", "-png", str(pdf_path),
         str(SLIDE_IMAGES_DIR / "slide")],
        capture_output=True, text=True
    )
    if result.returncode != 0:
        print(f"ERROR: pdftoppm failed: {result.stderr}")
        raise SystemExit(1)
    existing_pngs = list(SLIDE_IMAGES_DIR.glob("slide-*.png"))
    print(f"Generated {len(existing_pngs)} PNGs in {SLIDE_IMAGES_DIR}")


# ── Load presentation ──────────────────────────────────────────────────────────
prs = Presentation(str(PPTX_PATH))
SLIDE_W = prs.slide_width
SLIDE_H = prs.slide_height
print(f"Slide dimensions: {SLIDE_W} x {SLIDE_H} EMU  ({len(prs.slides)} slides)")

# ── Extract all media from PPTX into media/ ────────────────────────────────────
# Walk every part in the package and write image blobs by their original filename.
extracted = 0
for part in prs.part.package.iter_parts():
    ct = part.content_type
    if any(ct.startswith(t) for t in ('image/', 'video/')):
        fname = part.partname.split('/')[-1]
        dest = MEDIA_DIR / fname
        if not dest.exists():
            dest.write_bytes(part.blob)
            extracted += 1
print(f"Extracted {extracted} new media files to {MEDIA_DIR} ({len(list(MEDIA_DIR.iterdir()))} total)")


# ── Determine which slides have GIFs and build visible-slide index ─────────────
def slide_has_gif(slide):
    for shape in slide.shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            try:
                rId = shape._element.blipFill.blip.rEmbed
                rel = slide.part.rels[rId]
                fname = rel.target_ref.split('/')[-1]
                if fname.lower().endswith('.gif'):
                    return True
            except Exception:
                pass
    return False

def is_hidden(slide):
    try:
        return slide._element.get('show') == '0'
    except Exception:
        return False

# Build mapping: pptx_index → visible_number (1-based, skipping hidden)
visible_num = {}  # pptx_index → int
vis = 0
for i, slide in enumerate(prs.slides):
    if not is_hidden(slide):
        vis += 1
        visible_num[i] = vis

total_slides = len(prs.slides)
hidden_count = total_slides - vis
print(f"Visible slides: {vis}  (hidden: {hidden_count})")

# pdftoppm pads with enough digits for the total count (2 for ≤99 pages, 3 for ≤999)
_sample_pngs = sorted(SLIDE_IMAGES_DIR.glob("slide-*.png"))
_PNG_PADDING = len(_sample_pngs[0].stem.split("-")[1]) if _sample_pngs else 2
_PDF_PAGE_COUNT = len(_sample_pngs)

# If the PDF includes hidden slides, page numbers match pptx_idx+1.
# If the PDF only has visible slides, page numbers match vis_n.
_PDF_INCLUDES_HIDDEN = (_PDF_PAGE_COUNT == total_slides and hidden_count > 0)
if _PDF_INCLUDES_HIDDEN:
    print(f"PDF includes hidden slides ({_PDF_PAGE_COUNT} pages = {total_slides} total PPTX slides)")

def keynote_png(pptx_idx, vis_n):
    page = (pptx_idx + 1) if _PDF_INCLUDES_HIDDEN else vis_n
    return SLIDE_IMAGES_DIR / f"slide-{page:0{_PNG_PADDING}d}.png"


def gif_matches_screenshot(gif_path, png_path, left_pct, top_pct, width_pct, height_pct, threshold=0.10):
    """Return True if the GIF's first frame visually matches the corresponding area in the screenshot."""
    try:
        from PIL import Image
        import numpy as np

        slide_img = Image.open(png_path).convert("RGB")
        sw, sh = slide_img.size

        x0 = int(left_pct / 100 * sw)
        y0 = int(top_pct / 100 * sh)
        x1 = int((left_pct + width_pct) / 100 * sw)
        y1 = int((top_pct + height_pct) / 100 * sh)
        x1, y1 = min(x1, sw), min(y1, sh)
        if x1 <= x0 or y1 <= y0:
            return True

        crop = slide_img.crop((x0, y0, x1, y1))

        gif_img = Image.open(gif_path)
        gif_img.seek(0)
        gif_frame = gif_img.convert("RGB")

        size = (64, 64)
        crop_r = np.array(crop.resize(size), dtype=float)
        gif_r  = np.array(gif_frame.resize(size), dtype=float)

        mae = np.mean(np.abs(crop_r - gif_r)) / 255.0
        return mae < threshold
    except Exception:
        return True  # if comparison fails, assume match and overlay


# ── Helper functions ───────────────────────────────────────────────────────────

def emu_to_pct_x(emu):
    return round(emu / SLIDE_W * 100, 4)

def emu_to_pct_y(emu):
    return round(emu / SLIDE_H * 100, 4)

def color_to_css(color_obj):
    try:
        return f"#{str(color_obj.rgb)}"
    except Exception:
        return None

def pt_to_pt(size_emu):
    if size_emu is None:
        return None
    return round(size_emu / 12700, 2)

def get_bg_image_for_slide(slide):
    for obj, part in [(slide, slide.part), (slide.slide_layout, slide.slide_layout.part)]:
        try:
            xml_str = etree.tostring(obj._element).decode()
            bg_section = re.search(r'<p:bg>.*?</p:bg>', xml_str, re.DOTALL)
            if bg_section:
                for rId in re.findall(r'r:embed="([^"]+)"', bg_section.group()):
                    if rId in part.rels:
                        rel = part.rels[rId]
                        if 'image' in rel.reltype:
                            return rel.target_ref.split('/')[-1]
        except Exception:
            pass
    return None

def get_bg_color_for_slide(slide):
    for obj in [slide, slide.slide_layout]:
        try:
            fill = obj.background.fill
            if str(fill.type) == 'SOLID (1)':
                c = color_to_css(fill.fore_color)
                if c:
                    return c
        except Exception:
            pass
    return "#FFFFFF"

def parse_text_frame(tf):
    paragraphs = []
    try:
        for para in tf.paragraphs:
            align_map = {
                'left (1)': 'left', 'center (2)': 'center', 'right (3)': 'right',
                'justify (4)': 'justify',
            }
            try:
                para_align = align_map.get(str(para.alignment).lower())
            except Exception:
                para_align = None

            runs = []
            for run in para.runs:
                run_data = {'text': run.text}
                try:
                    run_data['bold'] = run.font.bold
                except Exception:
                    run_data['bold'] = None
                try:
                    run_data['italic'] = run.font.italic
                except Exception:
                    run_data['italic'] = None
                try:
                    run_data['underline'] = run.font.underline
                except Exception:
                    run_data['underline'] = None
                try:
                    sz = run.font.size
                    run_data['size_pt'] = pt_to_pt(sz) if sz else None
                except Exception:
                    run_data['size_pt'] = None
                try:
                    run_data['color'] = color_to_css(run.font.color)
                except Exception:
                    run_data['color'] = None
                try:
                    run_data['font'] = run.font.name
                except Exception:
                    run_data['font'] = None
                runs.append(run_data)

            if not runs and para.text.strip():
                runs.append({'text': para.text, 'bold': None, 'italic': None,
                             'underline': None, 'size_pt': None, 'color': None, 'font': None})

            paragraphs.append({'runs': runs, 'align': para_align})
    except Exception:
        pass
    return paragraphs


def shape_to_dict(shape, part):
    try:
        left_pct = emu_to_pct_x(shape.left or 0)
        top_pct = emu_to_pct_y(shape.top or 0)
        width_pct = emu_to_pct_x(shape.width or 0)
        height_pct = emu_to_pct_y(shape.height or 0)
    except Exception:
        return None

    result = {'left': left_pct, 'top': top_pct, 'width': width_pct, 'height': height_pct}

    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        try:
            rId = shape._element.blipFill.blip.rEmbed
            media_filename = part.rels[rId].target_ref.split('/')[-1]
            result['type'] = 'image'
            result['src'] = f"media/{media_filename}"
            result['is_gif'] = media_filename.lower().endswith('.gif')
            return result
        except Exception:
            return None

    if shape.shape_type == MSO_SHAPE_TYPE.LINE:
        try:
            result['type'] = 'line'
            result['color'] = color_to_css(shape.line.color) or '#cccccc'
            return result
        except Exception:
            return None

    if shape.has_text_frame:
        paragraphs = parse_text_frame(shape.text_frame)
        bg_color = None
        try:
            fill = shape.fill
            if str(fill.type) == 'SOLID (1)':
                bg_color = color_to_css(fill.fore_color)
        except Exception:
            pass

        va_map = {'TOP (1)': 'flex-start', 'MIDDLE (3)': 'center', 'BOTTOM (4)': 'flex-end'}
        try:
            vertical_align = va_map.get(str(shape.text_frame.vertical_anchor), 'flex-start')
        except Exception:
            vertical_align = 'flex-start'

        result['type'] = 'text'
        result['paragraphs'] = paragraphs
        result['bg_color'] = bg_color
        result['vertical_align'] = vertical_align
        return result

    return None


# ── Process slides ─────────────────────────────────────────────────────────────
slides_data = []

for pptx_idx, slide in enumerate(prs.slides):
    hidden = is_hidden(slide)
    has_gif = slide_has_gif(slide)
    vis_n = visible_num.get(pptx_idx)

    entry = {
        'pptx_idx': pptx_idx,
        'hidden': hidden,
        'has_gif': has_gif,
        'vis_n': vis_n,  # 1-based visible number, None if hidden
    }

    if not hidden:
        png_path = keynote_png(pptx_idx, vis_n)
        png_exists = png_path.exists()

        if has_gif and png_exists:
            # Screenshot + GIF overlay mode: perfect text from screenshot, live GIF on top
            entry['mode'] = 'gif_overlay'
            entry['png'] = f"slide_images_hires/{keynote_png(pptx_idx, vis_n).name}"
            entry['gifs'] = []
            png_path = keynote_png(pptx_idx, vis_n)
            for shape in slide.shapes:
                if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    try:
                        rId = shape._element.blipFill.blip.rEmbed
                        fname = slide.part.rels[rId].target_ref.split('/')[-1]
                        if fname.lower().endswith('.gif'):
                            left  = emu_to_pct_x(shape.left or 0)
                            top   = emu_to_pct_y(shape.top or 0)
                            width = emu_to_pct_x(shape.width or 0)
                            height = emu_to_pct_y(shape.height or 0)
                            gif_file = MEDIA_DIR / fname
                            if gif_file.exists() and not gif_matches_screenshot(
                                    gif_file, png_path, left, top, width, height):
                                print(f"    GIF {fname} does not match screenshot area — skipping overlay")
                                continue
                            entry['gifs'].append({
                                'src': f"media/{fname}",
                                'left': left,
                                'top': top,
                                'width': width,
                                'height': height,
                            })
                    except Exception:
                        pass
            # If no GIFs matched the screenshot, fall back to pure screenshot mode
            if not entry['gifs']:
                entry['mode'] = 'screenshot'
                del entry['gifs']
        elif not png_exists:
            # Fallback HTML mode if screenshot missing
            entry['mode'] = 'html'
            entry['bg_image'] = get_bg_image_for_slide(slide)
            entry['bg_color'] = get_bg_color_for_slide(slide)
            entry['shapes'] = []
            layout = slide.slide_layout
            for shape in layout.shapes:
                if shape.shape_type in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.LINE):
                    d = shape_to_dict(shape, layout.part)
                    if d:
                        d['from_layout'] = True
                        entry['shapes'].append(d)
            for shape in slide.shapes:
                d = shape_to_dict(shape, slide.part)
                if d:
                    entry['shapes'].append(d)
        else:
            # Screenshot mode
            entry['mode'] = 'screenshot'
            entry['png'] = f"slide_images_hires/{keynote_png(pptx_idx, vis_n).name}"

    slides_data.append(entry)
    mode = entry.get('mode', 'hidden')
    gif_count = len(entry.get('gifs', []))
    print(f"  Slide {pptx_idx+1:02d} vis={vis_n} mode={mode} gifs={gif_count}")

# Only visible slides go into the HTML
visible_slides = [s for s in slides_data if not s['hidden']]
total_slides = len(visible_slides)
print(f"\n{total_slides} visible slides: "
      f"{sum(1 for s in visible_slides if s['mode']=='screenshot')} screenshots, "
      f"{sum(1 for s in visible_slides if s['mode']=='gif_overlay')} gif_overlay, "
      f"{sum(1 for s in visible_slides if s['mode']=='html')} html")


# ── HTML rendering helpers ─────────────────────────────────────────────────────

def html_escape(text):
    return (text
        .replace('&', '&amp;')
        .replace('<', '&lt;')
        .replace('>', '&gt;')
        .replace('"', '&quot;'))

# Font family map — PPTX font names → CSS Google Fonts names
FONT_MAP = {
    'Red Hat Display': "'Red Hat Display', sans-serif",
    'RedHatDisplay': "'Red Hat Display', sans-serif",
    'Red Hat Display Medium': "'Red Hat Display', sans-serif",
    'RedHatDisplayMedium': "'Red Hat Display', sans-serif",
    'Red Hat Text': "'Red Hat Text', sans-serif",
    'RedHatText': "'Red Hat Text', sans-serif",
    'Red Hat Text Medium': "'Red Hat Text', sans-serif",
    'RedHatTextMedium': "'Red Hat Text', sans-serif",
    'Overpass': "'Overpass', sans-serif",
    'Overpass Light': "'Overpass', sans-serif",
    'OverpassLight': "'Overpass', sans-serif",
    'Overpass SemiBold': "'Overpass', sans-serif",
    'OverpassSemiBold': "'Overpass', sans-serif",
    'Barlow': "'Barlow', sans-serif",
    'Montserrat': "'Montserrat', sans-serif",
    'MontserratSemiBold': "'Montserrat', sans-serif",
    'Arial': "Arial, sans-serif",
}

DEFAULT_FONT = "'Red Hat Text', 'Overpass', sans-serif"

def css_font(font_name):
    if not font_name:
        return DEFAULT_FONT
    return FONT_MAP.get(font_name, DEFAULT_FONT)


def render_shape_html(shape):
    style = (
        f"position:absolute;"
        f"left:{shape['left']}%;"
        f"top:{shape['top']}%;"
        f"width:{shape['width']}%;"
        f"height:{shape['height']}%;"
        f"overflow:hidden;"
    )

    if shape['type'] == 'image':
        return (
            f'<div style="{style}">'
            f'<img src="{shape["src"]}" alt="" style="width:100%;height:100%;object-fit:contain;display:block;" />'
            f'</div>'
        )

    elif shape['type'] == 'line':
        return f'<div style="{style}background:{shape["color"]};"></div>'

    elif shape['type'] == 'text':
        if shape.get('bg_color'):
            style += f"background:{shape['bg_color']};"
        va = shape.get('vertical_align', 'flex-start')
        style += f"display:flex;flex-direction:column;justify-content:{va};"

        inner = []
        for para in shape['paragraphs']:
            align = para.get('align') or 'left'
            para_style = f"text-align:{align};margin:0;padding:0;line-height:1.35;min-height:0.1em;"
            spans = []
            for run in para['runs']:
                span_style = f"font-family:{css_font(run.get('font'))};"
                if run.get('size_pt'):
                    span_style += f"font-size:{run['size_pt']}pt;"
                if run.get('bold'):
                    span_style += "font-weight:bold;"
                if run.get('italic'):
                    span_style += "font-style:italic;"
                if run.get('underline'):
                    span_style += "text-decoration:underline;"
                if run.get('color'):
                    span_style += f"color:{run['color']};"
                text = html_escape(run['text'])
                spans.append(f'<span style="{span_style}">{text}</span>')

            if spans:
                inner.append(f'<p style="{para_style}">{"".join(spans)}</p>')
            else:
                inner.append(f'<p style="{para_style} opacity:0;">&nbsp;</p>')

        return f'<div style="{style}">{"".join(inner)}</div>'

    return ''


def build_slide_div(slide_entry, display_idx):
    """Build a single <div class="slide"> for the viewer."""
    slide_id = f"slide-{display_idx}"

    img_style = "position:absolute;inset:0;width:100%;height:100%;object-fit:fill;display:block;"

    if slide_entry['mode'] == 'screenshot':
        png = slide_entry['png']
        return (
            f'<div class="slide" id="{slide_id}">'
            f'<img src="{png}" alt="Slide {display_idx}" style="{img_style}" />'
            f'</div>'
        )

    if slide_entry['mode'] == 'gif_overlay':
        png = slide_entry['png']
        gifs_html = ""
        for gif in slide_entry.get('gifs', []):
            gifs_html += (
                f'<img src="{gif["src"]}" alt="" style="'
                f'position:absolute;'
                f'left:{gif["left"]}%;top:{gif["top"]}%;'
                f'width:{gif["width"]}%;height:{gif["height"]}%;'
                f'object-fit:fill;" />'
            )
        return (
            f'<div class="slide" id="{slide_id}">'
            f'<img src="{png}" alt="Slide {display_idx}" style="{img_style}" />'
            f'{gifs_html}'
            f'</div>'
        )

    # HTML mode
    bg_style = "position:absolute;inset:0;width:100%;height:100%;"
    if slide_entry.get('bg_image'):
        bg_img = slide_entry['bg_image']
        bg_style += f"background:url('media/{bg_img}') center/cover no-repeat;"
    else:
        bg_style += f"background:{slide_entry.get('bg_color','#ffffff')};"

    shapes_html = ""
    for shape in slide_entry.get('shapes', []):
        try:
            shapes_html += render_shape_html(shape)
        except Exception:
            pass

    return (
        f'<div class="slide" id="{slide_id}">'
        f'<div style="{bg_style}"></div>'
        f'<div style="position:absolute;inset:0;width:100%;height:100%;">{shapes_html}</div>'
        f'</div>'
    )


# ── Assemble HTML ──────────────────────────────────────────────────────────────
all_slides_html = "\n".join(
    build_slide_div(s, i + 1) for i, s in enumerate(visible_slides)
)


HTML = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>{PPTX_PATH.stem} — Slides</title>
<link rel="preconnect" href="https://fonts.googleapis.com" />
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />
<link href="https://fonts.googleapis.com/css2?family=Red+Hat+Display:ital,wght@0,300;0,400;0,500;0,600;0,700;0,800;0,900;1,300;1,400;1,500;1,600;1,700&family=Red+Hat+Text:ital,wght@0,300;0,400;0,500;0,600;0,700;1,300;1,400;1,500&family=Overpass:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;0,900;1,100;1,200;1,300;1,400&family=Barlow:ital,wght@0,300;0,400;0,500;0,600;0,700;1,400&family=Montserrat:ital,wght@0,400;0,500;0,600;0,700;1,400&display=swap" rel="stylesheet" />
<style>
  *, *::before, *::after {{ box-sizing: border-box; }}

  :root {{
    --bg: #111216;
    --chrome: #18191f;
    --chrome2: #1d1e26;
    --border: #2c2e3d;
    --accent: #e83535;
    --accent2: #5b8af5;
    --text: #dde1f0;
    --muted: #5c6078;
  }}

  html, body {{
    margin: 0; padding: 0;
    background: var(--bg);
    color: var(--text);
    font-family: 'Red Hat Text', 'Overpass', sans-serif;
    height: 100%;
    overflow: hidden;
    -webkit-font-smoothing: antialiased;
  }}

  .fs-btn {{
    background: none;
    border: 1px solid var(--border);
    border-radius: 4px;
    color: var(--muted);
    font-size: 11px;
    padding: 3px 10px;
    cursor: pointer;
    font-family: 'Red Hat Text', monospace;
    transition: color 0.15s, border-color 0.15s, background 0.15s;
  }}
  .fs-btn:hover {{ color: var(--text); border-color: var(--accent2); background: rgba(91,138,245,0.08); }}

  .progress-bar {{
    position: fixed;
    top: 0; left: 0;
    height: 2px;
    background: linear-gradient(90deg, var(--accent), var(--accent2));
    transition: width 0.3s cubic-bezier(0.4,0,0.2,1);
    z-index: 500;
    box-shadow: 0 0 8px rgba(232,53,53,0.4);
  }}

  .app {{
    position: fixed;
    top: 2px; left: 0; right: 0; bottom: 0;
    display: grid;
    grid-template-rows: 1fr 52px;
  }}

  .stage {{
    display: flex;
    align-items: center;
    justify-content: center;
    position: relative;
    overflow: hidden;
    padding: 20px 64px;
    background: radial-gradient(ellipse at center, #1a1b22 0%, var(--bg) 70%);
  }}

  .slide-viewport {{
    position: relative;
    aspect-ratio: {SLIDE_W} / {SLIDE_H};
    max-width: calc((100vh - 92px - 52px) * {SLIDE_W} / {SLIDE_H});
    max-height: calc(100vh - 92px - 52px);
    width: 100%;
    background: #fff;
    border-radius: 3px;
    overflow: hidden;
    box-shadow:
      0 0 0 1px rgba(255,255,255,0.06),
      0 4px 12px rgba(0,0,0,0.3),
      0 20px 60px rgba(0,0,0,0.5),
      0 60px 120px rgba(0,0,0,0.3);
  }}

  .slide {{
    display: none;
    position: absolute;
    inset: 0;
    width: 100%;
    height: 100%;
  }}
  .slide.active {{ display: block; }}

  .nav-btn {{
    position: absolute;
    top: 50%;
    transform: translateY(-50%);
    background: rgba(24, 25, 31, 0.7);
    border: 1px solid var(--border);
    border-radius: 50%;
    width: 44px; height: 44px;
    display: flex;
    align-items: center;
    justify-content: center;
    cursor: pointer;
    color: var(--text);
    font-size: 18px;
    user-select: none;
    backdrop-filter: blur(12px);
    transition: background 0.15s, border-color 0.15s, transform 0.15s, box-shadow 0.15s;
    z-index: 100;
  }}
  .nav-btn:hover {{
    background: var(--accent);
    border-color: var(--accent);
    transform: translateY(-50%) scale(1.1);
    box-shadow: 0 0 20px rgba(232,53,53,0.3);
  }}
  .nav-btn.prev {{ left: 12px; }}
  .nav-btn.next {{ right: 12px; }}
  .nav-btn.disabled {{ opacity: 0.2; pointer-events: none; }}

  .chrome {{
    background: var(--chrome);
    border-top: 1px solid var(--border);
    display: flex;
    align-items: center;
    gap: 12px;
    padding: 0 16px;
    height: 52px;
  }}

  .counter {{
    display: none;
  }}

  .kbd-hint {{
    font-family: 'Red Hat Text', monospace;
    font-size: 10px;
    color: var(--muted);
    white-space: nowrap;
    display: flex;
    align-items: center;
    gap: 4px;
    opacity: 0.7;
  }}
  .kbd {{
    border: 1px solid var(--border);
    border-radius: 3px;
    padding: 1px 5px;
    font-size: 9px;
    background: var(--chrome2);
  }}
</style>
</head>
<body>

<div class="progress-bar" id="progress-bar" style="width:0%"></div>

<div class="app">
  <div class="stage">
    <button class="nav-btn prev disabled" id="btn-prev" onclick="prevSlide()">&#8592;</button>
    <div class="slide-viewport" id="slide-viewport">
{all_slides_html}
    </div>
    <button class="nav-btn next" id="btn-next" onclick="nextSlide()">&#8594;</button>
  </div>

  <div class="chrome">
    <button class="fs-btn" onclick="toggleFullscreen()">&#x26F6; Fullscreen</button>
    <div class="kbd-hint">
      <span class="kbd">&#8592;</span>
      <span class="kbd">&#8594;</span>
      &nbsp;navigate &nbsp;
      <span class="kbd">F</span>
      fullscreen
    </div>
  </div>
</div>

<script>
(function() {{
  const TOTAL = {total_slides};
  let current = 1;

  function goTo(n) {{
    n = Math.max(1, Math.min(TOTAL, n));
    const prevEl = document.getElementById('slide-' + current);
    if (prevEl) prevEl.classList.remove('active');
    current = n;

    const curEl = document.getElementById('slide-' + current);
    if (curEl) curEl.classList.add('active');

    document.getElementById('counter').textContent = current + ' / ' + TOTAL;
    const pct = TOTAL > 1 ? ((current - 1) / (TOTAL - 1) * 100).toFixed(2) : 100;
    document.getElementById('progress-bar').style.width = pct + '%';
    document.getElementById('btn-prev').classList.toggle('disabled', current === 1);
    document.getElementById('btn-next').classList.toggle('disabled', current === TOTAL);
  }}

  window.goTo = goTo;
  window.nextSlide = function() {{ goTo(current + 1); }};
  window.prevSlide = function() {{ goTo(current - 1); }};

  window.toggleFullscreen = function() {{
    const el = document.getElementById('slide-viewport');
    if (!document.fullscreenElement) {{
      el.requestFullscreen().catch(() => {{}});
    }} else {{
      document.exitFullscreen();
    }}
  }};

  document.addEventListener('keydown', function(e) {{
    if (e.target.tagName === 'INPUT' || e.target.tagName === 'TEXTAREA') return;
    switch(e.key) {{
      case 'ArrowRight': case 'ArrowDown': case 'PageDown':
        e.preventDefault(); nextSlide(); break;
      case 'ArrowLeft': case 'ArrowUp': case 'PageUp':
        e.preventDefault(); prevSlide(); break;
      case ' ':
        e.preventDefault(); nextSlide(); break;
      case 'Home': e.preventDefault(); goTo(1); break;
      case 'End': e.preventDefault(); goTo(TOTAL); break;
      case 'f': case 'F': toggleFullscreen(); break;
    }}
  }});

  let touchStartX = 0;
  document.addEventListener('touchstart', e => {{ touchStartX = e.touches[0].clientX; }}, {{ passive: true }});
  document.addEventListener('touchend', e => {{
    const dx = e.changedTouches[0].clientX - touchStartX;
    if (Math.abs(dx) > 50) dx < 0 ? nextSlide() : prevSlide();
  }});

  goTo(1);
}})();
</script>
</body>
</html>
"""

OUTPUT_HTML.write_text(HTML, encoding='utf-8')
print(f"\nWrote {OUTPUT_HTML}  ({OUTPUT_HTML.stat().st_size / 1024:.1f} KB)")
