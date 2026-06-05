# genaiops-slides

Slide decks for the AI501 GenAIOps Enablement course, served via GitHub Pages at `https://rhoai-genaiops.github.io/genaiops-slides/`.

Also contains `convert.py` — a tool to convert PowerPoint (.pptx) files to self-contained HTML slideshows, preserving animated GIFs, fonts, diagrams, and colors.

## The approach

A naive pptx → HTML conversion loses fonts and diagrams because text styling is usually inherited from the slide master/theme rather than set inline. A naive screenshot approach loses animated GIFs.

**Solution: hybrid rendering**

| Slide type | Rendering |
|---|---|
| Static slide | Pixel-perfect PNG screenshot (from PDF via pdftoppm) |
| Slide with GIF(s) | Screenshot as background layer + animated GIF overlaid at exact position |

This gives you the best of both worlds: perfect fidelity for text/diagrams/colors, and live animation for GIF slides.

## Requirements

- **poppler** (`pdftoppm`) for PDF → PNG conversion: `brew install poppler`
- Python 3 with **python-pptx** and **lxml**

## Setup

```bash
python3 -m venv venv
venv/bin/pip install -r requirements.txt
brew install poppler   # if not already installed
```

## Usage

### Step 1 — Get a PDF of the deck

Export a PDF from PowerPoint, Keynote, or Google Slides — whichever you have access to. This PDF is used to generate high-res slide screenshots.

### Step 2 — Run the converter

```bash
venv/bin/python3 convert.py --slide /path/to/deck.pptx --pdf /path/to/deck.pdf
```

The script will:
1. Create a `deck/` subfolder next to the PPTX
2. Run `pdftoppm` to convert the PDF to 1920×1080 PNGs
3. Extract media (images, GIFs) from the PPTX
4. Generate `deck/deck.html`

If you already ran the script before (PNGs exist), the `--pdf` flag is optional — it skips the `pdftoppm` step automatically.

## Naming convention

Use Linux-friendly names with no spaces to avoid URL encoding issues on GitHub Pages:

| Pattern | Example |
|---|---|
| `N-Title_Words` | `1-The_AI_Orientation` |
| `N.M-Title_Words` | `1.5-What_is_GenAIOps` |
| Replace ` - ` with `-` | `2 - Prompt Engineering` → `2-Prompt_Engineering` |
| Replace spaces with `_` | within the title |
| Replace `&` with `and` | `Safety & Guardrails` → `Safety_and_Guardrails` |
| Strip trailing spaces | `11 - MaaS ` → `11-MaaS` |

## Output structure

Each deck gets its own subfolder, so multiple decks never collide:

```
genaiops-slides/
├── convert.py
├── requirements.txt
├── my-deck.pptx          # source (not committed)
├── my-deck.pdf           # source (not committed)
└── my-deck/              # committed — served via GitHub Pages
    ├── my-deck.html      # the slideshow
    ├── media/            # images and GIFs extracted from the PPTX
    └── slide_images_hires/  # 1920×1080 PNGs generated from the PDF
```

## HTML viewer features

- Prev/next arrow buttons + keyboard navigation (←/→, Space, PageUp/Down, Home/End)
- Touch/swipe support
- Progress bar
- Fullscreen button — goes full-screen on the slide itself (F key)
- Hidden slides from the PPTX are automatically skipped

## How GIF overlay works

For slides that contain GIFs:

1. The screenshot PNG is used as the full-bleed background — giving correct fonts, colors, and any diagrams
2. Each GIF's position and size is read from the PPTX (in EMU units), converted to percentages of slide dimensions
3. The GIF is absolutely positioned as an `<img>` on top of the screenshot at exactly those coordinates

This means the static screenshot covers the GIF's "static frame" beneath it, and the live GIF sits on top, perfectly registered.

## Notes

- PDF + `pdftoppm` at 192dpi gives crisp 1920×1080 PNGs. Keynote's built-in PNG export is only 720×405 — avoid it.
- Hidden slides (`show="0"` in the PPTX XML) are detected and excluded automatically.

## Reducing repo size: base64 embedding

Each deck's `slide_images_hires/` folder (1920×1080 PNGs) is the main source of size — typically 5–100MB per deck. If the repo gets too large for GitHub (soft limit: 1GB; hard per-file limit: 100MB), you can embed the PNGs as base64 directly into the HTML so the output is a single self-contained file with no external dependencies.

Add this post-processing step after `convert.py` generates the HTML:

```python
import base64, re
from pathlib import Path

def embed_images(html_path):
    html = Path(html_path).read_text()

    def to_base64(m):
        src = m.group(1)
        # Only embed local paths, not http/data URIs
        if src.startswith('http') or src.startswith('data:'):
            return m.group(0)
        img_path = Path(html_path).parent / src
        if not img_path.exists():
            return m.group(0)
        ext = img_path.suffix.lstrip('.').lower()
        mime = {'png': 'image/png', 'jpg': 'image/jpeg', 'jpeg': 'image/jpeg',
                'gif': 'image/gif', 'svg': 'image/svg+xml'}.get(ext, 'image/png')
        b64 = base64.b64encode(img_path.read_bytes()).decode()
        return f'src="data:{mime};base64,{b64}"'

    html = re.sub(r'src="([^"]+)"', to_base64, html)
    Path(html_path).write_text(html)
    print(f"Embedded images into {html_path}  ({Path(html_path).stat().st_size / 1024 / 1024:.1f} MB)")

embed_images("my-deck/my-deck.html")
```

**Trade-offs:**

| | External files (default) | Base64 embedded |
|---|---|---|
| Output | HTML + `media/` + `slide_images_hires/` | Single HTML file |
| Repo size | Same | Same (base64 is ~33% larger than binary) |
| Git performance | Many small files, git tracks diffs | One large blob, no diffs |
| Browser load | Files cached separately | Entire file must load before first slide |
| Portability | Must keep folders together | Truly self-contained, easy to share |

Base64 embedding does **not** reduce total repo size — it trades many files for one large file. The real size reduction comes from lowering the PNG resolution (e.g. `-r 120` instead of `-r 192` in `pdftoppm`) or using JPEG instead of PNG for the screenshot slides.
