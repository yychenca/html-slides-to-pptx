---
name: html-slides-to-pptx
description: >-
  Convert HTML+SVG presentation files into PowerPoint (.pptx) with native
  editable shapes. Use when user wants to convert HTML slides, SVG
  presentations, or web-based slide decks into PowerPoint format. Parses
  SVG elements and creates corresponding native PowerPoint shapes (text boxes,
  rectangles, lines, circles, polygons, donut/pie charts). Supports any HTML
  presentation with class="slide" SVG elements.
---

# HTML Slides to PPTX Converter

Convert self-contained HTML+SVG presentations into PowerPoint files with
**native editable shapes** — text boxes, rectangles, lines, circles, charts, and polygons.

## Requirements

Python packages (install if missing): `python-pptx`, `beautifulsoup4`

## Usage

```bash
python scripts/convert.py <input.html> [output.pptx]
```

## How It Works

1. Parse HTML, find all `<svg class="slide">` elements
2. **Bake animation end-states**: Before converting, apply `<animate to="...">` values
   to parent elements so animated charts render at their final state (e.g., bars that
   grow from width=0 get their final width applied)
3. For each SVG slide, walk the element tree and convert:
   - `<rect>` → PowerPoint rectangle (rounded if `rx` > 0)
   - `<text>` → PowerPoint text box with font, color, alignment
   - `<line>` → Freeform line shape
   - `<circle>` → Oval, or **donut/pie segment** if stroke-dasharray present
   - `<ellipse>` → PowerPoint oval
   - `<polygon>`, `<polyline>` → Freeform shape
   - `<g>` → Recurse with transform offset
4. Coordinate mapping: SVG viewBox 3840×2160 → PPTX 16:9 widescreen (scale ≈ 3175 EMU/unit)
5. Font scaling: SVG px × 0.25 = PowerPoint pt
6. Filter decorative elements using per-element-type opacity thresholds:
   - `<text>` opacity < 0.5 → skip (matrix rain, ghost text)
   - `<line>` opacity < 0.9 → skip (decorative border lines)
   - Other elements opacity < 0.36 → skip
7. Skip corner bracket polylines (L-shaped marks at slide edges)

## Supported SVG Features

| SVG Element | PPTX Shape | Notes |
|---|---|---|
| `<rect>` | Rectangle / Rounded Rectangle | Corner radius via adjustments |
| `<text>` | TextBox | text-anchor, font-size, font-weight, fill color |
| `<line>` | Freeform (2 points) | stroke color and width |
| `<circle>` | Oval | cx, cy, r |
| `<circle>` + stroke-dasharray | Freeform annular arc | Donut/pie chart segments |
| `<ellipse>` | Oval | cx, cy, rx, ry |
| `<polygon>` | Freeform (closed) | points attribute |
| `<polyline>` | Freeform (open) | points attribute |
| `<g>` | Group (recursed) | translate transform, opacity |
| `<image>` | Picture | Base64 data URI images (avatars, logos) |
| `<animate>` | (baked into parent) | End-state applied before conversion |

## Key Implementation Details

### Animation Baking
SVG charts often animate from zero to final values (e.g., `<rect width="0"><animate
attributeName="width" to="1640">`). The converter applies the `to` value to the parent
element before conversion. Supported animated attributes: width, height, x, y, cx, cy, r,
font-size, opacity, stroke-dasharray, stroke-dashoffset.

### Donut/Pie Chart Segments
SVG donut charts use `<circle>` with `stroke-dasharray` and `stroke-dashoffset` to draw
arc segments. The converter detects this pattern (fill=none + stroke-dasharray + thick
stroke-width) and draws each segment as a filled freeform annular arc, using the stroke
color as the fill color.

### Decorative Element Filtering
HTML+SVG presentations often include decorative background elements (matrix rain text,
corner brackets, faint border lines). The converter uses per-element-type opacity
thresholds to filter these while preserving intentional semi-transparent content like
chart bars.

### Embedded Images
SVG `<image>` elements with base64 data URIs (e.g., logos, avatars) are decoded and
inserted as PowerPoint pictures at the correct position and size.

## Limitations

- `<path>` elements skipped (complex bezier curves)
- SVG filters (blur, glow) not replicated
- Gradient/pattern fills skipped
- Text width is estimated (may clip on very long strings)
