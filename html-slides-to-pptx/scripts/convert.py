"""
HTML+SVG Slides to Native PowerPoint Converter

Parses SVG elements from HTML presentation files and converts them to
native, editable PowerPoint shapes (text boxes, rectangles, lines, etc.).

Usage:
    python convert.py <input.html> [output.pptx]
"""

import argparse
import base64
import io
import math
import re
import sys
import tempfile
from pathlib import Path

try:
    from bs4 import BeautifulSoup, NavigableString
except ImportError:
    print("ERROR: beautifulsoup4 not installed. Run: pip install beautifulsoup4")
    sys.exit(1)

try:
    from pptx import Presentation
    from pptx.util import Emu, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.oxml.ns import qn
except ImportError:
    print("ERROR: python-pptx not installed. Run: pip install python-pptx")
    sys.exit(1)

# ---------------------------------------------------------------------------
# Constants — SVG viewBox 3840×2160 → PPTX 16:9 widescreen
# ---------------------------------------------------------------------------
VIEWBOX_W = 3840
VIEWBOX_H = 2160
SLIDE_W_EMU = 12192000  # 13.333 inches
SLIDE_H_EMU = 6858000   # 7.5 inches
SCALE = SLIDE_W_EMU / VIEWBOX_W  # 3175 EMU per SVG unit
FONT_SCALE = SCALE / 12700       # SVG font-size → pt  ≈ 0.25

# ---------------------------------------------------------------------------
# Utility helpers
# ---------------------------------------------------------------------------

def svg_to_emu(val):
    return int(float(val) * SCALE)

def svg_font_to_pt(font_size):
    return max(1, round(float(font_size) * FONT_SCALE, 1))

def get_f(elem, attr, default=0.0):
    v = elem.get(attr)
    if v is None:
        return default
    try:
        return float(v)
    except ValueError:
        return default

def parse_color(s):
    """Return (RGBColor, alpha) or (None, 0)."""
    if not s or s.strip() in ('none', ''):
        return None, 0
    s = s.strip()
    if s.startswith('url('):
        return None, 0
    m = re.match(r'rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*(?:,\s*([\d.]+))?\)', s)
    if m:
        r, g, b = int(m.group(1)), int(m.group(2)), int(m.group(3))
        a = float(m.group(4)) if m.group(4) else 1.0
        return RGBColor(r, g, b), a
    m = re.match(r'^#([0-9a-fA-F]{6})$', s)
    if m:
        h = m.group(1)
        return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)), 1.0
    m = re.match(r'^#([0-9a-fA-F]{3})$', s)
    if m:
        h = m.group(1)
        return RGBColor(int(h[0]+h[0], 16), int(h[1]+h[1], 16), int(h[2]+h[2], 16)), 1.0
    named = {'white': (255,255,255), 'black': (0,0,0), 'red': (255,0,0),
             'green': (0,128,0), 'blue': (0,0,255), 'yellow': (255,255,0)}
    if s.lower() in named:
        r,g,b = named[s.lower()]
        return RGBColor(r,g,b), 1.0
    return None, 0

def parse_points(s):
    return [(float(x), float(y)) for x, y in re.findall(r'([-\d.]+)[,\s]+([-\d.]+)', s)]

def parse_font_family(ff):
    if not ff:
        return 'Arial'
    first = ff.split(',')[0].strip().strip("'\"")
    if first and first not in ('monospace', 'sans-serif'):
        return first
    return 'Courier New' if 'monospace' in ff else 'Arial'

def get_text_content(elem):
    parts = []
    for child in elem.children:
        if isinstance(child, NavigableString):
            t = child.strip()
            if t:
                parts.append(t)
    return ' '.join(parts) if parts else elem.get_text(strip=True)

def set_fill_alpha(shape, alpha):
    """Set fill transparency via OOXML."""
    if alpha >= 0.99:
        return
    solid = shape._element.find('.//' + qn('a:solidFill'))
    if solid is None:
        return
    srgb = solid.find(qn('a:srgbClr'))
    if srgb is None:
        return
    a_el = srgb.find(qn('a:alpha'))
    if a_el is None:
        from lxml import etree
        a_el = etree.SubElement(srgb, qn('a:alpha'))
    a_el.set('val', str(int(alpha * 100000)))

SKIP_TAGS = frozenset([
    'animate', 'animateTransform', 'animateMotion', 'set',
    'filter', 'defs', 'use', 'clipPath', 'mask', 'style',
    'linearGradient', 'radialGradient', 'pattern',
    'feGaussianBlur', 'feMerge', 'feMergeNode',
    'title', 'desc', 'metadata', 'switch',
])

# ---------------------------------------------------------------------------
# Converter
# ---------------------------------------------------------------------------

class SVGToPPTXConverter:
    def __init__(self):
        self.prs = Presentation()
        self.prs.slide_width = Emu(SLIDE_W_EMU)
        self.prs.slide_height = Emu(SLIDE_H_EMU)
        self.blank_layout = None
        for lo in self.prs.slide_layouts:
            if 'blank' in lo.name.lower():
                self.blank_layout = lo
                break
        if not self.blank_layout:
            self.blank_layout = self.prs.slide_layouts[6]
        self.stats = {'slides': 0, 'shapes': 0, 'skipped': 0}

    # ------------------------------------------------------------------
    def convert(self, html_path, pptx_path):
        html = Path(html_path).read_text(encoding='utf-8-sig')
        soup = BeautifulSoup(html, 'html.parser')
        svgs = soup.find_all('svg', class_='slide')
        if not svgs:
            print("ERROR: No <svg class='slide'> elements found"); sys.exit(1)
        print(f"Found {len(svgs)} slides")
        for i, svg in enumerate(svgs):
            self._apply_animations(svg)
            self._process_slide(svg, i)
        self.prs.save(pptx_path)
        import os
        mb = os.path.getsize(pptx_path) / 1048576
        print(f"Saved: {pptx_path} ({mb:.1f} MB)")
        print(f"Slides: {self.stats['slides']}  Shapes: {self.stats['shapes']}  Skipped: {self.stats['skipped']}")

    # ------------------------------------------------------------------
    @staticmethod
    def _apply_animations(svg):
        """Bake animation end-states into parent element attributes.

        SVG animations (e.g. <animate attributeName="width" to="1640">)
        start from initial values and animate to final values. Since PPTX
        is static, we apply the 'to' value directly so charts render at
        their final state.
        """
        for anim in svg.find_all('animate'):
            attr = anim.get('attributename') or anim.get('attributeName')
            to_val = anim.get('to')
            parent = anim.parent
            if not attr or not to_val or not parent:
                continue
            # Only apply for geometric/visual attributes
            if attr in ('width', 'height', 'x', 'y', 'cx', 'cy', 'r',
                        'rx', 'ry', 'x1', 'y1', 'x2', 'y2',
                        'font-size', 'opacity',
                        'stroke-dasharray', 'stroke-dashoffset'):
                parent[attr] = to_val

    # ------------------------------------------------------------------
    def _process_slide(self, svg, idx):
        slide = self.prs.slides.add_slide(self.blank_layout)
        for ph in list(slide.placeholders):
            ph._element.getparent().remove(ph._element)
        self._walk(slide, svg, 0, 0)
        self.stats['slides'] += 1
        print(f"  Slide {idx+1}")

    def _walk(self, slide, parent, ox, oy):
        for child in parent.children:
            if isinstance(child, NavigableString):
                continue
            try:
                self._handle(slide, child, ox, oy)
            except Exception:
                self.stats['skipped'] += 1

    def _handle(self, slide, el, ox, oy):
        tag = el.name
        if not tag or tag in SKIP_TAGS:
            return
        if tag == 'g':
            dx, dy = 0, 0
            t = el.get('transform', '')
            m = re.search(r'translate\(\s*([-\d.]+)[,\s]+([-\d.]+)', t)
            if m:
                dx, dy = float(m.group(1)), float(m.group(2))
            op = get_f(el, 'opacity', 1)
            if op < 0.5:
                return
            self._walk(slide, el, ox+dx, oy+dy)
            return
        op = get_f(el, 'opacity', 1)
        # Per-element-type opacity thresholds:
        #   text < 0.5  → decorative matrix rain (opacity 0.2–0.45)
        #   line < 0.9  → decorative box border lines (opacity 0.7–0.8)
        #   others < 0.36 → ghost overlays
        if tag == 'text' and op < 0.5:
            return
        if tag == 'line' and op < 0.9:
            return
        if tag not in ('text', 'line') and op < 0.36:
            return
        # Skip corner bracket polylines (short L-shaped marks at slide edges)
        if tag == 'polyline':
            pts = parse_points(el.get('points', ''))
            if len(pts) == 2 and self._is_corner_bracket(pts):
                return
        fill_s = el.get('fill', '')
        if fill_s.startswith('url('):
            self.stats['skipped'] += 1
            return
        dispatch = {
            'rect': self._rect, 'text': self._text, 'line': self._line,
            'circle': self._circle, 'ellipse': self._ellipse,
            'polygon': self._polygon, 'polyline': self._polyline,
            'image': self._image,
        }
        fn = dispatch.get(tag)
        if fn:
            fn(slide, el, ox, oy)
        else:
            self.stats['skipped'] += 1

    # ------------------------------------------------------------------
    # Element handlers
    # ------------------------------------------------------------------
    @staticmethod
    def _is_corner_bracket(pts):
        """Detect L-shaped corner brackets at slide edges."""
        if len(pts) != 2:
            return False
        (x1, y1), (x2, y2) = pts
        MARGIN = 250
        at_edge = lambda v, lo, hi: v <= lo + MARGIN or v >= hi - MARGIN
        if at_edge(x1, 0, VIEWBOX_W) and at_edge(y1, 0, VIEWBOX_H):
            span = abs(x2 - x1) + abs(y2 - y1)
            return span <= MARGIN
        if at_edge(x2, 0, VIEWBOX_W) and at_edge(y2, 0, VIEWBOX_H):
            span = abs(x2 - x1) + abs(y2 - y1)
            return span <= MARGIN
        return False

    def _rect(self, slide, el, ox, oy):
        x = get_f(el, 'x') + ox
        y = get_f(el, 'y') + oy
        w = get_f(el, 'width')
        h = get_f(el, 'height')
        if w <= 0 or h <= 0:
            return
        rx = get_f(el, 'rx')
        stype = MSO_SHAPE.ROUNDED_RECTANGLE if rx > 0 else MSO_SHAPE.RECTANGLE
        shape = slide.shapes.add_shape(
            stype, Emu(svg_to_emu(x)), Emu(svg_to_emu(y)),
            Emu(svg_to_emu(w)), Emu(svg_to_emu(h)))
        if rx > 0:
            shorter = min(w, h)
            if shorter > 0:
                try:
                    shape.adjustments[0] = min(rx / (shorter / 2), 0.5)
                except Exception:
                    pass
        self._fill_stroke(shape, el)
        self.stats['shapes'] += 1

    def _text(self, slide, el, ox, oy):
        text = get_text_content(el)
        if not text:
            return
        x = get_f(el, 'x') + ox
        y = get_f(el, 'y') + oy
        fs = get_f(el, 'font-size', 48)
        pt = svg_font_to_pt(fs)
        anchor = el.get('text-anchor', 'start')
        ff = parse_font_family(el.get('font-family', ''))
        bold = el.get('font-weight', '') in ('bold', '700', '800', '900')
        fill_c, fa = parse_color(el.get('fill', '#000000'))
        if not fill_c:
            fill_c = RGBColor(0, 0, 0)

        is_mono = 'courier' in ff.lower() or 'mono' in ff.lower()
        cw = 0.62 if is_mono else 0.52
        est_w = len(text) * fs * cw + fs * 2
        est_w = max(est_w, fs * 3)
        box_h = fs * 1.5

        if anchor == 'middle':
            box_l = x - est_w / 2
        elif anchor == 'end':
            box_l = x - est_w
        else:
            box_l = x

        box_t = y - fs * 0.82

        # Clamp
        if box_l < 0:
            est_w += box_l
            box_l = 0
        if box_l + est_w > VIEWBOX_W:
            est_w = VIEWBOX_W - box_l
        if box_t < 0:
            box_t = 0
        est_w = max(est_w, fs)

        txbox = slide.shapes.add_textbox(
            Emu(svg_to_emu(box_l)), Emu(svg_to_emu(box_t)),
            Emu(svg_to_emu(est_w)), Emu(svg_to_emu(box_h)))
        tf = txbox.text_frame
        tf.word_wrap = False
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Emu(0)

        p = tf.paragraphs[0]
        p.text = text
        if anchor == 'middle':
            p.alignment = PP_ALIGN.CENTER
        elif anchor == 'end':
            p.alignment = PP_ALIGN.RIGHT
        else:
            p.alignment = PP_ALIGN.LEFT
        p.space_before = p.space_after = Pt(0)

        run = p.runs[0]
        run.font.name = ff
        run.font.size = Pt(pt)
        run.font.color.rgb = fill_c
        run.font.bold = bold
        self.stats['shapes'] += 1

    def _line(self, slide, el, ox, oy):
        x1 = get_f(el, 'x1') + ox; y1 = get_f(el, 'y1') + oy
        x2 = get_f(el, 'x2') + ox; y2 = get_f(el, 'y2') + oy
        sc, _ = parse_color(el.get('stroke', '#000'))
        sw = get_f(el, 'stroke-width', 1)
        if not sc:
            return
        ex1, ey1 = svg_to_emu(x1), svg_to_emu(y1)
        ex2, ey2 = svg_to_emu(x2), svg_to_emu(y2)
        bld = slide.shapes.build_freeform(ex1, ey1)
        bld.add_line_segments([(ex2, ey2)])
        shape = bld.convert_to_shape()
        shape.fill.background()
        shape.line.color.rgb = sc
        shape.line.width = Emu(max(svg_to_emu(sw), 1))
        self.stats['shapes'] += 1

    def _circle(self, slide, el, ox, oy):
        cx = get_f(el, 'cx') + ox; cy = get_f(el, 'cy') + oy
        r = get_f(el, 'r')
        if r <= 0:
            return
        # Detect donut/pie segment: circle with stroke-dasharray and thick stroke
        dasharray = el.get('stroke-dasharray', '').strip()
        sw = get_f(el, 'stroke-width', 0)
        fill_s = el.get('fill', '')
        if dasharray and sw > 0 and fill_s in ('none', ''):
            self._donut_segment(slide, el, cx, cy, r, sw, dasharray)
            return
        shape = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            Emu(svg_to_emu(cx - r)), Emu(svg_to_emu(cy - r)),
            Emu(svg_to_emu(2*r)), Emu(svg_to_emu(2*r)))
        self._fill_stroke(shape, el)
        self.stats['shapes'] += 1

    def _donut_segment(self, slide, el, cx, cy, r, sw, dasharray):
        """Convert a stroke-dasharray circle segment into a filled annular arc."""
        parts = [float(x) for x in dasharray.replace(',', ' ').split()]
        if len(parts) < 1 or parts[0] <= 0:
            return
        arc_len = parts[0]
        circumference = 2 * math.pi * r
        if circumference <= 0:
            return
        offset = get_f(el, 'stroke-dashoffset', 0)
        # SVG circle stroke starts at 3 o'clock, goes clockwise
        # Negative dashoffset shifts start forward along the path
        start_angle = (-offset / circumference) * 2 * math.pi
        arc_angle = (arc_len / circumference) * 2 * math.pi

        r_outer = r + sw / 2
        r_inner = r - sw / 2
        n_seg = max(36, int(abs(arc_angle) / (math.pi / 36)))

        # Outer arc (clockwise)
        points = []
        for i in range(n_seg + 1):
            t = start_angle + (arc_angle * i / n_seg)
            points.append((svg_to_emu(cx + r_outer * math.cos(t)),
                           svg_to_emu(cy + r_outer * math.sin(t))))
        # Inner arc (reverse to close shape)
        for i in range(n_seg, -1, -1):
            t = start_angle + (arc_angle * i / n_seg)
            points.append((svg_to_emu(cx + r_inner * math.cos(t)),
                           svg_to_emu(cy + r_inner * math.sin(t))))

        bld = slide.shapes.build_freeform(points[0][0], points[0][1])
        bld.add_line_segments(points[1:] + [points[0]])
        shape = bld.convert_to_shape()

        # Fill with the stroke color (SVG donut uses stroke as visual color)
        sc, _ = parse_color(el.get('stroke', ''))
        if sc:
            shape.fill.solid()
            shape.fill.fore_color.rgb = sc
            op = get_f(el, 'opacity', 1)
            if op < 0.99:
                set_fill_alpha(shape, op)
        shape.line.fill.background()
        self.stats['shapes'] += 1

    def _ellipse(self, slide, el, ox, oy):
        cx = get_f(el, 'cx') + ox; cy = get_f(el, 'cy') + oy
        rx = get_f(el, 'rx'); ry = get_f(el, 'ry')
        if rx <= 0 or ry <= 0:
            return
        shape = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            Emu(svg_to_emu(cx - rx)), Emu(svg_to_emu(cy - ry)),
            Emu(svg_to_emu(2*rx)), Emu(svg_to_emu(2*ry)))
        self._fill_stroke(shape, el)
        self.stats['shapes'] += 1

    def _polygon(self, slide, el, ox, oy):
        pts = parse_points(el.get('points', ''))
        if len(pts) < 3:
            return
        pts = [(px+ox, py+oy) for px,py in pts]
        ep = [(svg_to_emu(px), svg_to_emu(py)) for px,py in pts]
        bld = slide.shapes.build_freeform(ep[0][0], ep[0][1])
        bld.add_line_segments(ep[1:] + [ep[0]])
        shape = bld.convert_to_shape()
        self._fill_stroke(shape, el)
        self.stats['shapes'] += 1

    def _polyline(self, slide, el, ox, oy):
        pts = parse_points(el.get('points', ''))
        if len(pts) < 2:
            return
        pts = [(px+ox, py+oy) for px,py in pts]
        ep = [(svg_to_emu(px), svg_to_emu(py)) for px,py in pts]
        bld = slide.shapes.build_freeform(ep[0][0], ep[0][1])
        bld.add_line_segments(ep[1:])
        shape = bld.convert_to_shape()
        self._fill_stroke(shape, el)
        self.stats['shapes'] += 1

    def _image(self, slide, el, ox, oy):
        """Insert base64-encoded <image> elements as pictures."""
        href = el.get('href') or el.get('xlink:href', '')
        if not href:
            return
        x = get_f(el, 'x') + ox
        y = get_f(el, 'y') + oy
        w = get_f(el, 'width')
        h = get_f(el, 'height')
        if w <= 0 or h <= 0:
            return
        # Handle data URI (base64)
        m = re.match(r'data:image/(\w+);base64,(.+)', href, re.DOTALL)
        if m:
            img_data = base64.b64decode(m.group(2))
            img_stream = io.BytesIO(img_data)
            slide.shapes.add_picture(
                img_stream,
                Emu(svg_to_emu(x)), Emu(svg_to_emu(y)),
                Emu(svg_to_emu(w)), Emu(svg_to_emu(h)))
            self.stats['shapes'] += 1
        else:
            self.stats['skipped'] += 1

    # ------------------------------------------------------------------
    def _fill_stroke(self, shape, el):
        fc, fa = parse_color(el.get('fill', ''))
        op = get_f(el, 'opacity', 1)
        if fc:
            shape.fill.solid()
            shape.fill.fore_color.rgb = fc
            total_a = fa * op
            if total_a < 0.99:
                set_fill_alpha(shape, total_a)
        else:
            shape.fill.background()

        sc, _ = parse_color(el.get('stroke', ''))
        sw = get_f(el, 'stroke-width', 0)
        if sc and sw > 0:
            shape.line.color.rgb = sc
            shape.line.width = Emu(max(svg_to_emu(sw), 1))
        else:
            shape.line.fill.background()


def main():
    ap = argparse.ArgumentParser(description="Convert HTML+SVG slides to native PowerPoint")
    ap.add_argument("input", help="HTML presentation file")
    ap.add_argument("output", nargs="?", help="Output .pptx (default: same name)")
    args = ap.parse_args()
    out = args.output or str(Path(args.input).with_suffix('.pptx'))
    SVGToPPTXConverter().convert(args.input, out)

if __name__ == "__main__":
    main()
