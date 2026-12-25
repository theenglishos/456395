"""Neumorphic style: soft double shadows + a colour line that traces each border."""
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Pt

BASE, INK = "E6EAF2", "0F172A"
RINGS = ["2563EB", "059669", "D97706", "DB2777", "7C3AED"]

def _shadow(shape, color, alpha, direction):
    sp = shape._element.spPr
    old = sp.find(qn("a:effectLst"))
    if old is not None:
        sp.remove(old)
    sp.append(parse_xml(
        '<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f'<a:outerShdw blurRad="190500" dist="88900" dir="{direction}" algn="ctr" rotWithShape="0">'
        f'<a:srgbClr val="{color}"><a:alpha val="{alpha}"/></a:srgbClr></a:outerShdw></a:effectLst>'))

def _flat(shape):
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(BASE)
    shape.line.fill.background()

def _like(shapes, src):
    s = shapes.add_shape(src.auto_shape_type, src.left, src.top, src.width, src.height)
    for i, v in enumerate(src.adjustments):
        s.adjustments[i] = v
    return s

def _raise(shapes, shape):
    """Turn a shape into a soft raised surface (a second copy behind gives the light side)."""
    _flat(shape)
    _shadow(shape, "8E9BB3", 55000, 2700000)     # dark, bottom right
    back = _like(shapes, shape)
    _flat(back)
    _shadow(back, "FFFFFF", 100000, 13500000)    # light, top left
    shape._element.addprevious(back._element)

def _ring(shapes, src, color):
    r = _like(shapes, src)
    r.fill.background()
    r.line.color.rgb = RGBColor.from_string(color)
    r.line.width = Pt(2.5)
    return r

def apply(slide, groups):
    """Restyle one finished slide. Returns (click_rings, auto_rings)."""
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor.from_string(BASE)
    for sh in list(slide.shapes):
        if sh.name == "!!band":
            _flat(sh)
            sh.shadow.inherit = False
    # white / pale text now sits on a light surface
    for sh in slide.shapes:
        if sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                for run in p.runs:
                    color = run.font.color
                    if color.type is not None and str(color.rgb) in ("FFFFFF", "E0E7FF"):
                        color.rgb = RGBColor.from_string(INK)
    auto = []
    for orb in [s for s in slide.shapes if s.name.startswith("!!orb")]:
        _raise(slide.shapes, orb)
        ring = _ring(slide.shapes, orb, RINGS[len(auto) % 5])
        ring.name = "!!ring" + orb.name[5:]
        orb._element.addnext(ring._element)
        auto.append(ring)
    rings = []
    for n, g in enumerate(groups):
        card = next(s for s in g.shapes if s.name == "card")
        ring = _ring(slide.shapes, card, RINGS[n % 5])
        _raise(g.shapes, card)
        rings.append(ring)
    return rings, auto
