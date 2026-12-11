"""
zjj-slidecraft reusable base components for python-pptx.
Provides:
- Strict 5-tier font scale (36 / 22 / 18 / 15 / 12 pt)
- Seamless 45-deg shadowed right-to-left stacked navigation bar
- Native PowerPoint Morph ('平滑') slide transition
- Auto-height takeaway banner with orphan-punctuation guard
- Built-in geometry, font-scale, morph, and clearance auditor
"""
import collections
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml

# Palette
C_NAVY = RGBColor(0x1F, 0x49, 0x7D)
C_DARK_NAVY = RGBColor(0x00, 0x20, 0x60)
C_COVER_BAND = RGBColor(0xD6, 0xDE, 0xE8)
C_LIGHT_BG = RGBColor(0xF4, 0xF7, 0xFB)
C_ALT_ROW = RGBColor(0xF2, 0xF6, 0xFA)
C_NAV_GRAY = RGBColor(0xE7, 0xE6, 0xE6)
C_NAV_TEXT = RGBColor(0x76, 0x71, 0x71)
C_RED = RGBColor(0xC0, 0x00, 0x00)
C_GOLD = RGBColor(0xFF, 0xD9, 0x66)
C_DARK = RGBColor(0x22, 0x22, 0x22)
C_MUTED = RGBColor(0x55, 0x55, 0x55)
C_BORDER = RGBColor(0xD0, 0xD7, 0xE2)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

FONT_CN = '微软雅黑'
FONT_EN = 'Times New Roman'

# Strict 5-tier font scale
FS_HERO = 36
FS_H1   = 22
FS_H2   = 18
FS_BODY = 15
FS_NOTE = 12
ALLOWED_SIZES = {FS_HERO, FS_H1, FS_H2, FS_BODY, FS_NOTE}

NAV_SHADOW_XML = (
    '<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
    '  <a:outerShdw blurRad="50800" dist="38100" dir="2700000" algn="tl" rotWithShape="0">'
    '    <a:prstClr val="black"><a:alpha val="40000"/></a:prstClr>'
    '  </a:outerShdw>'
    '</a:effectLst>'
)

MORPH_TRANSITION_XML = (
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
    '  <mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">'
    '    <p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="med">'
    '      <p159:morph option="byObject"/>'
    '    </p:transition>'
    '  </mc:Choice>'
    '  <mc:Fallback>'
    '    <p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="med">'
    '      <p:fade/>'
    '    </p:transition>'
    '  </mc:Fallback>'
    '</mc:AlternateContent>'
)


def new_deck():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.500)
    return prs


def add_morph_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    sld = slide._element
    trans_el = parse_xml(MORPH_TRANSITION_XML)
    clr = sld.find(qn('p:clrMapOvr'))
    if clr is not None:
        clr.addnext(trans_el)
    else:
        sld.append(trans_el)
    return slide


def set_run(run, text, size=FS_BODY, bold=False, color=C_DARK, font_name=FONT_CN):
    assert size in ALLOWED_SIZES, f'Font size {size} not in 5-tier scale {ALLOWED_SIZES}'
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn('a:ea'))
    if ea is None:
        ea = parse_xml(f'<a:ea xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" typeface="{FONT_CN}"/>')
        rPr.append(ea)
    else:
        ea.set('typeface', FONT_CN)


def apply_nav_shadow(shape):
    spPr = shape._element.spPr
    old = spPr.find(qn('a:effectLst'))
    if old is not None:
        spPr.remove(old)
    spPr.append(parse_xml(NAV_SHADOW_XML))


def add_rect(slide, x, y, w, h, fill_color=None, line_color=None, line_pt=1.0, rounded=False):
    st = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(st, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        sh.adjustments[0] = 0.06
    if fill_color is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill_color
    else:
        sh.fill.background()
    if line_color is not None:
        sh.line.color.rgb = line_color
        sh.line.width = Pt(line_pt)
    else:
        sh.line.fill.background()
    sh.shadow.inherit = False
    return sh


def add_textbox(slide, x, y, w, h, text='', size=FS_BODY, bold=False, color=C_DARK,
                align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, font_name=FONT_CN, word_wrap=True):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = word_wrap
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.06)
    tf.margin_right = Inches(0.06)
    tf.margin_top = Inches(0.03)
    tf.margin_bottom = Inches(0.03)
    if text:
        p = tf.paragraphs[0]
        p.alignment = align
        set_run(p.add_run(), text, size=size, bold=bold, color=color, font_name=font_name)
    return tb


def estimate_cjk_units(text):
    return sum(1.0 if ord(ch) > 127 else 0.55 for ch in text)


def add_nav_bar(slide, nav_items, active_idx, page_num, total_pages,
                badge_top='PPT', badge_sub='学术汇报', footer_right=''):
    """Seamless right-to-left shadowed nav bar."""
    nav_h = 0.867
    badge_w = 1.763
    n = len(nav_items)
    rem_w = 13.333 - badge_w
    tab_w = rem_w / n

    specs = []
    for i, label in enumerate(nav_items):
        x = badge_w + i * tab_w
        w = (13.333 - x) if i == n - 1 else tab_w
        specs.append((x, w, label, i))

    for x, w, label, idx in reversed(specs):
        is_act = (idx == active_idx)
        sh = add_rect(slide, x, 0.0, w, nav_h, fill_color=(C_NAVY if is_act else C_NAV_GRAY))
        apply_nav_shadow(sh)
        tf = sh.text_frame
        tf.word_wrap = False
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        set_run(p.add_run(), label, size=FS_H1, bold=True, color=(C_WHITE if is_act else C_NAV_TEXT))

    badge = add_rect(slide, 0.0, 0.0, badge_w, nav_h, fill_color=C_WHITE)
    apply_nav_shadow(badge)
    tfb = badge.text_frame
    tfb.word_wrap = True
    tfb.vertical_anchor = MSO_ANCHOR.MIDDLE
    p1 = tfb.paragraphs[0]
    p1.alignment = PP_ALIGN.CENTER
    set_run(p1.add_run(), badge_top, size=FS_H1, bold=True, color=C_NAVY, font_name=FONT_EN)
    p2 = tfb.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    set_run(p2.add_run(), badge_sub, size=FS_NOTE, bold=True, color=C_NAV_TEXT)

    add_textbox(slide, 0.55, 7.06, 2.0, 0.34, f'{page_num} / {total_pages}',
                size=FS_NOTE, color=C_NAV_TEXT, align=PP_ALIGN.LEFT, font_name=FONT_EN)
    if footer_right:
        add_textbox(slide, 3.80, 7.06, 8.98, 0.34, footer_right,
                    size=FS_NOTE, color=C_NAV_TEXT, align=PP_ALIGN.RIGHT, font_name=FONT_EN)


def add_takeaway_banner(slide, segments):
    """Auto-height bottom takeaway banner preventing orphan punctuation."""
    full_text = ''.join(t for t, _ in segments)
    cjk_units = estimate_cjk_units(full_text)
    n_lines = 2 if (cjk_units > 38 or '\n' in full_text) else 1
    h = 0.88 if n_lines == 2 else 0.62
    y = 7.00 - h
    sh = add_rect(slide, 0.55, y, 12.23, h, fill_color=C_NAVY)
    tf = sh.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.18)
    tf.margin_right = Inches(0.18)
    tf.margin_top = Inches(0.06)
    tf.margin_bottom = Inches(0.06)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    p.line_spacing = 1.18
    for text, hi in segments:
        set_run(p.add_run(), text, size=FS_H2, bold=True, color=(C_GOLD if hi else C_WHITE))
    return y


def set_cell_borders(cell, color='D0D7E2', sz='6'):
    tcPr = cell._tc.get_or_add_tcPr()
    for edge in ('lnL', 'lnR', 'lnT', 'lnB'):
        el = tcPr.find(qn(f'a:{edge}'))
        if el is not None:
            tcPr.remove(el)
        ln = parse_xml(
            f'<a:{edge} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" w="{int(sz)*1270}">'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
            f'</a:{edge}>'
        )
        tcPr.append(ln)


def audit_pptx(path):
    """Run full quality audit on a generated PPTX."""
    prs = Presentation(path)
    sizes = collections.Counter()
    issues = []
    W, H = prs.slide_width.inches, prs.slide_height.inches
    for idx, s in enumerate(prs.slides, 1):
        if 'p159:morph' not in s._element.xml:
            issues.append(f'Slide {idx}: missing Morph transition')
        if not (s.has_notes_slide and s.notes_slide.notes_text_frame.text.strip()):
            issues.append(f'Slide {idx}: missing speaker notes')
        banner_top = None
        max_bottom = 0.0
        for sh in s.shapes:
            l, t, w, h = sh.left.inches, sh.top.inches, sh.width.inches, sh.height.inches
            if l < -0.05 or t < -0.05 or (l + w) > W + 0.05 or (t + h) > H + 0.05:
                issues.append(f'Slide {idx}: shape out of bounds')
            if sh.has_text_frame:
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        if r.text.strip() and r.font.size:
                            sizes[round(r.font.size.pt, 1)] += 1
            if sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells:
                        for p in cell.text_frame.paragraphs:
                            for r in p.runs:
                                if r.text.strip() and r.font.size:
                                    sizes[round(r.font.size.pt, 1)] += 1
            if t > 6.0 and h >= 0.55 and sh.has_text_frame:
                banner_top = t
                cjk = estimate_cjk_units(sh.text_frame.text.strip())
                if 38.0 < cjk <= 42.0:
                    issues.append(f'Slide {idx}: banner in orphan-punctuation danger zone ({cjk:.1f} units)')
            elif 1.0 <= t < 6.0:
                max_bottom = max(max_bottom, t + h)
        if banner_top and (banner_top - max_bottom) < 0.10:
            issues.append(f'Slide {idx}: tight gap ({banner_top - max_bottom:.2f} in) above banner')

    extra_sizes = set(sizes.keys()) - set(ALLOWED_SIZES)
    if extra_sizes:
        issues.append(f'Non-standard font sizes found: {extra_sizes}')
    return {'slides': len(prs.slides), 'font_sizes': dict(sizes), 'issues': issues}
