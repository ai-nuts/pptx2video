#!/usr/bin/env python3
"""Native PowerPoint helpers for the product showcase.

Requires python-pptx (installed with pptx2video). No image assets or slide
generator are needed. All coordinates are in inches on a 16:9 canvas.
"""
from pathlib import Path
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR
from pptx.oxml import parse_xml
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

# Light editorial palette: paper, navy typography, and soft sea-glass accents.
BG = "F8FAF9"
PANEL = "FFFFFF"
LINE = "D6E0E5"
TEXT = "193047"
MUTED = "586B7B"
MINT = "D8F0E5"
BLUE = "DFE9FA"
CORAL = "F9E2D6"
INK = "193047"
ACCENT = "167565"
BLUE_INK = "365EA8"
CORAL_INK = "A35236"
FONT = "Inter"
MONO = "DejaVu Sans Mono"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
PRESETS = {"fade": (10, 0, "fade"), "fly": (2, 4, "slide(fromLeft)"),
           "wipe": (22, 1, "wipe(left)"), "zoom": (23, 0, "image")}


def shape(parent, x, y, w, h, fill, radius=False, border=None, kind=None):
    s = parent.add_shape(kind or (MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE),
                         Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = RGBColor.from_string(fill)
    s.line.fill.background()
    # Suppress the template's inherited dark drop shadow in PowerPoint and LO.
    s._element.spPr.append(OxmlElement("a:effectLst"))
    for effect_ref in s._element.xpath("./p:style/a:effectRef"):
        effect_ref.set("idx", "0")
    if border:
        s.line.color.rgb = RGBColor.from_string(border)
        s.line.width = Pt(1)
    if radius:
        s.adjustments[0] = 0.10
    return s


def text(parent, x, y, w, h, value, size=24, color=TEXT, bold=False, font=FONT):
    s = parent.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = s.text_frame
    tf.clear()
    tf.margin_left = tf.margin_right = 0
    tf.margin_top = tf.margin_bottom = 0
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for i, line in enumerate(value.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line
        p.font.name = font
        p.font.size = Pt(size)
        p.font.bold = bold
        p.font.color.rgb = RGBColor.from_string(color)
        p.space_before = p.space_after = Pt(0)
        p.line_spacing = 1.05
    return s


def group(slide, handle):
    g = slide.shapes.add_group_shape()
    g.name = handle
    return g


def pill(parent, x, y, w, label, fill=MINT, color=INK, size=12):
    shape(parent, x, y, w, .34, fill, True)
    text(parent, x + .13, y, w - .20, .34, label, size, color, True)


def waveform(parent, x, y, w, h, color=ACCENT):
    levels = [.16, .30, .48, .22, .68, .85, .43, .64, .97, .70, .35, .55,
              .76, .44, .22, .52, .68, .38, .19, .33, .57, .29, .17, .10]
    for i, level in enumerate(levels):
        bar = h * level
        shape(parent, x + i * w / len(levels), y + (h - bar) / 2,
              w / len(levels) * .45, bar, color, True)


def base(prs, index, section):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = RGBColor.from_string(BG)
    shape(s.shapes, .55, .46, .10, .24, ACCENT, True)
    text(s.shapes, .80, .40, 3, .35, "pptx2video", 17, TEXT, True)
    text(s.shapes, 9.40, .42, 3.1, .32, section.upper(), 11, MUTED)
    shape(s.shapes, .65, 6.88, 12.0, .012, LINE)
    text(s.shapes, .68, 7.02, 9, .25, "EDITABLE SLIDES.  NARRATED STORIES.", 9, MUTED)
    text(s.shapes, 12.0, 7.0, .6, .28, f"0{index}", 10, MUTED, font=MONO)
    for j in range(5):
        shape(s.shapes, 10.60 + j * .24, 7.09, .16, .035, ACCENT if j < index else LINE)
    return s


def narration(slide, blocks):
    """Attach identical canonical blocks to Notes and target Alt Text."""
    notes = []
    for target, script in blocks:
        block = f"## [{target.name}] {target.name.replace('-', ' ')}\n{script}"
        target._element.xpath(".//p:cNvPr")[0].set("descr", block)
        notes.append(block)
    slide.notes_slide.notes_text_frame.text = "\n\n".join(notes)


def animate(slide, targets):
    """Write standard click groups: one editable Animation Pane row per group."""
    rows = []
    for i, (target, effect) in enumerate(targets):
        n = 3 + i * 5
        pid, subtype, effect_filter = PRESETS[effect]
        rows.append(f'''<p:par><p:cTn id="{n}" fill="hold">
          <p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>
          <p:par><p:cTn id="{n+1}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
          <p:par><p:cTn id="{n+2}" presetID="{pid}" presetClass="entr" presetSubtype="{subtype}" fill="hold" nodeType="clickEffect">
          <p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
          <p:set><p:cBhvr><p:cTn id="{n+3}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
          <p:tgtEl><p:spTgt spid="{target.shape_id}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>
          <p:animEffect transition="in" filter="{effect_filter}"><p:cBhvr><p:cTn id="{n+4}" dur="520"/>
          <p:tgtEl><p:spTgt spid="{target.shape_id}"/></p:tgtEl></p:cBhvr></p:animEffect>
          </p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>''')
    xml = f'''<p:timing xmlns:p="{P_NS}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>
      <p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>{''.join(rows)}</p:childTnLst></p:cTn>
      <p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>
      <p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>
      </p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>'''
    slide._element.append(parse_xml(xml))
