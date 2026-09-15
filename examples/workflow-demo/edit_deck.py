#!/usr/bin/env python3
"""Make the visible edit demonstrated in the workflow GIF."""
from pathlib import Path
from pptx import Presentation
from pptx.dml.color import RGBColor

ROOT=Path(__file__).resolve().parent
OLD="Finish with a takeaway people can remember."
NEW="Make the takeaway something your audience can act on."


def edit():
    p=Presentation(ROOT/"story.pptx")
    s=p.slides[0]
    g=next(g for g in s.shapes if g.name=="idea-3")
    for child in g.shapes:
        if child.name=="card-3":child.fill.fore_color.rgb=RGBColor.from_string("F4C5A5")
        if child.name=="title-3":child.text_frame.paragraphs[1].runs[0].text="actionable."
        if child.has_text_frame:
            for para in child.text_frame.paragraphs:
                if para.text=="LEAVE A TAKEAWAY":para.runs[0].text="MAKE THE NEXT STEP CLEAR"
                if para.font.color.type and str(para.font.color.rgb)=="6F589D":
                    para.font.color.rgb=RGBColor.from_string("A35236")
        if child.shape_type==1 and child.name!="card-3":
            try:
                if str(child.fill.fore_color.rgb)=="6F589D":child.fill.fore_color.rgb=RGBColor.from_string("A35236")
            except (AttributeError,TypeError):pass
    cnv=g._element.xpath(".//p:cNvPr")[0]
    cnv.set("descr",cnv.get("descr").replace(OLD,NEW))
    s.notes_slide.notes_text_frame.text=s.notes_slide.notes_text_frame.text.replace(OLD,NEW)
    # The demonstration changes the actual native animation, not just the UI.
    # Zoom (23/0, 0.35 s) becomes a faster Wipe from left (22/1, 0.30 s).
    rows=s._element.xpath('.//p:cTn[@presetClass="entr"]')
    ns={'p':'http://schemas.openxmlformats.org/presentationml/2006/main'}
    target_row=next(row for row in rows if str(g.shape_id) in row.xpath('.//p:spTgt/@spid',namespaces=ns))
    target_row.set('presetID','22')
    target_row.set('presetSubtype','1')
    target_row.xpath('.//p:animEffect',namespaces=ns)[0].set('filter','wipe(left)')
    for duration_node in target_row.xpath('.//p:animEffect/p:cBhvr/p:cTn',namespaces=ns):
        duration_node.set('dur','300')
    # Swap the real group positions. Keep object identities 02 and 03 visible.
    second=next(shape for shape in s.shapes if shape.name=='idea-2')
    second.left,g.left=g.left,second.left
    # Reorder native click groups and Notes to the same new 1 -> 3 -> 2 order.
    main=s._element.xpath('.//p:cTn[@nodeType="mainSeq"]/p:childTnLst')[0]
    by_target={node.xpath('.//p:spTgt/@spid',namespaces=ns)[0]:node for node in main}
    first=next(shape for shape in s.shapes if shape.name=='idea-1')
    for node in list(main):main.remove(node)
    for target in [first,g,second]:main.append(by_target[str(target.shape_id)])
    notes=s.notes_slide.notes_text_frame.text.split('\n\n')
    by_handle={block.split(']')[0].split('[')[1]:block for block in notes if block.strip()}
    s.notes_slide.notes_text_frame.text='\n\n'.join(by_handle[h] for h in ['idea-1','idea-3','idea-2'])
    p.save(ROOT/"story-edited.pptx")
    print(ROOT/"story-edited.pptx")


if __name__=="__main__":edit()
