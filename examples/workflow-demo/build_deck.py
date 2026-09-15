#!/usr/bin/env python3
"""Create the real PPTX used in the before/after workflow showcase."""
from pathlib import Path
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches
from pptx_helpers import shape, text, group, narration, animate

ROOT=Path(__file__).resolve().parent


def build():
    p=Presentation()
    p.slide_width,p.slide_height=Inches(13.333333),Inches(7.5)
    p.core_properties.title="Make the idea easy to follow"
    p.core_properties.author="pptx2video contributors"
    s=p.slides.add_slide(p.slide_layouts[6])
    s.background.fill.solid();s.background.fill.fore_color.rgb=RGBColor.from_string("F8FAF9")
    text(s.shapes,.70,.46,9,.36,"A SHORT PRESENTATION",11,"167565",True)
    text(s.shapes,.72,1.12,12,.95,"Make the idea easy to follow.",38,"193047",True)
    text(s.shapes,.76,2.13,11.9,.45,"One idea. Three moments. A story your audience can follow.",18,"586B7B")
    blocks=[]
    for i,(title,sub,bg,ink,script) in enumerate([
        ("Start with\nan idea.","GIVE IT A CLEAR BEGINNING","DFE9FA","365EA8","Start with one clear idea."),
        ("Explain\nthe point.","REVEAL IT AT THE RIGHT TIME","D8F0E5","167565","Reveal the next point when it is time to explain it."),
        ("Make it\nmemorable.","LEAVE A TAKEAWAY","EAE3F5","6F589D","Finish with a takeaway people can remember."),
    ]):
        x=.76+i*4.13;g=group(s,f"idea-{i+1}")
        card=shape(g.shapes,x,3.12,3.82,3.12,bg,True);card.name=f"card-{i+1}"
        text(g.shapes,x+.26,3.34,1,.75,f"0{i+1}",35,ink,True)
        title_shape=text(g.shapes,x+.28,4.23,3.27,1.06,title,26,"193047",True);title_shape.name=f"title-{i+1}"
        shape(g.shapes,x+.28,5.57,3.18,.012,ink)
        text(g.shapes,x+.28,5.79,3.20,.27,sub,9.5,ink,True)
        blocks.append((g,script))
    shape(s.shapes,.72,6.98,11.94,.012,"D6E0E5")
    text(s.shapes,.75,7.10,9,.24,"EDITABLE TEXT + NATIVE ANIMATIONS + NARRATION IN NOTES",9,"586B7B")
    narration(s,blocks)
    animate(s,[(blocks[0][0],"fly"),(blocks[1][0],"wipe"),(blocks[2][0],"zoom")])
    for node in s._element.xpath('.//p:animEffect/p:cBhvr/p:cTn'):
        node.set('dur','350')
    p.save(ROOT/"story.pptx")
    print(ROOT/"story.pptx")


if __name__=="__main__":build()
