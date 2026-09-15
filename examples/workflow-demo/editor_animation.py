"""Draw a PowerPoint-style editor and a continuous, illustrated editing sequence.

The user-supplied screenshot is a visual reference only. No screenshot pixels
are loaded here. Slide imagery comes from the real original/edited PPTX files.
"""
import math
import subprocess
from functools import lru_cache
from PIL import Image,ImageDraw,ImageFont

INK='#193047';MUTED='#687989';LINE='#D9E1E4';TEAL='#147768'
ORANGE='#BF5636';PAPER='#F8FAF9';CHROME='#F5F5F7';GREEN='#59945B'
EW,EH=1080,650
VIEW=(109,131,856,574)
SLIDE=(133,149,833,543)
OLD='Finish with a takeaway people can remember.'
NEW='Make the takeaway something your audience can act on.'


@lru_cache(maxsize=100)
def font(size,bold=False,mono=False):
    fam='DejaVu Sans Mono' if mono else ('Inter:style=Bold' if bold else 'Inter:style=Regular')
    path=subprocess.check_output(['fc-match','-f','%{file}',fam],text=True).strip()
    return ImageFont.truetype(path,size)


def text(d,xy,s,size=15,fill=INK,bold=False,anchor=None,mono=False):
    d.text(xy,s,font=font(size,bold,mono),fill=fill,anchor=anchor)


def rect(d,box,fill='#FFFFFF',radius=6,outline=None,width=1):
    d.rounded_rectangle(box,radius=radius,fill=fill,outline=outline,width=width)


def star(d,x,y,r=12,color=GREEN):
    pts=[]
    for i in range(10):
        a=-math.pi/2+i*math.pi/5;rr=r if i%2==0 else r*.44
        pts.append((x+rr*math.cos(a),y+rr*math.sin(a)))
    d.polygon(pts,fill=color)


def ease(v):
    v=max(0,min(1,v));return v*v*(3-2*v)


def lerp(a,b,t):return a+(b-a)*t


def mix(a,b,t):
    aa=tuple(int(a[i:i+2],16) for i in (1,3,5));bb=tuple(int(b[i:i+2],16) for i in (1,3,5))
    return tuple(round(lerp(x,y,t)) for x,y in zip(aa,bb))


def state(t):
    selected=t>=20
    zoom=1.0
    if 20.2<=t<37.6:zoom=lerp(1,1.65,ease((t-20.2)/.85))
    elif 37.6<=t<38.6:zoom=lerp(1.65,1,ease((t-37.6)/1.0))
    typing=23.05<=t<25.5
    word='memorable.'
    if typing:word='actionable.'[:max(0,min(11,int((t-23.05)/2.20*11)))]
    elif t>=25.25:word='actionable.'
    note=OLD
    if 35.5<=t<37.25:note=NEW[:int((t-35.5)/1.6*len(NEW))]
    elif t>=37.1:note=NEW
    return {'selected':selected,'zoom':zoom,'word':word,'typing':typing,
            'text_selection':22.25<=t<23.05,'fill':ease((t-28.1)/.45),
            'palette':27.05<=t<28.8,'wipe':t>=31.9,'duration':t>=34.0,
            'note':note,'notes_selection':35.1<=t<35.5,'notes_typing':35.5<=t<37.25,
            'saved':t>=43.4,'animation_tab':t<21.5 or t>=29.8,'time':t,
            'swap':ease((t-39)/1.35),'order_mix':ease((t-41.3)/.75),'reordered':t>=42.05}


def current_slide(before,after,st):
    # During typing, repaint only the real third card using the deck's geometry.
    if st['saved']:return after.copy()
    im=before.copy()
    if not st['selected']:return im
    d=ImageDraw.Draw(im)
    k=1600/13.333333
    x,y,w,h=[round(v*k) for v in (9.02,3.12,3.82,3.12)]
    fill=mix('#EAE3F5','#F4C5A5',st['fill'])
    ink=mix('#6F589D','#A35236',st['fill'])
    rect(d,(x,y,x+w,y+h),fill,27)
    text(d,(x+round(.26*k),round(3.40*k)),'03',59,ink,True)
    # Match the text rows in the actual slide while making the caret visible.
    tx=x+round(.28*k);ty=round(4.29*k)
    text(d,(tx,ty),'Make it',44,INK,True)
    word_y=round(4.70*k)
    if st['text_selection']:
        tw=d.textlength('memorable.',font=font(44,True))
        rect(d,(tx-3,word_y-2,tx+tw+4,word_y+52),'#AECFF4',2)
    text(d,(tx,word_y),st['word'],44,INK,True)
    if st['typing'] and int(st['time']*3)%2==0:
        tw=d.textlength(st['word'],font=font(44,True))
        d.line((tx+tw+3,word_y,tx+tw+3,word_y+51),fill=INK,width=3)
    d.line((x+34,round(5.57*k),x+round(3.46*k),round(5.57*k)),fill=ink,width=1)
    sub='MAKE THE NEXT STEP CLEAR' if st['word']=='actionable.' else 'LEAVE A TAKEAWAY'
    text(d,(x+34,round(5.84*k)),sub,16,ink,True)
    if st['swap']>0:
        second_x=round(4.89*k)
        second=im.crop((second_x,y,second_x+w,y+h))
        third=im.crop((x,y,x+w,y+h))
        im.paste(PAPER,(second_x,y,second_x+w,y+h))
        im.paste(PAPER,(x,y,x+w,y+h))
        progress=st['swap'];distance=x-second_x
        lift=round(math.sin(math.pi*progress)*42)
        im.paste(second,(round(second_x+distance*progress),y+lift))
        im.paste(third,(round(x-distance*progress),y-lift))
    return im


def map_point(x,y,zoom):
    # Scale around the third card, then translate it to the central canvas.
    sx,sy,_,_=SLIDE
    original_x=sx+x*700/1600;original_y=sy+y*394/900
    focal=(716,406);dest=(586,386)
    dx=(dest[0]-focal[0])*(zoom-1)/.65
    dy=(dest[1]-focal[1])*(zoom-1)/.65
    return (focal[0]+(original_x-focal[0])*zoom+dx,
            focal[1]+(original_y-focal[1])*zoom+dy)


def draw_editor(before,after,t):
    st=state(t);im=Image.new('RGB',(EW,EH),CHROME);d=ImageDraw.Draw(im)
    d.rectangle((0,0,1080,33),fill='#F2F3F5')
    slide_im=current_slide(before,after,st)
    # macOS title bar and familiar presentation controls.
    for x,c in [(17,'#FC625D'),(36,'#FDBC40'),(55,'#35C84A')]:d.ellipse((x-5,12,x+5,22),fill=c)
    text(d,(78,9),'AutoSave',11,MUTED)
    rect(d,(139,10,165,24),'#DDE0E2',7);d.ellipse((142,12,152,22),fill='white')
    d.rectangle((184,9,196,22),outline=MUTED,width=1);d.rectangle((187,9,193,14),fill=MUTED)
    for x,flip in [(221,False),(249,True)]:
        d.arc((x-6,9,x+7,23),190 if not flip else 270,80 if not flip else 160,fill=MUTED,width=1)
        d.polygon([(x-7,11),(x-2,9),(x-3,15)] if not flip else [(x+7,11),(x+2,9),(x+3,15)],fill=MUTED)
    filename='story-edited.pptx' if st['saved'] else 'story.pptx'
    text(d,(550,16),filename+'  —  '+('Saved' if st['saved'] or t<20 else 'Editing'),13,INK,True,anchor='mm')
    rect(d,(990,7,1064,28),ORANGE,10);text(d,(1027,17),'Share',12,'white',True,anchor='mm')
    tabs=[('Home',65),('Insert',130),('Draw',193),('Design',255),('Transitions',328),('Animations',435),('Slide Show',552),('Review',665),('View',742)]
    active='Animations' if st['animation_tab'] else 'Home'
    for name,x in tabs:
        text(d,(x,42),name,14,INK,name==active)
        if name==active:d.line((x,61,x+d.textlength(name,font=font(14,True)),61),fill=ORANGE,width=3)
    rect(d,(8,67,1072,127),'#FFFFFF',10,LINE)
    if st['animation_tab']:
        star(d,38,88,12);text(d,(38,112),'Preview',10,MUTED,anchor='mm')
        d.line((72,74,72,119),fill=LINE)
        for name,x in [('Appear',120),('Fade',203),('Fly In',286),('Wipe',369),('Zoom',452)]:
            chosen=name==('Wipe' if st['wipe'] else 'Zoom')
            if chosen:rect(d,(x-35,73,x+35,119),'#EAF3E9',5,'#95BA97')
            star(d,x,88,12,'#6AA36B');text(d,(x,111),name,10,INK,anchor='mm')
        d.line((502,74,502,119),fill=LINE)
        star(d,540,88,12,'#D3B469');text(d,(540,111),'Emphasis',10,MUTED,anchor='mm')
        star(d,620,88,12,'#CB7771');text(d,(620,111),'Exit',10,MUTED,anchor='mm')
        d.line((664,74,664,119),fill=LINE)
        text(d,(691,76),'Start',11,MUTED);rect(d,(752,73,883,95),'#FAFBFC',3,LINE);text(d,(761,77),'On Click',11)
        d.polygon([(869,81),(877,81),(873,86)],fill=MUTED)
        text(d,(691,103),'Duration',11,MUTED);rect(d,(752,100,883,122),'#FAFBFC',3,ORANGE if 33<=t<34.5 else LINE)
        val='0.30 s' if st['duration'] else '0.35 s'
        if 33.25<=t<34.0:val='0.30'[:int((t-33.25)/.65*4)]+'|'
        text(d,(761,104),val,11)
        text(d,(920,86),'Animation Pane',12,TEAL,True)
    else:
        for label,x in [('Paste',36),('New Slide',108)]:
            rect(d,(x-9,78,x+9,100),'#F1F4F5',3,'#8797A0');text(d,(x,112),label,10,MUTED,anchor='mm')
        rect(d,(164,77,310,100),'white',2,LINE);text(d,(173,80),'Inter',13)
        rect(d,(320,77,365,100),'white',2,LINE);text(d,(329,80),'26',13)
        text(d,(176,103),'B   I   U     A',15,INK,True)
        for j in range(3):d.line((415,80+j*7,453,80+j*7),fill=MUTED,width=2)
        for j in range(3):d.line((475,80+j*7,510,80+j*7),fill=MUTED,width=2)
        text(d,(430,112),'Align',10,MUTED,anchor='mm')
        d.rectangle((644,78,664,98),fill='#F4C5A5',outline=ORANGE)
        d.polygon([(673,85),(681,85),(677,90)],fill=MUTED);text(d,(663,112),'Shape Fill',10,INK,anchor='mm')
        rect(d,(718,78,738,98),'white',2,MUTED);text(d,(733,112),'Outline',10,MUTED,anchor='mm')
        text(d,(843,88),'Arrange     Select',12,MUTED)
    # Sidebar / editing canvas / animation pane.
    d.rectangle((0,131,103,630),fill='#F1F2F4');d.line((103,131,103,630),fill='#D6DBE0')
    text(d,(8,144),'1',12,INK)
    rect(d,(21,143,96,190),'white',3,ORANGE,2)
    thumb=slide_im.resize((69,39),Image.Resampling.LANCZOS)
    im.paste(thumb,(24,147));star(d,11,171,5)
    d.rectangle(VIEW,fill='#E5E7EB')
    z=st['zoom'];new_size=(round(700*z),round(394*z));slide_scaled=slide_im.resize(new_size,Image.Resampling.LANCZOS)
    origin=map_point(0,0,z)
    viewport=Image.new('RGB',(VIEW[2]-VIEW[0],VIEW[3]-VIEW[1]),'#E5E7EB')
    viewport.paste(slide_scaled,(round(origin[0]-VIEW[0]),round(origin[1]-VIEW[1])))
    im.paste(viewport,(VIEW[0],VIEW[1]));d=ImageDraw.Draw(im)
    # Editable-object handles plus PowerPoint-style numbered click badges.
    positions=[.76,4.89+4.13*st['swap'],9.02-4.13*st['swap']]
    for i,x in enumerate(positions):
        lift=(0 if i==0 else (1 if i==1 else -1))*math.sin(math.pi*st['swap'])*42
        bx,by=map_point(x*120,3.12*120+lift,z)
        if VIEW[0]<bx<VIEW[2] and VIEW[1]<by<VIEW[3]:
            rect(d,(bx-17,by-15,bx+2,by+2),'#FFFFFF',2,'#839399')
            badge=([1,3,2] if st['reordered'] else [1,2,3])[i]
            text(d,(bx-7,by-6),str(badge),10,INK,anchor='mm')
    if st['selected']:
        x=positions[2];lift=-math.sin(math.pi*st['swap'])*42
        a=map_point(x*120,3.12*120+lift,z);b=map_point((x+3.82)*120,6.24*120+lift,z)
        d.rectangle((*a,*b),outline='#387CC5',width=1)
        for xx in (a[0],(a[0]+b[0])/2,b[0]):
            for yy in (a[1],(a[1]+b[1])/2,b[1]):
                if VIEW[0]+3<xx<VIEW[2]-3 and VIEW[1]+3<yy<VIEW[3]-3:
                    d.rectangle((xx-3,yy-3,xx+3,yy+3),fill='white',outline='#387CC5')
    d.rectangle((864,131,1080,630),fill='#FFFFFF');d.line((863,131,863,630),fill=LINE)
    text(d,(879,144),'Animation',17,INK,True);text(d,(1061,144),'×',16,MUTED,anchor='ra')
    d.polygon([(881,180),(881,196),(895,188)],fill=GREEN);text(d,(902,179),'Play All',12,MUTED)
    for i,name in enumerate(['Fly In','Wipe','Wipe' if st['wipe'] else 'Zoom']):
        y=212+i*52+(52*st['order_mix'] if i==1 else -52*st['order_mix'] if i==2 else 0)
        if i==2 and st['selected']:rect(d,(874,y-4,1070,y+43),'#F8E9E1',3)
        badge=([1,3,2] if st['reordered'] else [1,2,3])[i]
        text(d,(882,y),str(badge),12,MUTED);star(d,907,y+11,7)
        text(d,(924,y),f'idea-{i+1}',15,INK,i==2 and st['selected'])
        text(d,(924,y+22),name+(' · 0.30 s' if i==2 and st['duration'] else ' · 0.35 s'),11,MUTED)
    if st['selected']:
        d.line((880,396,1067,396),fill=LINE)
        text(d,(880,413),'Selected object',11,MUTED)
        text(d,(880,436),'idea-3',16,INK,True)
        text(d,(880,470),'Effect',11,MUTED);text(d,(953,467),'Wipe' if st['wipe'] else 'Zoom',14,TEAL,True)
        text(d,(880,502),'Duration',11,MUTED);text(d,(953,499),'0.30 s' if st['duration'] else '0.35 s',14,TEAL,True)
    # Notes surface displays the actual canonical block for the edited target.
    d.rectangle((104,577,863,630),fill='#FCFCFD');d.line((104,577,863,577),fill=LINE)
    text(d,(114,582),'Notes',10,MUTED,True)
    text(d,(167,580),'## [idea-3] idea 3',11,TEAL,mono=True)
    if st['notes_selection']:rect(d,(165,599,695,619),'#AECFF4',1)
    text(d,(167,599),st['note'],12,INK)
    if st['notes_typing'] and int(t*4)%2==0:
        tw=d.textlength(st['note'],font=font(12));d.line((168+tw,600,168+tw,616),fill=INK,width=1)
    d.rectangle((0,631,1080,650),fill='#F3F4F5');d.line((0,631,1080,631),fill=LINE)
    text(d,(12,635),'Slide 1 of 1',10,MUTED)
    text(d,(700,635),'Notes',10,MUTED)
    d.rectangle((746,635,757,644),outline=MUTED)
    for xx in [769,775]:
        for yy in [635,641]:d.rectangle((xx,yy,xx+3,yy+3),outline=MUTED)
    d.line((913,641,1013,641),fill='#C3CCD1',width=2);d.ellipse((956,637,964,645),fill='#8197A4')
    text(d,(1064,635),f'{round(z*100)}%',10,MUTED,anchor='ra')
    if st['palette']:
        rect(d,(624,123,800,229),'#FFFFFF',6,'#B7C5CC')
        text(d,(636,133),'Theme colors',11,MUTED)
        cols=['#DFE9FA','#D8F0E5','#EAE3F5','#F4C5A5','#365EA8','#167565','#6F589D','#A35236']
        for j,c in enumerate(cols):
            x=636+(j%4)*38;y=155+(j//4)*33
            rect(d,(x,y,x+27,y+25),c,3,'#D4DCDF')
        if t>=28.1:rect(d,(748,154,778,182),None,3,ORANGE,2)
    return im,st


def pointer(t):
    # These keyframes visibly perform the same operations saved in the PPTX.
    keys=[(19,(290,390)),(20,(727,435)),(21.2,(598,355)),(22.25,(527,385)),
          (25.5,(624,385)),(26.65,(670,91)),(27.1,(676,91)),(28.1,(762,167)),(28.4,(762,167)),
          (29.25,(476,49)),(30.4,(950,331)),(31.9,(369,88)),(32.2,(369,88)),(33.2,(788,111)),
          (34.4,(803,111)),(35.15,(402,608)),(37.3,(585,608)),
          (38.6,(714,350)),(39,(714,350)),(40.35,(497,350)),(40.6,(497,350)),
          (41.3,(950,331)),(42.05,(950,279)),(42.3,(950,279)),
          (43.2,(190,17)),(44.0,(190,17))]
    if t<keys[0][0] or t>keys[-1][0]:return None
    for (ta,pa),(tb,pb) in zip(keys,keys[1:]):
        if ta<=t<=tb:
            e=ease((t-ta)/(tb-ta));return (lerp(pa[0],pb[0],e),lerp(pa[1],pb[1],e))
    return keys[-1][1]


def draw_pointer(im,t,offset):
    p=pointer(t)
    if not p:return
    d=ImageDraw.Draw(im);x,y=p[0]+offset[0],p[1]+offset[1]
    for click in [20,22.25,27.1,28.1,29.8,30.4,31.9,33.2,35.15,39,41.3,43.2]:
        age=t-click
        if 0<=age<.42:
            at=pointer(click);cx,cy=at[0]+offset[0],at[1]+offset[1]
            r=8+age*36;d.ellipse((cx-r,cy-r,cx+r,cy+r),outline='#DF9475',width=max(1,round(3*(1-age/.42))))
    pts=[(x,y),(x,y+27),(x+7,y+20),(x+12,y+31),(x+17,y+28),(x+12,y+18),(x+22,y+18)]
    d.polygon([(xx+2,yy+2) for xx,yy in pts],fill='#CBD3D6')
    d.polygon(pts,fill='#FFFFFF',outline='#253E52',width=2)
