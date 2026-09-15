"""Continuous, shared-window choreography for the two skill invocations.

The same editor and player move and scale throughout. The small skill node
expands into its invocation panel, then collapses. No full-page cut is used.
"""
from functools import lru_cache
from PIL import Image,ImageDraw,ImageFilter
from editor_animation import text,rect

W,H=1920,1080
TEAL='#147768';MUTED='#62788A';INK='#183149'
EDITOR=(48,269,1128,919)
PLAYER=(1240,322,1872,820)
NODE=(1138,459,1230,594)
FOCUS_EDITOR=(48,395,528,684)
FOCUS_PLAYER=(1450,391,1872,724)
FOCUS_SKILL=(592,270,1372,870)
SKILL_CROP=(570,270,1350,870)
REFS={}


def smooth(x):
    x=max(0,min(1,x))
    return x*x*x*(x*(x*6-15)+10)


def geometry(a,b,q):return tuple(round(x+(y-x)*q) for x,y in zip(a,b))


def envelope(t):
    for enter_start,enter_end,exit_start,exit_end,updated,call_start in [
        (2.2,3.4,9.0,10.0,False,3.0),
        (36.6,37.6,43.0,44.0,True,37.0),
    ]:
        if enter_start<=t<exit_end:
            if t<enter_end:q=smooth((t-enter_start)/(enter_end-enter_start))
            elif t<exit_start:q=1.0
            else:q=1-smooth((t-exit_start)/(exit_end-exit_start))
            return q,updated,max(0,t-call_start),t>=exit_start
    return None


@lru_cache(maxsize=1)
def background():
    im=Image.new('RGB',(W,H));d=ImageDraw.Draw(im)
    for y in range(H):
        f=y/(H-1)
        c=tuple(round(a+(b-a)*f) for a,b in zip((248,240,227),(238,225,206)))
        d.line((0,y,W,y),fill=c)
    return im


@lru_cache(maxsize=12)
def rounded_mask(size,radius):
    mask=Image.new('L',size,0)
    ImageDraw.Draw(mask).rounded_rectangle((0,0,size[0]-1,size[1]-1),radius=radius,fill=255)
    return mask


@lru_cache(maxsize=4)
def shadow_sprite(size):
    # Cache a soft shadow at the native panel size, then scale it with the panel.
    w,h=size;pad=64
    result=Image.new('RGBA',(w+2*pad,h+2*pad),(0,0,0,0))
    for dy,blur,alpha in [(18,25,46),(6,8,29),(1,2,15)]:
        mask=Image.new('L',result.size,0)
        ImageDraw.Draw(mask).rounded_rectangle((pad,pad+dy,pad+w,pad+h+dy),radius=16,fill=alpha)
        layer=Image.new('RGBA',result.size,(66,51,34,0));layer.putalpha(mask.filter(ImageFilter.GaussianBlur(blur)))
        result=Image.alpha_composite(result,layer)
    return result


def put_window(im,content,box,opacity=1.0):
    x1,y1,x2,y2=box;w,h=x2-x1,y2-y1
    sx,sy=w/content.width,h/content.height
    shadow=shadow_sprite(content.size)
    scaled=shadow.resize((round(shadow.width*sx),round(shadow.height*sy)),Image.Resampling.BILINEAR)
    if opacity<1:scaled.putalpha(scaled.getchannel('A').point(lambda x:round(x*opacity)))
    im.paste(scaled,(round(x1-64*sx),round(y1-64*sy)),scaled)
    tile=content.convert('RGBA').resize((w,h),Image.Resampling.LANCZOS)
    mask=rounded_mask((w,h),max(8,min(15,round(15*min(sx,sy)))))
    if opacity<1:mask=mask.point(lambda x:round(x*opacity))
    im.paste(tile,(x1,y1),mask)


def faded_crop(im,source,box,alpha):
    if alpha<=0:return
    tile=source.crop(box).convert('RGBA');tile.putalpha(round(alpha*255))
    im.paste(tile,box[:2],tile)


def reference(workflow_render,updated,media):
    key=(updated,*[id(x) for x in media])
    if key not in REFS:
        before,after,poster1,poster2,start1,start2=media
        entry=workflow_render(32.1 if updated else 2.99,before,after,poster1,poster2)
        exit_frame=workflow_render(34 if updated else 5,before,after,poster1,poster2)
        # Replace the playback placeholder with the actual first video frame.
        exit_frame.paste(start2 if updated else start1,(1256,386))
        REFS[key]=(entry,exit_frame)
    return REFS[key]


def frame(t,workflow_render,skill_render,before,after,poster1,poster2,start1,start2):
    env=envelope(t)
    if env is None:return None
    q,updated,local,exiting=env
    entry,exit_frame=reference(workflow_render,updated,(before,after,poster1,poster2,start1,start2))
    skill=skill_render(local,updated,before,after,poster2 if updated else poster1)
    work=exit_frame if exiting else entry
    im=background().copy()
    # Persistent brand and background establish one uninterrupted space.
    im.paste(work.crop((0,0,W,100)),(0,0))
    head=(0,100,W,225)
    # Fade one caption out before the next appears; never stack two headlines.
    if q<.5:faded_crop(im,work,head,1-smooth(q/.5))
    else:faded_crop(im,skill,head,smooth((q-.5)/.5))
    faded_crop(im,work,(1240,839,1872,917),1-q)
    left_box=geometry(EDITOR,FOCUS_EDITOR,q)
    player_box=geometry(PLAYER,FOCUS_PLAYER,q)
    skill_box=geometry(NODE,FOCUS_SKILL,q)
    editor=work.crop(EDITOR)
    put_window(im,editor,left_box)
    # Prepare the first real video frame before expanding the player back.
    # At t=10/44, native playback takes over at precisely that same frame.
    ready=1.0 if exiting else smooth((local-(4.6 if updated else 1.7))/.75)
    player=Image.blend(entry.crop(PLAYER),exit_frame.crop(PLAYER),ready)
    if q>.01:
        focused=player.copy();d=ImageDraw.Draw(focused)
        d.rectangle((14,462,620,491),fill='white')
        label='Ready to play' if local>=5 or exiting else 'pptx2video is preparing the output'
        text(d,(20,471),label,12,MUTED)
        # Change this small status only once the panel is almost settled.
        if q>.8:player=focused
    put_window(im,player,player_box)
    # The small skill node grows into the same skill's working panel.
    body=skill.crop(SKILL_CROP)
    width,height=skill_box[2]-skill_box[0],skill_box[3]-skill_box[1]
    body=body.resize((width,height),Image.Resampling.LANCZOS)
    content=Image.new('RGB',(width,height),'#FFFDFC')
    content=Image.blend(content,body,smooth((q-.42)/.4))
    # Redraw the small node crisply while expanding instead of enlarging its
    # low-resolution lettering. Hide it before revealing the full panel body.
    node_alpha=1-smooth(q/.42)
    if node_alpha>0:
        node=Image.new('RGBA',content.size,(0,0,0,0));nd=ImageDraw.Draw(node)
        text(nd,(width/2,height*.14),'SKILL',11,MUTED,True,anchor='mm')
        text(nd,(width/2,height*.30),'pptx2video',13+round(q*12),TEAL,True,anchor='mm')
        a,b=width*.15,width*.85;y=height*.55
        nd.line((a,y,b-9,y),fill=TEAL,width=4)
        nd.polygon([(b-13,y-9),(b,y),(b-13,y+9)],fill=TEAL)
        text(nd,(width/2,height*.83),'RENDER AGAIN' if updated else 'RENDER',11,TEAL,True,anchor='mm')
        node.putalpha(node.getchannel('A').point(lambda a:round(a*node_alpha)))
        content.paste(node,(0,0),node)
    # Supply a fixed reference size so the shadow remains attached as it grows.
    # The content's final resize has already been performed above.
    if q<.001:
        im.paste(work.crop(NODE),NODE[:2])
    else:
        # Shadow size is cached for the final skill panel, not per animation frame.
        sh=shadow_sprite((780,600));sx,sy=width/780,height/600
        sh=sh.resize((round(sh.width*sx),round(sh.height*sy)),Image.Resampling.BILINEAR)
        im.paste(sh,(round(skill_box[0]-64*sx),round(skill_box[1]-64*sy)),sh)
        im.paste(content,skill_box[:2],rounded_mask(content.size,12))
    d=ImageDraw.Draw(im)
    text(d,(left_box[0],left_box[1]-32),'EDITABLE POWERPOINT',17,'#147768',True)
    text(d,(player_box[0],player_box[1]-34),'VIDEO OUTPUT',17,'#147768',True)
    if q>.65:
        layer=Image.new('RGBA',(W,H),(0,0,0,0));ld=ImageDraw.Draw(layer)
        for a,b in [(left_box[2]+12,skill_box[0]-14),(skill_box[2]+14,player_box[0]-14)]:
            if b-a>20:
                y=550
                ld.line((a,y,b-8,y),fill='#147768',width=4)
                ld.polygon([(b-13,y-9),(b,y),(b-13,y+9)],fill='#147768')
        text(ld,(left_box[0],left_box[3]+23),'story-edited.pptx' if updated else 'story.pptx',20,INK,True)
        text(ld,(left_box[0],left_box[3]+54),'Your source stays editable.',17,MUTED)
        if local>=5:
            rect(ld,(player_box[0],player_box[3]+18,player_box[2],player_box[3]+77),'#FFFFFF',10,'#D5DAD9')
            text(ld,(player_box[0]+17,player_box[3]+29),'video.pptx  ·  editable source returned',17,TEAL,True)
        text(ld,(FOCUS_SKILL[0],891),'npx skills add ai-nuts/pptx2video --skill pptx2video',16,TEAL,mono=True)
        alpha=smooth((q-.65)/.35)
        layer.putalpha(layer.getchannel('A').point(lambda a:round(a*alpha)))
        im.paste(layer,(0,0),layer)
    # Repaint the fixed footer over the clean backdrop, without copying the
    # old windows' shadows along with it.
    d=ImageDraw.Draw(im)
    rect(d,(48,949,1872,1017),'white',12,'#D5DAD9')
    text(d,(70,968),'/pptx2video '+('story-edited.pptx' if updated else 'story.pptx'),26,TEAL,mono=True)
    text(d,(1850,975),'OPEN-SOURCE SKILL  ·  PPTX → MP4 + EDITABLE PPTX',16,MUTED,True,anchor='ra')
    active=3 if updated else (1 if q>.05 or exiting else 0)
    for i,label in enumerate(['1  EDITABLE PPTX','2  RUN PPTX2VIDEO','3  EDIT THE SOURCE','4  RUN THE SKILL AGAIN']):
        x=51+i*464
        d.line((x,1037,x+406,1037),fill=TEAL if i<=active else '#D5DAD9',width=3)
        text(d,(x,1048),label,17,TEAL if i==active else MUTED,i==active)
    return im
