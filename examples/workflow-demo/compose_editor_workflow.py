#!/usr/bin/env python3
"""Animated editor reconstruction + real before/after PPTX video outputs."""
import argparse
import hashlib
import json
import subprocess
from functools import lru_cache
from pathlib import Path
from PIL import Image,ImageDraw,ImageFilter
from editor_animation import draw_editor,draw_pointer,text,rect,ease
from skill_invocation import frame as skill_frame
from smooth_flow import frame as smooth_skill_frame

HERE=Path(__file__).resolve().parent
W,H=1920,1080
EX,EY=48,269
RX,RY,RW,RH=1256,386,600,364
BG='#F4EADB';INK='#183149';MUTED='#62788A';TEAL='#147768';LINE='#D5DAD9'
TOTAL=60


def run(args):subprocess.run([str(x) for x in args],check=True)
def read(p):return json.loads(p.read_text())
def sha(p):return hashlib.sha256(p.read_bytes()).hexdigest()
def probe(p):return json.loads(subprocess.check_output(['ffprobe','-v','error','-show_entries','format=duration,size:stream=codec_name,width,height,r_frame_rate','-of','json',str(p)],text=True))


@lru_cache(maxsize=1)
def floating_stage():
    """Warm page behind two elevated neutral windows; never tint their content."""
    stage=Image.new('RGBA',(W,H));draw=ImageDraw.Draw(stage)
    top=(248,240,227);bottom=(238,225,206)
    for y in range(H):
        f=y/(H-1)
        color=tuple(round(a+(b-a)*f) for a,b in zip(top,bottom))+(255,)
        draw.line((0,y,W,y),fill=color)
    for x1,y1,x2,y2 in [(EX,EY,EX+1080,EY+650),(1240,322,1872,820)]:
        for offset,blur,alpha in [(18,25,46),(6,8,29),(1,2,15)]:
            mask=Image.new('L',(W,H),0)
            ImageDraw.Draw(mask).rounded_rectangle((x1,y1+offset,x2,y2+offset),radius=16,fill=alpha)
            mask=mask.filter(ImageFilter.GaussianBlur(blur))
            shadow=Image.new('RGBA',(W,H),(66,51,34,0));shadow.putalpha(mask)
            stage=Image.alpha_composite(stage,shadow)
    return stage.convert('RGB')


@lru_cache(maxsize=1)
def editor_window_mask():
    mask=Image.new('L',(1080,650),0)
    ImageDraw.Draw(mask).rounded_rectangle((0,0,1079,649),radius=14,fill=255)
    return mask


def editor_clock(t):
    if t<15:return t*19/15
    if t<32:return 19+(t-15)*25/17
    return 44+(t-32)


def phase(t):
    et=editor_clock(t)
    if t<3:return ('Your PPTX. Brought to life by pptx2video.','The open-source skill turns your editable PowerPoint into a narrated video.',0)
    if t<5:return ('One command. The same slide.','Visuals, narration, and native animations come from the PPTX.',1)
    if t<15:return ('Watch the original render.','The right-hand player shows actual pptx2video output.',1)
    if t<32:
        if et<22.25:return ('Select the object you want to change.','Edit the original PowerPoint, with the source and output side by side.',2)
        if et<27:return ('Rewrite the takeaway.','Select the text. Replace “memorable” with “actionable”.',2)
        if et<29.8:return ('Choose a new fill color.','The selected card changes from lavender to coral.',2)
        if et<33:return ('Change its animation, too.','In the Animation Pane: Zoom becomes Wipe.',2)
        if et<35.1:return ('Make the entrance snappier.','Set the new Wipe animation to 0.30 seconds.',2)
        if et<38.6:return ('Update the narration.','Keep the spoken words with the object you are editing.',2)
        if et<41.3:return ('Swap cards 02 and 03.','Drag the third card into the middle. Move the second to the right.',2)
        if et<42.5:return ('Match the new playback order.','Reorder the Animation Pane: 01 → 03 → 02.',2)
        return ('Save the edited PowerPoint.','New positions, new text, new narration, and faster animation.',2)
    if t<34:return ('Render the edited PowerPoint.','Use the updated PPTX to create a fresh video.',3)
    if t<44:return ('The new layout carries into the video.','Watch the new order: 01 → 03 → 02.',3)
    return ('Edit the PPTX. Render with pptx2video.','Keep the editable source. Call the skill again whenever your slides change.',3)


def workflow_frame(t,before,after,poster1,poster2):
    title,sub,active=phase(t);et=editor_clock(t)
    im=floating_stage().copy();d=ImageDraw.Draw(im)
    rect(d,(49,46,61,77),TEAL,3)
    text(d,(79,43),'pptx2video',30,INK,True)
    text(d,(1871,57),'github.com/ai-nuts/pptx2video',18,TEAL,True,anchor='ra')
    text(d,(47,111),title,58,INK,True)
    text(d,(51,192),sub,25,MUTED)
    text(d,(49,237),'EDITABLE POWERPOINT',17,TEAL,True)
    text(d,(1240,288),'VIDEO OUTPUT',17,TEAL,True)
    # Neutral chrome, rounded corners, and a fine edge above the soft shadow.
    rect(d,(EX-1,EY-1,EX+1080,EY+650),'#FFFFFF',15,'#C4CBD0',1)
    editor,st=draw_editor(before,after,et)
    im.paste(editor,(EX,EY),editor_window_mask());d=ImageDraw.Draw(im)
    rect(d,(EX,EY,EX+1079,EY+649),None,14,'#CDD2D6',1)
    updated=t>=34
    rect(d,(1240,322,1872,820),'white',15,'#C4CBD0',1)
    rect(d,(1257,339,1318,370),'#E3F1EA',7)
    text(d,(1287,354),'MP4',15,TEAL,True,anchor='mm')
    text(d,(1332,342),'video-v2.mp4' if updated else 'video.mp4',23,INK,True)
    if 15<=t<34:status='PREVIOUS RENDER'
    elif updated:status='UPDATED'
    else:status='ORIGINAL'
    text(d,(1855,349),status,11,MUTED,True,anchor='ra')
    d.line((1242,382,1870,382),fill=LINE)
    poster=poster2 if updated else poster1
    im.paste(poster,(RX,RY));d=ImageDraw.Draw(im)
    if t<5:
        d.ellipse((RX+260,RY+140,RX+340,RY+220),fill=TEAL)
        d.polygon([(RX+289,RY+157),(RX+289,RY+203),(RX+322,RY+180)],fill='white')
    playing=(5<=t<15) or (34<=t<44)
    if playing:
        # Replaced by unaltered video playback in the final compositor.
        d.rectangle((RX,RY,RX+RW,RY+RH),fill='#F8FAF9')
    local=t-34 if updated else t-5
    duration=10
    progress=max(0,min(1,local/duration)) if playing else (1 if t>=15 else 0)
    d.line((1261,780,1850,780),fill='#E3EAE7',width=3)
    if progress>0:d.line((1261,780,1261+589*progress,780),fill=TEAL,width=3)
    text(d,(1260,793),'Playing actual render' if playing else ('Previous output' if 15<=t<34 else 'PPTX → narrated MP4'),12,MUTED)
    # The arrow always preserves the user's requested source-to-output layout.
    rect(d,(1138,459,1230,594),'#FFFDFC',12,'#AACABC',1)
    text(d,(1184,476),'SKILL',11,MUTED,True,anchor='mm')
    text(d,(1184,500),'pptx2video',13,TEAL,True,anchor='mm')
    d.line((1145,531,1214,531),fill=TEAL,width=6)
    d.polygon([(1200,516),(1220,531),(1200,546)],fill=TEAL)
    text(d,(1184,571),'RENDER AGAIN' if t>=32 else 'RENDER',11,TEAL,True,anchor='mm')
    if (3<=t<5) or (32<=t<34):
        x=1147+((t*1.2)%1)*60;d.ellipse((x-5,526,x+5,536),fill='#A9D8C1')
    # Clear change summary remains readable beside the smaller player.
    rect(d,(1240,839,1872,917),'#E7F1EB',12)
    if t<15:
        text(d,(1260,856),'ORIGINAL ORDER',12,MUTED,True)
        text(d,(1260,878),'01 → 02 → 03',25,INK,True)
    elif t<34 and et<31.9:
        text(d,(1260,855),'EDITING THE SOURCE',12,MUTED,True)
        text(d,(1260,878),'memorable → actionable',23,INK,True)
    elif t<34 and et<39:
        text(d,(1260,855),'ANIMATION UPDATED IN PPTX',12,MUTED,True)
        text(d,(1260,878),'Zoom → Wipe · 0.30 s' if et>=34 else 'Zoom → Wipe',23,TEAL,True)
    elif t<34:
        text(d,(1260,855),'SWAP THE POSITIONS AND PLAYBACK ORDER',12,MUTED,True)
        text(d,(1260,878),'01 → 03 → 02',25,TEAL,True)
    else:
        text(d,(1260,855),'UPDATED LAYOUT + FASTER ANIMATION',12,MUTED,True)
        text(d,(1260,878),'01 → 03 → 02  ·  Wipe 0.30 s',23,TEAL,True)
    # The edit cursor and click rings are drawn over the reconstructed UI.
    draw_pointer(im,et,(EX,EY));d=ImageDraw.Draw(im)
    rect(d,(48,949,1872,1017),'white',12,LINE)
    cmd='/pptx2video story-edited.pptx' if t>=32 else '/pptx2video story.pptx'
    text(d,(70,968),cmd,26,TEAL,mono=True)
    if t>=44:text(d,(1850,970),'github.com/ai-nuts/pptx2video',23,INK,True,anchor='ra')
    else:text(d,(1850,975),'OPEN-SOURCE SKILL  ·  PPTX → MP4 + EDITABLE PPTX',16,MUTED,True,anchor='ra')
    for i,label in enumerate(['1  EDITABLE PPTX','2  RUN PPTX2VIDEO','3  EDIT THE SOURCE','4  RUN THE SKILL AGAIN']):
        x=51+i*464
        d.line((x,1037,x+406,1037),fill=TEAL if i<=active else LINE,width=3)
        text(d,(x,1048),label,17,TEAL if i==active else MUTED,i==active)
    return im


def frame(t,before,after,poster1,poster2,start1,start2):
    animated=smooth_skill_frame(t,workflow_frame,skill_frame,before,after,poster1,poster2,start1,start2)
    if animated is not None:return animated
    old_t=t if t<3 else t-5 if t<37 else t-10
    return workflow_frame(old_t,before,after,poster1,poster2)


def build(original,edited,out,preview_only=False):
    out.mkdir(parents=True,exist_ok=True)
    images=[]
    for name in ['story','story-edited']:
        run(['libreoffice',f'-env:UserInstallation=file://{out}/lo-profile','--headless','--convert-to','pdf','--outdir',out,HERE/f'{name}.pptx'])
        run(['pdftoppm','-singlefile','-scale-to','1600','-png',out/f'{name}.pdf',out/name])
        images.append(Image.open(out/f'{name}.png').convert('RGB').resize((1600,900),Image.Resampling.LANCZOS))
    reports=[];posters=[];starts=[]
    for version,bundle,expected,duration in [('original',original,'Zoom In',.35),('edited',edited,'Wipe In',.30)]:
        qa=read(bundle/'assets/meta/reports/video_qa_report.json')
        timing=read(bundle/'assets/meta/reports/subtitle_timing_alignment.json')
        assert qa['passed'] and qa['counts']['error']==qa['counts']['warning']==0
        assert timing['status']=='word_aligned'
        animation=read(bundle/'assets/meta/reports/animation_render_report.json')
        effect=next(e for e in animation['slides'][0]['effects'] if e['locator']=='idea-3')
        assert effect['name']==expected and abs(effect['duration']-duration)<.001,effect
        order=[e['locator'] for e in animation['slides'][0]['effects']]
        assert order==(['idea-1','idea-2','idea-3'] if version=='original' else ['idea-1','idea-3','idea-2']),order
        sec=float(probe(bundle/'video.mp4')['format']['duration']);assert sec<=10
        run(['ffmpeg','-v','error','-y','-ss',str(sec-.2),'-i',bundle/'video.mp4','-frames:v','1',out/f'poster-{version}.png'])
        posters.append(Image.open(out/f'poster-{version}.png').convert('RGB').resize((RW,RH),Image.Resampling.LANCZOS))
        run(['ffmpeg','-v','error','-y','-i',bundle/'video.mp4','-vf',f"select='eq(n,16)',scale={RW}:{RH}:flags=lanczos",'-frames:v','1',out/f'first-{version}.png'])
        starts.append(Image.open(out/f'first-{version}.png').convert('RGB'))
        reports.append({'version':version,'video_sha256':sha(bundle/'video.mp4'),'duration_seconds':sec,
                        'qa_counts':qa['counts'],'subtitle_timing':timing['status'],'native_order':order,
                        'edited_target':{'handle':'idea-3','name':effect['name'],'duration':effect['duration'],'global_start':effect['global_start']}})
    for t in [0,2.2,2.6,3.0,3.4,5.0,8.8,9.0,9.5,9.9,15,25,34.5,36.6,37.0,37.6,39,41,43,43.5,43.9,47,52,58]:
        frame(t,*images,*posters,*starts).save(out/f'preview-{t:04.1f}.png')
    if preview_only:return
    # Animate the cursor, selection, typing, palette, and native-effect controls.
    command=['ffmpeg','-v','error','-y','-f','rawvideo','-pix_fmt','rgb24','-s','1920x1080','-r','30','-i','pipe:0',
             '-an','-c:v','libx264','-preset','fast','-crf','18','-pix_fmt','yuv420p','-r','30',str(out/'editor-background.mp4')]
    proc=subprocess.Popen(command,stdin=subprocess.PIPE)
    try:
        for i in range(TOTAL*30):
            proc.stdin.write(frame(i/30,*images,*posters,*starts).tobytes())
            if i%300==0:print(f'Editor animation: {i/30:.0f}/{TOTAL} seconds',flush=True)
    finally:proc.stdin.close()
    assert proc.wait()==0
    filters=(
        f'[1:v]trim=start_frame=16,setpts=PTS-STARTPTS,scale={RW}:{RH}:flags=lanczos,setsar=1,tpad=stop_mode=clone:stop_duration=3,setpts=PTS+10/TB[v1];'
        f'[2:v]trim=start_frame=16,setpts=PTS-STARTPTS,scale={RW}:{RH}:flags=lanczos,setsar=1,tpad=stop_mode=clone:stop_duration=3,setpts=PTS+44/TB[v2];'
        f"[0:v][v1]overlay={RX}:{RY}:enable='gte(t,10)*lt(t,20)':eof_action=pass:repeatlast=0[tmp];"
        f"[tmp][v2]overlay={RX}:{RY}:enable='gte(t,44)*lt(t,54)':eof_action=pass:repeatlast=0,format=yuv420p[out];"
        '[1:a]atrim=start=0.533333333333,asetpts=PTS-STARTPTS,aresample=48000,aformat=channel_layouts=stereo,adelay=10000|10000,apad,atrim=duration=60[a1];'
        '[2:a]atrim=start=0.533333333333,asetpts=PTS-STARTPTS,aresample=48000,aformat=channel_layouts=stereo,adelay=44000|44000,apad,atrim=duration=60[a2];'
        '[a1][a2]amix=inputs=2:normalize=0[a]')
    run(['ffmpeg','-v','error','-y','-i',out/'editor-background.mp4','-i',original/'video.mp4','-i',edited/'video.mp4',
         '-filter_complex',filters,'-map','[out]','-map','[a]','-t',str(TOTAL),'-r','30','-c:v','libx264','-preset','fast','-crf','18',
         '-c:a','aac','-b:a','160k','-movflags','+faststart',out/'workflow.mp4'])
    vf='fps=20,scale=1280:-1:flags=lanczos'
    # Include static neutral UI surfaces when choosing the GIF palette.
    run(['ffmpeg','-v','error','-y','-i',out/'workflow.mp4','-vf',vf+',palettegen=max_colors=256:stats_mode=full',out/'palette.png'])
    run(['ffmpeg','-v','error','-y','-i',out/'workflow.mp4','-i',out/'palette.png','-filter_complex',
         f'[0:v]{vf}[v];[v][1:v]paletteuse=dither=none:diff_mode=rectangle','-loop','0',out/'workflow.gif'])
    with Image.open(out/'workflow.gif') as gif:
        ms=0;count=gif.n_frames
        for i in range(count):gif.seek(i);ms+=gif.info['duration']
        assert gif.info['loop']==0 and abs(ms-TOTAL*1000)<100
    video=probe(out/'workflow.mp4');assert abs(float(video['format']['duration'])-TOTAL)<.1
    evidence={'kind':'animated editor reconstruction with actual before/after PPTX renders',
              'reference_usage':'The supplied screenshot informed layout only. No screenshot pixels are included.',
              'source_renders':reports,'source_pptx_sha256':sha(HERE/'story.pptx'),'edited_pptx_sha256':sha(HERE/'story-edited.pptx'),
              'video':video,'gif_seconds':ms/1000,'gif_frames':count,'gif_width':1280,'gif_fps':20,
              'workflow_mp4_sha256':sha(out/'workflow.mp4'),'workflow_gif_sha256':sha(out/'workflow.gif'),
              'timeline_seconds':{'intro':[0,3],'first_skill_invocation':[3,10],'original_playback':[10,20],
                'editing':[20,33.6],'swap_cards':[33.6,35.2],'reorder_and_save':[35.2,37],
                'second_skill_invocation':[37,44],'edited_playback':[44,54],'closing':[54,60]},
              'skill':{'name':'pptx2video','repository':'https://github.com/ai-nuts/pptx2video',
                'invocations':['/pptx2video story.pptx','/pptx2video story-edited.pptx'],
                'result_files':['video.mp4','video.pptx'],
                'depiction':'Illustrated skill invocations and condensed workflow stages, backed by the verified CLI output bundles; not an agent-session recording or conversion-speed measurement.'},
              'actual_native_edit':{'target':'idea-3','before':'Zoom / 0.35 s','after':'Wipe from left / 0.30 s',
                'position_swap':['idea-2','idea-3'],'before_order':['idea-1','idea-2','idea-3'],'after_order':['idea-1','idea-3','idea-2']},
              'pptx_background':'#F8FAF9','editor_edit_speedup':25/17,
              'outer_stage_background':['#F8F0E3','#EEE1CE'],
              'window_style':'neutral white/light-gray chrome, rounded corners, fine borders, and layered soft shadows on both windows',
              'transitions':{'kind':'continuous shared-window interpolation with quintic easing',
                'first_expand':[2.2,3.4],'first_collapse':[9.0,10.0],
                'second_expand':[36.6,37.6],'second_collapse':[43.0,44.0],
                'persistent_elements':['PowerPoint editor','video player','pptx2video skill node'],
                'playback_handoff':'The actual first slide frame is placed in the player before live playback begins.',
                'source_leading_padding_trimmed_frames':16,
                'source_leading_padding_trimmed_seconds':16/30},
              'presentation':'PowerPoint-style editor reconstructed in code on the left; actual source-video playback on the right. Editing actions are an illustrated sequence, not a screen recording or a conversion-speed measurement.'}
    (out/'workflow-evidence.json').write_text(json.dumps(evidence,indent=2)+'\n')
    print(json.dumps({'seconds':ms/1000,'gif_bytes':(out/'workflow.gif').stat().st_size,'native_edit_verified':True}))


def main():
    p=argparse.ArgumentParser();p.add_argument('original',type=Path);p.add_argument('edited',type=Path);p.add_argument('output',type=Path);p.add_argument('--preview-only',action='store_true')
    a=p.parse_args();build(a.original.resolve(),a.edited.resolve(),a.output.resolve(),a.preview_only)


if __name__=='__main__':main()
