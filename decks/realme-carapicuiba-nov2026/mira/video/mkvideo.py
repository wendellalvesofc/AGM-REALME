import sys
from pptx import Presentation
from pptx.util import Emu
from lxml import etree
NS='http://schemas.openxmlformats.org/presentationml/2006/main'
out=sys.argv[1]
prs=Presentation(); W=Emu(12192000); H=Emu(6858000); prs.slide_width=W; prs.slide_height=H
def timing(spid,dur_ms):
    return f'''<p:timing xmlns:p="{NS}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>
<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>
<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst>
<p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
<p:par><p:cTn id="5" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="afterEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
<p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="6" dur="{dur_ms}" fill="hold"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:cmd>
</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>
</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>
<p:video><p:cMediaNode vol="80000"><p:cTn id="7" fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cMediaNode></p:video>
</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>'''
for i in (1,2,3):
    s=prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid(); 
    from pptx.dml.color import RGBColor
    s.background.fill.fore_color.rgb=RGBColor(10,10,10)
    mv=s.shapes.add_movie(f'slide{i}.mp4',0,0,W,H,poster_frame_image=f'poster{i}.png',mime_type='video/mp4')
    mv.name=f'Slide {i} animado'
    sld=s._element
    for t in sld.findall(f'{{{NS}}}timing'): sld.remove(t)
    tr=etree.fromstring(f'<p:transition xmlns:p="{NS}" spd="med"><p:fade/></p:transition>')
    sld.append(tr); sld.append(etree.fromstring(timing(mv.shape_id,6000)))
prs.save(out); print('ok',out)
