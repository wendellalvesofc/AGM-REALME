"""Gera a versão do PowerPoint com animações nativas (entrada coreografada) a partir do PPTX editável."""
import sys
from pptx import Presentation
from lxml import etree
NS='http://schemas.openxmlformats.org/presentationml/2006/main'
src,out=sys.argv[1],sys.argv[2]
R=lambda a,b:list(range(a,b+1))
# (atraso ms, efeito, ids)
PLAN={
 1:[(0,'rise',[8,9,58]),(200,'rise',[10,11]),(500,'rise',[12,13,14,15,16,17]),
    (350,'fade',[33,36,37,38]),(600,'wipe',[35,47]),(1100,'fade',[39,43,48]),(900,'fade',R(40,42)+R(44,46)+R(49,51)),
    (800,'rise',R(18,21)),(900,'rise',R(22,25)),(1000,'rise',R(26,29)),(1100,'rise',R(30,32)),
    (1500,'zoom',[34]),(1700,'rise',R(52,55)),(2000,'rise',[56,57])],
 2:[(0,'rise',[8,9,74]),(200,'rise',R(10,13)),(350,'rise',R(14,16)+[17]),(500,'rise',R(18,21)),(650,'rise',R(22,24)),
    (300,'rise',R(25,28)),(500,'rise',R(29,37)),(750,'rise',R(38,40)),
    (400,'rise',R(41,44)+[70]),
    (700,'wipe',[46]),(850,'wipe',[51]),(1000,'wipe',[56]),(1150,'wipe',[61]),(1300,'wipe',[66]),
    (1200,'fade',[45,47]),(1350,'fade',[50,52]),(1500,'fade',[55,57]),(1650,'fade',[60,62]),(1800,'fade',[65,67]),
    (1600,'zoom',[48,49]),(1750,'zoom',[53,54]),(1900,'zoom',[58,59]),(2050,'zoom',[63,64]),(2200,'zoom',[68,69]),
    (1900,'rise',[71]),(2100,'rise',[72,73])],
 3:[(0,'rise',[8,9,55]),(300,'rise',R(10,13)),(450,'rise',R(14,24)),(650,'rise',R(25,35)),(850,'rise',R(36,46)),
    (1200,'rise',[47]+R(49,53)),(1500,'zoom',[48]),(1600,'rise',[54])],
}
DUR={'rise':650,'fade':500,'wipe':900,'zoom':500}
class C:
    n=2
    def __call__(self): self.n+=1; return self.n
def eff(c,spid,kind,delay,first):
    nt='afterEffect' if first else 'withEffect'
    d=DUR[kind]
    pid={'rise':42,'fade':10,'wipe':22,'zoom':53}[kind]; sub={'wipe':4}.get(kind,0)
    vis=f'<p:set><p:cBhvr><p:cTn id="{c()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>'
    def anim(attr,a,b):
        return f'<p:anim calcmode="lin" valueType="num"><p:cBhvr><p:cTn id="{c()}" dur="{d}" fill="hold"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>{attr}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="{a}"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="{b}"/></p:val></p:tav></p:tavLst></p:anim>'
    filt={'wipe':'wipe(up)'}.get(kind,'fade')
    fx=f'<p:animEffect transition="in" filter="{filt}"><p:cBhvr><p:cTn id="{c()}" dur="{d}"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>'
    body=vis+fx
    if kind=='rise': body+=anim('ppt_x','#ppt_x','#ppt_x')+anim('ppt_y','#ppt_y+.025','#ppt_y')
    if kind=='zoom': body+=anim('ppt_w','0','#ppt_w')+anim('ppt_h','0','#ppt_h')
    return (f'<p:par><p:cTn id="{c()}" presetID="{pid}" presetClass="entr" presetSubtype="{sub}" fill="hold" grpId="0" nodeType="{nt}">'
            f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst><p:childTnLst>{body}</p:childTnLst></p:cTn></p:par>')
prs=Presentation(src)
for i,s in enumerate(prs.slides,1):
    ids={sh.shape_id:sh for sh in s.shapes}
    c=C(); items=[]; seen=set(); first=True
    for delay,kind,lst in sorted(PLAN[i],key=lambda x:x[0]):
        for spid in lst:
            assert spid in ids and spid not in seen,(i,spid); seen.add(spid)
            items.append(eff(c,spid,kind,delay,first)); first=False
    bld=''.join((f'<p:bldGraphic spid="{sp}" grpId="0"><p:bldAsOne/></p:bldGraphic>' if ids[sp].shape_type==3 else f'<p:bldP spid="{sp}" grpId="0" animBg="1"/>') for sp in seen)
    xml=(f'<p:timing xmlns:p="{NS}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
         f'<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
         f'<p:par><p:cTn id="{c()}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst>'
         f'<p:par><p:cTn id="{c()}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>{"".join(items)}</p:childTnLst></p:cTn></p:par>'
         f'</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn>'
         f'<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>'
         f'</p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst>{bld}</p:bldLst></p:timing>')
    sld=s._element
    for t in sld.findall(f'{{{NS}}}timing')+sld.findall(f'{{{NS}}}transition'): sld.remove(t)
    sld.append(etree.fromstring(f'<p:transition xmlns:p="{NS}" spd="med"><p:fade/></p:transition>'))
    sld.append(etree.fromstring(xml))
prs.save(out); print('ok',out)
