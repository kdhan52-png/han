import copy
from pptx import Presentation
from pptx.util import Emu,Pt
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from lxml import etree
from PIL import Image
src="도심항공모빌리티(UAM) _ FSV 입체교통망 구축 사업계획_20261202_1640.pptx"
out="도심항공모빌리티(UAM) _ FSV 입체교통망 구축 사업계획_20261202_1710.pptx"
p=Presentation(src)
s3=p.slides[2]
cities=[("sejong_vertiport.jpg","세종 버티포트 (중앙 허브)"),("daejeon_vertiport.jpg","대전 버티포트"),("chungcheong_uam_vertiport_concept.jpg","청주 버티포트"),("gongju_vertiport.jpg","공주 버티포트")]
hdr=[sh for sh in s3.shapes if sh.name in("Group 2","Group 4","Group 6")]
new=[]
for img,title in cities:
    sl=p.slides.add_slide(s3.slide_layout)
    for sh in list(sl.shapes): sh._element.getparent().remove(sh._element)
    for h in hdr: sl.shapes._spTree.append(copy.deepcopy(h._element))
    g6=[sh for sh in sl.shapes if sh.name=="Group 6"][0]
    tb=[x for x in g6.shapes if x.has_text_frame and x.text_frame.text.strip()][0]
    tb.text_frame.paragraphs[0].runs[0].text=title
    w,h=Image.open(img).size
    ax,ay,aw,ah=823608,1950000,16654624,7400000
    sc=min(aw/w,ah/h); pw,ph=int(w*sc),int(h*sc)
    sl.shapes.add_picture(img,ax+(aw-pw)//2,ay+(ah-ph)//2,pw,ph)
    new.append(sl)
for name,i in {"TextBox 20":0,"TextBox 26":1,"TextBox 32":2,"TextBox 38":3}.items():
    sh=[x for x in s3.shapes if x.name==name][0]
    rel=s3.part.relate_to(new[i].part,RT.SLIDE)
    for run in sh.text_frame.paragraphs[0].runs:
        hl=etree.SubElement(run._r.get_or_add_rPr(),qn("a:hlinkClick")); hl.set(qn("r:id"),rel); hl.set("action","ppaction://hlinksldjump")
lst=p.slides._sldIdLst; ids=list(lst)[-4:]
for e in ids: lst.remove(e)
for k,e in enumerate(ids): lst.insert(3+k,e)
p.save(out)
