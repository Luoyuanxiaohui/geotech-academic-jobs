import json,hashlib
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
def shade(p,c):
    pPr=p._p.get_or_add_pPr(); sh=OxmlElement('w:shd'); sh.set(qn('w:fill'),c); sh.set(qn('w:val'),'clear'); pPr.append(sh)
def border(p,c):
    pPr=p._p.get_or_add_pPr(); pb=OxmlElement('w:pBdr')
    for e in ['top','left','bottom','right']:
        x=OxmlElement(f'w:{e}'); x.set(qn('w:val'),'single'); x.set(qn('w:sz'),'12'); x.set(qn('w:space'),'4'); x.set(qn('w:color'),c); pb.append(x)
    pPr.append(pb)
def para(doc,align=None,after=8):
    p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(0); p.paragraph_format.space_after=Pt(after); p.paragraph_format.line_spacing=1.75
    if align: p.alignment=align
    return p
def run(p,t,size=11.5,bold=False,color=None):
    r=p.add_run(t); r.font.size=Pt(size); r.bold=bold; r.font.name='Microsoft YaHei'
    if color: r.font.color.rgb=RGBColor.from_string(color)
    return r
jobs=json.load(open('jobs.json'))['jobs']
doc=Document()
for s in doc.sections: s.left_margin=s.right_margin=Pt(20)
p=para(doc,WD_ALIGN_PARAGRAPH.CENTER,2); shade(p,'16303A'); run(p,'岩 园 土 荟',22,True,'FFFFFF')
p=para(doc,WD_ALIGN_PARAGRAPH.CENTER); shade(p,'16303A'); run(p,'土木雷达 · 每天帮你刷岗位',12,True,'FFD700')
p=para(doc); run(p,'本期55个岩土学术岗位，按博士生/博士后/助理教授/研究员分组，组内按截止日期排。12月31日4个截止，先看这4个。',11.5)
for name in ['博士生','博士后','助理教授','研究员']:
    items=sorted([j for j in jobs if j['type']==name],key=lambda j:j.get('deadline') or '9999')
    p=para(doc,WD_ALIGN_PARAGRAPH.CENTER,2); p.add_run().add_picture('article-images/divider-radar.gif',width=Inches(3.2))
    p=para(doc,WD_ALIGN_PARAGRAPH.CENTER); shade(p,'1F4E5F'); run(p,f'{name}（{len(items)}个）',15,True,'FFFFFF')
    for j in items:
        h=hashlib.md5(j.get('institution','').encode()).hexdigest()[:8]
        p=para(doc,WD_ALIGN_PARAGRAPH.CENTER,2); p.add_run().add_picture(f'school-badges/{h}.jpg',width=Inches(5.8))
        p=para(doc,after=16); shade(p,'EEF3F5'); border(p,'1F4E5F')
        run(p,j.get('title_zh',''),12,True); run(p,'\n'+(j.get('title_en') or ''),10,False,'666666')
        run(p,'\n'+j.get('institution','').replace('（','\n（'),11); run(p,f"\n{j.get('country','')} · {j.get('field','')}",11)
        if j.get('summary'): run(p,'\n'+j['summary'],11)
        run(p,'\n截止：',11,True,'2E6DA4'); run(p,j.get('deadline_text') or j.get('deadline') or '原文未列',13,True,'C0392B')
        if j.get('unverified'): run(p,'（待核实）',10,False,'C0392B')
        run(p,'\n'+(j.get('url') or ''),9.5,False,'888888')
p=para(doc); shade(p,'FFF3D6'); border(p,'E67E22'); run(p,'欢迎投稿',13,True,'C05A00'); run(p,'\n导师、课题组，或刚看到没被收录的岗位，后台私信：【投稿】类型＋机构＋方向＋截止日期＋原文链接。',11.5)
p=para(doc); run(p,'说明：整理公开招聘信息，申请以原文为准；聚合来源标「待核实」。文末「阅读原文」可直达七站总入口。AI辅助整理、人工抽查。',10,False,'888888')
for t in ['整理 | 岩园土荟','审核 | 岩园土荟']:
    p=para(doc,WD_ALIGN_PARAGRAPH.CENTER,0); run(p,t,10,False,'888888')
doc.save('wechat-academic-v4.docx'); print('ok')
