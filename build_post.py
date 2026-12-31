from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
def shade(p,color):
    sh=OxmlElement('w:shd'); sh.set(qn('w:fill'),color); p.paragraph_format.element.get_or_add_pPr().append(sh)
def border(p,color):
    pb=OxmlElement('w:pBdr')
    for edge in ['top','left','bottom','right']:
        e=OxmlElement(f'w:{edge}'); e.set(qn('w:val'),'single'); e.set(qn('w:sz'),'8'); e.set(qn('w:color'),color); e.set(qn('w:space'),'6'); pb.append(e)
    p.paragraph_format.element.get_or_add_pPr().append(pb)
def build(out,intro,sections,closing,source):
    doc=Document()
    s=doc.sections[0]; s.top_margin=Inches(0.5); s.bottom_margin=Inches(0.5); s.left_margin=Inches(0.6); s.right_margin=Inches(0.6)
    def para(align=None,after=8):
        p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(0); p.paragraph_format.space_after=Pt(after); p.paragraph_format.line_spacing=1.75
        if align: p.alignment=align
        return p
    def run(p,t,size=11.5,bold=False,color=None):
        r=p.add_run(t); r.bold=bold; r.font.size=Pt(size); r.font.name='Microsoft YaHei'
        if color: r.font.color.rgb=RGBColor.from_string(color)
        return r
    p=para(WD_ALIGN_PARAGRAPH.CENTER); shade(p,'1F4E5F'); run(p,'岩 园 土 荟',18,True,'FFFFFF'); run(p,'\n土木雷达 · 每天帮你刷岗位',12,True,'FFD700')
    for t in intro:
        p=para(); run(p,t)
    for title,color,paras in sections:
        p=para(WD_ALIGN_PARAGRAPH.CENTER,2); p.add_run().add_picture('/home/hatch/workspace/geotech-jobs-pages/article-images/divider-radar.gif',width=Inches(2.6))
        p=para(WD_ALIGN_PARAGRAPH.CENTER); shade(p,color); run(p,title,14,True,'FFFFFF')
        for t in paras:
            p=para(after=16); shade(p,'F2F5F7'); border(p,color); run(p,t,11)
    p=para(); run(p,closing)
    p=para(); shade(p,'FFF3D6'); border(p,'E67E22'); run(p,'欢迎投稿',13,True,'C05A00'); run(p,'\n导师课题组、单位招聘、海外经验，都可以私信发我们。格式：类型＋机构＋方向＋截止日期＋原文链接。',11.5)
    p=para(); run(p,'信息来源',13,True)
    p=para(); run(p,source,10,False,'888888')
    p=para(); run(p,'说明：本文为公开信息整理。文末「阅读原文」可直达七站总入口。',10,False,'888888')
    for t in ['整理 | 岩园土荟','审核 | 岩园土荟']:
        p=para(WD_ALIGN_PARAGRAPH.CENTER,0); run(p,t,10,False,'888888')
    doc.save(out); print('saved',out)
