from pathlib import Path
import re, shutil
from docx import Document
from docx.shared import Cm,Pt,RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
O=Path(__file__).resolve().parent

def fonts(obj,east='宋体',latin='Times New Roman'):
 obj.font.name=latin;obj.font.bold=False;obj.font.italic=False
 rp=obj._element.get_or_add_rPr();rf=rp.rFonts
 if rf is None:rf=OxmlElement('w:rFonts');rp.insert(0,rf)
 for k,v in [('ascii',latin),('hAnsi',latin),('eastAsia',east),('cs',latin)]:rf.set(qn('w:'+k),v)
 for k in ['asciiTheme','hAnsiTheme','eastAsiaTheme','cstheme']:
  if qn('w:'+k) in rf.attrib:del rf.attrib[qn('w:'+k)]
 for name in ['bCs','iCs']:
  el=rp.find(qn('w:'+name))
  if el is None:el=OxmlElement('w:'+name);rp.append(el)
  el.set(qn('w:val'),'0')

def beautify(name,appendix=False):
 path=O/(name+'.docx');d=Document(path)
 for st in d.styles:
  if st.type==1:
   fonts(st);st.font.color.rgb=RGBColor.from_string('202020')
 for sec in d.sections:
  sec.page_width=Cm(21);sec.page_height=Cm(29.7);sec.top_margin=Cm(2.1);sec.bottom_margin=Cm(2.0);sec.left_margin=Cm(2.2);sec.right_margin=Cm(2.2);sec.header_distance=Cm(.9);sec.footer_distance=Cm(.9)
  head=sec.header.paragraphs[0];head.clear();r=head.add_run('RESEARCH ARTICLE  /  生物医学数据分析' if not appendix else 'SUPPLEMENTARY MATERIAL  /  补充材料');fonts(r,'微软雅黑');r.font.size=Pt(8);r.font.color.rgb=RGBColor.from_string('666666')
  pp=head._p.get_or_add_pPr();bd=OxmlElement('w:pBdr');bt=OxmlElement('w:bottom');bt.set(qn('w:val'),'single');bt.set(qn('w:sz'),'5');bt.set(qn('w:color'),'137C80');bd.append(bt);pp.append(bd)
  foot=sec.footer.paragraphs[0];foot.clear();foot.alignment=WD_ALIGN_PARAGRAPH.RIGHT;r=foot.add_run('LDA & LOGISTIC REGRESSION   ·   ');fonts(r);r.font.size=Pt(8);fld=OxmlElement('w:fldSimple');fld.set(qn('w:instr'),'PAGE');foot._p.append(fld)
 for p in d.paragraphs:
  style=p.style.name;pf=p.paragraph_format
  for r in p.runs:fonts(r)
  if style=='Title':
   pf.space_before=Pt(14);pf.space_after=Pt(20);pf.line_spacing=1.18;pf.keep_with_next=True
   for r in p.runs:fonts(r,'微软雅黑');r.font.size=Pt(23);r.font.color.rgb=RGBColor.from_string('123D45')
  elif style.startswith('Heading'):
   pf.space_before=Pt(17);pf.space_after=Pt(7);pf.keep_with_next=True;pf.first_line_indent=Pt(0)
   for r in p.runs:fonts(r,'微软雅黑');r.font.size=Pt(14 if style=='Heading 1' else 11.5);r.font.color.rgb=RGBColor.from_string('12676E')
  elif style=='Caption':
   pf.space_before=Pt(5);pf.space_after=Pt(13);pf.line_spacing=1.2;pf.first_line_indent=Pt(0);pf.keep_with_next=False
   for r in p.runs:r.font.size=Pt(9);r.font.color.rgb=RGBColor.from_string('555555')
  elif p._p.xpath('.//a:blip'):
   p.alignment=WD_ALIGN_PARAGRAPH.CENTER;pf.space_before=Pt(9);pf.space_after=Pt(0);pf.keep_with_next=True
  else:
   p.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY;pf.line_spacing=1.45;pf.space_after=Pt(7);pf.first_line_indent=Pt(21);pf.widow_control=True
   for r in p.runs:r.font.size=Pt(10.5)
 for shape in d.inline_shapes:
  if shape.width>Cm(16.5):ratio=Cm(16.5)/shape.width;shape.width=int(shape.width*ratio);shape.height=int(shape.height*ratio)
 d.save(path)
 hp=O/(name+'.html');t=hp.read_text(encoding='utf8')
 css='''<style>
*{box-sizing:border-box}html{background:#eef0f1}body{max-width:960px;margin:38px auto;padding:56px 72px 66px;background:white;color:#242424;font-family:"Times New Roman","SimSun","宋体",serif;font-size:17px;line-height:1.95;font-weight:400;font-synthesis:none;-webkit-text-size-adjust:100%;box-shadow:0 3px 25px #18343c0c}body:before{content:"RESEARCH ARTICLE  /  生物医学数据分析";display:block;font:400 11px/1.5 Arial,"Microsoft YaHei",sans-serif;letter-spacing:1.8px;color:#617078;border-bottom:2px solid #176d73;padding-bottom:13px;margin-bottom:30px}h2{font-family:"Microsoft YaHei",Arial,sans-serif;font-size:21px;font-weight:400;color:#12676e;line-height:1.5;margin:34px 0 14px;break-after:avoid}body>h2:first-of-type{font-size:32px;color:#173d44;line-height:1.5;margin:0 0 30px;letter-spacing:.3px}p{text-align:justify;text-indent:2em;margin:0 0 15px;font-weight:400}img{display:block;max-width:100%;height:auto;margin:26px auto 8px;break-inside:avoid}.caption{font-family:Arial,"SimSun",serif;text-indent:0;text-align:left;color:#596369;font-size:13px;line-height:1.6;margin:8px 0 28px;padding-bottom:12px;border-bottom:1px solid #e2e7e8}b,strong{font-weight:400}@media(max-width:700px){html{background:white}body{margin:0;padding:24px 20px;font-size:16px;box-shadow:none}body>h2:first-of-type{font-size:25px}}@media print{@page{size:A4;margin:19mm}html{background:white}body{max-width:none;margin:0;padding:0;box-shadow:none;font-size:10.5pt;line-height:1.65}h2{font-size:14pt}body>h2:first-of-type{font-size:22pt}img{max-height:225mm;object-fit:contain}.caption{break-before:avoid}p{orphans:3;widows:3}}
</style>'''
 t=re.sub(r'<style>.*?</style>',css,t,flags=re.S)
 if appendix:t=t.replace('RESEARCH ARTICLE  /  生物医学数据分析','SUPPLEMENTARY MATERIAL  /  补充材料')
 hp.write_text(t,encoding='utf8')
 print(name,'verified normal text explicit nonbold; images',len(d.inline_shapes))
beautify('LDA与Logistic_论文式正文');beautify('LDA与Logistic_补充材料',True)
for base,aliases in [('LDA与Logistic_论文式正文',['LDA与Logistic_正文详解修订版','LDA与Logistic_完整实验比较报告']),('LDA与Logistic_补充材料',['LDA与Logistic_独立附录_全部输出图形版'])]:
 for alias in aliases:
  for ext in ['docx','html']:shutil.copy2(O/(base+'.'+ext),O/(alias+'.'+ext))
