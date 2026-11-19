# -*- coding: utf-8 -*-
"""Editorial tables based on the four user-supplied Lancet PDF pages."""
import math
import pandas as pd
from docx.shared import Pt,Cm,RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT,WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

PINK='F5E2DE'; RED='D71946'; GRAY='8B8583'
def num(x,d=1):
 return f'{float(x):,.{d}f}'.replace('-','−')
def prob(x):
 x=float(x)
 if x>=.001:return f'{x:.3f}'
 if x==0:return '<0.000001'
 exp=int(math.floor(math.log10(x))); sup=str(exp).translate(str.maketrans('-0123456789','⁻⁰¹²³⁴⁵⁶⁷⁸⁹'))
 return f'{x/10**exp:.2f}×10{sup}'
def pct(x):return f'{100*float(x):.1f}%'
def ci(r):return num(r.delta_AML_minus_ALL)+'\n('+num(r.ci95_low)+' 至 '+num(r.ci95_high)+')'
METHOD={'raw':'未经校正','bonferroni':'Bonferroni','bh':'BH'}

def editorial(frame,caption):
 """Return display-only values; original full precision CSVs remain unchanged."""
 key=caption.split('：')[0]; grouped=[]
 if key=='表1':
  data=[[{'train':'发现集','test':'历史留出集'}[r.original_split],str(r.ALL),str(r.AML),str(r.ALL+r.AML)] for r in frame.itertuples()]
  headers=['样本集','ALL，n','AML，n','合计，n']; widths=[.4,.2,.2,.2];wide=False;note='ALL=急性淋巴细胞白血病。AML=急性髓系白血病。'
 elif key=='表2':
  headers=['检验规则','发现数\n均值（SD）','FWER','FDR'];widths=[.29,.31,.2,.2];wide=False
  data=[[METHOD[r.method],f'{r.mean_R:.2f} ({r.sd_R:.2f})',pct(r.FWER_estimate),pct(r.FDR_estimate)] for r in frame.itertuples()]
  note='1000次全零模拟。FWER=至少一次假发现的比例；FDR=平均假发现比例。全零时功效无定义。'
 elif key=='表3':
  headers=['检验规则','发现数','假发现数','FDP'];widths=[.31,.22,.25,.22];wide=False
  data=[[METHOD[r.method],str(r.R),str(r.V),pct(r.FDP)] for r in frame.itertuples()];note='第一次重复（run=0）。FDP=本次假发现数/发现数；未发现时记为0。'
 elif key=='表S1':
  headers=['检验规则','发现数\n均值（SD）','第5–95百分位'];widths=[.32,.35,.33];wide=False
  data=[[METHOD[r.method],f'{r.mean_R:.2f} ({r.sd_R:.2f})',f'{r.p05_R:.0f}–{r.p95_R:.0f}'] for r in frame.itertuples()];note='每次1000项独立正态特征；1000次重复。'
 elif key=='表4':
  headers=['检验规则','发现数','假发现数','FDR','功效'];widths=[.28,.18,.2,.17,.17];wide=False;data=[]
  for scenario,label in [('signal_1.0','均值偏移 δ=1.0'),('signal_0.5','均值偏移 δ=0.5')]:
   grouped.append(len(data));data.append([label]+['']*4)
   for r in frame[frame.scenario.eq(scenario)].itertuples(): data.append([METHOD[r.method],num(r.mean_R,2),num(r.mean_V,2),pct(r.FDR_estimate),pct(r.mean_power)])
  note='前100项为真信号，其余900项为零；各1000次。发现数和假发现数为重复均值。'
 elif key=='表5':
  headers=['检验规则','显著探针，n'];widths=[.65,.35];wide=False
  data=[[METHOD[m],f'{int(frame.iloc[0][m]):,}'] for m in ['raw','bonferroni','bh']];note='发现集全部7129个探针，阈值均为0.05。'
 elif key=='表6':
  headers=['探针','原始 p','完整家族\n校正 p','先选20项\n错误校正 p'];widths=[.34,.2,.23,.23];wide=True;data=[]
  for meth,correct,wrong in [('BH','bh','WRONG_bh_after_selecting_top20'),('Bonferroni','bonferroni','WRONG_bonf_after_selecting_top20')]:
   grouped.append(len(data));data.append([meth]+['']*3)
   for _,r in frame.iterrows():data.append([r.probe,prob(r.raw),prob(r[correct]),prob(r[wrong])])
  note='原始p最小的前5项；完整20项见数据附件。完整家族m=7129；先按p筛选再将m改为20不能控制原搜索过程的错误率。'
 elif key=='表7':
  headers=['探针','均值差（95% CI）\nAML−ALL','Cohen d\nBH校正 p'];widths=[.31,.43,.26];wide=False
  data=[[r.probe,ci(r),num(r.cohen_d,2)+'\n'+prob(r.bh)] for r in frame.itertuples()];note='发现集：AML n=11，ALL n=27。区间为逐项95% CI，未作多重或选择后调整；差异为原强度单位。末列上行为d，下行为BH校正p。'
 elif key=='表8':
  headers=['探针','均值差（95% CI）\nAML−ALL','校正 p\n验证判据'];widths=[.31,.43,.26];wide=False
  data=[[r.probe,ci(r),prob(r.bonferroni)+'\n'+('通过' if r.replicated else '未通过')] for r in frame.itertuples()];note='留出集：AML n=14，ALL n=20。末列为10项Bonferroni校正p及验证结论。验证须同方向且校正p≤0.05；CI为逐项区间。Cohen d见完整数据表。'
 elif key=='表9':
  headers=['探针','秩检验\n校正 p','截尾检验\n校正 p'];widths=[.44,.28,.28];wide=False
  data=[[r.probe,prob(r.mw_bonf),prob(r.trim_bonf)] for r in frame.itertuples()];note='Mann–Whitney双侧渐近检验；20%截尾Welch检验。两种方法各自对10候选作Bonferroni校正。原始p见sensitivity.csv。'
 elif key=='表10':
  headers=['探针','删除后差异范围','方向\n一致'];widths=[.4,.45,.15];wide=False
  data=[[r.probe,num(r.loo_min)+' 至 '+num(r.loo_max),'是' if r.loo_same_direction else '否'] for r in frame.itertuples()];note='每次删除一个留出样本，再计算AML−ALL均值差。方向稳定不等于显著性稳定。'
 else:raise ValueError(key)
 return pd.DataFrame(data,columns=headers),widths,wide,note,grouped

def edge(parent,tag,val='single',size=4,color=RED):
 e=OxmlElement('w:'+tag);e.set(qn('w:val'),val);e.set(qn('w:sz'),str(size));e.set(qn('w:color'),color);parent.append(e)
def shade(cell,color):
 pr=cell._tc.get_or_add_tcPr();e=OxmlElement('w:shd');e.set(qn('w:fill'),color);pr.append(e)
def make_table(doc,frame,widths,caption,note,groups,width_cm):
 t=doc.add_table(rows=1,cols=len(frame.columns));t.autofit=False;t.alignment=WD_TABLE_ALIGNMENT.CENTER
 props=t._tbl.tblPr
 style=props.find(qn('w:tblStyle'))
 if style is not None:props.remove(style)
 borders=OxmlElement('w:tblBorders')
 for name in ['top','left','bottom','right']:edge(borders,name,size=4,color='ED8B9F')
 for name in ['insideH','insideV']:edge(borders,name,val='nil')
 props.append(borders)
 mar=OxmlElement('w:tblCellMar')
 for name,value in [('top',55),('bottom',55),('left',75),('right',75)]:
  e=OxmlElement('w:'+name);e.set(qn('w:w'),str(value));e.set(qn('w:type'),'dxa');mar.append(e)
 props.append(mar)
 for col,fraction in zip(t.columns,widths):col.width=Cm(width_cm*fraction)
 header=t.rows[0];repeat=OxmlElement('w:tblHeader');header._tr.get_or_add_trPr().append(repeat)
 for j,(cell,label) in enumerate(zip(header.cells,frame.columns)):
  cell.width=Cm(width_cm*widths[j]);cell.text=label;shade(cell,PINK)
  cb=OxmlElement('w:tcBorders');edge(cb,'bottom',size=4,color=GRAY);cell._tc.get_or_add_tcPr().append(cb)
 for i,values in enumerate(frame.itertuples(index=False,name=None)):
  row=t.add_row()
  if i in groups:
   c=row.cells[0].merge(row.cells[-1]);c.text=str(values[0]);shade(c,PINK)
  else:
   for j,(c,value) in enumerate(zip(row.cells,values)):
    c.width=Cm(width_cm*widths[j]);c.text=str(value);shade(c,'FFFFFF' if i%2==0 else PINK)
 for text,kind in [(note,'note'),(caption,'caption')]:
  row=t.add_row();c=row.cells[0].merge(row.cells[-1]);c.text=text;shade(c,PINK)
  if kind=='caption':
   cb=OxmlElement('w:tcBorders');edge(cb,'top',size=4,color=GRAY);c._tc.get_or_add_tcPr().append(cb)
 for ri,row in enumerate(t.rows):
  cant=OxmlElement('w:cantSplit');row._tr.get_or_add_trPr().append(cant)
  for ci,c in enumerate(row.cells):
   c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
   for para in c.paragraphs:
    pf=para.paragraph_format;pf.space_before=Pt(0);pf.space_after=Pt(0);pf.line_spacing=1.06;pf.keep_with_next=ri<len(t.rows)-1
    para.alignment=WD_ALIGN_PARAGRAPH.LEFT
    for run in para.runs:
     run.font.name='Arial';run._element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'),'微软雅黑')
     run.font.size=Pt(7.7 if width_cm<10 else 8.1);run.font.color.rgb=RGBColor(25,25,25)
     if ri==0 or ri==len(t.rows)-1 or ri-1 in groups:run.bold=True
     if ri==len(t.rows)-2:run.font.size=Pt(7.1 if width_cm<10 else 7.5)
 return t
