from pathlib import Path
from docx import Document
from docx.shared import Inches
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn
import base64,html,shutil
O=Path(__file__).resolve().parent
# The supplied figure is the existing converted bootstrap CI figure; identify it by row labels.
old=Document(O/'LDA与Logistic_补充材料.docx')
# find matching original image using dimensions and original generation index
from PIL import Image
candidates=[]
for f in (O/'figures_revised').glob('converted*'):
 im=Image.open(f)
 if f.name.startswith('converted_29_') or f.name.startswith('converted_28_'):print(f.name,im.size)
# locate source table in generator: figure immediately following bootstrap heading
ref=Document(O/'LDA与Logistic_正文详解修订版.docx')
# regenerate exact same chart from the source CSV to retain full resolution
import os
os.environ['MPLCONFIGDIR']=str(O/'.mplcache')
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import pandas as pd,numpy as np
ci=pd.read_csv(O/'tables/15_test_bootstrap_CI.csv');labels=(ci.Model+' | '+ci.Metric).tolist()
fig,axes=plt.subplots(1,3,figsize=(15,4.7))
for ax,col in zip(axes,['Low','Median','High']):
 vals=ci[col];yy=np.arange(len(ci));ax.barh(yy,vals,color='#267c9c');ax.set_yticks(yy);ax.set_yticklabels(labels,fontsize=6);ax.invert_yaxis();ax.set_title(col,fontsize=10);ax.grid(axis='x',alpha=.2)
 for y,v in zip(yy,vals):ax.text(v,y,f' {v:.3g}',va='center',fontsize=6)
fig.tight_layout();img=O/'figures/08_test_paired_bootstrap.png';fig.savefig(img,dpi=220,bbox_inches='tight');plt.close(fig)
d=Document(O/'LDA与Logistic_论文式正文.docx')
result='配对bootstrap进一步区分了点估计的差异与重抽样下的不确定性（图8）。LDA减逻辑回归的AUC差值中位数为−0.011，95%百分位区间为−0.065至0.029；AP差值为−0.015（−0.074至0.032）。Brier差值为0.020，区间为−0.004至0.049。三个区间均跨越0，因此当前样本中的排序和概率误差优势尚未在配对区间中形成清晰分离。相较之下，LDA的代价差值中位数为−3，区间为−7至0，特异度差值为0.100，区间为0至0.233，呈现较少误报的方向，但区间端点仍包含两模型相同的情况。图中的Median是1000次bootstrap统计量的中位数，并非原始测试点估计；例如LDA的AUC中位数为0.835，而原始测试AUC为0.829。'
extra='两模型的灵敏度重抽样区间均为1至1，差值区间为0至0，源于本次测试集中两模型对24例阳性均未漏诊。对这些固定预测重抽样不会产生新的漏诊病例，因此该退化区间只反映已观察样本的结构，不能解释为总体灵敏度已无不确定性。代价与概率指标的量纲也不同：图8三个面板分别展示下限、中位数与上限，同一面板内应按相同指标比较模型，不能用不同指标的柱长判断效应大小。'
cap='图8　测试指标及配对差值的bootstrap分布摘要。Low和High为2.5%与97.5%分位数，Median为中位数；差值按LDA减逻辑回归计算。'
anchor=None
for p in d.paragraphs:
 if p.text.startswith('图7'):anchor=p;break
# create appended elements then move them into the results section
items=[]
for text in [result,extra]:p=d.add_paragraph(text);items.append(p._p)
p=d.add_paragraph();p.alignment=1;p.add_run().add_picture(str(img),width=Inches(6.2));items.append(p._p)
p=d.add_paragraph(cap,style='Caption');items.append(p._p)
for e in items:anchor._p.addnext(e);anchor=Paragraph(e,d)
for p in d.paragraphs:
 if p.text.startswith('本研究显示，线性模型之间'):
  p.text='本研究显示，线性模型之间的比较不能压缩成单一性能排名。逻辑回归的测试AUC、AP、Brier及log loss点估计均优于主LDA，训练重抽样的概率波动也较低；但测试配对差值区间均跨越0，当前证据不支持将这些点估计差异写成已确立的性能优势。LDA在冻结阈值下维持相同阳性检出数，并减少3例误报，其代价差值区间为−7至0，支持本次决策规则下较低代价的方向，同时保留与逻辑回归相同的情况。概率估计与阈值行动回答不同问题，因而这些结果可以同时成立。'
# save and rebuild html preserving journal CSS
for name in ['LDA与Logistic_论文式正文','LDA与Logistic_正文详解修订版','LDA与Logistic_完整实验比较报告']:
 d.save(O/(name+'.docx'))
import re
existing=(O/'LDA与Logistic_论文式正文.html').read_text(encoding='utf8');css=re.search(r'<style>.*?</style>',existing,re.S).group()
parts=['<!doctype html><meta charset="utf-8">'+css]
for e in d.element.body:
 if e.tag!=qn('w:p'):continue
 p=Paragraph(e,d);tag='h2' if p.style.name.startswith('Heading') or p.style.name=='Title' else 'p'
 if p.text:parts.append(f'<{tag} class="'+('caption' if p.style.name=='Caption' else '')+'">'+html.escape(p.text)+f'</{tag}>')
 for b in e.xpath('.//a:blip'):
  part=d.part.related_parts[b.get(qn('r:embed'))];parts.append('<img src="data:'+part.content_type+';base64,'+base64.b64encode(part.blob).decode()+'">')
for name in ['LDA与Logistic_论文式正文','LDA与Logistic_正文详解修订版','LDA与Logistic_完整实验比较报告']:(O/(name+'.html')).write_text('\n'.join(parts),encoding='utf8')
print('Updated main reports; figures:',len(d.inline_shapes))
