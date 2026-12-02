from pathlib import Path
import os
O=Path(__file__).resolve().parent;os.environ['MPLCONFIGDIR']=str(O/'.mplcache')
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import pandas as pd,numpy as np,base64,html
from docx import Document
from docx.shared import Inches
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
plt.rcParams['font.sans-serif']=['Microsoft YaHei'];plt.rcParams['axes.unicode_minus']=False
F=O/'figures_revised';F.mkdir(exist_ok=True)
source=Document(O/'LDA与Logistic_完整实验比较报告.docx')
main=Document();app=Document();main.add_heading('多中心心脏病分类：LDA与Logistic Regression的性能、适用条件与稳定性',0);app.add_heading('独立附录：完整实验输出与planning历史产物',0)
def p(doc,t):doc.add_paragraph(t)
def pic(doc,f):doc.add_picture(str(f),width=Inches(6.2))
def extend(doc,title):
 texts={
 '引言':['本研究的核心并不是寻找一个在所有指标上占优的分类器，而是区分三个层次的问题：模型能否把阳性记录排在阴性记录之前，预测概率能否接近真实发生频率，以及将概率转化为行动后会产生多少漏诊和误报。AUC对应第一个问题，Brier与log loss对应第二个问题，加权错误代价对应第三个问题。将这些层次分开，才能解释为何两个模型的评价排序会发生变化。','LDA与Logistic共享线性评分结构，但信息利用路线不同。LDA从各类特征的中心和共同散布结构建立概率模型；Logistic将已观察到的标签与特征直接联系起来。前者把协方差估计放在核心位置，后者把条件log-odds的函数形式和系数估计放在核心位置。因此，研究分别设计协方差收缩实验和正则化、样条实验，再用共同验证协议连接两条分析路线。'],
 '方法':['分析遵循先定义输入和评价规则、再开发、最后测试的顺序。训练折中的中位数和众数用于填补本折训练样本及对应验证样本，标准差和分类编码也只由训练折学习。这样，验证记录不能提前影响变量尺度和缺失替代值。ID、中心标签和标签来源字段不作为输入，避免把身份或结局编码混入预测信息。','开发集的重复交叉验证回答模型在多次训练—验证划分中的表现；单次五折OOF预测则为每条开发记录提供一个由未见该记录的模型产生的概率，供统一阈值搜索使用。两类结果不可混成同一个实验。测试集上的模型和阈值保持固定，配对bootstrap在同一组重采样记录上计算两模型差值，保留病例难度相同这一比较基础。','Brier分数对每例的概率与0/1标签之差取平方再平均。它同时受区分与校准影响，因此报告另外绘制分箱校准曲线。log loss对接近0或1却预测错误的概率惩罚更强。AP概括精确率—召回率表现，其基线随阳性比例变化；留一中心时，中心间AP数值必须结合各中心阳性构成一起解释。'],
 '结果：LDA独立分析':['LDA的判别方向w=Σ⁻¹(μ₁−μ₀)包含两步：先计算两类中心的差，再按类内协方差修正方向。单变量均值差很大并不必然产生很大的判别权重，因为该变量可能有较大类内波动，或其信息已被相关变量提供。协方差图用于观察这些尺度与相关关系，判别投影则把多个输入合成一个可直接比较的评分。','收缩将经验协方差向更规则的目标拉近，降低不稳定方向的影响。不同收缩强度下的OOF Brier和AUC分别显示其对概率误差和排序的作用。自动收缩方案的AUC约0.833、Brier约0.178，而0.9收缩的Brier约0.205；强收缩在本实验中没有带来概率收益，说明规则化程度必须由开发证据确定，不能仅凭模型更简单就提高收缩强度。'],
 '结果：Logistic Regression独立分析':['C是惩罚强度的倒数。C较小时系数向0收缩更明显，降低对训练样本偶然结构的追随；C较大时拟合更接近无惩罚模型。开发集结果中C=0.1的Brier约0.169，C=100约0.189，说明减弱正则化并未改善概率预测。样条模型Brier约0.167，在相同OOF协议下为检验连续变量非线性提供了直接对照。','系数图的水平位置表示log-odds方向与大小，横线表示训练重抽样下的95%百分位范围。区间跨越0意味着不同训练样本可产生不同符号或接近零的估计。变量按训练标准差缩放，因此连续变量OR对应增加一个训练标准差；分类变量则相对于被删去的参照水平解释。系数图与预测稳定性图共同回答“解释是否稳定”和“输出是否稳定”两个问题。'],
 '结果：两种方法的直接比较':['在54例固定测试记录中，两模型在各自冻结阈值下均检出24例阳性，漏诊为0。Logistic误报17例，LDA误报14例，因此LDA代价比Logistic少3。这个差异完全来自误报数量，而不是漏诊数量。由于模型阈值分别为0.125和0.130，这里比较的是各自开发期形成的完整决策规则；它与固定0.5阈值下的比较具有不同含义。','概率质量给出另一幅图景：Logistic测试Brier为0.1635，LDA为0.1844；Logistic的AUC为0.8431，LDA为0.8292。这说明在本次测试中，较低的行动代价并不伴随更低的整体概率误差。实践中应先明确究竟需要概率估计还是阈值行动，再决定评价重点，而不是把所有指标解释为相同意义的“准确”。','训练稳定性实验使用固定54例开发探测记录，与54例最终测试记录是不同的集合。LDA平均逐例概率SD为0.1558，Logistic为0.1174；两者曾发生类别翻转的比例分别为74.07%和62.96%。翻转比例考察200次拟合中是否至少出现一次跨过0.5，因此它是“曾翻转”的比例，不是平均每次错误率。较低的概率SD表明Logistic对本次训练池抽样变化的输出更集中。','留一中心实验揭示随机划分难以直接显示的结构变化。在VA Long Beach，LDA与Logistic的AUC分别约0.621和0.633；在Hungary分别约0.812和0.845。中心间差异大于两模型在相同中心的若干差异，说明数据来源和输入分布值得与算法选择同等关注。该实验在开发集内完成，所有中心验证记录均未参与其对应训练。'],
 '讨论：适用条件与各自优势':['若任务首先需要经过校准的风险概率和对连续变量关系的灵活表达，Logistic提供直接的条件概率建模路线，正则化和样条能够分别处理估计波动与函数形式问题。本次结果中的较低测试Brier以及较低训练概率SD支持将它作为概率输出任务的主要候选。系数可用于描述条件关联，但解释过程还须逐项说明单位与参照。','若任务侧重低漏诊代价下的线性判别规则，并希望显式检查类中心、共享协方差及低维投影，LDA提供较完整的生成式描述。本次冻结规则中LDA在保持相同漏诊数时减少了3个误报。收缩实验同时显示协方差处理会改变结果，因而LDA的使用应配合分布审计与正则化对照。','两种方法的优势并不互斥。研究的直接结论是：Logistic在本次概率质量与训练扰动稳定性上表现较好，LDA在本次冻结阈值的加权错误代价上较低。选择依据应写成“目标—指标—实验结果—所选规则”的完整链条。下一轮分析若改变代价比，应重新在开发数据上确定行动阈值，而不能将当前测试结果反向用于搜索新规则。']}
 for k,v in texts.items():
  if title.startswith(k):
   for t in v:p(doc,t)

def chart_table(doc,table,index):
 rows=[[c.text for c in r.cells] for r in table.rows]
 if len(rows)<2:return
 headers=rows[0];data=rows[1:];df=pd.DataFrame(data,columns=[f'{h}_{i}' for i,h in enumerate(headers)])
 nums={i:pd.to_numeric(df.iloc[:,i],errors='coerce') for i in range(len(headers))};valid=[i for i,s in nums.items() if s.notna().mean()>.65]
 labels=[' | '.join(str(row[j]) for j in range(min(3,len(row))) if j not in valid) for row in data];labels=[s or str(i+1) for i,s in enumerate(labels)]
 if not valid:
  # text-only coverage and metadata become explanatory paragraphs
  for row in data:p(doc,'；'.join(f'{h}：{v}' for h,v in zip(headers,row)))
  return
 for start in range(0,len(data),35):
  stop=min(start+35,len(data));vs=valid[:];ncol=min(3,len(vs));nrow=(len(vs)+ncol-1)//ncol
  fig,axes=plt.subplots(nrow,ncol,figsize=(min(17,5*ncol),max(4,min(14,(stop-start)*.26))*nrow),squeeze=False)
  for ax,j in zip(axes.flat,vs):
   values=nums[j].iloc[start:stop];yy=np.arange(stop-start);ax.barh(yy,values,color='#267c9c');ax.set_yticks(yy);ax.set_yticklabels(labels[start:stop],fontsize=7);ax.invert_yaxis();ax.set_title(headers[j] or f'数值列{j+1}',fontsize=10);ax.grid(axis='x',alpha=.2)
   for a,b in zip(yy,values):
    if np.isfinite(b):ax.text(b,a,f' {b:.3g}',va='center',fontsize=6)
  for ax in list(axes.flat)[len(vs):]:ax.set_visible(False)
  fig.tight_layout();f=F/f'converted_{index}_{start}.png';fig.savefig(f,dpi=140,bbox_inches='tight');plt.close(fig);pic(doc,f)
 p(doc,f'图示说明：本组图将原结果的{len(data)}条记录按指标拆成独立面板，纵轴标识模型、实验条件或记录，横轴保留各指标原始尺度，不将不同量纲相加。柱端标注为实际数值。AUC、AP、灵敏度和特异度较高表示对应维度表现较好；Brier、LogLoss、FN、FP与Cost较低表示对应误差较少。阈值、样本量及参数设置属于实验条件，不按大小评价优劣。')
 summaries=[]
 for j in valid:
  s=nums[j];good=s.dropna()
  if len(good):
   lo=good.idxmin();hi=good.idxmax();summaries.append(f'{headers[j]}的范围为{good.min():.4g}至{good.max():.4g}，最小值对应“{labels[lo]}”，最大值对应“{labels[hi]}”')
 for start in range(0,len(summaries),3):p(doc,'结果解读：'+'；'.join(summaries[start:start+3])+'。比较时先固定实验条件，再沿同一指标读取差异；不同条件下的数值用于展示变化路径。')
mode='main';idx=0
for el in source.element.body:
 if el.tag==qn('w:p'):
  paragraph=Paragraph(el,source);text=paragraph.text
  if text.startswith('附录A：'):mode='app'
  if text.startswith('参考文献与说法核验'):mode='main'
  doc=main if mode=='main' else app
  if text:
   style=paragraph.style.name
   if style.startswith('Heading'):
    level=int(style[-1]) if style[-1].isdigit() else 1;doc.add_heading(text,min(level,3));extend(doc,text)
   elif style!='Title':p(doc,text)
  for blip in el.xpath('.//a:blip'):
   part=source.part.related_parts[blip.get(qn('r:embed'))];f=F/f'existing_{idx}.png';f.write_bytes(part.blob);pic(doc,f);p(doc,'读图说明：本图保留原实验的轴标签、分组和数值关系。首先确认数据属于开发验证、固定探测集还是最终测试，再比较同一横轴与同一指标的模型结果。曲线形状揭示随阈值或概率分箱变化的模式，区间和重复拟合分布揭示样本扰动下的估计变化。具体数值与相邻图组对应，模型选择综合排序、概率误差与行动代价。');idx+=1
 elif el.tag==qn('w:tbl'):
  chart_table(main if mode=='main' else app,Table(el,source),idx);idx+=1
# output matching HTML
for doc,name in [(main,'LDA与Logistic_正文详解修订版'),(app,'LDA与Logistic_独立附录_全部输出图形版')]:
 for sec in doc.sections:sec.header.paragraphs[0].text=name
 doc.save(O/f'{name}.docx');parts=['<!doctype html><meta charset="utf-8"><style>body{font-family:Microsoft YaHei;max-width:1100px;margin:40px auto;line-height:1.85;color:#243750}img{max-width:100%}h1,h2,h3{color:#123c61}p{white-space:pre-wrap}</style>']
 for el in doc.element.body:
  if el.tag!=qn('w:p'):continue
  pp=Paragraph(el,doc);tag='h2' if pp.style.name.startswith('Heading') else 'p'
  if pp.text:parts.append(f'<{tag}>{html.escape(pp.text)}</{tag}>')
  for b in el.xpath('.//a:blip'):
   part=doc.part.related_parts[b.get(qn('r:embed'))];parts.append('<img src="data:'+part.content_type+';base64,'+base64.b64encode(part.blob).decode()+'">')
 (O/f'{name}.html').write_text('\n'.join(parts),encoding='utf8');print(name,'paragraphs',len(doc.paragraphs),'tables',len(doc.tables),'figures',len(doc.inline_shapes))
# update default report entry points to revised main
import shutil
for ext in ['docx','html']:shutil.copy2(O/f'LDA与Logistic_正文详解修订版.{ext}',O/f'LDA与Logistic_完整实验比较报告.{ext}')
