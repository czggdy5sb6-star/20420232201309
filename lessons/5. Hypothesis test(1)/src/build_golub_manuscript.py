# -*- coding: utf-8 -*-
from pathlib import Path
import os,json,html,base64
os.environ['MPLCONFIGDIR']=str(Path(__file__).parent/'.mplconfig')
import numpy as np
import pandas as pd
from scipy import stats
import matplotlib.pyplot as plt
from docx import Document
from docx.shared import Inches,Pt,Cm,RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.section import WD_SECTION_START
from docx.enum.text import WD_ALIGN_PARAGRAPH
from lancet_table_design import editorial,make_table,RED,PINK
from analysis_golub_article import OUT,DATA,META,adjust

df=pd.read_csv(DATA); d=pd.read_csv(OUT/'discovery.csv'); rep=pd.read_csv(OUT/'replication.csv'); probes=rep.probe.tolist()
train=df[df.original_split.eq('train')]; test=df[df.original_split.eq('test')]
# Sensitivity analyses use only the previously locked ten candidates.
rows=[]
for p in probes:
 a=test.loc[test.diagnosis.eq('AML'),p].to_numpy(float); b=test.loc[test.diagnosis.eq('ALL'),p].to_numpy(float)
 mw=stats.mannwhitneyu(a,b,alternative='two-sided',method='asymptotic').pvalue
 trim=stats.ttest_ind(a,b,equal_var=False,trim=.2).pvalue
 deltas=[np.delete(a,i).mean()-b.mean() for i in range(len(a))]+[a.mean()-np.delete(b,i).mean() for i in range(len(b))]
 rows.append(dict(probe=p,mw_p=mw,trim_p=trim,loo_min=min(deltas),loo_max=max(deltas),loo_same_direction=all(np.sign(x)==np.sign(a.mean()-b.mean()) for x in deltas)))
sens=pd.DataFrame(rows); sens['mw_bonf']=np.minimum(sens.mw_p*10,1); sens['trim_bonf']=np.minimum(sens.trim_p*10,1); sens.to_csv(OUT/'sensitivity.csv',index=False)
fig,axs=plt.subplots(1,3,figsize=(10,3.2))
null=pd.read_csv(OUT/'simulation-all-null.csv')
for ax,m in zip(axs,['raw','bonferroni','bh']):
 x=null.loc[null.method.eq(m),'R']; ax.hist(x,bins=np.arange(x.min()-.5,x.max()+1.5),color='#287f8e'); ax.set(title=m,xlabel='Discoveries',ylabel='Repetitions')
fig.tight_layout(); fig.savefig(OUT/'all-null-variation.png',dpi=200); plt.close(fig)
sig=pd.read_csv(OUT/'signal-summary.csv'); fig,axs=plt.subplots(1,2,figsize=(9,3.5))
for scenario,color in [('signal_1.0','#287f8e'),('signal_0.5','#b64b4b')]:
 z=sig[sig.scenario.eq(scenario)]; xpos=np.arange(3)+(0 if scenario.endswith('1.0') else .35)
 axs[0].bar(xpos,z.FDR_estimate,width=.35,label=scenario,color=color); axs[1].bar(xpos,z.mean_power,width=.35,label=scenario,color=color)
for ax,title in zip(axs,['False discovery rate','Power']): ax.set_xticks(np.arange(3)+.175,['raw','Bonferroni','BH']); ax.set_title(title); ax.legend(fontsize=7)
axs[0].axhline(.05,color='black',ls='--'); fig.tight_layout(); fig.savefig(OUT/'simulation-tradeoff.png',dpi=200); plt.close(fig)
for panel in range(2):
 fig,axs=plt.subplots(2,3,figsize=(9,6))
 for ax,probe in zip(axs.flat,probes[panel*5:panel*5+5]):
  vals=[test.loc[test.diagnosis.eq(g),probe].to_numpy() for g in ['ALL','AML']]; ax.boxplot(vals,labels=['ALL','AML'],showfliers=False)
  for k,v in enumerate(vals): ax.scatter(k+1+np.linspace(-.12,.12,len(v)),v,s=13,alpha=.65)
  ax.set_title(probe,fontsize=11); ax.tick_params(labelsize=10)
 axs.flat[-1].set_visible(False)
 fig.tight_layout(); fig.savefig(OUT/f'candidate-distributions-{panel+1}.png',dpi=220); plt.close(fig)

doc=Document(); sec=doc.sections[0]; sec.page_height=Cm(29.7);sec.page_width=Cm(21);sec.top_margin=Cm(2.0);sec.bottom_margin=Cm(1.7);sec.left_margin=Cm(1.65);sec.right_margin=Cm(1.65);sec.header_distance=Cm(1.05);sec.footer_distance=Cm(.9)
normal=doc.styles['Normal'];normal.font.name='Times New Roman';normal.font.size=Pt(9.3);normal.element.rPr.rFonts.set(qn('w:eastAsia'),'宋体');normal.paragraph_format.space_after=Pt(3);normal.paragraph_format.line_spacing=Pt(12.2);normal.paragraph_format.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
for name in ['Title','Heading 1','Heading 2']:
 doc.styles[name].font.name='Arial';doc.styles[name].element.rPr.rFonts.set(qn('w:eastAsia'),'微软雅黑');doc.styles[name].font.color.rgb=RGBColor.from_string(RED if name=='Heading 1' else '202020');doc.styles[name].font.bold=True
doc.styles['Title'].font.size=Pt(18);doc.styles['Title'].paragraph_format.space_after=Pt(9)
title_border=doc.styles['Title'].element.find('w:pPr/w:pBdr',doc.styles['Title'].element.nsmap)
if title_border is not None:title_border.getparent().remove(title_border)
doc.styles['Heading 1'].font.size=Pt(11);doc.styles['Heading 1'].paragraph_format.space_before=Pt(9);doc.styles['Heading 1'].paragraph_format.space_after=Pt(3)
doc.styles['Heading 2'].font.size=Pt(9.5);doc.styles['Heading 2'].paragraph_format.space_before=Pt(6);doc.styles['Heading 2'].paragraph_format.space_after=Pt(2)
doc.styles['Caption'].font.name='Arial';doc.styles['Caption'].element.rPr.rFonts.set(qn('w:eastAsia'),'微软雅黑');doc.styles['Caption'].font.size=Pt(8);doc.styles['Caption'].font.italic=False
doc.styles['Caption'].font.color.rgb=RGBColor(30,30,30)
header=sec.header.paragraphs[0];header.text='Articles';header.alignment=WD_ALIGN_PARAGRAPH.RIGHT
header.runs[0].font.name='Arial';header.runs[0].bold=True;header.runs[0].font.size=Pt(11)
border=OxmlElement('w:pBdr');line=OxmlElement('w:bottom');line.set(qn('w:val'),'single');line.set(qn('w:sz'),'10');line.set(qn('w:color'),RED);line.set(qn('w:space'),'6');border.append(line);header._p.get_or_add_pPr().append(border)
footer=sec.footer.paragraphs[0];footer.style='Normal';footer.text='Golub leukemia expression evidence  |  2026\t';footer.paragraph_format.tab_stops.add_tab_stop(Cm(17.6),WD_ALIGN_PARAGRAPH.RIGHT)
footer.runs[0].font.name='Arial';footer.runs[0].font.size=Pt(7)
fld=OxmlElement('w:fldSimple');fld.set(qn('w:instr'),'PAGE');footer._p.append(fld)
md=[]; web=[]; two_columns=False
def columns(n):
 section=doc.add_section(WD_SECTION_START.CONTINUOUS)
 cols=section._sectPr.find(qn('w:cols'));cols.set(qn('w:num'),str(n));cols.set(qn('w:space'),'340')
def p(text):
 para=doc.add_paragraph()
 if '  ' in text and len(text.split('  ',1)[0])<12:
  lead,body=text.split('  ',1);run=para.add_run(lead+'  ');run.bold=True;run.font.color.rgb=RGBColor.from_string(RED);para.add_run(body)
 else:para.add_run(text)
 md.append(text+'\n');web.append('<p>'+html.escape(text)+'</p>')
def h(text,level=1): doc.add_heading(text,level);md.append('#'*(level+1)+' '+text+'\n');web.append(f'<h{level+1}>'+html.escape(text)+f'</h{level+1}>')
def table(frame,caption):
 display,widths,wide,note,groups=editorial(frame,caption)
 key=caption.split('：')[0]
 titles={'表1':'发现集与历史留出集的样本构成','表2':'全零场景中的错误发现','表3':'全零场景第一次运行的结果','表S1':'全零场景重复间波动','表4':'不同信号强度下的错误率与功效','表5':'不同检验规则下的发现数','表6':'完整家族校正与选择后错误校正','表7':'发现集锁定的10个候选探针','表8':'锁定候选在历史留出集中的验证','表9':'候选差异的统计方法敏感性','表10':'逐一样本删除后的效应方向'}
 caption=key+'：'+titles[key]
 if two_columns and wide: columns(1)
 make_table(doc,display,widths,caption,note,groups,17.7 if wide or not two_columns else 8.55)
 spacer=doc.add_paragraph();spacer.paragraph_format.space_after=Pt(3);spacer.paragraph_format.space_before=Pt(0);spacer.paragraph_format.line_spacing=Pt(2);spacer.add_run().font.size=Pt(2)
 frame=display
 md.append(caption+'\n'+note+'\n')
 md.append('| '+' | '.join(map(str,frame.columns))+' |\n| '+' | '.join(['---']*len(frame.columns))+' |\n'+'\n'.join('| '+' | '.join(str(x) for x in row)+' |' for row in frame.itertuples(index=False,name=None))+'\n')
 web.append('<div class="table-panel">'+frame.to_html(index=False,border=0).replace('\\n','<br>')+'<p class="table-note">'+html.escape(note)+'</p><p class="table-caption">'+html.escape(caption)+'</p></div>')
 if two_columns and wide: columns(2)
def fig(name,caption):
 wide=name not in ['discovery-p-values.png','pca.png']
 if two_columns and wide: columns(1)
 doc.add_picture(str(OUT/name),width=Cm(17.7 if wide else 8.55));ip=doc.paragraphs[-1];ip.alignment=WD_ALIGN_PARAGRAPH.CENTER;ip.paragraph_format.keep_with_next=True;ip.paragraph_format.space_after=Pt(2);ip.paragraph_format.line_spacing=1.0
 para=doc.add_paragraph(caption);para.style='Caption';para.paragraph_format.space_after=Pt(7);para.paragraph_format.keep_with_next=False;md.append(f'![{caption}](golub_analysis_outputs/{name})\n')
 web.append('<figure><img src="data:image/png;base64,'+base64.b64encode((OUT/name).read_bytes()).decode()+'"><figcaption>'+html.escape(caption)+'</figcaption></figure>')
 if two_columns and wide: columns(2)

title='Golub 白血病表达谱中值得进一步验证的 AML 与 ALL 差异：多重检验、留出复现与稳健性再分析'
doc.add_heading(title,0);md.append('# '+title+'\n');p('研究类型：公开微阵列表达数据的回顾性再分析 | 未开展新患者招募或临床干预')
h('Summary 摘要')
p('背景  高维表达分析能揭示急性髓系白血病（AML）与急性淋巴细胞白血病（ALL）的分子差异，但大量同时检验和结果驱动选择可能夸大可信度。本研究评估哪些探针差异足以进入后续验证，而非建立临床诊断工具。')
p('方法  仅使用本地 data/leukemia.csv 的72份表达样本、7129个探针。发现部分包含27份ALL和11份AML，历史留出部分包含20份ALL和14份AML。发现阶段进行双侧Welch检验，并比较原始p、Bonferroni和Benjamini–Hochberg（BH）校正。按发现集BH≤0.05者的原始p排序锁定10个候选，验证判据为同方向且10项Bonferroni≤0.05。以独立正态模拟说明错误率与功效，并对锁定候选增加秩检验、截尾均值与逐一样本删除分析。')
p('结果  发现阶段原始p≤0.05、Bonferroni≤0.05、BH≤0.05的探针分别为1694、26和535个。10个锁定候选的验证方向全部一致，其中7个达到验证判据。M92287_at、U05259_rna1_at、M31211_s_at及X59417_at在留出部分具有较强负向标准化差异；M55150_at为达到验证判据的正向候选。')
p('解释  七个探针应优先进入独立队列及正交测量验证。当前证据支持谱系间表达关联，尚不能证明致病机制、预后作用或临床诊断效用。历史留出样本不能替代跨中心外部验证。资助 本次再分析未声明专项外部资助。')
h('Research in context 研究背景框')
p('既往证据  2026年11月5日以Golub、leukemia、gene expression、AML、ALL、validation等关键词开展针对性网络文献检索，非系统综述。Golub等最初证明表达谱能够区分急性白血病谱系；Valk等进一步显示AML内部存在分子异质性。[1,2]')
p('新增价值  本研究完整公开全部7129项发现结果，并将候选选择、验证家族及稳健性分析分开报告，展示一个差异如何从显著结果转变为可核查的验证优先级。')
p('全部证据的含义  多重校正减少统计发现中的错误风险，但无法消除批次、亚型构成和样本来源混杂。下一步应锁定检测对象及阈值，在新的患者队列中验证，而不是继续在现有留出集优化规则。')
columns(2);two_columns=True
h('Introduction 引言')
p('AML与ALL是具有不同细胞谱系背景的急性白血病。表达谱提供了超出形态学的分子观察窗口。Golub等在1999年的研究中使用38例训练样本，并在34例样本中评价分类：达到预设预测置信阈值的29例均正确，其余5例未达到阈值。[1]这一结果支持分子分类的可行性，但并不意味着所有单探针差异均已获得临床验证。')
p('高维数据的关键问题是研究者能够在成千上万个比较中挑出极小p值。Bonferroni控制家族至少发生一次错误拒绝的风险，BH则针对平均假发现比例，在其理论条件下提供更具功效的控制。[3]此外，AML内部表达异质性提示组间差异可能部分反映亚型组成。[2]因此，本研究关注差异表达证据的层级：是否经全家族校正、能否在锁定候选后复现、是否对统计假设和个别样本敏感。')
h('Methods 方法')
h('研究设计与数据来源',2)
p('分析唯一实测输入为6. multiple-test/6. multiple-test/data/leukemia.csv。CSV SHA-256为915bce00295ac470f6bd970a4032730a170a080642a5da53ab0bcb0545156f19。样本编号为G001—G072；original_split沿用历史train/test划分。7129列包含控制探针，不能等同于7129个独立基因。文章不使用其他目录中的实测数据，也未下载额外表达矩阵。外部文献仅用于背景。')
p('表达值为处理后的微阵列强度，包含负数，不直接取log或称作RNA-seq计数。主分析保留原尺度，不进行按显著性预筛选。均值差统一为AML减ALL，不能称为fold change。当前字段不足以核验患者重复、中心、治疗状态或批次，亦不能调整这些因素。')
h('统计分析与验证策略',2)
p('全部发现探针组成单一检验家族，双侧Welch检验，阈值0.05；BH调整值不称为Storey q值。报告均值差、逐项95%置信区间和Cohen d。CI未作多重或选择后调整。候选选择规则继承原notebook：BH≤0.05者按原始p及探针名称排序取前10。脚本在计算留出检验前写出候选名单；这是一项规则固定的再分析，未声称正式前瞻预注册。验证仅对这10项校正。')
p('复现原notebook的三组模拟：每组1000次、每次1000个独立正态特征，ALL样本数27、AML样本数11；随机种子42。全零场景无真信号；部分信号场景前100项均值偏移为1.0或0.5，其余900项为零。模拟采用合并方差t检验，因生成分布满足等方差正态；实测数据采用Welch检验。模拟不是新患者或新增实测数据，是复现notebook所必需的人工计算实验。FDR估计为平均FDP，R=0时FDP=0；全零场景功效无定义。')
p('新增探索包括全表达标准化后PCA、发现效应量排名、留出候选Mann–Whitney双侧渐近检验、20%截尾Welch检验及逐一样本删除的均值差方向检查。后两类检验分别在10候选内Bonferroni校正，各为不同敏感性分析家族，不能合并宣称总体错误率仍为0.05。PCA利用全体样本仅作描述，不构成独立验证或预测准确率证据。')
h('Results 结果')
table(pd.crosstab(df.original_split,df.diagnosis).reset_index(),'表1：发现与历史留出样本构成。')
p('72×7132的CSV包含三个元数据字段和7129个探针。发现部分共38份，留出部分34份。表达数据用于组间比较；无健康对照、结局或时间随访，故本研究不估计疾病发生风险、生存率或治疗效果。')
h('错误发现与功效的计算实验',2)
ns=pd.read_csv(OUT/'null-summary.csv');table(ns[['method','mean_R','sd_R','FWER_estimate','FDR_estimate']],'表2：全零模拟，1000次。mean_R为平均拒绝数；全零时拒绝均为假发现。')
table(null[null.run.eq(0)][['method','R','V','FDP']],'表3：全零场景第一次运行，作为重复波动的具体实例。')
variation=null.groupby('method',sort=False).R.agg(mean_R='mean',sd_R='std',p05_R=lambda x:x.quantile(.05),p95_R=lambda x:x.quantile(.95)).reset_index()
variation.to_csv(OUT/'null-variation.csv',index=False)
table(variation,'表S1：全零模拟发现数的均值、标准差及第5与95百分位，覆盖原notebook的重复波动实验。')
fig('all-null-variation.png','图1：全零模拟每次发现数的分布。三幅图横轴范围不同；Bonferroni与BH的发现通常为零。')
p('未经校正平均约50次假发现，至少一次假发现的经验概率为1。Bonferroni与BH的全零FWER/FDR估计均为0.051；1000次模拟的二项Monte Carlo标准误约0.007，因此不能将0.051解读为理论控制失效。')
table(sig[['scenario','method','mean_R','mean_V','FDR_estimate','mean_power']],'表4：100个真信号时的发现、错误率与功效。')
fig('simulation-tradeoff.png','图2：信号强度改变时的经验FDR与功效；虚线为0.05。场景使用相同种子的成对噪声。')
p('强信号场景BH的平均功效为0.2865，明显高于Bonferroni的0.0596，经验FDR为0.0461。弱信号时BH功效仅0.00335；严格校正后的不显著不能自动解释为没有生物学差异。真实数据没有已知零假设真值，不能直接计算其实际假发现数。')
h('全探针发现与选择偏倚',2)
table(pd.read_csv(OUT/'discovery_counts.csv'),'表5：发现集显著探针数量，所有方法阈值均为0.05。')
p('Bonferroni对应原始p阈值为0.05/7129=7.0136×10⁻⁶；BH保留535项。较宽的发现清单是后续研究的候选池，不意味着其中每一个探针的真实性概率均为95%。')
fig('discovery-p-values.png','图3：发现部分7129个原始p值的分布。小p值富集与广泛谱系差异相容，但本图不能估计具体假阳性数量。')
wrong=pd.read_csv(OUT/'selection-bias.csv');table(wrong[['probe','raw','bonferroni','bh','WRONG_bh_after_selecting_top20','WRONG_bonf_after_selecting_top20']].head(5),'表6：前20项中前5项的正确与错误校正示例；完整20项见selection-bias.csv。')
p('先挑最小的20个p值再按20项校正，是数据驱动地缩小检验家族。错误Bonferroni相较正确校正缩小7129/20=356.45倍；它不恢复完整搜索过程的错误率控制。本演示不用于候选可信度判断。')
h('锁定候选的历史留出验证',2)
chosen=d.set_index('probe').loc[probes].reset_index();table(chosen[['probe','delta_AML_minus_ALL','ci95_low','ci95_high','cohen_d','raw','bh']],'表7：发现集锁定候选的差异、逐项95% CI及BH调整值。')
table(rep[['probe','delta_AML_minus_ALL','ci95_low','ci95_high','cohen_d','bonferroni','replicated']],'表8：留出结果；差异为AML−ALL，CI为未作同时校正的95%区间。')
fig('replication-effects.png','图4：10个锁定候选的留出效应与逐项95% CI。CI排除零不等价于达到10项Bonferroni阈值；原始强度跨探针比较需谨慎。')
fig('candidate-distributions-1.png','图5A：前5个锁定候选的留出原始表达分布与全部样本点；每幅图纵轴独立，ALL n=20、AML n=14。')
fig('candidate-distributions-2.png','图5B：后5个锁定候选的留出原始表达分布与全部样本点。箱体为四分位区间，横线为中位数；全部样本均显示为散点。')
p('达到同方向且Bonferroni≤0.05的7项为U22376_cds2_s_at、X59417_at、M55150_at、M31211_s_at、D26156_s_at、M92287_at和U05259_rna1_at。M55150_at在AML中更高，其余6项更低。L13278_at、U09087_s_at及X74262_at虽然方向一致、逐项95%CI均未跨零，但未达到预设验证家族阈值，因而只能列为证据较弱的候选。')
h('补充探索与稳健性',2)
table(sens[['probe','mw_p','mw_bonf','trim_p','trim_bonf']],'表9：留出候选的秩检验和20%截尾Welch检验；Bonferroni分别在各自10项检验内计算。')
table(sens[['probe','loo_min','loo_max','loo_same_direction']],'表10：逐一样本删除分析；loo为删除任一个留出样本后的AML−ALL效应范围。')
p(f'秩检验有{int((sens.mw_bonf<=.05).sum())}/10项、截尾检验有{int((sens.trim_bonf<=.05).sum())}/10项达到各自校正阈值；{int(sens.loo_same_direction.sum())}/10项在任一样本删除后维持效应方向。方向稳健不保证显著性稳健，也不能排除多个样本共同驱动。敏感性分析是事后补充，不用于重新定义7/10的主验证结论。')
fig('pca.png','图6：全部7129个标准化探针的PCA；红色AML、蓝色ALL。此图使用全部样本作描述，不能用来报告外部分类性能。')
p('另输出发现集绝对Cohen d最大的50项，便于比较按p与按效应筛选的差异。该表不创建新的验证成功清单。PCA中的整体结构可提示样本异质性，但缺少批次信息，不能认定所有结构均来自诊断。')
h('Discussion 讨论')
p('本研究最直接的发现是，可信度评估改变了候选清单的含义：1694个未经校正的差异收缩为535个BH发现；极小p值排序前10项中，只有7项满足固定留出验证判据。最值得继续投入的是有明确方向、在留出中校正后仍成立、且对统计方法和样本删除不高度敏感的探针。以留出标准化差异看，U05259_rna1_at、M92287_at、M31211_s_at和X59417_at是较强负向关联；M55150_at提供正向关联。该优先级是统计再分析判断，不是已确立的临床标志物排名。')
p('进一步比较稳健性，X59417_at、M55150_at、M31211_s_at、D26156_s_at、M92287_at及U05259_rna1_at同时通过主Welch、秩检验和20%截尾检验的各自10项Bonferroni阈值，可作为统计层面更优先的六项。U22376_cds2_s_at通过主分析与秩检验，但截尾检验调整p=0.132，提示其效应需要结合尾部分布进一步检查；截尾检验样本更少且目标为截尾均值，这种差异不能单独证明存在异常值或假阳性。')
p('证据中也存在效应衰减，例如U22376_cds2_s_at的均值差从发现集约−3161降至留出约−1767；这种变化与筛选后效应高估相容，但也可能受样本构成影响，不能据此唯一归因为“赢家诅咒”。效应方向一致比单次小p值更有价值，但同研究留出并未消除共用技术平台、中心或处理流程造成的系统偏差。')
p('不应根据探针名直接给出未经核对的基因机制。本地数据缺少经版本核验的探针—基因映射，后缀还可能反映交叉杂交或重复测量。原始文献中的基因数与本地7129探针列不构成一一对应。本研究保留原始探针标识，后续应以平台注释和序列重新映射、识别控制探针及重复基因，再选取正交检测靶点。')
p('后续验证建议分三步。第一，在不利用验证结果调整选择规则的前提下，确认7项探针对应转录本、动态范围和检测特异性。第二，在来自新中心、具备年龄、治疗状态、细胞比例和分子亚型信息的样本中，以qPCR或另一平台复测，预先固定方向、终点、缺失处理及多重校正规则。第三，如目标是辅助诊断，再开发锁定模型，并评价灵敏度、特异度、校准、阈值和相对常规诊断的增益。现有研究没有这些临床终点，不能从本表推出临床效益。')
p('局限包括样本量小且AML/ALL不平衡，Welch检验对极端值和分布假设仍敏感；缺少完整上游归一化参数、年龄及批次变量；表达差异可反映细胞组成；假设患者独立尚未由现有字段完全核验；多个相关探针不构成独立生物证据；选择后的发现CI可能过于乐观，BH控制依赖单项p值有效性及依赖结构条件。新增敏感性分析不能修复未测混杂。')
p('结论是七个探针具有值得进一步验证的表达关联证据，另三项应保留为较弱候选。可信的表述是“在既定本地数据及分析规则下得到可复现的差异”，而不是“已证明AML或ALL致病基因”或“可直接用于临床”。')
h('数据、代码与声明')
p('全部实测输入来自指定data目录。analysis_golub_article.py实现原notebook统计实验；build_golub_manuscript.py实现补充敏感性分析、图表与Word生成。golub_analysis_outputs中提供发现全表、候选名单、验证、模拟逐次结果、敏感性结果和图像。本文为二次分析，不编造伦理审批号、试验注册号、作者单位或患者同意信息。作者贡献和利益冲突须由实际署名者确认。')
h('References 参考文献')
refs=['Golub TR, et al. Molecular classification of cancer: class discovery and class prediction by gene expression monitoring. Science 1999;286:531–537. https://doi.org/10.1126/science.286.5439.531', 'Valk PJM, et al. Prognostically useful gene-expression profiles in acute myeloid leukemia. N Engl J Med 2004;350:1617–1628. https://doi.org/10.1056/NEJMoa040465','Benjamini Y, Hochberg Y. Controlling the false discovery rate: a practical and powerful approach to multiple testing. J R Stat Soc B 1995;57:289–300. https://doi.org/10.1111/j.2517-6161.1995.tb02031.x','Al-Lamee R, et al. ORBITA. Lancet 2018;391:31–40. https://doi.org/10.1016/S0140-6736(17)32714-9','CRASH-3 trial collaborators. Effects of tranexamic acid on death, disability, vascular occlusive events and other morbidities in patients with acute traumatic brain injury. Lancet 2019;394:1713–1723. https://doi.org/10.1016/S0140-6736(19)32233-0','RECOVERY Collaborative Group. Tocilizumab in patients admitted to hospital with COVID-19 (RECOVERY). Lancet 2021;397:1637–1645. https://doi.org/10.1016/S0140-6736(21)00676-0','Goodall RL, et al. Evaluation of two short standardised regimens for the treatment of rifampicin-resistant tuberculosis (STREAM stage 2). Lancet 2022;400:1858–1868. https://doi.org/10.1016/S0140-6736(22)02078-5']
for i,r in enumerate(refs,1):
 p(f'{i}. {r}')
 refpara=doc.paragraphs[-1];refpara.alignment=WD_ALIGN_PARAGRAPH.LEFT;refpara.paragraph_format.keep_together=True;refpara.paragraph_format.line_spacing=Pt(10.4);refpara.paragraph_format.space_after=Pt(4);refpara.paragraph_format.left_indent=Cm(.32);refpara.paragraph_format.first_line_indent=Cm(-.32)
 for run in refpara.runs:run.font.size=Pt(8.1)
columns(2)
doc.save('Golub白血病差异表达_完整论文_嵌入图表.docx');Path('Golub白血病差异表达_完整论文.md').write_text('\n'.join(md),encoding='utf-8')
css='body{max-width:1000px;margin:40px auto;font:16px/1.7 Georgia,"SimSun",serif;color:#202020;padding:0 30px}h1{font-size:30px;border-top:8px solid #183b48;padding-top:20px}h2{border-bottom:1px solid #bbb;margin-top:30px}h3{font-size:18px}table{border-collapse:collapse;width:100%;font:12px/1.5 Arial,"SimSun",sans-serif;margin:15px 0 25px}th{border-top:2px solid #234;background:#eef3f4}td,th{padding:7px 5px;border-bottom:1px solid #bbb;text-align:left;overflow-wrap:anywhere}figure{margin:25px 0}img{width:100%;height:auto}figcaption{font-size:13px;color:#444}@media print{body{margin:0;padding:0;font-size:10pt}figure,table{break-inside:avoid}h2,h3{break-after:avoid}@page{size:A4;margin:18mm}}'
css+='h1{border-top:2px solid #d71946}h2{color:#c20b36;border:0}table{margin:0;font:13px/1.5 Arial,"Microsoft YaHei",sans-serif}th{background:#f5e2de;border:0;border-bottom:1px solid #999}td{border:0;padding:6px 8px;white-space:pre-line}tr:nth-child(even){background:#fff}tr:nth-child(odd){background:#f5e2de}.table-panel{border:1px solid #ed8b9f;background:#f5e2de;margin:22px 0;padding:8px}.table-note{font:12px/1.6 Arial,"Microsoft YaHei",sans-serif;margin:8px 0}.table-caption{border-top:1px solid #999;margin:0;padding-top:5px;font:bold 13px/1.5 Arial,"Microsoft YaHei",sans-serif}figcaption{font-weight:bold;color:#222}'
Path('Golub白血病差异表达_完整论文_嵌入图表.html').write_text('<!doctype html><html lang="zh-CN"><meta charset="utf-8"><title>'+title+'</title><style>'+css+'</style><body><h1>'+title+'</h1>'+''.join(web)+'</body></html>',encoding='utf-8')
print('Manuscript generated; sensitivity:',sens[['mw_bonf','trim_bonf','loo_same_direction']].to_dict('list'))
