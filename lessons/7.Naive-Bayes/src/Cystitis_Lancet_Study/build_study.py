# -*- coding: utf-8 -*-
from pathlib import Path
import sys,json,hashlib,itertools,shutil,platform
import os
os.environ.setdefault('MPLCONFIGDIR',str(Path(__file__).resolve().parent/'.mplconfig'))
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from sklearn.naive_bayes import BernoulliNB
from sklearn.linear_model import LogisticRegression
from sklearn.model_selection import StratifiedKFold,LeaveOneGroupOut,cross_val_predict
from sklearn.metrics import roc_curve,precision_recall_curve,auc,mean_squared_error
from docx import Document
from docx.shared import Inches,Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.lib.utils import ImageReader
from reportlab.platypus import Paragraph,Frame
from reportlab.lib.styles import ParagraphStyle
import fitz

OUT=Path(__file__).resolve().parent
BASE=OUT.parent/'7. Naive-Bayes'
sys.path.insert(0,str(BASE/'scripts'))
from lab_utils import *
for folder in ['tables','figures','code','completed_materials']: (OUT/folder).mkdir(exist_ok=True)
tr=pd.read_csv(BASE/'data/student/train.csv');va=pd.read_csv(BASE/'data/student/validation.csv')
te=pd.read_csv(BASE/'data/student/locked-test-features.csv').merge(pd.read_csv(BASE/'data/teacher/locked-test-labels.csv'),on='sample_id',validate='one_to_one')
allrows=pd.concat([tr,va,te],ignore_index=True); target='bladder_inflammation'
model=fit_model(tr);p=model.predict_proba(va[FEATURES])[:,1]
t=choose_threshold(threshold_table(va[target],p))
(OUT/'frozen_protocol.json').write_text(json.dumps(dict(features=FEATURES,target=target,alpha=1,threshold=t,refit=False,note='Retrospective reproduction; prior authors already inspected test results'),indent=2),encoding='utf8')
sections=[]
def add(title,frame,conclusion):
 frame=pd.DataFrame(frame);i=len(sections)+1;frame.to_csv(OUT/'tables'/f'{i:02d}.csv',index=False,encoding='utf-8-sig');sections.append((title,frame,conclusion))
add('A 数据来源与分割审计',[dict(split=n,n=len(d),positive=int(d[target].sum()),missing=int(d.isna().sum().sum()),patterns=len(d[FEATURES].drop_duplicates()),duplicates=int(d.drop(columns='sample_id').duplicated().sum())) for n,d in [('train',tr),('validation',va),('test',te)]],'120条专家设计记录不能解释为120名独立患者；不删除原有重复。输入为六个二元症状，体温按38℃二值化，ID和另一疾病标签均不入模。')
hand,w,post=hand_calculation(tr,[0,0,0,1,1,1]);add('A2 六项似然与后验手算',hand,f'查询000111的阳性后验为{post:.8f}，未归一化权重{w.tolist()}；0值症状仍以补概率参与乘积。')
h,w2,p2=hand_calculation(tr,[0,0,0,1,1,0]);add('旧版Q3 查询000110手算',h,f'阳性后验{p2:.8f}；两版查询不同，均独立复现。')
add('B 训练、验证、先验基线',[dict(name=n,**scores(d[target],pr)) for n,d,pr in [('NB_train',tr,model.predict_proba(tr[FEATURES])[:,1]),('NB_validation',va,p),('Prior_validation',va,np.full(len(va),tr[target].mean()))]],'概率模型优于只输出训练先验的基线；不能只凭准确率评价概率。')
add('B 阈值路径',threshold_table(va[target],p),f'只在验证集按敏感度≥0.90、特异度最大、距0.5最近、较小阈值优先的规则选出{t}；主模型不重训。')
toy=[]
for name,prob in [('A',[.8,.2,.4,.1]),('B',[.99,.01,.01,.01])]:
 y=np.array([1,0,1,0]);prob=np.array(prob)
 for i,z in enumerate(-(y*np.log(prob)+(1-y)*np.log(1-prob))):toy.append(dict(model=name,row=i+1,y=y[i],p=prob[i],loss=z))
add('旧版Q4 交叉熵与均方误差示例',toy,'这是原notebook给定的数学示例，未增加实验数据。两组accuracy均0.75；MSE=(1²+(-2)²)/2=2.5℃²，不能与分类交叉熵混为同一目标。')
add('旧版Q5 单调变换与排序',[dict(name=n,**scores(va[target],pr),pr_trapezoid=auc(*precision_recall_curve(va[target],pr)[1::-1])) for n,pr in [('original',p),('0.25+0.5p',.25+.5*p)]],'严格递增变换保持ROC-AUC和AP，改变log loss与Brier；原notebook非完美排序示例的AP=0.833333、梯形PR面积=0.791667，二者不应混称。')
add('C 校准分箱',reliability(va[target],p),'分箱样本量很少；Brier同时受校准与区分能力影响，不是纯校准误差。')
add('C 类内条件依赖',dependence(tr),'按类别比较联合频率与边缘乘积；有限样本中的相等不能证明总体独立。')
dups=[]
for copies in [0,1,5]:
 x=tr[FEATURES].copy();z=va[FEATURES].copy()
 for i in range(copies):x[f'copy{i}']=x.lumbar_pain;z[f'copy{i}']=z.lumbar_pain
 dm=BernoulliNB(alpha=1,binarize=None).fit(x,tr[target]);dp=dm.predict_proba(z)[:,1]
 dups.append(dict(copies=copies,**scores(va[target],dp),max_change=float(abs(dp-p).max()),confidence=float(np.maximum(dp,1-dp).mean())))
add('C 复制腰痛0、1、5份',dups,'复制没有提供新信息，却改变后验及概率损失；一次复制不必然使每项指标恶化。')
grid=np.array(list(itertools.product([0,1],repeat=6)));dup=BernoulliNB(alpha=1).fit(np.c_[tr[FEATURES],tr.nausea],tr[target]);gp=model.predict_proba(pd.DataFrame(grid,columns=FEATURES))[:,1];gdp=dup.predict_proba(np.c_[grid,grid[:,1]])[:,1]
add('旧版Q6 穷举64种向量并复制恶心',pd.DataFrame(np.c_[grid,gp,gdp],columns=FEATURES+['p','p_duplicate']),f'64种是设计空间，不是64名患者；类别变化{int(((gp>=.5)!=(gdp>=.5)).sum())}种，最大概率差{abs(gp-gdp).max():.6f}。')
tp=model.predict_proba(te[FEATURES])[:,1];testscore=scores(te[target],tp,t)
add('D 固定测试评价',[testscore],'这是已被材料作者查看过的固定教学测试，不是新盲测或外部验证。')
add('D Wilson 95%区间',[dict(metric=n,lower=wilson(k,total)[0],upper=wilson(k,total)[1],numerator=k,denominator=total) for n,k,total in [('accuracy',testscore['tn']+testscore['tp'],24),('sensitivity',testscore['tp'],12),('specificity',testscore['tn'],12)]],'区间仅演示独立二项抽样近似；专家设计记录及重复模式不支持对临床总体作同样推断。')
add('D 跨集合模式覆盖',[dict(split=n,n=len(d),seen=sum(tuple(x) in set(map(tuple,tr[FEATURES].to_numpy())) for x in d[FEATURES].to_numpy())) for n,d in [('validation',va),('test',te)]],'行ID隔离不等于新症状模式泛化。测试的全部二元模式均在训练出现。')
stressdf=stress(model,te,te[target],t);add('D 测量误差压力实验',stressdf,'独立翻转六项输入，1000次、seed42；5%与95%分位仅表示模拟机制下波动，不是临床置信区间。')
nm=fit_model(tr,'nephritis');nv=nm.predict_proba(va[FEATURES])[:,1];nt=choose_threshold(threshold_table(va.nephritis,nv))
add('E nephritis迁移阈值',threshold_table(va.nephritis,nv),f'同一行划分，验证选阈值{nt}，更换标签不等于外部验证。')
add('E nephritis固定测试',[scores(te.nephritis,nm.predict_proba(te[FEATURES])[:,1],nt)],'作为模型假设在另一标签上的检查，不与主任务混为同一结局。')
add('E nephritis类内依赖',dependence(tr,'nephritis'),'详细依赖审计补充迁移任务；不按测试成绩选择目标。')
two=BernoulliNB(alpha=1).fit(tr[FEATURES[3:5]],tr[target]);twop=two.predict_proba(va[FEATURES[3:5]])[:,1]
add('翻转课堂 二症状模型',[scores(va[target],twop)],'只取尿急与排尿痛，仍在72条上训练、24条上验证；敏感度与特异度分别按真实阳性、阴性分母计算。')
add('旧版Q6 低患病率数学情景',[dict(TP=95,FN=5,FP=495,TN=9405,precision=95/590,accuracy=.95,all_negative_accuracy=.99)],'1%患病率、95%敏感度与特异度为原教学假设，不是新增患者或实测外部性能；precision仅16.1%。')
# Additional analyses use development data only, preserving the fixed test.
oldcal=[]
for lo,hi in [(0,.1),(.1,.5),(.5,.9),(.9,1)]:
 mask=(p>=lo)&((p<hi) if hi<1 else (p<=hi))
 if mask.sum():oldcal.append(dict(lower=lo,upper=hi,n=int(mask.sum()),positive=int(va.loc[mask,target].sum()),mean_p=float(p[mask].mean()),observed_rate=float(va.loc[mask,target].mean())))
add('旧版Q5 原四区间校准表',oldcal,'保留旧版0/0.1/0.5/0.9/1分箱，与新版五个等宽区间分别报告。')
joint=[]
for label in [1,0]:
 for a,b in itertools.product([0,1],repeat=2):joint.append(dict(label=label,urine=a,pain=b,n=int(((tr[target]==label)&(tr.urine_pushing==a)&(tr.micturition_pain==b)).sum())))
add('旧版Q6 二症状联合计数',joint,'以类别内频数计算联合概率；与边缘概率乘积比较，而非直接假定独立。')
classroom=va.groupby(FEATURES[3:5]+[target]).size().reset_index(name='n');classroom['posterior']=two.predict_proba(classroom[FEATURES[3:5]])[:,1];classroom['prediction']=(classroom.posterior>=.5).astype(int)
add('翻转课堂 二症状聚合预测',classroom,'按n加权可重建逐条验证的混淆矩阵，不能将每个聚合行视为一名患者。')
dev=pd.concat([tr,va],ignore_index=True);X=dev[FEATURES];y=dev[target];groups=pd.factorize(list(map(tuple,X.to_numpy())))[0]
cvrows=[]
for name,est in [('BernoulliNB',BernoulliNB(alpha=1,binarize=None)),('LogisticRegression',LogisticRegression(C=1,max_iter=2000,random_state=42))]:
 for method,cv,g in [('row_stratified_5fold',StratifiedKFold(5,shuffle=True,random_state=42),None),('leave_profile_out',LeaveOneGroupOut(),groups)]:
  pr=cross_val_predict(est,X,y,groups=g,cv=cv,method='predict_proba')[:,1];cvrows.append(dict(model=name,validation=method,**scores(y,pr)))
add('新增1 按症状模式留组验证与模型对照',cvrows,'在96条开发记录上生成折外预测。留出整个六位模式比随机分行更接近未见组合的挑战；模式组很少，不代表外部临床验证。逻辑回归固定C=1，未搜参。')
ab=[]
for f in [None]+FEATURES:
 cols=[c for c in FEATURES if c!=f];m=BernoulliNB(alpha=1,binarize=None).fit(tr[cols],tr[target]);ab.append(dict(removed=f or 'none',**scores(va[target],m.predict_proba(va[cols])[:,1])))
add('新增2 单症状消融',ab,'仅训练/验证，逐一移除症状，比较概率损失与分类；这是模型依赖性，不是症状的因果效应。')
smooth=[]
for a in [.1,.5,1,2,5,10]:
 m=BernoulliNB(alpha=a,binarize=None).fit(tr[FEATURES],tr[target]);smooth.append(dict(alpha=a,**scores(va[target],m.predict_proba(va[FEATURES])[:,1])))
add('新增3 平滑敏感性',smooth,'只在开发集探索alpha；主文固定alpha=1结果不因探索而替换。')
pred=te[['sample_id',target]].copy();pred['probability']=tp;pred['prediction']=(tp>=t).astype(int);pred.to_csv(OUT/'tables/test_predictions.csv',index=False)
# Figures.
fig,ax=plt.subplots(1,3,figsize=(12,3.4));fpr,tpr,_=roc_curve(va[target],p);ax[0].plot(fpr,tpr);ax[0].plot([0,1],[0,1],'--',color='grey');ax[0].set(xlabel='False positive rate',ylabel='Sensitivity',title='Validation ROC')
prec,rec,_=precision_recall_curve(va[target],p);ax[1].plot(rec,prec);ax[1].set(xlabel='Recall',ylabel='Precision',title='Validation PR');rel=reliability(va[target],p).dropna();ax[2].scatter(rel.mean_probability,rel.observed_fraction,s=rel.n*8);ax[2].plot([0,1],[0,1],'--');ax[2].set(xlabel='Predicted probability',ylabel='Observed proportion',title='Calibration (size = n)');fig.tight_layout();fig.savefig(OUT/'figures/01_validation.png',dpi=220);plt.close(fig)
fig,ax=plt.subplots(1,2,figsize=(10,3.5));s=stressdf[stressdf.metric=='accuracy'];ax[0].errorbar(s.flip_rate,s['mean'],yerr=np.array([s['mean']-s.q05,s.q95-s['mean']]),marker='o');ax[0].set(xlabel='Independent bit-flip probability',ylabel='Accuracy',title='Measurement error stress');c=pd.DataFrame(cvrows);ax[1].barh(c.model+' / '+c.validation,c.accuracy,color=['#167987','#be7044']*2);ax[1].set(xlim=(0,1),xlabel='Out-of-fold accuracy');fig.tight_layout();fig.savefig(OUT/'figures/02_robustness.png',dpi=220);plt.close(fig)
fig,ax=plt.subplots(figsize=(7,3));a=pd.DataFrame(ab);ax.barh(a.removed,a.log_loss,color='#167987');ax.set(xlabel='Validation log loss',title='Leave-one-feature-out ablation');fig.tight_layout();fig.savefig(OUT/'figures/03_ablation.png',dpi=220);plt.close(fig)

pdfmetrics.registerFont(UnicodeCIDFont('STSong-Light'))
style=ParagraphStyle('body',fontName='STSong-Light',fontSize=9,leading=13,wordWrap='CJK')
def pdf_report(path,title,blocks,columns=1):
 c=canvas.Canvas(str(path),pagesize=(595,842));page=0
 def start():
  nonlocal page
  page+=1;c.setFillColorRGB(.05,.32,.38);c.rect(32,803,531,3,fill=1,stroke=0);c.setFont('STSong-Light',9);c.drawString(32,816,'Articles | Reproducible secondary analysis');c.setFillColorRGB(0,0,0);c.drawRightString(563,22,str(page));c.setFont('STSong-Light',8);c.drawString(32,22,'Cystitis | Local data only | 12 November 2026')
 start();col=0;ypos=785;width=(531-(columns-1)*19)/columns
 def advance():
  nonlocal col,ypos
  col+=1;ypos=785
  if col==columns:c.showPage();start();col=0
 for kind,text in [('h',title)]+blocks:
  if kind=='image':
   im=ImageReader(str(text));iw,ih=im.getSize();height=width*ih/iw
   if ypos-height<45:advance()
   c.drawImage(im,32+col*(width+19),ypos-height,width,height);ypos-=height+12;continue
  st=ParagraphStyle('s',parent=style,fontSize=13 if kind=='h' else 8.5,leading=17 if kind=='h' else 12)
  # Split paragraphs to keep very large tables and code legible.
  for line in str(text).split('\n'):
   import html
   para=Paragraph(html.escape(line or ' '),st);w,h=para.wrap(width,740)
   if ypos-h<45:advance()
   para.drawOn(c,32+col*(width+19),ypos-h);ypos-=h+4
 c.save()

testtext=f"固定测试24条：TN={testscore['tn']}、FP={testscore['fp']}、FN={testscore['fn']}、TP={testscore['tp']}；accuracy={testscore['accuracy']:.3f}，ROC-AUC={testscore['roc_auc']:.3f}，AP={testscore['average_precision']:.3f}，log loss={testscore['log_loss']:.5f}，Brier={testscore['brier']:.5f}。"
cvtext='；'.join(f"{r['model']} {r['validation']} accuracy={r['accuracy']:.3f}, log loss={r['log_loss']:.3f}" for r in cvrows)
blocks=[('h','六项症状预测膀胱炎症标签：专家设计病例的朴素贝叶斯模型、概率质量与泛化边界'),('p','作者：待填写。研究性质：公开教学数据的可复现二次分析；本稿按The Lancet Articles的结构与双栏版式组织，未投稿，非该刊发表文章。'),('h','Summary'),('p','Background 尿急、排尿痛与尿道灼痛可提示下尿路疾病，但高分预测是否反映可信临床能力仍取决于数据来源与验证设计。本研究评价六项症状预测专家给定膀胱炎症标签的表现及其适用边界。'),('p',f'Methods 仅使用项目data目录的Acute Inflammations数据，保留120条记录和固定72/24/24划分。体温≥38℃转为发热，与另外五症状组成Bernoulli输入。训练集加一平滑估计先验及似然；验证集按既定规则选阈值{t}；主模型不重训。复现两个notebook全部分析并在开发集增加按模式留组验证、逻辑回归对照、症状消融及平滑敏感性。'),('p','Findings '+testtext+' '+cvtext),('p','Interpretation 朴素贝叶斯适合作为下一轮离线方法比较的可解释基线。高固定测试分数主要支持已见模式中的专家标签重现，不支持真实患者诊断、因果解释或临床部署。'),('p','Funding 无外部资助信息；未声称存在资助。'),('h','Research in context'),('p','Evidence before this study 2026年11月12日通过网络检索EAU、NICE、UCI及预测模型报告规范；检索词包括cystitis symptoms diagnosis、Acute Inflammations及TRIPOD+AI。这是定向背景检索，非系统综述。EAU强调症状史、阴道症状排除及系统性感染征象；NICE明确单一症状或组合并非完全可靠。[1–3]'),('p','Added value of this study 同时检查判别、阈值、概率损失与症状组合覆盖，完整保留两版notebook的不同查询和冗余实验，并将原教学材料转化为研究假设、分析规程与局限性证据。'),('p','Implications of all available evidence 应保留离线基线，优先验证新组合、测量误差和独立临床样本；不把专家设计病例上的完美分类解释为临床效果。'),('h','Introduction'),('p','膀胱炎诊断需要把局部尿路症状放在具体临床背景中判断。EAU将发热、寒战、腰胁痛等系统表现与局限性膀胱炎区分，NICE强调其他病因与警示征象的排除。[1,2] 本数据没有性别、年龄、妊娠、阴道症状、尿培养或随访，因此研究对象是既有标签而非经培养确认的感染。'),('p','Acute Inflammations由专家设计潜在病例，用于专家系统测试。[3] 对这类小数据，模型既可能学习症状与标签的规则关系，也可能因训练测试共享少数模式而高估泛化。本研究将“能否拟合标签”与“是否值得信任”作为相连但不同的问题，重点评价信息压缩、条件独立与验证单位。'),('h','Methods'),('p','Study design and data 仅读取data/student的训练、验证、测试特征及data/teacher的测试标签，按sample_id一对一关联。三个集合ID无交集，保留重复记录；不从assets读取实验数据，不引入其他疾病数据。原始连续体温保留用于审计，但六输入模型只用其发热派生项。'),('p','Model and statistical analysis 对类别c，πc=nc/n，θjc=(njc+1)/(nc+2)，后验正比于πc乘以各项θjc^xj(1−θjc)^(1−xj)。这是计数型生成模型，不是以梯度优化交叉熵训练。阈值将后验映射为标签。评价accuracy、sensitivity、specificity、precision、F1、ROC-AUC、AP、log loss和Brier，明确各自分母与含义。'),('p','Validation and robustness 固定测试此前已被教材作者查看，本研究为回顾性复现，不宣称前瞻冻结或盲测。Wilson区间仅作二项近似演示。新增探索限于96条开发记录：五折分层验证及按六位症状模式留一组验证，固定C=1逻辑回归对照；单项消融及alpha敏感性不用于替换主模型。没有估计因果效应或开展多重症状显著性筛选。'),('p','Ethics and role of funding 使用本地公开专家设计数据，无新增受试者招募。未虚构伦理审批号、患者同意、试验注册或资助方。'),('h','Results'),('p','Data audit 120条中膀胱炎症标签阳性59、阴性61；训练阳性35/72，验证和测试各12/24。完整原始输入有99种组合，体温二值化后仅9种。测试24/24条的二元模式均在训练出现。重复不是自动泄漏的证明，却限制了可推论的独立信息量。'),('p','Model fitting and predictive performance 查询000111及旧版000110的后验均在全实验附录列出，手算与程序一致。主模型在验证集优于先验基线；阈值路径显示敏感度与特异度的取舍。'+testtext+' 当24/24分类正确时Wilson准确率下限约86.2%；12/12时敏感度或特异度下限约75.8%，而独立抽样假设仍未得到保证。'),('image',OUT/'figures/01_validation.png'),('p','Figure 1 验证集ROC、PR与可靠性图。气泡大小对应箱内记录数；校准图不是外部概率验证。'),('p','Probability and dependence 严格递增概率变换保留排序，改变概率损失。腰痛副本与恶心副本在不同实验中分别检查，均不代表新增信息。64种向量穷举为模型设计空间审计。原notebook交叉熵、MSE与低患病率示例只作数学论证，不计入120条样本。'),('p','Additional exploratory analyses '+cvtext+'。该比较直接检查随机分行与新模式预测是否产生不同结论。单项消融结果见Figure 3及附表，改变特征会改变模型结构，不能据此宣称症状有独立病因作用。'),('image',OUT/'figures/02_robustness.png'),('p','Figure 2 测量误差下准确率均值和5%–95%模拟分位，以及开发集折外验证。两种验证难度不同，均非外部患者队列。'),('image',OUT/'figures/03_ablation.png'),('p','Figure 3 留一症状消融的验证log loss；所有拟合仅使用原72条训练记录。'),('h','Discussion'),('p','本研究最明确的发现是：六症状模型能够重现既有专家标签，但固定测试表现与信任范围并不等价。二值化使99种原始组合压缩为9种，测试模式全部已见，因此测试主要考察已见组合的重复而非新组合。高AUC不能证明概率已校准，准确率也无法体现低患病率场景的阳性预测负担。'),('p','条件独立是建模近似，不是数据已证明的事实。复制症状会重复计入似然信息；其损害不必在一次复制时表现在accuracy上，却可以改变概率。保留NB作为可解释基线有助于对照更复杂模型；新增逻辑回归和留组验证提供方法线索，但没有给出部署授权。'),('p','局限包括样本小、专家生成、患者独立性未知、只有9种二元模式、同源开发与固定测试以及缺少临床参照标准。无法开展按年龄、性别或中心的公平性评价，不能估计治疗收益或患者预后。重复记录使经典区间可能过窄，模拟翻转概率也不等于真实测量误差率。新增探索属于事后分析，未进行独立外部确认。'),('p','下一步应优先收集明确人群、连续入组、独立参照标准的真实病例，预先规定样本量、模型、阈值和缺失值处理，再作时间或中心外部验证；同时检查未见症状组合、校准及临床净获益。本地结果支持继续离线比较与验证，不足以支持症状自动诊断。'),('h','Contributors / Declaration of interests / Data sharing'),('p','作者信息和利益冲突声明待实际作者核实填写；不虚构署名。全部本地分析代码、CSV数值、图和notebook复现记录随稿提供。数据来源为UCI Acute Inflammations，转换为发热二元项并保留原有行划分。[3]'),('h','References'),('p','1 European Association of Urology. EAU Guidelines on Urological Infections. https://uroweb.org/guidelines/urological-infections/chapter/the-guideline (accessed Nov 12, 2026).'),('p','2 NICE. Quality statement 1: Diagnosing urinary tract infections in women under 65. https://www.nice.org.uk/guidance/qs90/chapter/Quality-statement-1-Diagnosing-urinary-tract-infections-in-women-under-65 (accessed Nov 12, 2026).'),('p','3 Czerniak J. Acute Inflammations. UCI Machine Learning Repository. doi:10.24432/C5V59S.'),('p','4 Collins GS, et al. TRIPOD+AI statement: updated guidance for reporting clinical prediction models that use regression or machine learning methods. BMJ 2024;385:e078378. doi:10.1136/bmj-2023-078378.'),('p','版式参照：用户提供四篇The Lancet PDF，PIIS0140673617327149、PIIS0140673619322330、PIIS0140673621006760、PIIS0140673622020785。只借鉴结构与版式，不沿用其疾病试验设计或结果。')]
pdf_report(OUT/'Manuscript_Lancet_style.pdf','Articles',blocks,2)
doc=Document();sec=doc.sections[0];sec.header.paragraphs[0].text='Articles | Cystitis prediction | Secondary analysis';sec.page_width=Inches(8.27);sec.page_height=Inches(11.69);sec.left_margin=sec.right_margin=Inches(.65)
cols=sec._sectPr.xpath('./w:cols')[0];cols.set(qn('w:num'),'2');cols.set(qn('w:space'),'300')
doc.styles['Normal'].font.name='Times New Roman';doc.styles['Normal']._element.rPr.rFonts.set(qn('w:eastAsia'),'宋体');doc.styles['Normal'].font.size=Pt(9)
for kind,text in blocks:
 if kind=='image':doc.add_picture(str(text),width=Inches(3.25))
 elif kind=='h':doc.add_heading(text,2)
 else:doc.add_paragraph(text)
doc.save(OUT/'Manuscript_Lancet_style.docx')
(OUT/'Manuscript.md').write_text('\n\n'.join(('## '+str(x) if k=='h' else '![]('+str(x.relative_to(OUT))+')' if k=='image' else str(x)) for k,x in blocks),encoding='utf8')
resultblocks=[('p','覆盖两个正式notebook的全部实验，包括旧版数学示例和新版选做；数学例子与模拟不算新增临床数据。每表完整CSV位于tables，同名编号可复核；代码见build_study.py。')]
for i,(title,frame,conclusion) in enumerate(sections,1):
 resultblocks.append(('h',f'{i}. {title}'));resultblocks.append(('p',conclusion))
 for start in range(0,len(frame.columns),5):
  subset=frame.iloc[:,start:start+5];resultblocks.append(('p',' | '.join(subset.columns.astype(str))))
  for row in subset.itertuples(index=False,name=None):resultblocks.append(('p',' | '.join(f'{v:.6g}' if isinstance(v,(float,np.floating)) else str(v) for v in row)))
for f in sorted((OUT/'figures').glob('*.png')):resultblocks.append(('image',f))
pdf_report(OUT/'Notebook_All_Experiments_Results.pdf','Notebook 全实验结果与结论',resultblocks)
# Include original experiment code for line-by-line traceability; execution is adapted to data-only inputs above.
codeblocks=[];cells=[]
for folder in ['notebook','notebooks']:
 for source in (BASE/folder).glob('*.ipynb'):
  original=json.loads(source.read_text(encoding='utf8'))
  for i,cell in enumerate(original['cells']):
   if cell['cell_type']=='code':
    codeblocks.extend([('h',f'{folder}/{source.name} — cell {i}'),('p',''.join(cell['source']))])
pdf_report(OUT/'Notebook_Original_Code_Trace.pdf','原notebook逐单元代码追踪',codeblocks)
repro={'nbformat':4,'nbformat_minor':5,'metadata':{'kernelspec':{'display_name':'Python 3','language':'python','name':'python3'}},'cells':[{'cell_type':'markdown','metadata':{},'source':['# 完整研究复现\n仅使用相邻项目data，输出全部结果。原notebook逐单元代码见独立代码追踪PDF。']},{'cell_type':'code','execution_count':None,'metadata':{},'outputs':[],'source':["from pathlib import Path\nexec(compile(Path('build_study.py').read_text(encoding='utf8'), 'build_study.py', 'exec'), {'__file__': str(Path('build_study.py').resolve()), '__name__':'__main__'})"]}]}
(OUT/'Reproduce_All_Experiments.ipynb').write_text(json.dumps(repro,ensure_ascii=False,indent=2),encoding='utf8')
integration='''整合说明与材料完成记录\n本研究围绕“六项症状能否可信预测膀胱炎症标签”组织，采用Lancet的Summary、Research in context、Introduction、Methods、Results、Discussion与共享声明，不按工作单题号写正文。四篇参考PDF已读取首页与研究背景，借鉴结构、双栏、图题与数值陈述方式，不伪造期刊刊号或试验身份。\nEvidence pack：所有实验由data重算，附录提供完整数值及结论；证据链转化为数据审计、模型评价与稳健性结果。\nTeaching plan：二症状训练、分母计算、错误分析和低患病率讨论全部完成，转化为简约模型对照及讨论中的预测价值界限；未虚构课堂实施或学生成效。\nStudent worksheet：输入标签、划分职责、平滑手算、交叉熵/MSE、分类与排序、校准、依赖与最终判断均由分析结果填写；两版notebook不同查询和复制变量分别保留。\nDesign rationale：采用专家生成数据的可解释性优势，同时把重复模式、已查看测试及不能推论临床作为方法与讨论的关键限制。未把教学冻结模拟称为前瞻注册。\n新增实验：仅在96条开发记录上做留模式验证、固定逻辑回归对照、单项消融与平滑敏感性；不重新选择主测试阈值。\n最终判断：保留NB作为后续离线比较基线；先增加新模式与独立临床验证，不能据本数据自动诊断。\n材料完成版均为研究者填写的分析答案与整合说明，不宣称真实学生作答、教学试验或临床验证。'''
(OUT/'Integration_Explanation.txt').write_text(integration,encoding='utf8');pdf_report(OUT/'Integration_Explanation.pdf','整合思路与材料完成说明',[('p',integration)])
for source in BASE.glob('pbl*.docx'):
 d=Document(source);d.add_page_break();d.add_heading('研究者完成版：分析答案与整合',1)
 for line in integration.splitlines():d.add_paragraph(line)
 for title,frame,conclusion in sections:
  d.add_heading(title,2);d.add_paragraph(conclusion);d.add_paragraph(frame.to_string(index=False,float_format=lambda x:f'{x:.5f}'))
 d.save(OUT/'completed_materials'/source.name)
hashes={str(f.relative_to(BASE)):hashlib.sha256(f.read_bytes()).hexdigest() for f in (BASE/'data').rglob('*') if f.is_file()}
(OUT/'data_provenance.json').write_text(json.dumps(dict(files=hashes,python=platform.python_version(),only_data_inputs=True),indent=2),encoding='utf8')
shutil.copy2(BASE/'scripts/lab_utils.py',OUT/'code/lab_utils.py')
(OUT/'README.txt').write_text('交付导航\nManuscript_Lancet_style.pdf/docx：完整论文，双栏Lancet风格。\nNotebook_All_Experiments_Results.pdf：两版notebook全部实验结果，逐项数值及结论。\ncompleted_materials：四份保留原内容并附研究者完成答案的Word材料。\nIntegration_Explanation.pdf：整合说明。\ntables、figures：完整CSV与高清图。\nbuild_study.py：完整分析及生成代码。复现：在本文件夹运行 py build_study.py，须保持与7. Naive-Bayes的相邻目录关系。\n依赖：numpy pandas scikit-learn matplotlib python-docx pymupdf nbformat reportlab。\n本研究为既有教学测试的回顾性复现，不是独立临床验证。',encoding='utf8')
print(testtext);print(cvtext);print('Sections',len(sections));print('DONE')
