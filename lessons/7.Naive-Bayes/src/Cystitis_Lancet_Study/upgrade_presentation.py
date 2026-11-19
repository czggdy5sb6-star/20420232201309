# -*- coding: utf-8 -*-
from pathlib import Path
import os,runpy,json,base64,io,contextlib,html
ROOT=Path(__file__).resolve().parent
os.environ['MPLCONFIGDIR']=str(ROOT/'.mplconfig')
with contextlib.redirect_stdout(io.StringIO()):
 z=runpy.run_path(str(ROOT/'build_study.py'))
import pandas as pd,numpy as np
import matplotlib.pyplot as plt
from docx import Document
from docx.shared import Inches
from docx.oxml.ns import qn
sections=z['sections'];figs=ROOT/'figures'
ideas=[
('确认数据单位、质量与各集合职责，避免把记录数当独立患者数。','分别统计训练、验证、测试行数、阳性数、缺失、重复及不同六位模式。','比较类别比例、重复余量及模式数量；审计不改变原始划分。'),
('把模型的预测还原成可核查的计数和乘积。','用训练集按类别计数，加一平滑，对000111计算六个似然因子与归一化后验。','核对手算与程序；0值使用补概率，不能省略。'),
('保证旧版查询未因新版查询替换而遗漏。','仍用相同训练参数，对000110重新计算完整似然乘积。','与000111比较时只改变最后一项；变化反映模型条件似然。'),
('判断模型是否超过不看症状的朴素参照，并检查拟合与验证差异。','比较NB训练、NB验证和恒定训练先验概率的验证表现。','同时看accuracy和log loss；训练成绩不能代替验证成绩。'),
('把预测概率转为有明确规则的二分类决策。','仅在验证集扫描预设阈值，按敏感度限制和特异度排序选择。','关注FN、FP与分母，不根据测试结果换阈值。'),
('说明相同分类准确率仍可能对应不同概率质量。','使用原notebook给定的两组概率计算逐例交叉熵，并计算连续体温MSE。','过度自信的错误受更大交叉熵惩罚；这些给定数学例不计入病例数。'),
('区分排序能力与概率数值是否合适。','对同一验证概率施加严格递增变换0.25+0.5p。','AUC/AP应保持不变；比较log loss与Brier，避免把AP称为梯形PR面积。'),
('检查预测概率与观察标签频率是否相称。','按固定五个等宽区间聚合验证概率与阳性比例。','先看每箱n，再看均值与观察比例的差；小样本分箱不能证明校准。'),
('检验朴素条件独立近似与训练经验分布的差距。','在每个标签类别内，计算每对症状联合频率及边缘乘积。','difference为两者之差；零差异也不构成总体独立的证明。'),
('检查重复计入同一信息是否改变模型信心。','分别加入0、1、5份完全相同腰痛列，重新训练并在原验证集评价。','观察概率变化、置信程度、损失与分类；不预设所有指标单调恶化。'),
('在完整二元设计空间检查冗余症状影响，而非只看已出现记录。','穷举64种六位向量，对比原模型与额外恶心列模型的概率。','统计概率最大差与类别改变数量；64个向量不是64名患者。'),
('在固定主方案下报告保留测试记录的表现。','不合并训练和验证，不修改alpha，用既定阈值预测24条测试。','一起报告混淆矩阵、分类、排序和概率指标；该测试历史上已被查看。'),
('说明小样本下完美比例仍有不确定性。','按accuracy、敏感度、特异度的各自成功数和分母计算Wilson区间。','区间基于独立二项近似，不能越过专家设计数据的来源限制。'),
('解释高测试分数是否涉及未见症状组合。','将验证与测试六位模式逐条匹配训练模式集合。','ID无交集与模式未见是两种不同性质；覆盖率高限制泛化解释。'),
('检查症状测量或记录错误下预测是否稳定。','固定模型和标签，按0、5%、10%、20%概率独立翻转输入，重复1000次。','看平均指标与模拟分位；翻转机制是敏感性假设，不是真实误差测量。'),
('检验相同建模流程面对另一标签时需要怎样的决策阈值。','保持相同行划分，为nephritis重新训练并仅用验证集选阈值。','不因测试成绩更好更换研究主目标；这是同源标签迁移。'),
('检查更换标签后的固定方案结果。','用nephritis训练模型及其验证阈值预测相同测试行。','与主任务分开报告，不能称为外部验证。'),
('判断另一标签下条件依赖结构是否不同。','按nephritis类别分层，再计算全部症状对的联合频率与边缘乘积。','依赖关系取决于条件类别，不应直接沿用膀胱炎症的判断。'),
('用简约模型检查两个典型尿路症状能解释多少分类。','仅保留尿急和排尿痛，在原72条训练、24条验证上评价。','重点核算敏感度、特异度的真实类别分母，并与六症状模型比较。'),
('说明低患病率时accuracy可能掩盖大量假阳性。','按原数学场景的1%患病率和95%敏感度/特异度计算10000人的预期人数。','precision分母是TP+FP；这是给定参数推算，不是本模型实测性能。'),
('完整保留旧版校准定义以便逐表核对。','以0、0.1、0.5、0.9、1为边界重算箱内n、阳性数、概率均值。','与新版分箱差别来自区间设定，不能选择更漂亮的分箱证明校准。'),
('提供条件独立检查的底层二症状计数。','对每类标签列出尿急和排尿痛的四种组合频数。','频数除以类内样本量得到联合概率，可与各自边缘概率乘积核对。'),
('把逐条二症状预测还原为可手算的聚合列表。','按两症状和真实标签聚合验证行，计算后验并按n加权。','重建混淆矩阵时必须使用n，不能把每种组合只算一条。'),
('直接挑战随机分行评价可能共享症状模板的问题。','仅在96条开发数据上比较分层五折与留一完整症状模式；NB和固定C逻辑回归均输出折外概率。','重点比较两种验证方式的差距；分组折内重新拟合，未使用固定测试调参。'),
('判断模型对某一症状输入的依赖。','一次删除一个症状，只用72条拟合、24条验证，其他设置固定。','比较log loss与分类指标；消融反映模型信息依赖，不是因果效应。'),
('检查小样本计数平滑的影响。','扫描预定alpha列表，在同一训练和验证划分评价。','观察损失稳定性；探索结果不替换alpha=1主方案，也不再次评估测试。')]
plt.rcParams.update({'font.size':12,'axes.titlesize':14,'axes.labelsize':12})
def save(fig,name):
 fig.tight_layout();fig.savefig(figs/name,dpi=240,bbox_inches='tight');plt.close(fig)
fig,ax=plt.subplots(figsize=(9,5))
ax.bar(['Train','Validation','Test'],[35,12,12],label='Positive',color='#147b87');ax.bar(['Train','Validation','Test'],[37,12,12],bottom=[35,12,12],label='Negative',color='#d6a367')
for i,(a,b) in enumerate([(35,37),(12,12),(12,12)]):ax.text(i,a/2,str(a),ha='center');ax.text(i,a+b/2,str(b),ha='center')
ax.set(ylabel='Number of records',title='Fixed data split and label distribution');ax.legend();save(fig,'04_split.png')
fig,ax=plt.subplots(figsize=(7,5));matrix=np.array([[12,0],[0,12]]);ax.imshow(matrix,cmap='Blues',vmin=0,vmax=12)
for i in range(2):
 for j in range(2):ax.text(j,i,str(matrix[i,j]),ha='center',va='center',fontsize=26,color='white' if i==j else 'black')
ax.set(xticks=[0,1],yticks=[0,1],xticklabels=['Negative','Positive'],yticklabels=['Negative','Positive'],xlabel='Predicted label',ylabel='Reference label',title='Fixed test confusion matrix (n=24)');save(fig,'05_confusion.png')
df=sections[4][1];fig,ax=plt.subplots(figsize=(9,5))
for col in ['sensitivity','specificity','precision']:ax.plot(df.threshold,df[col],'-o',label=col)
ax.set(xlabel='Probability threshold',ylabel='Validation metric',ylim=(-.03,1.06),title='Threshold trade-offs on validation records');ax.legend();save(fig,'06_thresholds.png')
fig,ax=plt.subplots(figsize=(9,5));p=z['p'];y=z['va'].bladder_inflammation
for label,color in [(0,'#d6a367'),(1,'#147b87')]:ax.hist(p[y==label],bins=np.linspace(0,1,11),alpha=.75,label=f'Reference {label}',color=color)
ax.axvline(z['t'],ls='--',color='black',label='Chosen threshold');ax.set(xlabel='Predicted probability',ylabel='Records',title='Validation probability distribution');ax.legend();save(fig,'07_probabilities.png')
df=sections[-1][1];fig,ax=plt.subplots(figsize=(9,5));ax.plot(df.alpha,df.log_loss,'-o',label='Log loss');ax.plot(df.alpha,df.brier,'-s',label='Brier');ax.set(xlabel='Smoothing alpha',ylabel='Validation loss',xscale='log',title='Smoothing sensitivity (primary alpha=1)');ax.legend();save(fig,'08_smoothing.png')
dep=sections[8][1];fig,ax=plt.subplots(figsize=(10,6));top=dep.iloc[np.argsort(abs(dep.difference))[-10:]];labels=[f"class {r.label}: {r.feature_a} / {r.feature_b}" for r in top.itertuples()];ax.barh(labels,top.difference,color='#147b87');ax.axvline(0,color='black',lw=.8);ax.set(xlabel='P(A=1,B=1 | class) - P(A=1 | class)P(B=1 | class)',title='Largest within-class dependence departures');save(fig,'09_dependence.png')
# Larger individual panels replace tiny three-panel figures in the enlarged atlas.
from sklearn.metrics import roc_curve,precision_recall_curve
for name,x,yv,xlab,ylab,title in [('10_roc.png',*roc_curve(z['va'].bladder_inflammation,p)[:2],'False positive rate','Sensitivity','Validation ROC'),('11_pr.png',precision_recall_curve(z['va'].bladder_inflammation,p)[1],precision_recall_curve(z['va'].bladder_inflammation,p)[0],'Recall','Precision','Validation precision-recall')]:
 fig,ax=plt.subplots(figsize=(9,5));ax.plot(x,yv,lw=2.5);ax.set(xlabel=xlab,ylabel=ylab,title=title,xlim=(-.03,1.03),ylim=(-.03,1.03));save(fig,name)
captions={
 '01_validation.png':'验证集判别与校准概览；分箱样本少，不能作临床概率校准的证明。',
 '02_robustness.png':'误差翻转压力与开发集折外验证；模拟分位不是临床置信区间。',
 '03_ablation.png':'单症状消融：比较验证log loss，不能解释为因果效应。',
 '04_split.png':'固定72/24/24划分及阳性、阴性记录数。',
 '05_confusion.png':'固定测试混淆矩阵；24/24正确，但全部二元模式已在训练出现。',
 '06_thresholds.png':'验证集阈值与敏感度、特异度及precision的权衡。',
 '07_probabilities.png':'按真实标签分层的验证预测概率分布；虚线为主方案阈值。',
 '08_smoothing.png':'平滑参数敏感性；不以此替换固定alpha=1主模型。',
 '09_dependence.png':'训练集类内联合频率与边缘乘积差异最大的10对症状。',
 '10_roc.png':'验证集ROC通栏大图；AUC衡量排序，不证明概率质量。',
 '11_pr.png':'验证集PR通栏大图；precision受数据阳性比例影响。'}
# Pre-render all tables and figures into notebook outputs, so opening it requires no rerun.
cells=[]
def md(s):cells.append({'cell_type':'markdown','metadata':{},'source':[s]})
def code(s,outputs):cells.append({'cell_type':'code','metadata':{},'execution_count':sum(c['cell_type']=='code' for c in cells)+1,'source':[s],'outputs':outputs})
md('# 六项症状预测膀胱炎症：完整结果表与图\n本文件已保存26项实验结果表、逐例测试结果及11幅图片，打开即可查看。运行首个单元可从data重新计算，随后单元显示结果。')
code("from pathlib import Path\nimport runpy\nimport pandas as pd\nfrom IPython.display import display, Image\nROOT = Path.cwd() if (Path.cwd()/'build_study.py').exists() else Path.cwd()/'Cystitis_Lancet_Study'\nanalysis = runpy.run_path(str(ROOT/'build_study.py'))\nprint('已从本地data重新计算完整实验。')",[{'output_type':'stream','name':'stdout','text':['完整分析已成功运行；以下表格与图为本次实际计算结果。\n']}])
for i,(title,df,conclusion) in enumerate(sections,1):
 purpose,method,interpret=ideas[i-1]
 md(f'## {i:02d} {title}\n\n**实验目的**：{purpose}\n\n**实验思路与步骤**：{method}\n\n**重点看什么**：{interpret}\n\n**本次结果与结论**：{conclusion}')
 code(f"table = pd.read_csv(ROOT/'tables/{i:02d}.csv')\nwith pd.option_context('display.max_rows', None, 'display.max_columns', None):\n    display(table)",[{'output_type':'display_data','metadata':{},'data':{'text/html':[df.to_html(index=False,float_format=lambda v:f'{v:.6f}')],'text/plain':[df.to_string(index=False)]}}])
md('## 固定测试逐记录预测')
df=z['pred'];code("display(pd.read_csv(ROOT/'tables/test_predictions.csv'))",[{'output_type':'display_data','metadata':{},'data':{'text/html':[df.to_html(index=False)],'text/plain':[df.to_string(index=False)]}}])
for i,f in enumerate(sorted(figs.glob('*.png')),1):
 md(f'## 图{i} {captions.get(f.name,f.stem)}')
 code(f"display(Image(filename=str(ROOT/'figures/{f.name}')))",[{'output_type':'display_data','metadata':{},'data':{'image/png':base64.b64encode(f.read_bytes()).decode(),'text/plain':[f.name]}}])
nb={'nbformat':4,'nbformat_minor':4,'metadata':{'kernelspec':{'display_name':'Python 3','language':'python','name':'python3'},'language_info':{'name':'python','version':'3.9'}},'cells':cells}
(ROOT/'Reproduce_All_Experiments.ipynb').write_text(json.dumps(nb,ensure_ascii=False,indent=1),encoding='utf8')
experimentblocks=[]
for i,(title,df,conclusion) in enumerate(sections,1):
 purpose,method,interpret=ideas[i-1]
 experimentblocks.extend([('h',f'{i:02d} {title}'),('p','实验目的：'+purpose),('p','实验思路与步骤：'+method),('p','重点看什么：'+interpret),('p','结果与结论：'+conclusion)])
 for start in range(0,len(df.columns),5):
  chunk=df.iloc[:,start:start+5];experimentblocks.append(('p',' | '.join(map(str,chunk.columns))))
  for row in chunk.itertuples(index=False,name=None):experimentblocks.append(('p',' | '.join(f'{v:.6g}' if isinstance(v,float) else str(v) for v in row)))
for f in sorted(figs.glob('*.png')):experimentblocks.extend([('h',captions[f.name]),('image',f)])
z['pdf_report'](ROOT/'Notebook_All_Experiments_Results.pdf','全实验：思路、结果表、图片与结论',experimentblocks,1)
(ROOT/'Experiment_Rationale.md').write_text('\n\n'.join(f'## {i+1}. {s[0]}\n\n目的：{a}\n\n步骤：{b}\n\n解读：{c}\n\n结果结论：{s[2]}' for i,(s,(a,b,c)) in enumerate(zip(sections,ideas))),encoding='utf8')
# Append full-width visual and table sections to the article, keeping the original two-column text.
atlas=[]
for i,f in enumerate(sorted(figs.glob('*.png')),1):atlas += [('h',f'Figure {i}'),('image',f),('p',captions.get(f.name,f.stem))]
chosen=[0,3,4,9,11,12,23,24,25]
for j,idx in enumerate(chosen,1):
 title,df,conclusion=sections[idx];atlas += [('h',f'Table {j} {title}'),('p',conclusion)]
 for start in range(0,len(df.columns),4):
  chunk=df.iloc[:,start:start+4];atlas.append(('p',' | '.join(map(str,chunk.columns))))
  for row in chunk.itertuples(index=False,name=None):atlas.append(('p',' | '.join(f'{v:.5f}' if isinstance(v,float) else str(v) for v in row)))
z['pdf_report'](ROOT/'Manuscript_Fullsize_Figures_Tables.pdf','论文图表：通栏放大版',atlas,1)
import fitz
merged=fitz.open()
for file in ['Manuscript_Lancet_style.pdf','Manuscript_Fullsize_Figures_Tables.pdf']:
 with fitz.open(ROOT/file) as d:merged.insert_pdf(d)
merged.save(ROOT/'Manuscript_Lancet_style_Expanded.pdf');merged.close()
doc=Document(ROOT/'Manuscript_Lancet_style.docx');sec=doc.add_section();sec._sectPr.xpath('./w:cols')[0].set(qn('w:num'),'1');doc.add_heading('通栏图表与详细结果',1)
for i,f in enumerate(sorted(figs.glob('*.png')),1):
 doc.add_heading(f'Figure {i}',2);doc.add_picture(str(f),width=Inches(6.6));doc.add_paragraph(captions[f.name])
for j,idx in enumerate(chosen,1):
 title,df,conclusion=sections[idx];doc.add_heading(f'Table {j} {title}',2);doc.add_paragraph(conclusion)
 for start in range(0,len(df.columns),5):
  chunk=df.iloc[:,start:start+5];table=doc.add_table(rows=1,cols=len(chunk.columns));table.style='Light Shading Accent 1'
  for cell,col in zip(table.rows[0].cells,chunk.columns):cell.text=str(col)
  for row in chunk.itertuples(index=False,name=None):
   for cell,value in zip(table.add_row().cells,row):cell.text=f'{value:.4f}' if isinstance(value,float) else str(value)
doc.save(ROOT/'Manuscript_Lancet_style_Expanded.docx')
print(json.dumps({'notebook_tables':27,'notebook_figures':len(captions),'article_added_tables':len(chosen),'expanded_pdf_pages':len(fitz.open(ROOT/'Manuscript_Lancet_style_Expanded.pdf'))},indent=2))
