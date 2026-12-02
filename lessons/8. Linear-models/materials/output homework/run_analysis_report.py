import os
from pathlib import Path
ROOT=Path(__file__).resolve().parent.parent
OUT=ROOT/'output homework'; os.environ['MPLCONFIGDIR']=str(OUT/'.mplcache')
import json,hashlib,warnings,shutil
warnings.filterwarnings('ignore')
import numpy as np,pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from scipy.stats import skew
from sklearn.base import clone
from sklearn.compose import ColumnTransformer
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import StandardScaler,OneHotEncoder,SplineTransformer
from sklearn.impute import SimpleImputer
from sklearn.linear_model import LogisticRegression
from sklearn.discriminant_analysis import LinearDiscriminantAnalysis
from sklearn.naive_bayes import GaussianNB
from sklearn.dummy import DummyClassifier
from sklearn.model_selection import train_test_split,StratifiedKFold,RepeatedStratifiedKFold,cross_val_predict,cross_validate
from sklearn.metrics import *
from sklearn.calibration import calibration_curve
from docx import Document
from docx.shared import Inches,Pt
plt.rcParams['font.sans-serif']=['Microsoft YaHei'];plt.rcParams['axes.unicode_minus']=False
for f in ['figures','tables','planning完整展示']: (OUT/f).mkdir(exist_ok=True)
D=pd.read_csv(ROOT/'8. Linear-models/data/heart.csv'); features=['age','sex','cp','trestbps','chol','fbs','restecg','thalach','exang','oldpeak','slope','ca','thal']; num=['age','trestbps','chol','thalach','oldpeak'];cat=[c for c in features if c not in num];X=D[features];y=D.heart_disease_present
idev,itest=train_test_split(np.arange(len(D)),test_size=.2,stratify=y,random_state=2026);xd,xt=X.iloc[idev],X.iloc[itest];yd,yt=y.iloc[idev],y.iloc[itest]
cv=StratifiedKFold(5,shuffle=True,random_state=2026)
def pre(spline=False,clean=False):
 n=Pipeline([('impute',SimpleImputer(strategy='median',add_indicator=clean)),('scale',StandardScaler())]+([('spline',SplineTransformer(n_knots=3,degree=2))] if spline else []))
 c=Pipeline([('impute',SimpleImputer(strategy='most_frequent')),('onehot',OneHotEncoder(handle_unknown='ignore',sparse_output=False,drop='first'))])
 return ColumnTransformer([('num',n,num),('cat',c,cat)])
def pipe(m,**kw):return Pipeline([('pre',pre(**kw)),('model',m)])
models={'Logistic':pipe(LogisticRegression(C=1,max_iter=3000)),'LDA':pipe(LinearDiscriminantAnalysis()),'Gaussian NB':pipe(GaussianNB()),'Prevalence':pipe(DummyClassifier(strategy='prior'))}
def met(y,p,t=.5):
 tn,fp,fn,tp=confusion_matrix(y,np.asarray(p)>=t,labels=[0,1]).ravel()
 return dict(AUC=roc_auc_score(y,p),AP=average_precision_score(y,p),Brier=brier_score_loss(y,p),LogLoss=log_loss(y,p),Sensitivity=tp/(tp+fn),Specificity=tn/(tn+fp),Accuracy=(tp+tn)/len(y),TN=tn,FP=fp,FN=fn,TP=tp,Cost=5*fn+fp,Threshold=t)
def save(df,name):df.to_csv(OUT/'tables'/f'{name}.csv',index=False,encoding='utf-8-sig');return df
def fig(name):plt.tight_layout();plt.savefig(OUT/'figures'/f'{name}.png',dpi=180,bbox_inches='tight');plt.close()
audit=save(pd.DataFrame({'变量':D.columns,'缺失数':D.isna().sum().values,'缺失比例':D.isna().mean().values,'唯一值数':D.nunique().values}),'01_data_audit');save(D.groupby('site').agg(n=('site','size'),positive=('heart_disease_present','sum')).reset_index(),'02_centres')
plt.figure(figsize=(10,4));D[features].isna().mean().sort_values().plot.barh();plt.xlabel('缺失比例');fig('01_missingness')
rows=[];oof={};threshold={};fitted={};testp={};throws=[]
for name,m in models.items():
 print('CV',name,flush=True)
 scores=cross_validate(m,xd,yd,cv=RepeatedStratifiedKFold(n_splits=5,n_repeats=5,random_state=2026),scoring={'AUC':'roc_auc','AP':'average_precision','Brier':'neg_brier_score','LogLoss':'neg_log_loss'})
 for j in range(25):rows.append({'Model':name,'Fold':j+1,**{k:(-1 if k in ['Brier','LogLoss'] else 1)*scores['test_'+k][j] for k in ['AUC','AP','Brier','LogLoss']}})
 oof[name]=cross_val_predict(m,xd,yd,cv=cv,method='predict_proba')[:,1]
 for t in np.round(np.linspace(.05,.95,181),3):throws.append({'Model':name,**met(yd,oof[name],t)})
 sub=[r for r in throws if r['Model']==name];threshold[name]=min(sub,key=lambda r:(r['Cost'],r['Threshold']))['Threshold'] if name in ['Logistic','LDA'] else .5
 fitted[name]=clone(m).fit(xd,yd);testp[name]=fitted[name].predict_proba(xt)[:,1]
fold=save(pd.DataFrame(rows),'03_repeated_cv');save(fold.groupby('Model')[['AUC','AP','Brier','LogLoss']].agg(['mean','std']).reset_index(),'04_cv_summary');save(pd.DataFrame(throws),'05_threshold_grid');test=save(pd.DataFrame([{'Model':k,**met(yt,v,threshold[k])} for k,v in testp.items()]),'06_locked_test')
save(pd.DataFrame([{'Model':k,**met(yd,v)} for k,v in oof.items()]),'07_oof_default_threshold')
figu,ax=plt.subplots(1,2,figsize=(11,4))
for k in ['Logistic','LDA']:
 f,t,_=roc_curve(yt,testp[k]);ax[0].plot(f,t,label=k);a,b=calibration_curve(yt,testp[k],n_bins=5,strategy='quantile');ax[1].plot(b,a,'o-',label=k)
for a in ax:a.plot([0,1],[0,1],'k:');a.legend()
ax[0].set(xlabel='1−特异度',ylabel='灵敏度',title='锁定测试 ROC');ax[1].set(xlabel='预测概率',ylabel='观察阳性率',title='锁定测试校准');fig('02_test_roc_calibration')
figu,ax=plt.subplots(1,2,figsize=(10,4))
for a,k in zip(ax,['Logistic','LDA']):
 sub=pd.DataFrame(throws).query('Model==@k');a.plot(sub.Threshold,sub.Cost);a.axvline(threshold[k],ls='--');a.set(title=k,xlabel='开发集 OOF 阈值',ylabel='5×FN+FP')
fig('03_threshold_cost')
# LDA distribution and covariance audit: development only
im=SimpleImputer(strategy='median');z=StandardScaler().fit_transform(im.fit_transform(xd[num]));z0=z[yd.values==0];z1=z[yd.values==1];c0=np.cov(z0,rowvar=False);c1=np.cov(z1,rowvar=False);covdiff=np.linalg.norm(c0-c1)/np.linalg.norm(c0)
ass=save(pd.DataFrame({'Feature':num,'Skew0':skew(z0),'Skew1':skew(z1),'CovRelativeDifference':covdiff}),'08_lda_assumptions')
figu,ax=plt.subplots(1,3,figsize=(12,3.5))
for a,c,title in [(ax[0],c0,'阴性类协方差'),(ax[1],c1,'阳性类协方差')]:
 a.imshow(c,cmap='coolwarm');a.set_xticks(range(5),num,rotation=60);a.set_yticks(range(5),num);a.set_title(title)
for label in [0,1]:ax[2].hist(fitted['LDA'].transform(xd)[yd.values==label,0],bins=15,alpha=.5,label=str(label))
ax[2].legend();ax[2].set_title('开发集 LDA 判别投影');fig('04_lda_covariance_projection')
variants={**{'LR_C='+str(c):pipe(LogisticRegression(C=c,max_iter=3000)) for c in [.01,.1,1,10,100]},'LR_spline':pipe(LogisticRegression(C=1,max_iter=3000),spline=True),**{'LDA_shrink='+str(s):pipe(LinearDiscriminantAnalysis(solver='lsqr',shrinkage=s)) for s in ['auto',.1,.5,.9]}}
vr=[]
for k,m in variants.items():
 pp=cross_val_predict(m,xd,yd,cv=cv,method='predict_proba')[:,1];vr.append({'Model':k,**met(yd,pp)})
var=save(pd.DataFrame(vr),'09_model_specific_experiments')
# missing/sentinel sensitivity
sens=[]
for strategy in ['原始编码','零值转缺失+缺失指示','删除高缺失ca_thal']:
 a=xd.copy()
 if strategy.startswith('零值'):
  for col in ['trestbps','chol','thalach']:a.loc[a[col]==0,col]=np.nan
 if strategy.startswith('删除'):a[['ca','thal']]=0
 for k,m in models.items():
  if k not in ['LDA','Logistic']:continue
  mm=pipe(clone(m.named_steps['model']),clean=strategy.startswith('零值'));pp=cross_val_predict(mm,a,yd,cv=cv,method='predict_proba')[:,1];sens.append({'Strategy':strategy,'Model':k,**met(yd,pp)})
save(pd.DataFrame(sens),'10_missingness_sensitivity')
# leave one centre out on development only
site_rows=[]
for site in D.site.unique():
 va=D.iloc[idev].site.values==site
 for k in ['LDA','Logistic']:
  mm=clone(models[k]).fit(xd.iloc[~va],yd.iloc[~va]);pp=mm.predict_proba(xd.iloc[va])[:,1];site_rows.append({'Site':site,'Model':k,'N':int(va.sum()),**met(yd.iloc[va],pp)})
save(pd.DataFrame(site_rows),'11_leave_centre_out')
# training bootstrap: coefficients and prediction stability on fixed development probe, excluded from resampling
itr,ipr=train_test_split(np.arange(len(xd)),test_size=.25,stratify=yd,random_state=2027);rng=np.random.default_rng(2026);probs={k:[] for k in ['LDA','Logistic']};coefs=[]
for b in range(200):
 idx=rng.choice(itr,len(itr),replace=True)
 for k in probs:
  mm=clone(models[k]).fit(xd.iloc[idx],yd.iloc[idx]);probs[k].append(mm.predict_proba(xd.iloc[ipr])[:,1])
 # stable fixed schema names via alignment
 ss=pd.Series(mm.named_steps['model'].coef_[0],index=mm.named_steps['pre'].get_feature_names_out());coefs.append(ss)
 if b%50==0:print('bootstrap',b,flush=True)
st=[]
for k,v in probs.items():
 a=np.asarray(v);st.append({'Model':k,'MeanProbabilitySD':a.std(axis=0).mean(),'MedianProbabilitySD':np.median(a.std(axis=0)),'FlipRate':np.mean((a>=.5).any(axis=0)&(a<.5).any(axis=0)),'B':200,'ProbeN':len(ipr)})
coef=pd.DataFrame(coefs);coefout=save(pd.DataFrame({'Feature':coef.columns,'MedianBeta':coef.median(),'Low':coef.quantile(.025),'High':coef.quantile(.975),'OR':np.exp(coef.median()),'SignStability':np.maximum((coef>0).mean(),(coef<0).mean())}).reset_index(drop=True),'12_logistic_bootstrap_coefficients');save(pd.DataFrame(st),'13_prediction_stability')
plt.figure(figsize=(9,6));s=coefout.sort_values('MedianBeta');plt.errorbar(s.MedianBeta,np.arange(len(s)),xerr=[s.MedianBeta-s.Low,s.High-s.MedianBeta],fmt='o');plt.yticks(np.arange(len(s)),s.Feature,fontsize=8);plt.axvline(0,c='grey');plt.xlabel('训练重抽样系数中位数与95%百分位区间');fig('05_logistic_coefficients')
figu,ax=plt.subplots(1,2,figsize=(9,4));ax[0].bar([s['Model'] for s in st],[s['MeanProbabilitySD'] for s in st]);ax[0].set_title('固定探测集概率SD');ax[1].bar([s['Model'] for s in st],[s['FlipRate'] for s in st]);ax[1].set_title('重复拟合中曾翻转的病例比例');fig('06_training_stability')
# near duplicate stress using independent development OOF
stress=[]
xx=xd.copy();xx['age_duplicate']=xx.age+rng.normal(0,.25,len(xx))
for duplicate in [False,True]:
 for C in [1,1e6]:
  pp=ColumnTransformer([('n',Pipeline([('impute',SimpleImputer(strategy='median')),('scale',StandardScaler())]),num+(['age_duplicate'] if duplicate else [])),('c',Pipeline([('impute',SimpleImputer(strategy='most_frequent')),('oh',OneHotEncoder(handle_unknown='ignore',sparse_output=False,drop='first'))]),cat)])
  mm=Pipeline([('pre',pp),('model',LogisticRegression(C=C,max_iter=5000))]);p0=cross_val_predict(mm,xx,yd,cv=cv,method='predict_proba')[:,1];mm.fit(xx,yd);names=mm.named_steps['pre'].get_feature_names_out();bet=mm.named_steps['model'].coef_[0];stress.append({'Duplicate':duplicate,'C':C,'AgeBeta':bet[list(names).index('n__age')],'DuplicateBeta':bet[list(names).index('n__age_duplicate')] if duplicate else np.nan,**met(yd,p0)})
save(pd.DataFrame(stress),'14_collinearity_stress')
# paired stratified bootstrap conditional on fixed test fits
bt=[];idx0=np.flatnonzero(yt.values==0);idx1=np.flatnonzero(yt.values==1)
for b in range(1000):
 ii=np.r_[rng.choice(idx0,len(idx0),True),rng.choice(idx1,len(idx1),True)]
 ms={k:met(yt.iloc[ii],testp[k][ii],threshold[k]) for k in ['LDA','Logistic']}
 for metric in ['AUC','AP','Brier','Sensitivity','Specificity','Cost']:
  for k in ms:bt.append({'Model':k,'Metric':metric,'Value':ms[k][metric]})
  bt.append({'Model':'LDA−Logistic','Metric':metric,'Value':ms['LDA'][metric]-ms['Logistic'][metric]})
bt=pd.DataFrame(bt);ci=save(bt.groupby(['Model','Metric']).Value.agg(Low=lambda x:x.quantile(.025),Median='median',High=lambda x:x.quantile(.975)).reset_index(),'15_test_bootstrap_CI')
# figures for model variants and CV
figu,ax=plt.subplots(1,2,figsize=(12,4));fold.boxplot(column='AUC',by='Model',ax=ax[0]);ax[0].set_title('重复交叉验证 AUC');var.plot.barh(x='Model',y='Brier',ax=ax[1],legend=False);ax[1].set_title('专属实验开发集 OOF Brier');plt.suptitle('');fig('07_cv_and_extensions')
# reproduce compact notebook exact full one-hot preprocessing
original_pre=ColumnTransformer([('num',Pipeline([('impute',SimpleImputer(strategy='median')),('scale',StandardScaler())]),num),('cat',Pipeline([('impute',SimpleImputer(strategy='most_frequent')),('onehot',OneHotEncoder(handle_unknown='ignore',sparse_output=False))]),cat)])
orig=[]
for k in ['Logistic','LDA','Gaussian NB']:
 mm=Pipeline([('pre',original_pre),('model',clone(models[k].named_steps['model']))]);pp=cross_val_predict(mm,xd,yd,cv=cv,method='predict_proba')[:,1];orig.append({'Model':k,**met(yd,pp)})
save(pd.DataFrame(orig),'16_compact_notebook_exact_encoding')
# exhaustive archive of planning outputs; preserve provenance, never use as current data
planning=ROOT/'8. Linear-models/planning';manifest=[]
for f in sorted(planning.rglob('*')):
 if f.is_file() and f.suffix.lower() in ['.csv','.json','.png','.jpg','.md','.txt','.html','.pdf','.ipynb']:
  rel=f.relative_to(planning);dest=OUT/'planning完整展示'/rel;dest.parent.mkdir(parents=True,exist_ok=True);shutil.copy2(f,dest);manifest.append({'File':str(rel),'Bytes':f.stat().st_size,'SHA256':hashlib.sha256(f.read_bytes()).hexdigest()})
save(pd.DataFrame(manifest),'17_planning_manifest')
metadata={'data_file':'8. Linear-models/data/heart.csv','sha256':hashlib.sha256((ROOT/'8. Linear-models/data/heart.csv').read_bytes()).hexdigest(),'n':len(D),'seed':2026,'development_indices':idev.tolist(),'test_indices':itest.tolist(),'thresholds':threshold,'source_policy':'Only heart.csv used for new experiments. Planning files displayed as historical artifacts.'}
(OUT/'analysis_manifest.json').write_text(json.dumps(metadata,ensure_ascii=False,indent=2),encoding='utf8')
print('ANALYSIS DONE',test.to_string(index=False),flush=True)
# manuscript, all tables and all figures, plus all planning outputs
DOC=Document();section=DOC.sections[0];section.header.paragraphs[0].text='心脏病分类 · 线性判别分析与逻辑回归'
style=DOC.styles['Normal'];style.font.name='Microsoft YaHei';style.font.size=Pt(10)
DOC.add_heading('多中心心脏病数据中 LDA 与 Logistic Regression 的性能、适用条件与预测稳定性比较',0)
def para(t):DOC.add_paragraph(t)
def heading(t,l=1):DOC.add_heading(t,l)
def table(df,title):
 DOC.add_heading(title,3);df=df.copy();t=DOC.add_table(rows=1,cols=len(df.columns));t.style='Light Shading Accent 1'
 for c,n in zip(t.rows[0].cells,df.columns):c.text=str(n)
 for row in df.itertuples(index=False,name=None):
  for c,v in zip(t.add_row().cells,row):c.text=f'{v:.4f}' if isinstance(v,(float,np.floating)) else str(v)
def picture(f,caption):DOC.add_picture(str(f),width=Inches(6.2));para(caption)
heading('结构式摘要')
cvmean=fold.groupby('Model').AUC.mean();lda=test.set_index('Model').loc['LDA'];lr=test.set_index('Model').loc['Logistic']
para('背景：线性判别分析通过类条件分布生成后验概率，逻辑回归直接拟合条件概率。本研究比较两种路线在多中心、混合变量和不完整数据中的分类性能与估计稳定性。')
para('方法：使用指定data目录的heart.csv，纳入270条记录、13项输入，按结局分层划分216例开发集与54例测试集。以折内填补、标准化和分类编码构建Pipeline；开发集进行5折×5次重复交叉验证，另以5折OOF概率选择5×FN+FP最小的阈值。开展收缩LDA、正则化Logistic、样条、缺失处理、留一中心和200次训练bootstrap实验；测试指标采用1000次配对分层bootstrap。')
para(f'结果：开发集平均AUC：LDA {cvmean["LDA"]:.3f}，Logistic {cvmean["Logistic"]:.3f}。测试AUC分别为{lda.AUC:.3f}与{lr.AUC:.3f}，Brier分别为{lda.Brier:.3f}与{lr.Brier:.3f}；冻结阈值分别为{lda.Threshold:.3f}与{lr.Threshold:.3f}，加权错误代价分别为{lda.Cost:.0f}与{lr.Cost:.0f}。')
para('解释：模型选择按排序、概率质量、错误代价和训练扰动稳定性分别展开。生成式分布结构和判别式条件概率各自提供不同的分析工具，适用性由数据结构与决策目标共同确定。')
heading('引言');para('心脏病分类既要识别阳性记录，也要输出可用于阈值决策的概率。两种模型都能形成线性边界，但LDA估计类均值和共享协方差，Logistic通过交叉熵估计log-odds系数。研究按“研究问题—验证协议—性能结果—稳定性—差异解释”的路径组织，借鉴CTG高分模板对性能与训练扰动稳定性的分开呈现；采用四篇指定Lancet文献的结构式摘要、方法、结果、讨论、图表说明与文末研究边界布局。')
heading('方法');para('唯一实验输入为8. Linear-models/data/heart.csv。sample_id、record_id与site作为审计字段，num及heart_disease_present作为标签相关字段，均不进入预测器。record_id无重复。连续变量age、trestbps、chol、thalach、oldpeak采用训练折中位数填补和标准化，其余8项采用众数填补与参照编码。主分析Logistic使用L2惩罚C=1，LDA使用SVD；分类编码丢弃一个参照。另完整复现简版notebook的全水平one-hot，结果单独呈现。')
para('缺失审计列出所有字段。零值转缺失敏感性仅处理trestbps、chol、thalach中的0，保持主分析原始数据不变。删除高缺失变量实验将ca与thal设置为常量，等效去除其预测信息。留一中心实验仅在开发集内完成，依次以一个中心作为验证集。')
para('专属实验在同一开发集5折上比较Logistic的C=0.01、0.1、1、10、100及二次样条，与LDA自动收缩及0.1、0.5、0.9收缩。所有扩展实验均作为开发期敏感性证据，未按测试结果调参。阈值搜索0.05–0.95、步长0.005，同代价时选择较低阈值。理想校准概率在本代价下对应阈值1/6。AP以average_precision_score计算，不与梯形PR面积混写。')
para('预测稳定性将开发集再分为训练池与固定25%探测集，训练池进行200次逐记录重抽样，每次重新拟合预处理和模型；报告探测集逐例概率SD的均值、中位数与曾发生类别翻转的比例。Logistic系数按特征名称对齐，列出bootstrap百分位区间与符号一致率。近重复年龄实验比较C=1和近无惩罚C=10⁶。测试bootstrap固定已拟合模型，并在同一重抽样索引上计算模型差值。')
heading('结果：数据与notebook基础实验')
para(f'270条记录中阳性120例、阴性150例，来自4个中心。ca缺失181例、thal缺失151例、slope缺失103例，因而完整教学数据的旧数值不能替代当前分析。数据审计、重复验证、阈值、系数、假设、共线性、测试和区间实验均重新计算。')
for n in ['01_data_audit','02_centres','07_oof_default_threshold','16_compact_notebook_exact_encoding']:table(pd.read_csv(OUT/'tables'/f'{n}.csv'),n)
picture(OUT/'figures/01_missingness.png','图1 数据缺失比例。填补参数仅从各训练折估计。')
heading('结果：LDA独立分析');para(f'连续变量类内标准化协方差的相对Frobenius差异为{covdiff:.3f}。类内偏度、协方差热图和判别投影分别描述分布形态、相关结构和判别方向。共享协方差从高斯对数密度比较中消去二次项，得到w=Σ⁻¹(μ₁−μ₀)。收缩实验检查协方差估计对概率表现的影响。')
table(ass,'LDA 类内分布审计');table(var[var.Model.str.startswith('LDA')],'LDA 收缩专属实验');picture(OUT/'figures/04_lda_covariance_projection.png','图2 LDA类内协方差与开发集判别投影。投影图为训练数据描述。')
bestlda=var[var.Model.str.startswith('LDA')].sort_values('Brier').iloc[0];para(f'LDA专属实验中，最低OOF Brier方案为{bestlda.Model}，Brier={bestlda.Brier:.4f}，AUC={bestlda.AUC:.4f}。该实验展示共享协方差估计的正则化效应。')
heading('结果：Logistic Regression独立分析');para('模型设定log[p/(1−p)]=β₀+xᵀβ，最小化伯努利负对数似然并施加L2惩罚。OR=exp(β)对应其他入模变量固定时的odds比；数值变量系数按训练标准差解释。正则化路径、样条和近重复特征实验分别检查收缩、函数形式及共线性。')
table(var[var.Model.str.startswith('LR')],'Logistic正则化与样条专属实验');table(coefout,'Logistic系数与训练重抽样区间');table(pd.DataFrame(stress),'近重复年龄压力测试');picture(OUT/'figures/05_logistic_coefficients.png','图3 Logistic训练bootstrap系数及95%百分位区间。')
bestlr=var[var.Model.str.startswith('LR')].sort_values('Brier').iloc[0];para(f'Logistic专属实验中，最低OOF Brier方案为{bestlr.Model}，Brier={bestlr.Brier:.4f}，AUC={bestlr.AUC:.4f}。与线性C=1对照可判断增加函数灵活性或改变收缩强度的实际收益。')
heading('结果：两种方法的直接比较')
table(fold.groupby('Model')[['AUC','AP','Brier','LogLoss']].agg(['mean','std']).round(4).reset_index(),'重复验证均值与折间SD');picture(OUT/'figures/07_cv_and_extensions.png','图4 重复验证分布与扩展实验。折间SD用于描述验证波动。')
table(pd.DataFrame(sens),'缺失处理敏感性');table(pd.DataFrame(site_rows),'开发集留一中心验证');table(pd.DataFrame(st),'训练扰动预测稳定性');picture(OUT/'figures/06_training_stability.png','图5 相同训练池扰动下的概率波动与类别翻转。')
table(test,'冻结协议后的54例测试结果');table(ci,'测试指标及配对差值的95%百分位区间');picture(OUT/'figures/02_test_roc_calibration.png','图6 锁定测试ROC与五分位分箱校准。');picture(OUT/'figures/03_threshold_cost.png','图7 开发集OOF阈值—错误代价曲线。')
para(f'在冻结阈值下，LDA为FN={lda.FN:.0f}、FP={lda.FP:.0f}，Logistic为FN={lr.FN:.0f}、FP={lr.FP:.0f}。两者代价差（LDA−Logistic）为{lda.Cost-lr.Cost:.0f}。排序、概率误差与阈值错误分别由AUC/AP、Brier/log loss和FN/FP给出，不以准确率替代任务代价。')
heading('讨论：适用条件与各自优势')
para('LDA的优势在于显式利用类中心与类内协方差，提供可视化判别投影，并能通过协方差收缩控制估计波动。适用性分析应优先观察类内结构、编码后维度、收缩收益及中心变化。其二类后验同样是sigmoid形式，但评分方向由生成式分布参数导出。')
para('Logistic的优势在于直接拟合目标条件概率，便于引入正则化、非线性基函数和交互，并以明确尺度报告条件odds关联。适用性分析应优先观察函数形式、C路径、系数稳定性和校准。近重复特征实验将“系数如何分配”与“概率是否改变”分开检验。')
para('比较结论分四层：重复验证描述开发集排序与概率误差；模型专属实验判断结构修正的收益；训练bootstrap评价样本扰动稳定性；冻结测试评价既定行动规则。留一中心结果用于检查跨中心变化，缺失处理结果用于判断数据质量决策是否改变结论。表中每个结果对应一个问题，不将多个目标压缩为单一模型排名。')
heading('notebook实验覆盖与变更记录')
coverage=pd.DataFrame([('数据审计与分层切分','表01、02；图1'),('5折验证与基线','表07、16'),('5折×5次重复验证','表03、04；图4'),('LDA偏度与协方差','表08；图2'),('Logistic OR与bootstrap','表12；图3'),('近重复年龄共线性','表14'),('OOF阈值与代价','表05；图7'),('锁定测试与校准','表06；图6'),('1000次bootstrap区间','表15'),('迁移任务','以同数据留一中心、缺失处理及专属模型实验替代外部乳腺癌数据'),('课堂投票、CERB、Evidence Card','在讨论与文末核验中回答，不作为数值实验')],columns=['原任务','本报告对应输出']);table(coverage,'实验覆盖矩阵')
heading('附录A：完整新实验数值输出')
para('下列完整表包括25折逐折指标与181个候选阈值，供逐行核对；正文已给出汇总与结论。')
for n in ['03_repeated_cv','05_threshold_grid']:table(pd.read_csv(OUT/'tables'/f'{n}.csv'),n+' 完整输出')
heading('附录B：planning目录全部既有输出展示')
para('本附录按文件逐项呈现planning既有输出；这些文件是历史产物，不作为本次heart.csv重新实验的结果。原件完整复制到planning完整展示目录，哈希清单见表17。不同文件所用数据、编码与划分依其原文标识，与本报告的新计算分开阅读。')
for item in manifest:
 f=OUT/'planning完整展示'/item['File'];heading(item['File'],2)
 if f.suffix=='.csv':table(pd.read_csv(f), '完整表格')
 elif f.suffix.lower() in ['.png','.jpg']:picture(f,'planning原始图像完整展示。')
 elif f.suffix in ['.json','.md','.txt']:para(f.read_text(encoding='utf-8-sig'))
 elif f.suffix=='.ipynb':
  nn=json.loads(f.read_text(encoding='utf8'))
  for cell in nn['cells']:
   if cell['cell_type']=='markdown':para(''.join(cell.get('source',[])))
   for output in cell.get('outputs',[]):
    if 'text' in output:para(''.join(output['text']))
    if 'text/plain' in output.get('data',{}):para(''.join(output['data']['text/plain']))
heading('参考文献与说法核验')
for t in ['Al-Lamee R, et al. Percutaneous coronary intervention in stable angina (ORBITA). Lancet. 2018;391:31–40. 指定PDF：PIIS0140673617327149。','CRASH-3 trial collaborators. Effects of tranexamic acid in patients with acute traumatic brain injury. Lancet. 2019;394:1713–1723. 指定PDF：PIIS0140673619322330。','RECOVERY Collaborative Group. Tocilizumab in patients admitted to hospital with COVID-19. Lancet. 2021;397:1637–1645. 指定PDF：PIIS0140673621006760。','Goodall RL, et al. STREAM stage 2. Lancet. 2022;400:1858–1868. 指定PDF：PIIS0140673622020785。','黄诗妍. UCI CTG片段分类中集成学习方法的性能与预测稳定性比较. 课程高分作业模板。','本地课程notebook、data/heart.csv与planning目录原始产物，完整文件清单附于输出目录。']:para(t)
para('Evidence Card：命题“只有Logistic能输出概率”为错误。LDA通过πₖfₖ(x)/Σⱼπⱼfⱼ(x)得到后验，二类共享协方差时其log-odds为线性函数；本次LDA概率的Brier、log loss与校准图提供可复核的实验对应。')
heading('研究限制、免责声明与解释边界（集中列示）')
para('本研究是对指定课程文件的内部分析，不构成诊断或患者照护建议。270例、4个中心及54例测试集限制估计精度；site为中心标签，并非独立前瞻性验证。记录ID唯一不等于已证明患者独立。旧planning产物与当前数据不一致，附录仅展示历史结果，不混作新证据。')
para('缺失机制未经识别，众数/中位数填补及零值处理不是已证实的数据生成机制。类内协方差差与偏度是描述量，未作“接受/拒绝LDA”的正式检验；离散变量不满足连续高斯假设。开发OOF上的阈值搜索及扩展实验带有选择波动；重复CV折并不独立，其SD不是置信区间。')
para('训练bootstrap稳定性依赖固定训练池与探测集；系数区间来自正则化、重抽样与折内编码，不能解释为无偏参数的标准Wald区间。测试区间条件于已拟合模型和固定患病率的分层重抽样，不含全部训练不确定性。测试数据已在此前会话中被查看，本次“锁定”指代码协议不使用测试结果调参，不构成首次盲态独立测试。')
para('OR是条件关联，不是概率倍数或因果效应。AUC、阈值代价及单次数据优势不能证明普遍优越、跨人群推广或临床获益；临床代价5:1为课程设定。四篇临床试验仅参考写作组织，不将当前观察性模型比较描述为随机试验。')
DOC.save(OUT/'LDA与Logistic_完整实验比较报告.docx')
# HTML report using the same docx paragraph/table/image ordering; standalone embeds
import base64,html
from docx.oxml.ns import qn
parts=['<!doctype html><meta charset="utf-8"><title>LDA与Logistic完整报告</title><style>body{font-family:Microsoft YaHei,sans-serif;max-width:1150px;margin:40px auto;line-height:1.65;color:#203040}table{border-collapse:collapse;font-size:12px;display:block;overflow:auto;margin:20px 0}td,th{border:1px solid #ccd5df;padding:5px}img{max-width:100%}h1,h2,h3{color:#123c61}p{white-space:pre-wrap}</style>']
for el in DOC.element.body:
 if el.tag==qn('w:p'):
  text=''.join(el.itertext()) if False else ''.join(el.xpath('.//w:t/text()'))
  styles=el.xpath('./w:pPr/w:pStyle/@w:val');tag='h1' if styles and styles[0] in ['Title','Heading1'] else 'h2' if styles and styles[0]=='Heading2' else 'h3' if styles and styles[0]=='Heading3' else 'p'
  if text:parts.append(f'<{tag}>{html.escape(text)}</{tag}>')
  for blip in el.xpath('.//a:blip'):
   rid=blip.get(qn('r:embed'));part=DOC.part.related_parts[rid];parts.append('<img src="data:'+part.content_type+';base64,'+base64.b64encode(part.blob).decode()+'">')
 elif el.tag==qn('w:tbl'):
  parts.append('<table>')
  for row in el.xpath('./w:tr'):parts.append('<tr>'+''.join('<td>'+html.escape(''.join(c.xpath('.//w:t/text()')))+'</td>' for c in row.xpath('./w:tc'))+'</tr>')
  parts.append('</table>')
(OUT/'LDA与Logistic_完整实验比较报告.html').write_text('\n'.join(parts),encoding='utf8')
(OUT/'README_阅读说明.txt').write_text('主报告：DOCX可编辑版本与HTML独立图文版本，内容一致。\n正文包含所有实验摘要、图表与结论；附录A逐行展示大表，附录B完整展示planning输出。\n新实验唯一数据源为8. Linear-models/data/heart.csv。planning仅作历史档案。\n复现：在安装numpy pandas scipy scikit-learn matplotlib python-docx后运行 py -X utf8 "output homework/run_analysis_report.py"。\n表格均在tables，图片均在figures，历史原件在planning完整展示，分析划分与SHA256见analysis_manifest.json。',encoding='utf8')
print('REPORT COMPLETE',flush=True)
