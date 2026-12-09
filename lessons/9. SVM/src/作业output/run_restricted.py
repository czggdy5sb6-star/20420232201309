from pathlib import Path
import runpy, os, sys, shutil, json
from zipfile import ZipFile
from io import BytesIO
import pandas as pd
import numpy as np
from sklearn.model_selection import train_test_split
from docx import Document
from docx.shared import Inches, Mm, Pt
from docx.oxml.ns import qn
o=Path(__file__).resolve().parent
src=o.parent/'9. SVM'
out=o/'限定数据结果'
out.mkdir(exist_ok=True)
os.environ['MPLCONFIGDIR']=str(out/'matplotlib-cache')
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
sys.path.insert(0,str(src/'scripts'))
import lab_utils as lab
from hashlib import sha256
archive=src/'data/raw/vertebral-column.zip'
with ZipFile(archive) as z:
    f=next(k for k in z.namelist() if k.endswith('column_2C.dat'))
    raw=pd.read_csv(BytesIO(z.read(f)),sep=r'\s+',header=None,usecols=[0,5,6])
raw.columns=lab.FEATURES+['class_code']
raw['sample_id']=[f'V{i:03}' for i in range(1,len(raw)+1)]
raw['abnormal']=raw.class_code.map({'NO':0,'AB':1})
assert raw.shape[0]==310 and not raw.isna().any().any()
splits={}
for k in ['train','validation','locked-test-features']:
    ids=pd.read_csv(src/f'data/student/{k}.csv').sample_id
    splits[k]=raw.set_index('sample_id').loc[ids].reset_index()
assert len(set.union(*(set(x.sample_id) for x in splits.values())))==310
assert dict(raw.class_code.value_counts())=={'AB':210,'NO':100}
for k,x in splits.items():
    x.to_csv(out/(k+'.csv'),index=False)
train,val,test=splits.values()
geo=lab.geometry_experiment(train)
grid,models=lab.parameter_experiment(train,val)
scale,changes=lab.scaling_experiment(train,val)
configs=lab.select_validation_configs(grid)
poly=grid[grid.kernel=='poly'].sort_values(['val_balanced_accuracy','C','gamma']).iloc[-1]
compare=dict(configs,poly=('poly',float(poly.C),float(poly.gamma)))
def evaluate(key,frame):
    return lab.metrics(frame.abnormal,models[key].decision_function(frame[lab.FEATURES]))
validation={k:evaluate(v,val) for k,v in compare.items()}
eligible=[k for k,m in validation.items() if m['balanced_accuracy']>=.75 and min(m['sensitivity'],m['specificity'])>=.65]
choose=max(eligible,key=lambda k:validation[k]['balanced_accuracy']) if eligible else None
held={k:evaluate(v,test) for k,v in compare.items()}
noise={k:lab.noise_experiment(models[v],train,val) for k,v in configs.items()}
rng=np.random.default_rng(91)
errors=rng.normal(size=(200,len(test)))
stress=[]
for k,v in compare.items():
    model=models[v]
    X=test[lab.FEATURES]
    base=model.predict(X)
    for level in [0,.1,.2]:
        bs=[]; flips=[]
        for eps in errors:
            xx=X.copy()
            xx[lab.FEATURES[1]]+=level*train[lab.FEATURES[1]].std(ddof=0)*eps
            pred=model.predict(xx)
            bs.append(np.mean([np.mean(pred[test.abnormal==c]==c) for c in [0,1]]))
            flips.append(np.mean(pred!=base))
        stress.append((k,level,np.mean(bs),np.std(bs),np.mean(flips)))
stress=pd.DataFrame(stress,columns=['kernel','noise','BA','SD','flip'])
audit=raw[lab.FEATURES].agg(['count','min','max']).T
audit['missing']=raw[lab.FEATURES].isna().sum()
audit['train SD']=train[lab.FEATURES].std(ddof=0)
tables={'data-audit':audit.reset_index(),'candidates':geo['candidates'],'geometry-points':geo['table'],'deletion':geo['changes'],'contradiction':geo['contradiction'],'parameters':grid,'scaling':scale,'validation':pd.DataFrame(validation).T.reset_index(),'test':pd.DataFrame(held).T.reset_index(),'stress':stress}
tables.update({'noise-'+k:v for k,v in noise.items()})
for k,t in tables.items():
    t.to_csv(out/(k+'.csv'),index=False)
(out/'provenance.json').write_text(json.dumps({'archive_sha256':sha256(archive.read_bytes()).hexdigest(),'split_seed':9,'split_source':'data/student teaching manifests','features':lab.FEATURES,'configurations':compare,'selected':choose,'score_delta':changes},indent=2),encoding='utf8')
def save(fig,name):
    fig.savefig(out/(name+'.png'),dpi=165,bbox_inches='tight')
    plt.close(fig)
fig,ax=plt.subplots(figsize=(7,3),layout='constrained')
for c,g in train.groupby('abnormal'):
    ax.scatter(g[lab.FEATURES[0]],g[lab.FEATURES[1]],s=15,alpha=.7,label=['NO','AB'][c])
ax.set(xlabel='Pelvic incidence (source scale)',ylabel='Spondylolisthesis (source scale)')
ax.legend()
save(fig,'training')
save(lab.draw_boundary(geo['model'],train,'Separable training subset',True,geo['scaler'],geo['subset']),'geometry')
for k,c,g in [('linear',1,.1),('poly',1,.1),('rbf',1,.01),('rbf',1,.1),('rbf',1,1),('rbf',1,10),('rbf',100,10)]:
    name=f'{k}-{c}-{g}'
    save(lab.draw_boundary(models[k,c,g],train,name),name)
lin=grid[grid.kernel=='linear']
fig,axs=plt.subplots(1,3,figsize=(10,3),layout='constrained')
for ax,key in zip(axs,['linear_width','mean_hinge','n_sv']):
    ax.semilogx(lin.C,lin[key],'o-',color='#087c77')
    ax.set(xlabel='C',ylabel=key)
save(fig,'c-path')
r=grid[grid.kernel=='rbf'].pivot(index='gamma',columns='C',values='val_balanced_accuracy')
fig,ax=plt.subplots(figsize=(6,3),layout='constrained')
im=ax.imshow(r,cmap='Blues',vmin=.5,vmax=.85)
ax.set(xticks=range(len(r.columns)),xticklabels=r.columns,yticks=range(len(r.index)),yticklabels=r.index,xlabel='C',ylabel='gamma')
for (i,j),v in np.ndenumerate(r.to_numpy()):
    ax.text(j,i,f'{v:.3f}',ha='center',va='center',color='white' if v>.74 else 'black')
fig.colorbar(im,ax=ax,label='Validation balanced accuracy')
save(fig,'rbf-grid')
fig,axs=plt.subplots(1,3,figsize=(8,2.7),layout='constrained')
for ax,(k,m) in zip(axs,held.items()):
    x=np.array([m['TN'],m['FP'],m['FN'],m['TP']]).reshape(2,2)
    ax.imshow(x,cmap='Blues',vmin=0,vmax=42)
    for (i,j),v in np.ndenumerate(x):
        ax.text(j,i,str(v),ha='center',va='center',color='white' if v>22 else 'black')
    ax.set(xticks=[0,1],xticklabels=['NO','AB'],yticks=[0,1],yticklabels=['NO','AB'],xlabel='Predicted',title=k)
axs[0].set_ylabel('Observed')
save(fig,'confusion')
for name,series in [('validation-noise',[(k,v.noise_sd_fraction,v.mean_balanced_accuracy,v.mean_flip_rate) for k,v in noise.items()]),('test-noise',[(k,v.noise,v.BA,v.flip) for k,v in stress.groupby('kernel')])]:
    fig,axs=plt.subplots(1,2,figsize=(7,3),layout='constrained')
    for k,x,b,f in series:
        axs[0].plot(x,b,'o-',label=k)
        axs[1].plot(x,f,'o-',label=k)
    for ax,y in zip(axs,['Mean balanced accuracy','Mean flip rate']):
        ax.set(xlabel='Noise SD / training SD',ylabel=y)
        ax.legend()
    save(fig,name)
from PIL import Image,ImageOps
def montage(names,dest):
    canvas=Image.new('RGB',(1400,850),'white')
    for i,k in enumerate(names):
        with Image.open(out/(k+'.png')) as im:
            thumb=ImageOps.contain(im.convert('RGB'),(695,420))
            canvas.paste(thumb,((i%2)*700+(700-thumb.width)//2,(i//2)*425))
    canvas.save(out/(dest+'.png'))
montage(['linear-1-0.1','poly-1-0.1','rbf-1-0.1','rbf-100-10'],'kernels')
montage(['rbf-1-0.01','rbf-1-0.1','rbf-1-1','rbf-1-10'],'gamma')
d=Document()
sec=d.sections[0]
sec.page_width=Mm(210);sec.page_height=Mm(297)
sec.left_margin=sec.right_margin=Mm(22)
for k in ['Normal','Title','Heading 1','Heading 2','Caption']:
    st=d.styles[k]
    st.font.name='Microsoft YaHei'
    st.element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'),'Microsoft YaHei')
d.styles['Normal'].font.size=Pt(10.5)
def h(x): d.add_heading(x,1)
def p(x): d.add_paragraph(x)
def f(n,cap,w=5.8):
    d.add_picture(str(out/(n+'.png')),width=Inches(w))
    d.add_paragraph(cap,'Caption')
def t(frame,cols=None,heads=None):
    if cols:frame=frame[cols]
    tb=d.add_table(rows=1,cols=len(frame.columns));tb.style='Light Shading Accent 1'
    for c,x in zip(tb.rows[0].cells,heads or frame.columns):c.text=str(x)
    for row in frame.itertuples(index=False,name=None):
        for c,x in zip(tb.add_row().cells,row):
            c.text=f'{x:.4g}' if isinstance(x,float) else str(x)
d.add_heading('支持向量机在 UCI 脊柱生物力学数据上的两特征实验',0)
h('摘要')
p('背景　支持向量机把间隔与分类违例纳入同一学习目标。本研究考察如何用两项脊柱生物力学测量区分既有的正常与异常标签。')
p('方法　从 UCI 原始二分类文件提取骨盆入射角和滑脱程度。采用 seed 9 的课程固定划分，186 条训练、62 条验证、62 条保留测试。执行几何与删点、合页损失、核与参数、尺度、冻结测试和输入扰动对照。')
p('结果　八点几何实验中，删除指定支持向量使最大得分差达到 0.4275，删除指定非支持向量时为 0。线性与 RBF 冻结设置的测试平衡准确率为 83.2% 和 84.4%。第一特征乘 100 后，训练内标准化将最大得分差从 1.538 降至 1.78×10⁻¹⁴。')
p('解读　间隔、输入尺度和核参数均影响模型在固定数据上的分类行为。各项对照量化了影响发生的条件。')
p('资助　未报告专项资助。')
h('研究背景与证据')
p('已有证据　Cortes 和 Vapnik 提出的支持向量网络通过间隔和违例控制分类决策。¹ UCI 发布了脊柱测量和分类标签。² Neto 和 Barreto 比较了集成分类器。³ da Rocha Neto 等研究了带拒判选项的脊柱记录分类。⁴ 文献背景依据原始方法、官方数据说明和 Crossref 核对的原始研究。')
p('本研究的新增证据　同一固定划分把几何、尺度、内部留出表现和逐记录翻转联系起来。')
p('证据含义　评价覆盖两类召回、参数筛选过程和输入扰动响应。')
h('引言')
p('UCI 原档中的 AB 合并椎间盘突出与脊椎滑脱，NO 表示正常。² 本研究以两项预先指定测量实现二维决策边界，并比较线性、二次多项式和径向基函数（RBF）核。')
h('方法')
p('分析脚本直接读取 UCI 压缩档中的 column_2C.dat，仅解析两列特征和标签。按课程固定 ID 选择训练、验证、测试记录，NO/AB 分别为 60/126、20/42、20/42。拟合与标准化使用训练记录，验证平衡准确率为两类召回的算术平均。相同验证分数时优先取较小 C 和 gamma。SVC 使用 scikit-learn。⁵')
p('两项数据审计和八点候选边界对应 Notebook A–B 与 Packet A。固定 scaler 的删点、同坐标反标签和 C 路径对应 Notebook C–D 与 Packet B。核、gamma、单位变化与冻结方案对应 Notebook E–F 与 Packet C；留出评价、双输入验证扰动及单输入测试扰动对应 Notebook F–G 与 Packet D。Packet 的几何与核对照统一使用 UCI 的八点子集或完整训练集。单输入测试扰动改为滑脱程度。')
h('结果')
d.add_heading('数据与候选边界',2)
t(tables['data-audit'])
f('training','图1　186 条完整训练记录，无显示裁剪。后续局部边界图报告范围外点数，拟合使用规定训练数据。')
p('两项特征均无缺失。训练散点的低滑脱值区域两类重叠。八点取自训练集中滑脱程度低于 5 的 NO 和高于 30 的 AB，各按 ID 取前四条。')
f('geometry','图2　八点几何对照。标准化空间实线为 f=0，虚线为 f=±1。',4.7)
t(geo['candidates'])
p('候选线 b 偏移 −0.6、0、+0.6，均零误分。最短带符号距离分别为 0.383、0.957、0.383。V061 的 f≈1，几何距离 |f|/‖w‖≈0.957。把 w、b 同乘 3，得分变为三倍，距离保持一致。C=10000 时参考带总宽约 1.914。')
d.add_heading('支持向量、合页损失与 C',2)
t(geo['changes'])
t(geo['contradiction'])
p('八点模型的支持向量是 V217、V061。保持 scaler 固定时，删去 V072 的最大分数变化为零，删去 V061 为 0.4275。同坐标反标签构造要求 f≥1 和 f≤−1 同时成立，软间隔允许约束违例。y·f 为 −0.5、0.4、1、1.8 时，合页损失为 1.5、0.6、0、0。0.4 分对且仍有损失。')
f('c-path','图3　完整训练集上线性参考带宽、平均合页损失和支持向量数随 C 的变化。')
t(lin,['C','linear_width','mean_hinge','train_errors','n_sv','val_balanced_accuracy'],['C','带宽','平均损失','训练错','SV','验证 BA'])
p('线性目标为 ½‖w‖²+CΣmax(0,1−yᵢfᵢ)。增大 C 提高违例代价。本次带宽由 12.414 收缩到 0.489，训练平均损失由 0.631 降至 0.399，验证 BA 在 C=1 时最高。')
d.add_heading('核、gamma 与尺度',2)
f('kernels','图4　线性、二次多项式、温和 RBF 与高 C、高 gamma RBF 边界，均基于同一训练集。')
f('gamma','图5　固定 C=1，gamma 依次为 0.01、0.1、1 和 10。')
f('rbf-grid','图6　RBF 验证平衡准确率。')
p('二维二次核的内积恒等式为 (x·z)²=φ(x)·φ(z)，其中 φ(x)=(x₁², √2x₁x₂, x₂²)。实际多项式核另有 gamma 和常数项。RBF 相似度为 exp(−gamma·d²)。距离 1 和 2 时，gamma=0.1 对应 0.905、0.670；gamma=1 对应 0.368、0.018。固定 gamma=10 时，C 从 10 增到 100，训练 BA 由 0.870 升至 0.910，验证 BA 由 0.805 降至 0.669。')
t(scale,['scaled','unit','val_balanced_accuracy'],['训练标准化','单位设置','验证 BA'])
p(f'第一特征乘 100 后，其欧氏距离平方分量乘 10000。未标准化时验证分数最大绝对差为 {changes["False"]:.4f}，训练内标准化后为 {changes["True"]:.3g}。')
d.add_heading('冻结方案、留出表现与扰动',2)
for label,vals in [('验证',validation),('测试',held)]:
    p(label)
    t(pd.DataFrame(vals).T.reset_index(),['index','TN','FP','FN','TP','balanced_accuracy','sensitivity','specificity','roc_auc'],['核','TN','FP','FN','TP','BA','AB召回','NO召回','AUC'])
p(f'多数类基线为 42/62 的准确率和 0.500 的 BA。课堂方案以验证 BA≥0.75 且两类召回各≥0.65 为预设门槛，选定配置为 {choose or "暂缓"}。线性冻结 C=1，RBF 冻结 C=10、gamma=10。二次核是事先指定的代表对照。')
f('confusion','图7　62 条保留记录的混淆矩阵。行表示实际类别，列表示预测。')
f('validation-noise','图8　验证集双输入扰动。标准差为各输入训练 SD 的 0%、5%、10%、20%，非零强度各重复 100 次。')
f('test-noise','图9　测试集滑脱程度单输入扰动。标准差为训练 SD 的 0%、10%、20%，各重复 200 次。')
p('双输入噪声达到训练 SD 的 20% 时，线性与 RBF 的平均翻转率约为 12.1%、22.0%。单输入测试结果见图9和 stress.csv。平衡准确率衡量标签识别，翻转率衡量相对无扰动预测的变化。')
h('讨论')
p('最大间隔原则依据最近样本的归一化距离区分多个零误分候选。支持向量移除改变了当前解，软间隔使重叠和矛盾标签可纳入同一个目标。RBF 的 gamma 控制相似度衰减，C 调节违例惩罚，这两个参数共同改变验证表现。')
p('既有研究讨论集成和拒判。³⁻⁴ 本研究提供固定阈值下的受控几何和参数对照。规模对照采用同一两变量设定：310 条记录的完整 float64 核矩阵约 0.77 MB，10 万条记录约 80 GB；这是按 8n² 字节计算的矩阵容量。')
h('声明与数据共享')
p('公开数据署名 Guilherme Barreto 和 Ajalmar Neto，CC BY 4.0。限定数据结果目录保存逐行划分、审计、表格、图和原档哈希。运行脚本从原项目目录读取原始压缩档与固定教学 ID。原队列伦理和作者利益冲突信息未提供。')
h('参考文献')
for x in ['1 Cortes C, Vapnik V. Support-vector networks. Mach Learn 1995; 20: 273–97. https://doi.org/10.1007/BF00994018','2 Barreto G, Neto A. Vertebral Column. UCI Machine Learning Repository. https://doi.org/10.24432/C5K89B. https://archive.ics.uci.edu/dataset/212/vertebral+column','3 Neto ARR, Barreto GA. On the application of ensembles of classifiers to the diagnosis of pathologies of the vertebral column: a comparative analysis. IEEE Lat Am Trans 2009. https://doi.org/10.1109/TLA.2009.5349049','4 da Rocha Neto AR, Sousa R, Barreto GA, Cardoso JS. Diagnostic of pathology on the vertebral column with embedded reject option. 2011. https://doi.org/10.1007/978-3-642-21257-4_73','5 scikit-learn developers. Support vector machines and SVC. https://scikit-learn.org/stable/modules/svm.html. https://scikit-learn.org/stable/modules/generated/sklearn.svm.SVC.html']:
    p(x)
h('文末说明与局限')
p('八点是按预设规则挑出的可分子集。反标签和噪声均为基于原记录的受控干预，独立于正式训练与留出评价。来源未提供患者标识、逐字段完整单位或实测误差分布。课程此前已查看同源留出结果。本实验无法确认临床效用、外部泛化或概率校准。')
p('报告采用《The Lancet》原创研究的结构习惯，包括结构式摘要、研究背景与证据及编号参考文献。官方作者指南在本次访问中返回 HTTP 403。')
target=o/'脊柱生物力学 SVM 实验报告.docx'
d.save(target)
check=Document(target)
assert len(check.inline_shapes)==9 and len(check.tables)==8,(len(check.inline_shapes),len(check.tables))
print(target,choose,len(check.inline_shapes),len(check.tables))
