from pathlib import Path
import sys, json, os
import pandas as pd
import numpy as np
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Mm
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
o=Path(__file__).resolve().parent
n=o/'Notebook实验'
p=o/'Packet实验'
os.environ['MPLCONFIGDIR']=str(o/'matplotlib-cache')
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
sys.path.insert(0,str(o.parent/'9. SVM'/'scripts'))
from lab_utils import load_development, FEATURES, make_model, draw_boundary
tr,va=load_development()
def read(folder,name):
    return pd.read_csv(folder/(name+'.csv'))
def save(fig,folder,name):
    fig.savefig(folder/(name+'.png'),dpi=165,bbox_inches='tight')
    plt.close(fig)
def bars(folder,name,labels,values,ylabel):
    fig,ax=plt.subplots(figsize=(7,2.7),layout='constrained')
    ax.bar(labels,values,color='#287a87')
    ax.set_ylabel(ylabel)
    ax.grid(axis='y',alpha=.25)
    save(fig,folder,name)
fig,ax=plt.subplots(figsize=(7,3),layout='constrained')
for c,g in tr.groupby('abnormal'):
    ax.scatter(g[FEATURES[0]],g[FEATURES[1]],s=15,alpha=.7,label=['NO','AB'][c])
ax.set(xlabel='Pelvic incidence',ylabel='Degree of spondylolisthesis')
ax.legend()
save(fig,n,'training-scatter')
de=read(n,'deletion')
bars(n,'deletion-effect',['Delete non-SV','Delete SV'],de.score_change_max,'Max absolute score change')
g=read(n,'parameters')
r=g[g.kernel=='rbf'].pivot(index='gamma',columns='C',values='val_balanced_accuracy')
fig,ax=plt.subplots(figsize=(6,3),layout='constrained')
im=ax.imshow(r,vmin=.5,vmax=.85,cmap='Blues')
ax.set(xticks=range(len(r.columns)),xticklabels=r.columns,yticks=range(len(r.index)),yticklabels=r.index,xlabel='C',ylabel='gamma')
for (i,j),v in np.ndenumerate(r.to_numpy()):
    ax.text(j,i,f'{v:.3f}',ha='center',va='center',color='white' if v>.74 else 'black')
fig.colorbar(im,ax=ax,label='Validation balanced accuracy')
save(fig,n,'rbf-grid')
for name,k,c,gamma in [('poly','poly',1,.1),('gamma-001','rbf',1,.01),('gamma-1','rbf',1,1),('gamma-10','rbf',1,10)]:
    m=make_model(k,c,gamma).fit(tr[FEATURES],tr.abnormal)
    save(draw_boundary(m,tr,name),n,name)
s=json.loads((n/'summary.json').read_text(encoding='utf-8'))
bars(n,'scale-effect',['Unscaled','Train-scaled'],[s['scale_score_change'][k] for k in ['False','True']],'Max absolute score change')
def confusion(folder,source,name,family,cols):
    t=read(folder,source)
    fig,axs=plt.subplots(1,len(t),figsize=(7,2.6),layout='constrained')
    for ax,(_,row) in zip(axs,t.iterrows()):
        x=row[cols].to_numpy(dtype=int).reshape(2,2)
        ax.imshow(x,cmap='Blues',vmin=0,vmax=42)
        for (i,j),v in np.ndenumerate(x):
            ax.text(j,i,str(v),ha='center',va='center',color='white' if v>22 else 'black')
        ax.set(xticks=[0,1],xticklabels=['NO','AB'],yticks=[0,1],yticklabels=['NO','AB'],title=row[family],xlabel='Predicted')
    axs[0].set_ylabel('Observed')
    save(fig,folder,name)
confusion(n,'locked-test','confusion','family',['TN','FP','FN','TP'])
confusion(p,'packet-d-test','confusion','kernel',['tn','fp','fn','tp'])
fig,axs=plt.subplots(1,2,figsize=(7,2.8),layout='constrained')
for k in ['linear','rbf']:
    v=read(n,'noise-'+k)
    for ax,y in zip(axs,['mean_balanced_accuracy','mean_flip_rate']):
        ax.plot(100*v.noise_sd_fraction,v[y],'o-',label=k)
for ax,y in zip(axs,['Mean balanced accuracy','Mean flip rate']):
    ax.set(xlabel='Noise SD / training SD (%)',ylabel=y)
    ax.legend()
    ax.grid(alpha=.2)
save(fig,n,'noise')
toy=read(p,'packet-a-six-points')
fig,ax=plt.subplots(figsize=(7,2.8),layout='constrained')
for c,v in toy.groupby('label'):
    ax.scatter(v.u,v.v,label=str(c),s=45)
    for row in v.itertuples():
        ax.annotate(row.id,(row.u,row.v),xytext=(4,4),textcoords='offset points')
for x,ls in [(0,'-'),(.5,'--')]:
    ax.axvline(x,ls=ls,color='#33475a',label=f'u={x:g}')
ax.set(xlabel='u',ylabel='v',ylim=(-1.5,1.5))
ax.legend(ncol=4,loc='lower center')
save(fig,p,'six-points')
d=Document()
sec=d.sections[0]
sec.page_width=Mm(210)
sec.page_height=Mm(297)
sec.left_margin=sec.right_margin=Mm(22)
sec.top_margin=sec.bottom_margin=Mm(19)
for name in ['Normal','Title','Heading 1','Heading 2','Caption']:
    st=d.styles[name]
    st.font.name='Microsoft YaHei'
    st.element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'),'Microsoft YaHei')
d.styles['Normal'].font.size=Pt(10.5)
d.styles['Normal'].paragraph_format.space_after=Pt(6)
sec.header.paragraphs[0].text='第 9 讲  /  支持向量机实验'
sec.footer.paragraphs[0].text='SVM 实验报告  ·  2026 年 12 月'
def para(t):
    d.add_paragraph(t)
def page(t,first=False):
    if not first:
        d.add_page_break()
    d.add_heading(t,1)
def fig(folder,name,cap,width=6.1):
    d.add_picture(str(folder/(name+'.png')),width=Inches(width))
    d.paragraphs[-1].alignment=WD_ALIGN_PARAGRAPH.CENTER
    d.add_paragraph(cap,'Caption')
def table(v,fields=None,headers=None):
    if fields: v=v[fields]
    t=d.add_table(rows=1,cols=len(v.columns))
    t.style='Light Shading Accent 1'
    for cell,key in zip(t.rows[0].cells,headers or v.columns):
        cell.text=str(key)
    for row in v.itertuples(index=False,name=None):
        for cell,x in zip(t.add_row().cells,row):
            cell.text='—' if pd.isna(x) else (f'{x:.4g}' if isinstance(x,float) else str(x))
d.add_heading('SVM 与最大间隔实验报告',0)
para('实验数据为 UCI Vertebral Column。NO 表示正常，AB 合并椎间盘突出和脊椎滑脱。两套实验均为 186 条训练、62 条验证和 62 条保留测试，但采用各自的课程划分与输入方案。使用 Python 3.9、scikit-learn 1.6.1 离线复算。')
page('Notebook A｜数据与标签',True)
para('每行是一条脊柱生物力学测量记录。输入固定为骨盆入射角和滑脱程度，sample_id 用于追踪。全数据 310 条（NO 100、AB 210），训练、验证、测试中的 NO/AB 分别为 60/126、20/42、20/42。训练用于拟合模型及标准化器，验证用于选参，测试用于评估冻结配置。')
fig(n,'training-scatter','图 A1　全部 186 个训练点。低滑脱值区域两类重叠，极端数值应根据测量定义与来源核查。')
para('八点几何实验从训练集按预设阈值取两类各四条，目的在于观察可分情形。正式参数实验使用完整训练集。标签表示已有记录的类别，模型分数反映分类方向和排序。')
page('Notebook B｜边界、距离与最大间隔')
para('标准化空间中 f(z)=wᵀz+b。将 V061 的 z≈(0.7108, 0.6700) 代入 w≈(0.7287, 0.7492)、b≈−0.0200，得 f≈1.000，判为 AB。‖w‖≈1.0451，几何距离 |f|/‖w‖≈0.9568。将 w 和 b 同乘 3，得分变为三倍，距离与边界保持一致。')
fig(n,'geometry','图 B1　八点几何子集。实线为决策边界，虚线为 f=±1。',5.2)
table(read(n,'candidates'))
para('三条平行候选线都零误分，中间候选线把最靠近边界的样本留在约 0.957 的距离处，两侧候选仅约 0.383。最大间隔关注最接近边界的约束点，远点距离之和会掩盖最近点。C=10000 近似硬间隔，总参考带宽为 2/‖w‖≈1.914。')
page('Notebook C｜支持向量、矛盾点与合页损失')
para('八点模型的支持向量是 V217、V061。保持标准化器和 C 固定，删除 V072 后原八点得分最大变化为 0，删除 V061 后为 0.4275。支持向量由当前数据及模型决定。存在冗余支持向量时，删除其中之一也可能保持同一个解。')
fig(n,'deletion-effect','图 C1　移除点后在原八点上测得的最大决策分数差。')
table(read(n,'contradiction'))
para('同坐标的两个相反标签要求 f≥1 与 f≤−1 同时成立，任何确定性核模型都无法满足这两条约束。软间隔允许违例，使优化仍有解。')
para('y·f 取 −0.5、0.4、1、1.8 时，合页损失 max(0,1−y·f) 分别为 1.5、0.6、0、0。第一点误分且在参考带内，第二点分对但在带内，第三点在参考线上，第四点在正确一侧的带外。软间隔支持向量可以位于错误侧。')
page('Notebook D｜参数 C 与软间隔')
fig(n,'c-path','图 D1　从左到右为线性参考带宽、平均合页损失和支持向量数量。')
lin=g[g.kernel=='linear']
table(lin,['C','linear_width','mean_hinge','train_errors','n_sv','val_balanced_accuracy'],['C','带宽','平均损失','训练错','SV','验证 BA'])
para('目标函数为 ½‖w‖²+CΣmax(0,1−yᵢfᵢ)。增大 C 提高训练违例的代价，本次宽度由 12.414 收缩到 0.489，训练平均合页损失由 0.631 降至 0.399。不同 C 的目标函数权重不同，比较模型时使用统一的评价指标。C=0.01 的宽带对应验证 BA 0.500，验证最高值出现在 C=1。')
page('Notebook E｜核函数与 gamma')
fig(n,'rbf-grid','图 E1　固定划分下的 RBF 验证平衡准确率。')
para('RBF 相似度为 exp(−gamma·d²)。距离 1 和 2 时，gamma=0.1 得 0.9048 和 0.6703，gamma=1 得 0.3679 和 0.0183。gamma 越大，影响越集中在邻近区域。固定 C=1 时，gamma=0.01、0.1、1、10 的验证 BA 为 0.500、0.773、0.785、0.769。固定 gamma=10 时，C 从 10 增到 100，训练 BA 从 0.870 升至 0.910，验证 BA 从 0.805 降到 0.669。')
para('线性核在标准化输入上产生直线，二次多项式核允许二次项和交互项，RBF 通过对支持向量相似度加权形成局部曲线。非线性模型的 f=±1 是分数等值线，原二维平面上的曲线间距随位置变化。')
page('Notebook E｜代表模型边界')
def montage(folder,names,dest):
    from PIL import Image,ImageOps
    canvas=Image.new('RGB',(1400,850),'white')
    for i,name in enumerate(names):
        with Image.open(folder/(name+'.png')) as im:
            thumb=ImageOps.contain(im.convert('RGB'),(695,420))
            canvas.paste(thumb,((i%2)*700+(700-thumb.width)//2,(i//2)*425))
    canvas.save(folder/(dest+'.png'))
montage(n,['linear','poly','gamma-1','gamma-10'],'boundary-comparison')
fig(n,'boundary-comparison','图 E2　按左上、右上、左下、右下依次为线性、二次多项式、RBF gamma=1 和 gamma=10，均固定 C=1。gamma=0.01 的边界另存为 PNG。')
page('Notebook F｜尺度对照与冻结测试')
fig(n,'scale-effect','图 F1　第一特征乘 100 前后的验证决策分数最大绝对差。')
t=read(n,'scaling')
table(t,['scaled','unit','val_balanced_accuracy'],['训练标准化','单位变换','验证 BA'])
para('x₁乘 100 使原距离平方的该维贡献乘 10,000。相同 RBF 参数下，未标准化的最大分数差为 1.538，训练内标准化后为 1.78×10⁻¹⁴，因为训练均值和标准差随单位同比变化。在全数据上拟合标准化器会把保留集的分布信息带入训练。')
fig(n,'confusion','图 F2　两种冻结设置在各 62 条保留记录上的混淆矩阵。')
para('验证集全预测 AB 的准确率为 42/62=0.677，BA 为 0.500。按验证 BA、再按较小 C 和 gamma 冻结线性 C=1 与 RBF C=10、gamma=10，验证 BA 为 0.760、0.805，测试 BA 为 0.832、0.844。线性漏判 12 条 AB，RBF 漏判 11 条。测试 ROC-AUC 为 0.824、0.814，说明默认阈值表现与排序表现可不同。')
page('Notebook G｜固定模型对输入扰动的敏感度')
fig(n,'noise','图 G1　固定验证模型，按训练标准差添加人工高斯噪声。')
for k in ['linear','rbf']:
    d.add_heading(k,2)
    table(read(n,'noise-'+k))
para('非零强度各重复 100 次（seed 9）。当噪声为训练标准差的 20% 时，线性模型翻转率约 12.1%，RBF 约 22.0%。边界附近的记录更可能在小扰动下跨越边界。这里的波动衡量给定人工噪声下的模型反应，真实测量误差需要独立资料。')
page('Packet A｜六变量审计与候选线')
a=read(p,'packet-a-audit')
table(a,['feature','n','missing','min','max','train_sd'],['变量','记录','缺失','最小','最大','训练 SD'])
para('二分类文件和三分类文件对应同一批 310 条记录。六个特征均无缺失，来源未列完整单位或患者识别码。极端值和负值按原样保留。骨盆入射角、骨盆倾斜角与骶骨倾角具有近似加和关系。')
fig(p,'six-points','图 PA1　六个指定模拟点与两条平行候选线。')
para('u=0 和 u=0.5 均分对六点，距最近点分别为 1 和 0.5。几何距离为 |f|/‖w‖，将得分函数乘以正数不改变这两个距离。在固定边界与同一度量下，距离较大的点可承受更大的欧氏扰动而保持类别。实际脊柱变量需先明确尺度及扰动含义。')
page('Packet B｜移除实验与模拟 C 路径')
table(read(p,'packet-b-removal'),['operation','remaining','boundary_u','width','support_ids'],['操作','保留数','边界 u','带宽','支持向量'])
para('全部样本的参考线为 u=−1 与 u=1，约束点为 N2、N3、P1。移除 N1 或 P2 后保持 u=0，移除 P1 后边界移至 u=1，参考带宽从 2 变到 4。')
fig(p,'figure-b1','图 PB1　月牙模拟数据上三个线性 C 的边界，圆圈标记支持向量。')
v=read(p,'packet-b-simulation')
table(v[v.kernel=='linear'],['C','errors','violations','sv','width','validation_correct'],['C','训练错','违例','SV','带宽','验证正确/24'])
para('模拟共 120 点，按 72/24/24 划分。本例 C=0.01 的验证正确数是 22，C=1 和 C=100 为 21。增大 C 改变合页损失的权重，违例计数与分类错误计数可以不同。模拟结果取决于几何分布和留出样本。')
page('Packet C｜模拟核对照与六变量验证')
fig(p,'figure-c1','图 PC1　固定 C=1，在同一月牙模拟样本上比较三种核。')
para('对二维向量，(x·z)² 等于映射 (x₁², √2x₁x₂, x₂²) 的内积。例如 x=(1,2)、z=(2,1) 时两者均为 16。实验中的二次核另含 gamma 与常数项。模拟验证正确数为线性 21/24、多项式 21/24、RBF 23/24。')
fig(p,'figure-c2','图 PC2　六变量 RBF 验证网格，按固定种子 9 划分。',5.2)
best=read(p,'packet-c-selected')
table(best,['kernel','C','gamma','validation_ba','validation_sensitivity','validation_specificity'],['核','C','gamma','BA','AB 召回','NO 召回'])
para('预设门槛为验证 BA≥0.75，且两类召回率各≥0.65。线性和 RBF 达标，多项式的 NO 召回率为 0.60。报告在 Packet C 冻结 RBF（C=10、gamma=0.01），理由是验证 BA 略高，且 NO 召回率为 0.70。线性也是达标方案。')
page('Packet C｜固定对照与选参证据')
table(read(p,'packet-c-contrast'),['setting','train_ba','validation_ba','validation_specificity','width'],['设置','训练 BA','验证 BA','NO 召回','线性带宽'])
para('先在每个核族内最大化验证 BA，并列时取较小 C、再取较小 gamma。尺度对照用相同 RBF 参数，只改变是否按训练集标准化。大 gamma 的对照固定 C=1，比较训练和验证表现。带宽只对线性评分的平行参考线作几何解释。')
fig(p,'figure-s1','图 PC3　模拟启动对照。真实六变量的完整参数表保存在 Packet实验 中。')
page('Packet D｜测试复核、扰动和规模')
fig(p,'confusion','图 PD1　三种核族的既定比较结果。冻结方案为 RBF。')
tests=read(p,'packet-d-test')
table(tests,['kernel','errors','ba','sensitivity','specificity'],['核','测试错','测试 BA','AB 召回','NO 召回'])
para('RBF 将 39/42 条 AB 和 15/20 条 NO 判对，BA=0.839。按课堂规则保留冻结方案用于同源离线算法比较。测试用于检查既定配置，本次判断维持 Packet C 的参数。')
fig(p,'figure-d1','图 PD2　固定模型，只对骨盆半径加入训练标准差 0%、10% 和 20% 的噪声，各重复 200 次。')
para('RBF 在 20% 噪声下的平均 BA 约 0.815，预测翻转率约 3.5%，两项指标分别反映相对标签的总体表现和个体判定变化。')
page('综合解释｜SVM 学到什么')
para('SVM 学习一个决策函数。零训练错误可对应多条边界，归一化距离使这些边界能够按最近样本距离比较。八点实验中三个候选均能分开两类，居中边界把最近点距离提高到约 0.957。删除 V061 改变边界，表明当前解受具有非零对偶权重的训练记录约束。')
para('真实记录重叠时，软间隔通过合页损失给误分以及分对但贴近边界的点计入代价。C 决定这种代价的权重。核函数定义比较样本的方式，gamma 决定 RBF 相似度衰减速度。单位变换实验说明数值尺度会改变距离，训练内标准化在本次正比例变换中抵消了影响。')
para('较大的几何间隔能提高固定边界下抵抗小扰动的余量。新样本表现还取决于数据分布、标签重叠和输入误差。面对新任务，需明确可用样本数、输入量纲、相似度含义、验证样本是否独立，以及使用者需要排序分数还是概率。概率需求需要另行拟合和评估校准。')
table(read(p,'packet-d-scale'),['scenario','n','p','full_gram_mb'],['情境','样本数','特征数','完整核矩阵 MB'])
para('80×2000 的高维小样本可把线性 SVM 纳入比较，特征处理与选择应在训练折内验证。十万条记录的完整 float64 核矩阵需约 80 GB，这是矩阵规模估计，具体实现的内存开销取决于缓存和求解器。大规模任务应比较训练耗时与可扩展的线性方案。非线性决策分数与支持向量也缺乏直接的单变量因果解释。')
para('两套实验分别为两变量教学对照与六变量模型比较。两者划分和设置不同，分数不能用于归因某一个变化；课程保留集已有可行性预跑，结果适用于本次同源数据上的教学复现。')
para('材料来源：原目录 student-worksheet.md、teacher-reference.md、svm-lab.ipynb、Packet A–D、data/README.md 与配套原始数据。复算输出见本目录的 CSV、JSON 和 PNG。')
target=o/'第9讲 SVM 实验报告.docx'
d.save(target)
check=Document(target)
assert len(check.inline_shapes)==16, len(check.inline_shapes)
assert len(check.tables)>=12
print(target, len(check.inline_shapes),len(check.tables))
