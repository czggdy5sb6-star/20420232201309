import runpy
from pathlib import Path
import pandas as pd
import numpy as np
from zipfile import ZipFile
from io import BytesIO
from docx import Document
from docx.shared import Pt
o=Path(__file__).resolve().parent
src=o.parent/'9. SVM'
with ZipFile(src/'data/raw/vertebral-column.zip') as archive:
    name=next(k for k in archive.namelist() if k.endswith('column_2C.dat'))
    raw=pd.read_csv(BytesIO(archive.read(name)),sep=r'\s+',header=None)
assert raw.shape==(310,7)
assert np.allclose(raw.iloc[:,:6].to_numpy(),pd.read_csv(o/'Packet实验/vertebral-column.csv').iloc[:,:6].to_numpy())
for split in ['train','validation','locked-test-features']:
    data=pd.read_csv(src/f'data/student/{split}.csv')
    i=data.sample_id.str[1:].astype(int).to_numpy()-1
    assert np.allclose(raw.iloc[i,[0,5]].to_numpy(),data[['pelvic_incidence','degree_spondylolisthesis']].to_numpy())
    if 'abnormal' in data:
        assert np.array_equal((raw.iloc[i,6]=='AB').to_numpy(),data.abnormal.to_numpy())
for f in [src/'data/raw/vertebral-column.zip',src/'data/teacher/split-manifest.json']:
    import shutil
    shutil.copy2(f,o/f.name)
s=runpy.run_path(str(o/'build_report.py'))
d=s['d']
base=s['target']
old=list(d.element.body)
chunks={}
current=None
for el in old:
    if el.tag.endswith('sectPr'): continue
    t=''.join(el.xpath('.//w:t/text()'))
    if t.startswith(('Notebook ','Packet ','综合解释｜')) and '｜' in t:
        current=t
        chunks[current]=[]
    if current:
        chunks[current].append(el)
for el in old:
    if not el.tag.endswith('sectPr'):
        d.element.body.remove(el)
def h(t,level=1):
    d.add_heading(t,level)
def p(t):
    d.add_paragraph(t)
def item(label,t):
    q=d.add_paragraph()
    q.add_run(label+'　').bold=True
    q.add_run(t)
def start(t):
    d.add_page_break()
    h(t)
h('支持向量机在 UCI 脊柱生物力学数据上的分类表现',0)
p('基于两套固定划分的离线复现实验')
h('摘要')
item('背景','骨盆和腰椎的形态测量可用于研究既有脊柱异常标签的分类。我们评估支持向量机的边界几何、参数敏感性及同源留出表现。')
item('方法','使用 UCI Vertebral Column 的 310 条记录，按课程方案分别复算两特征和六特征实验。每套划分包含 186 条训练、62 条验证及 62 条测试记录。训练内拟合标准化器，以验证平衡准确率选择核族内参数，并在留出集评估冻结配置。通过移除样本、改变量纲和加入人工噪声检验机制。')
item('结果','两特征实验中，删除一个支持向量使原八点决策分数最大绝对变化达到 0.4275，删除指定非支持向量时为 0。线性及 RBF 模型测试平衡准确率分别为 83.2% 和 84.4%。六特征实验中，冻结的 RBF 配置测试时识别 39/42 条异常记录和 15/20 条正常记录，平衡准确率为 83.9%。')
item('解读','间隔、输入尺度和核参数共同影响模型的分类行为。固定划分和训练内标准化使这些影响能够通过受控对照量化。')
item('资助','未报告专项资助。')
start('研究背景与证据')
h('本研究之前的证据',2)
p('Cortes 和 Vapnik 提出的支持向量网络将间隔与分类违例纳入同一学习目标。¹ UCI 脊柱数据发布了六项骨盆与腰椎测量及既有标签。² Neto 和 Barreto 比较了用于脊柱病变分类的集成分类器。³ da Rocha Neto 等研究了带拒判选项的分类，把难以判定的记录作为建模与评价的一部分。⁴ 本报告采用 UCI 官方数据说明、Crossref 题名检索及原始方法文献建立背景。')
h('本研究的新增证据',2)
p('本研究在固定输入和固定划分下，把支持向量移除、软间隔权衡、核与尺度对照、留出评价及预测翻转连接到同一份可复算证据。两变量实验提供二维几何图，六变量实验提供完整特征下的课堂方案比较。')
h('全部证据的含义',2)
p('分类器比较应同时报告两类召回、参数筛选流程和输入扰动结果。带拒判决策与本报告的固定零阈值决策属于不同评价问题。')
h('引言')
p('数据包含正常、椎间盘突出和脊椎滑脱三类记录。课程把后两类合并为 AB，研究形态测量与当前二分类标签之间的关系。² 本研究以两条问题为主线：哪些样本和参数决定 SVM 边界，以及在预先规定的评价流程中如何判断模型的离线表现。')
start('方法')
item('研究设计与数据','公开数据二次分析。原始二分类 DAT 包含 310×7 个字段，其中 100 条 NO、210 条 AB。六项输入是骨盆入射角、骨盆倾斜测量、腰椎前凸角、骶骨倾斜测量、骨盆半径和滑脱程度。使用原始 ZIP 核对六特征表和两特征划分中的记录数值。')
item('划分与模型','两套分析各按课程的 seed 9 划分保留 186/62/62 条记录，分组内 NO/AB 为 60/126、20/42、20/42。两特征预先指定骨盆入射角和滑脱程度。使用 scikit-learn SVC，训练内标准化。线性核扫描 C，RBF 核交叉扫描 C 与 gamma，二次多项式核用于对照。⁵')
item('受控对照','八点可分子集比较平行候选线和固定 scaler 的删点重训；同坐标反标签构造展示不可分。Packet 中另用六个指定点和 120 个有噪月牙点检查核与 C。尺度实验对第一输入乘 100，并比较标准化前后的得分。扰动实验固定模型，对验证集两维或测试集骨盆半径加高斯噪声。')
item('统计分析','平衡准确率为两类召回的算术平均。各核族按验证平衡准确率选参，并列取较小 C 和 gamma。六特征课堂方案额外要求验证平衡准确率至少 0.75，两类召回率各至少 0.65。报告混淆计数、平衡准确率及两特征测试 ROC-AUC。扰动结果报告平均表现及相对无扰动预测的翻转比例。Python 3.9、scikit-learn 1.6.1。')
item('资助方角色','本实验未记录资助方参与。')
start('结果')
p('按两套实验的原始编号呈现。Notebook A–G 依次回答输入、几何、支持向量、C、核、尺度及扰动问题；Packet A–D 依次呈现原数据审计、模拟对照、六变量选参和测试复核。')
revisions={
'标签表示已有记录的类别，模型分数反映分类方向和排序。':'标签表示已有记录的类别。',
'模拟结果取决于几何分布和留出样本。':'',
'真实测量误差需要独立资料。':'',
'gamma=0.01 的边界另存为 PNG。':'',
'两者划分和设置不同，分数不能用于归因某一个变化；课程保留集已有可行性预跑，结果适用于本次同源数据上的教学复现。':'',
'极端数值应根据测量定义与来源核查。':'',
'源未列完整单位或患者识别码。':'源未列完整单位或患者识别码。',
}
from copy import deepcopy
for key,els in chunks.items():
    if key.startswith('综合解释'): continue
    if key!='Notebook A｜数据与标签':
        d.add_page_break()
    for el in els:
        if el.xpath('.//w:br[@w:type="page"]'): continue
        el=deepcopy(el)
        for t in el.xpath('.//w:t'):
            for a,b in revisions.items():
                t.text=(t.text or '').replace(a,b)
            if (t.text or '').startswith('图 A1'):
                t.text='图 A1　186 条完整训练记录，无显示裁剪。低滑脱值区域两类重叠。后续局部边界图报告范围外点数，拟合使用规定训练数据。'
        d.element.body.sectPr.addprevious(el)
    if key=='Notebook E｜代表模型边界':
        fig=s['fig']
        fig(o/'Notebook实验','gamma-001','图 E3　固定 C=1，gamma=0.01 的边界。',4.8)
start('讨论')
p('支持向量移除实验和可分子集上的候选线对照给出了最大间隔原则的几何证据。C 路径展示了宽度、合页损失与验证表现的不同变化。两特征 RBF 的固定 gamma 对照还显示，训练平衡准确率上升可以与验证平衡准确率下降同时发生。')
p('尺度实验隔离了正比例单位变化的影响。训练内标准化将同一信息的两种数值表示对齐。扰动实验进一步表明，在指定噪声模型下，整体平衡准确率和逐记录预测翻转回答不同问题。六特征课堂方案按验证预设门槛冻结 RBF，保留测试主要用于检查其对两类记录的识别情况。')
p('既有研究分别考察了集成分类器和拒判策略。³⁻⁴ 本报告补充的是受控参数对照和内部评价流程。若扩展到高维小样本，可在训练折内比较线性方法及其正则化。十万条记录的完整 float64 核矩阵约 80 GB；具体实现的训练费用受求解器和缓存影响。')
h('声明与数据共享')
item('数据与代码','原始 ZIP 和固定划分清单随报告交付。UCI 数据署名 Guilherme Barreto 和 Ajalmar Neto，CC BY 4.0，DOI 10.24432/C5K89B。² 结果、图及运行脚本保存在作业输出目录。')
item('伦理与利益冲突','使用公开、未提供患者识别码的数据。原队列伦理审查和同意信息在本实验材料中未报告。未提供作者利益冲突信息。')
start('参考文献')
refs=[
'Cortes C, Vapnik V. Support-vector networks. Mach Learn 1995; 20: 273–97. https://doi.org/10.1007/BF00994018',
'Barreto G, Neto A. Vertebral Column [dataset]. UCI Machine Learning Repository. https://doi.org/10.24432/C5K89B. 官方元数据 https://archive.ics.uci.edu/dataset/212/vertebral+column',
'Neto ARR, Barreto GA. On the application of ensembles of classifiers to the diagnosis of pathologies of the vertebral column: a comparative analysis. IEEE Lat Am Trans 2009. https://doi.org/10.1109/TLA.2009.5349049',
'da Rocha Neto AR, Sousa R, Barreto GA, Cardoso JS. Diagnostic of pathology on the vertebral column with embedded reject option. 2011. https://doi.org/10.1007/978-3-642-21257-4_73',
'scikit-learn developers. Support vector machines and SVC. https://scikit-learn.org/stable/modules/svm.html and https://scikit-learn.org/stable/modules/generated/sklearn.svm.SVC.html',
]
for i,r in enumerate(refs,1):
    p(f'{i}　{r}')
h('文末说明与局限')
p('两套实验使用不同的划分和特征设置，跨套分数差无法归因于特征数。本研究仅有一次同源留出，课程此前已预跑测试。来源未提供患者级标识、逐字段完整单位或测量误差资料。人工噪声的重复波动不等同于人群抽样置信区间；结果不支持临床部署、跨机构泛化或概率校准。')
p('《The Lancet》作者指南下载返回 HTTP 403。本报告采用其常见原创研究结构与编号参考文献，按中文教学作业体例排版。文献背景采用可核对的来源与原始研究，未执行系统综述。')
target=o/'脊柱生物力学 SVM 实验报告.docx'
d.save(target)
check=Document(target)
assert len(check.inline_shapes)==17 and len(check.tables)==12,(len(check.inline_shapes),len(check.tables))
base.unlink()
print(target,len(check.inline_shapes),len(check.tables))
