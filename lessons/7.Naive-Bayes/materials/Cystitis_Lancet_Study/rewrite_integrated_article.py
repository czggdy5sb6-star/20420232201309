# -*- coding: utf-8 -*-
from pathlib import Path
import json
import pandas as pd
from docx import Document
from docx.shared import Inches,Pt,RGBColor
from docx.enum.section import WD_SECTION_START
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
R=Path(__file__).resolve().parent
d=Document();s=d.sections[0]
s.page_width=Inches(8.27);s.page_height=Inches(11.69)
s.top_margin=Inches(.65);s.bottom_margin=Inches(.62);s.left_margin=s.right_margin=Inches(.67)
s.header_distance=Inches(.28);s.footer_distance=Inches(.28)
normal=d.styles['Normal'];normal.font.name='Times New Roman';normal.font.size=Pt(10)
normal._element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'),'宋体')
normal.paragraph_format.space_after=Pt(6);normal.paragraph_format.line_spacing=1.12
for name,size in [('Title',21),('Heading 1',14),('Heading 2',11)]:
 st=d.styles[name];st.font.name='Arial';st.font.size=Pt(size);st.font.color.rgb=RGBColor.from_string('176574');st._element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'),'微软雅黑')
 st.paragraph_format.keep_with_next=True
head=s.header.paragraphs[0];head.text='ARTICLES  /  PREDICTION AND EVIDENCE';head.runs[0].font.size=Pt(8);head.runs[0].font.color.rgb=RGBColor.from_string('176574')
foot=s.footer.paragraphs[0];foot.text='六项症状与膀胱炎症标签  ·  可复现二次分析                                      '
f=OxmlElement('w:fldSimple');f.set(qn('w:instr'),'PAGE');foot._p.append(f)
current=1;layout=[]
def columns(n):
 global current
 if n==current:return
 sec=d.add_section(WD_SECTION_START.CONTINUOUS);cols=sec._sectPr.xpath('./w:cols')[0];cols.set(qn('w:num'),str(n));cols.set(qn('w:space'),'340');current=n
def p(t):
 q=d.add_paragraph(t);q.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY;return q
def h(t):d.add_heading(t,1)
def fig(file,num,title,note,wide=False):
 if wide:columns(1)
 q=d.add_paragraph();q.alignment=WD_ALIGN_PARAGRAPH.CENTER;q.paragraph_format.space_before=Pt(7);q.paragraph_format.space_after=Pt(3)
 q.add_run().add_picture(str(R/'figures'/file),width=Inches(6.85 if wide else 3.15))
 q.paragraph_format.keep_with_next=True
 cap=d.add_paragraph();run=cap.add_run(f'图{num}｜{title}');run.bold=True;run.font.size=Pt(9)
 cap.add_run('\n'+note).font.size=Pt(8);cap.paragraph_format.space_after=Pt(10)
 layout.append(dict(kind='figure',number=num,file=file,columns=2 if wide else 1))
 if wide:columns(2)
def table(num,title,df,note,wide=False):
 if wide:columns(1)
 q=d.add_paragraph(f'表{num}｜{title}');q.runs[0].bold=True;q.paragraph_format.keep_with_next=True
 t=d.add_table(rows=1,cols=len(df.columns));t.autofit=True
 for c,v in zip(t.rows[0].cells,df.columns):c.text=str(v)
 for row in df.itertuples(index=False,name=None):
  for c,v in zip(t.add_row().cells,row):c.text=f'{v:.3f}' if isinstance(v,float) else str(v)
 for i,row in enumerate(t.rows):
  for c in row.cells:
   for para in c.paragraphs:
    para.paragraph_format.space_after=Pt(3);para.paragraph_format.space_before=Pt(3)
    for run in para.runs:run.font.size=Pt(8 if wide else 8.5);run.bold=i==0
   if i==0:
    shade=OxmlElement('w:shd');shade.set(qn('w:fill'),'DFEEF0');c._tc.get_or_add_tcPr().append(shade)
  pr=row._tr.get_or_add_trPr();pr.append(OxmlElement('w:cantSplit'))
 notepara=d.add_paragraph(note);notepara.paragraph_format.space_after=Pt(10)
 for run in notepara.runs:run.font.size=Pt(8)
 layout.append(dict(kind='table',number=num,columns=2 if wide else 1))
 if wide:columns(2)
d.add_paragraph('六项症状预测膀胱炎症标签：\n从完美分类到未见症状组合的验证边界',style='Title')
p('基于专家设计病例的朴素贝叶斯模型与可复现稳健性分析')
p('作者信息待填写  |  公开数据二次分析  |  2026年11月12日')
h('Summary')
p('Background　尿路症状可以支持膀胱炎的临床判断，但教学数据上的高预测分数是否可信，取决于记录来源、验证单位和概率质量。本研究评价六项症状对专家给定膀胱炎症标签的预测，并区分已见模式重现与未见模式泛化。')
p('Methods　仅使用项目data目录中的120条Acute Inflammations记录及既定72/24/24划分。将体温≥38℃转为发热，与恶心、腰痛、尿急、排尿痛和尿道灼痛共同输入加一平滑Bernoulli朴素贝叶斯。仅在验证集选阈值，固定测试时不重训。完整复现两版notebook，并在96条开发记录上补充按症状模式留组验证、固定参数逻辑回归对照、单症状消融与平滑敏感性分析。')
p('Findings　主模型在验证和固定测试中均全部分类正确；固定测试log loss为0.074，Brier为0.013。然而，测试24条记录的六位症状模式全部已在训练出现。开发集随机分层五折验证准确率为100%，按完整模式留组后，朴素贝叶斯降至55.2%，逻辑回归为64.6%。额外复制五份腰痛列使验证准确率降至75.0%，而平均置信程度升高。')
p('Interpretation　朴素贝叶斯能够重现本数据的专家标签，适合作为离线方法比较基线；但对新症状模式的可信度明显有限。现有结果不能代替独立临床验证，也不支持自动诊断。')
p('Funding　无外部资助信息。')
columns(2)
h('Research in context')
p('已有证据　2026年11月12日定向检索EAU、NICE及预测模型报告文献。指南强调在尿路症状之外排除其他病因、阴道症状和系统性感染警示；单一症状或组合并非完全可靠。[1,2] 本次检索不是系统综述。')
p('本研究增加的证据　将分类、排序、概率质量和输入模式覆盖纳入同一证据链，并用留模式验证检验随机分行所得高分的边界。')
p('证据的含义　后续研究应优先补充未见组合、独立患者来源和明确参照标准，而非继续以同源随机分行高分证明可靠性。')
h('Introduction')
p('膀胱炎的诊断依赖症状与临床背景的共同判断。尿急、排尿痛及尿道灼痛具有提示意义，但发热或腰胁痛可能要求进一步评估系统性感染；患者人群及其他病因也影响解释。[1,2] 因此，从症状输出一个概率，与形成可用于患者诊疗的可信模型，具有不同证据要求。')
p('Acute Inflammations由医学专家设计潜在病例，用于专家系统测试，并非已确认独立患者的临床队列。[3] 该数据适合演示计数训练与贝叶斯推断，却可能因少量症状模式在不同集合中重复出现而产生很高的内部成绩。本研究据此提出三个相连问题：模型是否优于只看先验的基线；其概率和假设是否稳定；固定测试的高分能否延伸到未见症状组合。')
h('Methods')
d.add_heading('数据来源、结局与表示',2)
p('全部实验输入来自项目data/student的训练、验证和测试特征，以及data/teacher的测试标签。以sample_id一对一关联测试标签，确认三个集合ID互不重叠。保留原有重复记录，不将另一疾病标签nephritis或样本ID纳入输入。主结局为bladder_inflammation，即专家给定的膀胱炎症标签，不解释为尿培养确诊感染。')
p('原始体温保留用于审计，建模时按38℃阈值转换为二元发热，其余五症状保持0/1。既定划分为训练72条、验证24条、固定测试24条（图1）。模型参数仅从训练集估计，验证集负责阈值与开发性检查。')
fig('04_split.png',1,'固定划分与标签分布','柱内数字为记录数；记录不等同于独立患者。')
d.add_heading('模型、阈值与评价',2)
p('对类别c，先验πc=nc/n；症状j的平滑概率θjc=(njc+1)/(nc+2)。后验正比于πc与六项θjc^xj(1−θjc)^(1−xj)的乘积。因此，无症状也以补概率参与计算。模型使用计数估计参数，并非通过梯度下降最小化交叉熵。两版notebook的查询000111和000110分别核对手算与程序。')
p('在预设阈值列表中，先保留验证敏感度≥0.90者，再依次选择特异度最大、距0.5最近、数值较小的阈值，最终为0.5。固定测试沿用72条训练得到的模型，不合并训练与验证重训。评价包括混淆矩阵、accuracy、sensitivity、specificity、precision、F1、ROC-AUC、AP、log loss及Brier。前两类评价分类和排序，后两项评价概率预测误差，不能相互替代。')
d.add_heading('验证、稳健性与新增分析',2)
p('复现内容包括先验基线、阈值扫描、概率单调变换、校准分箱、类内依赖、冗余症状复制、二症状模型、测量误差翻转及nephritis标签迁移。原notebook给定的交叉熵、MSE及低患病率例子仅作数学论证，既不增加样本量，也不视为实测外部表现。全部逐项思路和数值见独立全实验结果文件。')
p('新增分析仅使用96条开发记录。随机分层五折与留一完整六位症状模式验证分别产生折外概率，比较固定alpha=1的朴素贝叶斯和固定C=1的逻辑回归。另在原训练、验证划分上逐项删除症状及扫描alpha。探索性结果不替换主模型或主测试阈值。')
p('固定测试结果此前已被教材作者查看，本研究是回顾性复现，不声称新的盲测或前瞻冻结。Wilson区间仅作独立二项抽样近似演示；模拟误差的分位范围仅反映指定翻转机制。未招募新受试者，未虚构伦理审批或注册信息。')
h('Results')
d.add_heading('记录隔离并未带来模式隔离',2)
p('120条记录中膀胱炎症阳性59条、阴性61条，未发现缺失。去除ID后的原始完整记录存在21条重复余量；原始六输入有99种组合，而将体温二值化后仅剩9种模式。训练包含全部9种模式，验证和测试的每条记录均可在训练中找到相同二元模式。因此，后续高分首先反映同类模式内的标签重现，而非对新组合的预测。')
audit=pd.read_csv(R/'tables/01.csv')[['split','n','positive','patterns','duplicates']];audit.columns=['集合','记录数','阳性数','模式数','重复余量'];audit['集合']=['训练','验证','测试']
table(1,'划分与数据结构审计',audit,'重复余量按去除ID后的全部列计算，各集合内单独统计。',True)
d.add_heading('模型超过先验基线，但满分并非概率无误差',2)
p('先验基线对每条验证记录均输出35/72，阈值0.5下全部判为阴性，accuracy为50.0%，敏感度为0。六症状模型在验证集全部分类正确，log loss从0.694降至0.087（表2）。二症状模型仅使用尿急与排尿痛，验证中漏判1条阳性，敏感度为91.7%、特异度为100%。六症状模型提供更小的概率误差，但其增益依赖本数据结构。')
df=pd.read_csv(R/'tables/04.csv');df=pd.concat([df,pd.read_csv(R/'tables/19.csv').assign(name='Two_symptom_validation')],ignore_index=True)
df=df[['name','accuracy','sensitivity','specificity','log_loss','brier']];df.columns=['模型／集合','准确率','敏感度','特异度','Log loss','Brier'];df.iloc[:,0]=['NB／训练','NB／验证','先验／验证','二症状／验证']
table(2,'主模型、先验与简约模型比较',df,'分类阈值均为0.5；验证n=24。先验模型无预测阳性，precision未定义。',True)
p('阈值变化展示了满分附近仍存在的决策差异：0.1阈值产生5条假阳性，0.9阈值漏判2条阳性；0.2、0.3和0.5均全部分类正确，依既定规则选择0.5（图2）。因此，应报告明确阈值与错误数量，而不能只展示AUC。')
fig('06_thresholds.png',2,'验证集阈值权衡','阈值选择仅使用验证集。Sensitivity与recall同义，precision的分母为预测阳性数。')
p('验证ROC-AUC和AP均为1.000，但概率并非恰为真实标签0或1。将概率变为0.25+0.5p后，排序完全不变，log loss升至0.344，Brier升至0.086。图3同时展示排序与分箱校准；每箱记录有限，不能由接近对角线推断临床概率已校准。')
fig('01_validation.png',3,'排序能力与概率质量是不同评价维度','左：ROC；中：PR；右：校准气泡图，气泡大小对应箱内记录数。组合图跨双栏显示，以保证坐标和分箱信息可读。',True)
p('在固定测试中，TN=12、TP=12、FP=0、FN=0（图4），log loss为0.07449，Brier为0.01264。Wilson 95%准确率区间为86.2%–100%，敏感度和特异度各为75.8%–100%；这些区间仍依赖独立二项近似，不能消除专家生成和模式重复带来的限制。')
fig('05_confusion.png',4,'固定测试混淆矩阵','标签0为阴性，1为阳性；n=24。高分并不构成新模式或外部临床验证。')
d.add_heading('冗余信息与测量误差改变可靠性',2)
p('类内联合频率与边缘概率乘积的差异表明，朴素条件独立并未得到经验分布的普遍支持（图5）。这不妨碍模型作为近似基线，但限制了把各项似然视为完全独立证据的解释。')
fig('09_dependence.png',5,'训练集类内依赖偏离最大的症状对','按差异绝对值展示10对。横轴为联合频率减去边缘频率乘积；类内差异不是症状因果效应。长标签采用跨双栏排版。',True)
p('复制腰痛一次时，验证分类仍全部正确，log loss还下降至0.070；复制五次后，准确率降至75.0%，log loss升至0.385，但平均最大类别概率升至0.944（表3）。模型可以更自信却更差，因此不能用置信程度替代正确性。旧版额外复制恶心并穷举64种向量的结果另行完整保留，64种设计向量不计作病例。')
df=pd.read_csv(R/'tables/10.csv')[['copies','accuracy','log_loss','confidence']];df.columns=['副本数','准确率','Log loss','平均置信度']
table(3,'重复腰痛输入的影响',df,'平均置信度为max(p,1−p)的均值；没有增加任何新信息。')
p('固定模型下，独立翻转每项症状的概率为5%、10%、20%时，1000次模拟的平均准确率分别为95.7%、90.9%、81.0%。输入错误越多，表现越弱；这些是人为设定机制下的敏感性结果，不是实际误差率估计（图6左）。')
d.add_heading('未见模式验证揭示主要泛化边界',2)
p('随机分层五折中，两种模型均100%正确；按完整症状模式留组后，朴素贝叶斯accuracy降至55.2%，ROC-AUC为0.490，log loss升至1.316。逻辑回归accuracy为64.6%、ROC-AUC为0.738、log loss为0.566（图6右、表4）。这种验证方式改变带来的差距，比同一随机划分内模型的细微差别更大。')
fig('02_robustness.png',6,'输入误差敏感性与未见模式泛化','左：准确率均值及5%–95%模拟分位。右：开发集折外准确率。组合图跨双栏，避免较长验证方式标签被压缩。',True)
df=pd.read_csv(R/'tables/24.csv')[['model','validation','accuracy','roc_auc','log_loss','brier']];df.columns=['模型','验证方式','准确率','ROC-AUC','Log loss','Brier'];df['模型']=['NB','NB','逻辑回归','逻辑回归'];df['验证方式']=['随机五折','留模式','随机五折','留模式']
table(4,'96条开发记录的折外预测比较',df,'两种方法均在每个折内重新拟合；留模式结果反映对未见症状组合的挑战，并非独立临床验证。',True)
p('逐症状消融进一步表明，移除尿急造成最大的验证log loss增加，从0.087升至0.290，准确率降至83.3%；移除排尿痛时分类仍100%正确，但log loss升至0.226。移除尿道灼痛的log loss略降至0.083（图7）。因此，症状对概率质量与分类的作用不同，不能只凭是否降低accuracy判断其价值。')
fig('03_ablation.png',7,'单症状消融的验证概率损失','每次只删除一项输入，其余训练设置固定。none为完整模型。长症状标签与数值比较采用跨双栏，消融不等于因果效应。',True)
p('alpha在0.1至10之间变化时，验证分类均保持100%正确，但log loss由0.067升至0.205，说明平滑主要改变了概率强度（图8）。主方案仍保持alpha=1，不因这项事后探索更改测试模型。nephritis同源迁移的固定测试亦全部正确（阳性6/24），仅说明流程可复用于另一专家标签，不构成外部验证。')
fig('08_smoothing.png',8,'平滑参数影响概率而不一定改变类别','横轴为对数刻度；主模型alpha=1。只比较开发集，未据此重新选择主测试模型。')
h('Discussion')
p('本研究支持一个明确但有限的判断：六症状朴素贝叶斯能够有效重现当前专家设计数据的标签，可以保留为下一轮离线比较基线。固定测试的完美分类并未延伸为对新组合的可靠预测。训练测试共享全部二元模式，而留模式验证显著下降，这使“验证单位是什么”成为解释高分的关键。')
p('这一结果还提示，是否值得信任不能由单一指标决定。相同排序可能具有不同概率损失，冗余输入可能提高信心却降低正确性，消融某项症状也可能只影响概率而不影响类别。原notebook的1%患病率情景进一步说明：即使敏感度和特异度均为95%，阳性预测值也仅约16.1%；该推算不是本模型的外部验证，却说明高accuracy不能回答实际筛查中的假阳性负担。')
p('局限首先来自数据。记录由专家生成，独立患者身份、性别、年龄、妊娠状态、尿培养及随访均不可获得，不能判断人群代表性、公平性或治疗收益。二值化使99种原始输入压缩为9种模式，改善手算的同时丢失信息。固定测试此前已被查看；新增分析为事后探索，留模式组数亦少，折外概率来自不同训练折，应谨慎解释汇总排序指标。经典二项区间和误差模拟均不能弥补这些设计限制。')
p('后续工作应优先获取明确目标人群中连续入组、独立参照标准的真实病例，并事先固定模型、阈值、缺失处理和评价方案。在时间或中心外部验证中，同时检验校准、未见组合和临床净获益。当前证据支持继续方法比较和验证，尚不足以将症状概率直接用于自动诊断。')
h('Contributors and declarations')
p('实际作者署名、贡献和利益冲突声明待核实填写。未声称存在外部资助、伦理审批号或试验注册。数据为公开专家设计病例的本地副本；完整处理代码、26项实验结果、逐记录预测与复现notebook随稿提供。正文以研究问题与证据组织，四份原教学材料的完成与整合逻辑另附说明。')
h('References')
for text in ['1 European Association of Urology. EAU Guidelines on Urological Infections. uroweb.org/guidelines/urological-infections/chapter/the-guideline (accessed Nov 12, 2026).','2 NICE. Diagnosing urinary tract infections in women under 65. Quality standard QS90. nice.org.uk/guidance/qs90 (accessed Nov 12, 2026).','3 Czerniak J. Acute Inflammations. UCI Machine Learning Repository. doi:10.24432/C5V59S.','4 Collins GS, et al. TRIPOD+AI statement: updated guidance for reporting clinical prediction models that use regression or machine learning methods. BMJ 2024; 385: e078378. doi:10.1136/bmj-2023-078378.']:
 q=p(text)
 for run in q.runs:run.font.size=Pt(8)
p('版式依据用户提供的四篇The Lancet文章重构；本稿为独立二次分析，不代表The Lancet已发表文章。')
dest=R/'Manuscript_Lancet_style_Integrated.docx';d.save(dest)
(R/'integrated_layout_manifest.json').write_text(json.dumps(layout,ensure_ascii=False,indent=2),encoding='utf8')
print(dest);print('figures',sum(x['kind']=='figure' for x in layout),'tables',sum(x['kind']=='table' for x in layout));print('single-column figures',sum(x['kind']=='figure' and x['columns']==1 for x in layout))
