from pathlib import Path
import base64,html
from copy import deepcopy
from docx import Document
from docx.shared import Inches,Pt
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn
O=Path(__file__).resolve().parent
old=Document(O/'LDA与Logistic_正文详解修订版.docx');oldapp=Document(O/'LDA与Logistic_独立附录_全部输出图形版.docx')
d=Document();a=Document()
def h(t):d.add_heading(t,1)
def p(t):d.add_paragraph(t)
def pic(file,caption):d.add_picture(str(O/'figures'/file),width=Inches(6.2));d.add_paragraph(caption,style='Caption')
def transferred(start,end):
 active=False
 for e in old.element.body:
  if e.tag!=qn('w:p'):continue
  text=Paragraph(e,old).text
  if text.startswith(start):active=True
  if active and end and text.startswith(end):break
  if active:
   for b in e.xpath('.//a:blip'):
    part=old.part.related_parts[b.get(qn('r:embed'))];import io;d.add_picture(io.BytesIO(part.blob),width=Inches(6.2))

d.add_heading('多中心心脏病数据中线性判别分析与逻辑回归的性能及预测稳定性比较',0)
h('摘要')
p('背景　线性判别分析（LDA）与逻辑回归均可形成线性分类边界，但两者对特征分布的处理、参数估计和概率生成方式不同。本研究比较其在小样本、多中心及存在缺失值的心脏病数据中的分类表现，并考察正则化、数据处理与训练样本扰动对结果的影响。方法　使用课程data目录中的270条记录和13项输入，按结局分层划分216例开发集与54例测试集。所有填补、标准化和分类编码均在训练折内完成。开发集采用5折×5次重复交叉验证；以独立的5折折外预测选择使5×FN+FP最小的阈值。分别开展LDA协方差收缩、逻辑回归正则化与样条实验，并通过留一中心验证、缺失处理敏感性、200次训练重抽样和1000次测试配对重抽样比较性能与稳定性。结果　测试集中逻辑回归与LDA的AUC分别为0.843和0.829，Brier分数分别为0.164和0.184。两模型采用开发集确定的阈值后均检出24例阳性；逻辑回归误报17例，LDA误报14例，对应加权错误代价17和14。训练重抽样下平均逐例概率标准差分别为0.117和0.156。解释　逻辑回归在本次分析中具有较低的概率误差和训练扰动波动，LDA则在冻结决策规则下以较少误报取得较低错误代价。两模型的选择需要与概率估计、分类行动和结果解释的具体目标对应。')
h('引言')
p('心脏病分类模型的用途不仅是给出阳性或阴性判断，还包括估计风险、确定进一步检查的对象，以及描述临床测量与结局之间的关系。这些用途对模型提出不同要求：风险估计关注概率误差，筛查关注漏诊与误报的权衡，关联分析则要求系数具有明确尺度并对样本变化保持稳定。仅报告一个准确率或AUC，无法同时回答这些问题。因此，比较分类方法需要把排序、概率和行动三个层面联系起来，并解释各项证据如何支持最终选择。')
p('LDA从各类别的特征分布出发，估计类中心、共享协方差和类别先验，再由Bayes公式计算后验概率；逻辑回归直接拟合给定特征后的阳性概率，以线性评分描述log-odds。两者都能输出概率和线性边界，但线性结构的来源不同。LDA将相关结构纳入生成式模型，逻辑回归则通过条件似然估计系数，并能较直接地加入惩罚项和非线性基函数。对于同时具有连续、二元和分类输入的数据，这一区别会影响假设审计、模型修正与解释方式。')
p('本研究使用课程提供的心脏病数据，在相同预处理和验证框架内分别考察两种方法，再比较其性能、训练稳定性和错误代价。分析沿用参考文章从研究问题、方法到结果和讨论的组织方式，将性能与训练样本扰动下的稳定性作为不同证据呈现。除复现notebook中的基础实验外，研究增加模型专属实验、缺失处理敏感性和留一中心验证，以确定模型差异究竟来自估计方法，还是来自数据结构与分析决策。')
h('方法')
p('研究唯一数据来源为8. Linear-models/data/heart.csv。数据包含270条记录，其中120条为阳性、150条为阴性，来自Cleveland、Hungary、VA Long Beach和Switzerland。纳入age、sex、cp、trestbps、chol、fbs、restecg、thalach、exang、oldpeak、slope、ca和thal共13项输入；sample_id、record_id和site用于数据审计，num与heart_disease_present属于结局相关字段，均未进入预测器。按阳性标签分层，以随机种子2026进行80%/20%划分，得到216例开发记录与54例测试记录。')
p('连续变量age、trestbps、chol、thalach和oldpeak在训练折中采用中位数填补并标准化，其余变量采用众数填补及参照编码。预处理与模型组成同一Pipeline，每次验证均重新估计填补值、尺度和编码。主模型分别为C=1的L2惩罚逻辑回归和SVD求解的LDA，另设Gaussian NB与患病率基线。简版notebook使用全水平one-hot的实验单独复现，以区分编码变化与估计方法造成的差异。')
p('逻辑回归设log[p/(1−p)]=β₀+xᵀβ，通过最小化伯努利负对数似然并施加L2惩罚估计系数。C为惩罚强度的倒数，分别设为0.01、0.1、1、10和100；另用二次样条、3个结点检验连续变量函数形式。LDA设X|Y=k服从具有类均值μₖ和共享协方差Σ的高斯分布。比较类别对数密度时，共同的二次项相消，得到判别方向Σ⁻¹(μ₁−μ₀)。其专属实验检查类内偏度和协方差，并比较自动收缩及0.1、0.5、0.9的固定收缩强度。')
p('开发阶段采用5折、重复5次的分层交叉验证，以ROC-AUC、平均精确率AP、Brier分数和log loss评价排序与概率质量。另采用一次固定5折得到每例折外概率，在0.05至0.95间以0.005为步长搜索阈值，最小化5×FN+FP，同代价时选择较低阈值。逻辑回归与LDA分别冻结其阈值，测试时不再调整。该代价比下，校准概率对应的理论行动阈值为1/6；经验搜索同时受有限样本概率分布影响，因此不预设其必须等于理论值。')
p('数据处理敏感性包括将trestbps、chol、thalach中的零值改为缺失并增加连续变量缺失指示，以及去除高缺失ca和thal的信息。留一中心验证仅使用开发数据，每次将一个中心全部留出，以其他中心训练。训练稳定性分析进一步将开发集划分为训练池和固定54例探测集，对训练池进行200次逐记录bootstrap，每次重新拟合完整Pipeline，计算探测集逐例预测概率的标准差和重复拟合中曾跨越0.5阈值的病例比例。逻辑回归另报告重抽样系数的百分位区间，并通过加入带微小噪声的近重复年龄变量，对照C=1和C=10⁶下的系数与预测变化。最终测试采用1000次按结局分层的配对重抽样，在相同病例索引上计算两模型指标及其差值。')
h('结果')
p('数据审计显示，缺失集中在部分检查变量：ca缺失181例，thal缺失151例，slope缺失103例，分别占67.0%、55.9%和38.1%。其他输入也存在不同程度的缺失，因此预处理本身构成模型流程的重要部分，而不是训练前可统一完成的固定操作。缺失比例及中心构成见图1；全部字段的审计结果另列于独立补充材料。')
pic('01_missingness.png','图1　各输入变量的缺失比例。')
p('在相同折外验证协议下，主逻辑回归的AUC为0.828、Brier为0.171，主LDA分别为0.810和0.192。重复交叉验证进一步描述划分变化下的性能分布；Gaussian NB与患病率模型用于判断线性模型相对于简单参照的收益。由于阈值并不参与AUC计算，后续错误代价的变化不能用于解释排序能力的变化。模型开发验证与扩展实验结果见图2。')
pic('07_cv_and_extensions.png','图2　重复交叉验证的AUC分布与模型专属实验的折外Brier分数。')
p('LDA的类内协方差图呈现两类连续测量的尺度与相关结构，判别投影则显示这些输入合成后的评分分布（图3）。通过Σ⁻¹对中心差异加权，LDA降低高波动方向的贡献，并调整输入间的相关信息。收缩实验中，自动收缩的折外AUC为0.833、Brier为0.178，较主LDA的0.810和0.192改善；固定收缩0.5时Brier为0.178，而收缩0.9时增至0.205。收益并不随收缩增强而持续增加，说明保留类别相关结构与降低协方差估计波动之间需要平衡。')
pic('04_lda_covariance_projection.png','图3　开发集类内协方差及LDA判别投影。')
p('逻辑回归的正则化实验呈现另一种修正路径。C由0.01增至0.1时，折外Brier由0.199降至0.169；继续增至100后升至0.189，AUC也由C=0.1时的0.830降至0.806。弱惩罚没有改善预测，适度收缩提供了更好的概率表现。样条模型的Brier为0.167、AUC为0.829，相比主线性模型主要改善概率误差，而没有相应扩大排序优势。这表明增加函数灵活性的作用应通过多个指标判断，不能仅以模型项数或训练拟合程度评价。')
p('系数重抽样分布与近重复年龄实验进一步揭示解释稳定性与预测稳定性的区别（图4）。系数图以标准化数值输入和分类参照为基础，展示每个条件关联的方向及样本扰动范围；OR对应odds的乘数变化，连续变量按训练标准差解释。加入近重复年龄后，两列可以共同表示近似相同的年龄信息，尤其在较弱惩罚下允许权重重新分配。因此，单一系数变化必须与整体评分和验证性能共同阅读，而不能直接等同于年龄信息在预测中消失或增强。')
pic('05_logistic_coefficients.png','图4　逻辑回归系数的训练bootstrap中位数及95%百分位区间。')
p('改变缺失处理后，两模型的表现均出现变化。零值转缺失并增加指示变量时，逻辑回归Brier由0.171升至0.174，LDA由0.192升至0.198；删除ca与thal的信息后分别为0.178和0.194。上述处理没有改善主分析的概率误差，因而未取代预定流程。中心变化的影响更为突出：留出VA Long Beach时，LDA和逻辑回归的AUC分别为0.621和0.633；留出Hungary时分别为0.812和0.845。相同中心内两模型的差异小于这些中心间差异，说明模型表现与数据来源紧密相关。完整敏感性和中心验证图见独立补充材料。')
p('在固定开发探测集上，200次训练重抽样产生的LDA平均逐例概率标准差为0.156，逻辑回归为0.117；中位数分别为0.177和0.120。LDA有74.1%的探测记录在重复拟合中曾出现0.5阈值下的类别翻转，逻辑回归为63.0%（图5）。这两项结果均显示逻辑回归的输出对本次训练池抽样变化更集中。翻转比例统计的是200次拟合中是否至少发生一次跨阈值，故不能解释为单次拟合的错误率，也不能与最终测试错误数直接相加。')
pic('06_training_stability.png','图5　训练重抽样下固定探测集的概率波动与类别翻转比例。')
p('开发集代价曲线确定逻辑回归阈值为0.125、LDA为0.130（图6）。相较0.5阈值，较低行动阈值将更多记录归为阳性，体现漏诊代价为误报五倍的设定。两阈值确定后，模型以全部开发数据拟合，并直接用于54例测试记录；该阶段比较的是两套完整决策规则，而不只是两条概率曲线。')
pic('03_threshold_cost.png','图6　开发集折外概率的阈值与加权错误代价。')
p('最终测试中，逻辑回归AUC为0.843、AP为0.800，LDA分别为0.829和0.782；Brier分别为0.164和0.184，log loss分别为0.486和0.541。ROC与校准结果见图7。采用冻结阈值后，两者均检出24例阳性，没有漏诊；逻辑回归在30例阴性中产生17例误报，LDA产生14例误报，特异度分别为0.433和0.533，加权错误代价分别为17和14。由此，LDA在行动规则上的收益来自少3例误报，逻辑回归则在排序与整体概率误差上表现较好。配对bootstrap将相同测试记录用于计算模型差值，其完整分布区间列于补充材料。')
pic('02_test_roc_calibration.png','图7　固定测试集的ROC曲线与分箱校准曲线。')
h('讨论')
p('本研究显示，线性模型之间的比较不能压缩成单一性能排名。逻辑回归的测试AUC、AP、Brier及log loss均优于主LDA，训练重抽样的概率波动也较低；LDA则在冻结阈值下维持相同阳性检出数，并减少3例误报。前一组结果回答概率输出的质量，后一结果回答给定错误代价下的行动后果。两种结论可以同时成立，其差异来自评价目标，而不是结果之间相互矛盾。')
p('对于以风险概率为主要输出的任务，逻辑回归提供了直接的条件概率建模框架。正则化路径显示适度惩罚优于接近无惩罚拟合，样条则在不明显改变排序的情况下减少概率误差。这使正则化和函数形式检查成为其使用流程的一部分。系数解释同时具有明确的尺度要求：连续变量的单位、分类参照以及共同进入模型的变量决定了OR的含义。训练重抽样和近重复年龄实验将解释稳定性单独呈现，避免把较稳定的总体预测误认为每个系数也同样稳定。')
p('LDA的优势在于将中心差异和类内相关结构连接起来，并提供直观的判别投影。自动协方差收缩改善主LDA的开发表现，表明生成式框架的收益不仅取决于类别中心，也取决于协方差如何估计。与此同时，强收缩导致Brier上升，说明消除估计波动不能以过度抹平相关结构为代价。以LDA为候选方法时，类内分布、协方差估计及其收缩对照应与分类性能共同报告，而不应把“线性边界”当成已充分说明方法的依据。')
p('数据处理和中心验证把模型差异放回数据背景中。高缺失变量的去留、异常零值的处理及中心构成，都会改变模型接收到的信息；在本次分析中，两项缺失修正没有改善Brier，而留一中心的性能差异较大。这一结果提示，比较算法的同时必须审计数据生成与测量过程。随机分层验证和留一中心验证分别描述不同的验证问题，前者不能替代后者。')
p('据此，本研究将逻辑回归作为本次概率估计和训练扰动稳定性目标下的优先候选，将LDA保留为具有较低冻结决策代价的线性判别方案。最终采用哪一种方法，应先明确概率输出还是阈值行动是主要任务，再按相应指标选择完整流程。若代价比发生改变，阈值应在开发流程中重新确定；若需要解释某个变量，则应另行检查其尺度、相关结构和系数稳定性。这样的选择规则比依据一次AUC排名更能连接模型的统计结构与实际分析目标。')
h('参考文献')
for s in ['Al-Lamee R, et al. Percutaneous coronary intervention in stable angina (ORBITA). Lancet. 2018;391:31–40.','CRASH-3 trial collaborators. Effects of tranexamic acid in patients with acute traumatic brain injury. Lancet. 2019;394:1713–1723.','RECOVERY Collaborative Group. Tocilizumab in patients admitted to hospital with COVID-19. Lancet. 2021;397:1637–1645.','Goodall RL, et al. Evaluation of two short standardised regimens for rifampicin-resistant tuberculosis (STREAM stage 2). Lancet. 2022;400:1858–1868.','黄诗妍. UCI CTG片段分类中集成学习方法的性能与预测稳定性比较. 课程作业模板.','课程文件：data/heart.csv及线性模型、LDA与Logistic Regression实验notebook.']:p(s)
h('研究限制与解释边界')
p('本研究基于270条课程记录及54例测试记录，属于内部教学分析；结果不构成诊断、患者照护、临床部署或因果结论。中心标签不等于独立前瞻性队列，记录ID唯一也不证明患者完全独立。缺失机制未被识别，中位数、众数和零值处理均为分析策略。重复验证各折并不独立，折间标准差不是置信区间；训练bootstrap区间描述当前训练池和编码策略下的波动，测试区间条件于已拟合模型及分层重抽样。此前会话已查看测试结果，因此本次冻结流程不应描述为首次盲态测试。5:1代价为课程设定，单次较低代价不能证明临床获益或普遍优越。OR表示条件关联，不是概率倍数或因果效应；外部泛化仍需独立数据与目标人群校准。指定临床试验仅参考文章组织方式，本研究未采用其试验设计。')
# appendix retain only new experiment graphics, remove all planning
import io
a.add_heading('补充材料：本次心脏病数据实验的完整图形输出',0);a.add_paragraph('本文件仅收录使用data/heart.csv重新计算的实验结果，不包含planning历史输出。图中柱端数值保留原始指标尺度；原始CSV用于逐项核对。')
for e in old.element.body:
 if e.tag!=qn('w:p'):continue
 # appendix gets all main figures, includes converted tables absent in rewritten article
 for b in e.xpath('.//a:blip'):
  part=old.part.related_parts[b.get(qn('r:embed'))];a.add_picture(io.BytesIO(part.blob),width=Inches(6.2))
active=True
for e in oldapp.element.body:
 if e.tag!=qn('w:p'):continue
 txt=Paragraph(e,oldapp).text
 if txt.startswith('附录B'):break
 if txt and Paragraph(e,oldapp).style.name.startswith('Heading'):a.add_heading(txt,2)
 for b in e.xpath('.//a:blip'):
  part=oldapp.part.related_parts[b.get(qn('r:embed'))];a.add_picture(io.BytesIO(part.blob),width=Inches(6.2))
for i,para in enumerate(list(a.paragraphs)):
 if para._p.xpath('.//a:blip'):
  new=a.add_paragraph('补充图　开发验证、模型敏感性及完整逐折与阈值搜索结果。',style='Caption');para._p.addnext(new._p)
def export(doc,name):
 doc.styles['Normal'].font.name='Microsoft YaHei';doc.styles['Normal'].font.size=Pt(10.5);doc.save(O/(name+'.docx'))
 parts=['<!doctype html><meta charset="utf-8"><style>body{font-family:Microsoft YaHei;max-width:960px;margin:45px auto;line-height:1.9;color:#203040}p{text-align:justify;text-indent:2em}img{max-width:100%}h1,h2{color:#123c61}.caption{text-align:center;text-indent:0;font-size:14px}</style>']
 for e in doc.element.body:
  if e.tag!=qn('w:p'):continue
  pp=Paragraph(e,doc);tag='h2' if pp.style.name.startswith('Heading') or pp.style.name=='Title' else 'p'
  if pp.text:parts.append(f'<{tag} class="'+('caption' if pp.style.name=='Caption' else '')+'">'+html.escape(pp.text)+f'</{tag}>')
  for b in e.xpath('.//a:blip'):
   part=doc.part.related_parts[b.get(qn('r:embed'))];parts.append('<img src="data:'+part.content_type+';base64,'+base64.b64encode(part.blob).decode()+'">')
 (O/(name+'.html')).write_text('\n'.join(parts),encoding='utf8')
for name in ['LDA与Logistic_论文式正文','LDA与Logistic_正文详解修订版','LDA与Logistic_完整实验比较报告']:export(d,name)
for name in ['LDA与Logistic_独立附录_全部输出图形版','LDA与Logistic_补充材料']:export(a,name)
print('正文',len(d.paragraphs),'段落',len(d.inline_shapes),'图；附录',len(a.inline_shapes),'图；表格',len(d.tables)+len(a.tables))
