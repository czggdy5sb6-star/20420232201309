from pathlib import Path
from docx import Document
from docx.shared import Mm,Pt
from docx.oxml.ns import qn
r=Path('作业output')
d=Document(r/'脊柱生物力学 SVM 实验报告（讨论与排版修订）.docx')
def add_before(prefix, title, text):
    a=next(p for p in d.paragraphs if p.text.startswith(prefix))
    a.insert_paragraph_before(title,'Heading 2')
    a.insert_paragraph_before(text)
headings=[('数据与候选边界','1  数据与几何｜分类正确后，怎样比较边界？'),('支持向量、合页损失与 C','2  从硬间隔到软间隔｜哪些点决定边界？'),('核、gamma 与尺度','3  模型表示与输入尺度｜怎样比较非线性？'),('冻结方案、留出表现与扰动','4  冻结与测试｜两类记录识别得怎样？')]
for a,b in headings:
    next(p for p in d.paragraphs if p.text==a).runs[0].text=b
for prefix,title,txt in [
('1  数据','研究路线','从完整训练散点提出问题，在八点子集上隔离几何机制，再回到完整训练集比较 C、核和尺度。验证集负责选择配置，冻结后在保留集复核，最后针对固定模型评估输入扰动。'),
('2  从','由候选边界转向约束样本','既然最近点区分了三个零误分候选，下一步就检验改变约束点能否改变解。删点实验沿用同一标准化器，将变化归因于训练样本的移除。'),
('3  模型','由线性容错转向模型表示','线性 C 路径展示了违例权重能改变带宽和验证表现。下一步固定数据和预处理，检验改变核与相似度范围能带来怎样的变化。单位变换是独立的尺度对照，支撑对距离型核的解释。'),
('4  冻结','从参数对照转向评价','网格结果只用于验证阶段。冻结规则先确定设置与课堂门槛，再用保留数据检查两类召回。测试计数与后续扰动实验分别描述原始输入表现和输入变化下的响应。'),
('双输入噪声达到','5  固定模型的稳定性｜哪些判定会翻转？','在同一模型上对输入加入定义明确的扰动，比较预测翻转和两类平均表现。模型参数沿用冻结阶段。')]:
    add_before(prefix,title,txt)
# Move stability heading before its two figures.
p=next(x for x in d.paragraphs if x.text.startswith('5  固定'))
q=next(x for x in d.paragraphs if x.text.startswith('在同一模型上'))
cap=next(x for x in d.paragraphs if x.text.startswith('图8'))
img=cap._p.getprevious()
img.addprevious(p._p);img.addprevious(q._p)
for i,names in {1:['截距偏移','实际截距 b','训练误分','最短带符号距离'],3:['C','训练误分','总合页损失','支持向量数']}.items():
    for cell,name in zip(d.tables[i].rows[0].cells,names):
        cell.paragraphs[0].runs[0].text=name
target=r/'脊柱生物力学 SVM 研究报告（研究链重编）.docx'
d.save(target)
assert len(Document(target).tables)==8 and len(Document(target).inline_shapes)==9
g=Document()
s=g.sections[0];s.page_width=Mm(210);s.page_height=Mm(297)
s.left_margin=s.right_margin=Mm(23)
for name in ['Normal','Title','Heading 1','Heading 2']:
    st=g.styles[name];st.font.name='Microsoft YaHei'
    st.element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'),'Microsoft YaHei')
g.styles['Normal'].font.size=Pt(11)
g.add_heading('SVM 实验顺序与证据衔接',0)
g.add_paragraph('同一份 UCI 原始数据，两项预设输入，seed 9 固定划分。主线从“边界怎样形成”推进到“固定模型在保留记录和输入变化下表现怎样”。')
steps=[
('1  审计与散点图','186 条训练记录的完整散点显示两类在低滑脱值区域重叠。','从训练集构造八点可分子集，先在简化设置中比较几何，再回到完整训练集研究重叠。'),
('2  候选线与几何距离','三个候选均零误分，居中线的最近点距离为 0.957，两侧为 0.383。','零误分无法选定唯一边界。最近点提供了删点对照的对象，下一步检验哪些约束点真正影响当前拟合。'),
('3  删点与矛盾标签','固定 scaler 后，删除 V072 的最大分数变化为 0，删除 V061 为 0.4275。同坐标相反标签要求冲突。','用支持向量解释边界的局部约束，再用反标签和合页损失解释为什么完整数据需要允许违例，由此引出 C 路径。'),
('4  完整训练集上的 C 路径','C 从 0.01 增至 100，带宽从 12.414 收缩到 0.489。验证 BA 在 C=1 时最高。','同时保留训练损失和验证指标。线性结果建立受控基准，接下来比较改变模型表示所带来的变化。'),
('5  核、gamma 与单位变换','固定 gamma=10 时，提高 C 使训练 BA 上升而验证 BA 下降。第一特征乘 100 后，训练内标准化将最大得分差降到浮点精度。','用固定参数切片解释 C 和 gamma，再用网格冻结配置。尺度实验可与核比较并行，回答相同数值 gamma 在不同坐标尺度下代表什么。'),
('6  冻结配置与保留测试','验证阶段冻结线性 C=1、RBF C=10 且 gamma=10。测试时两者均识别 19 条 NO，分别识别 30 和 31 条 AB。','锁定模型与阈值，保存无扰动预测作为扰动实验的参照。BA 与 AUC 分开解释，测试结果用于描述冻结模型的行为。'),
('7  双输入和单输入扰动','双输入噪声达到训练 SD 的 20% 时，线性与 RBF 翻转率约为 12.1% 与 22.0%。单变量对照只改变滑脱程度。','双输入回答联合波动下的敏感度，单输入回答指定测量变化的影响。下一轮可按无扰动得分离零阈值的远近分组，检查翻转集中在哪些记录。')]
for title, finding, link in steps:
    g.add_heading(title,1)
    g.add_paragraph('所得证据　'+finding)
    g.add_paragraph('对下一步的帮助　'+link)
g.add_heading('报告如何使用这条证据链',1)
g.add_paragraph('引言提出边界形成与留出表现两个问题。方法先定义固定划分、标准化范围和冻结规则。结果依次呈现几何约束、容错与模型表示、留出评价、固定模型扰动。讨论把每组证据连回研究问题。')
g.add_heading('文末说明',1)
g.add_paragraph('八点和反标签用于机制对照。人工扰动结果取决于规定的噪声模型。下一轮分组分析是待验证问题，同源保留集结果的适用范围见主报告。')
path=r/'SVM 实验顺序与证据衔接说明.docx';g.save(path)
assert sum(p.text.startswith('对下一步的帮助') for p in Document(path).paragraphs)==7
print(target,path)
