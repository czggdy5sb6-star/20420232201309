from pathlib import Path
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
root=Path(__file__).resolve().parent
path=root/'脊柱生物力学 SVM 实验报告.docx'
d=Document(path)
def after(anchor,text,style=None):
    p=d.add_paragraph(text,style)
    anchor._p.addnext(p._p)
    return p
def before(anchor,text,style=None):
    return anchor.insert_paragraph_before(text,style)
expansions=[
('候选线 b 偏移',[
'三条线的法向方向相同，因此比较隔离了截距移动的影响。截距偏移 0.6 时，最近点到边界的距离减少约 0.574 个标准化距离单位。这个差值说明，零训练误分会忽略边界贴近某一类的程度。比较最小距离会把注意力放在最先跨越边界的记录上。',
'对一个线性模型，输入变化在法向上的投影决定得分变化。若扰动的欧氏长度小于该点到边界的垂直距离，无论扰动方向如何，预测都维持原类别。这个几何关系也说明了使用标准化坐标的理由：距离应按同一套尺度定义。']),
('八点模型的支持向量',[
'固定标准化器使删除实验只改变参与拟合的点。V072 移除后，原来的约束仍界定同一解。V061 移除后，剩余点允许决策面重新定位，原八点得分随之变化。最大得分差用于衡量重拟合影响，得分差与样本到边界的几何距离使用不同定义。',
'同一个位置的两条相反标签满足 y·f=a 和 y·f=−a，其合页损失之和至少为 2。降低一个样本的损失时，另一个样本会产生代价。这个对照把标签冲突与边界表达能力分开：换核会改变可表达的函数，同一输入仍只有一个决策分数。']),
('线性目标为',[
'C 从 0.01 增至 1 时，验证 BA 从 0.500 升至 0.760；继续增至 100 时，训练误分从 37 降至 35，验证 BA 回落至 0.710。最宽的参考带出现在 C=0.01，同时出现最低的验证 BA。把间隔宽度与两类留出识别表现合起来考察，才能看见过强正则化的代价。',
'训练误分只记录分类符号是否正确。合页损失继续区分分对但靠近边界的记录，以及处于错误侧不同深度的记录。支持向量数则反映多少条训练记录具有非零对偶权重。三项指标分别描述不同性质。']),
('二维二次核的内积',[
'并列边界图使用同一批训练记录。线性边界以单一方向累加两个输入的贡献。二次核把平方项及交互项引入相似度，有机会形成弯曲的分界。RBF 决策分数由训练支持向量与当前输入的相似度加权求和，使不同区域的边界可以有不同走向。',
'固定 C=1 时，gamma 从 0.01 增至 1，验证 BA 从 0.500 升至 0.785；再增至 10，回落到 0.769。固定 gamma=10 时，C 的变化又改变了训练与验证表现的差距。两条切片分别隔离相似度衰减和违例惩罚，为二维网格上的联合选参提供依据。']),
('第一特征乘 100 后',[
'单位变换增加了第一输入在未经标准化的欧氏距离中的权重，于是同一个数值 gamma 对应新的相似度范围。训练均值和标准差随正比例变换同时乘 100，标准化坐标在浮点精度内一致。标准化参数由训练集确定，再直接应用到验证集和测试集。']),
('多数类基线为',[
'多数类规则的 AB 召回为 1，NO 召回为 0，两类等权后得到 0.500。测试集中，线性与 RBF 都判对 19 条 NO，RBF 多判对一条 AB。因而两者 BA 相差约 1.19 个百分点。测试 ROC-AUC 分别为 0.824 与 0.814。BA 使用零阈值下的类别判定，AUC 汇总不同阈值下的排序表现。']),
('双输入噪声达到',[
'扰动图的横轴采用各输入的训练标准差作为单位。相同的比例让两个输入按各自的离散程度变化，并使模型保持固定。翻转可以发生在两个方向，整体 BA 可能因部分记录的错误相互抵消而变化较小。联合阅读两项指标能区分总体识别和单条记录判定的变化。'])
]
for prefix,paragraphs in expansions:
    anchor=next(p for p in d.paragraphs if p.text.startswith(prefix))
    for txt in paragraphs:anchor=after(anchor,txt)
discussion=next(p for p in d.paragraphs if p.text=='声明与数据共享')
for label,txt in [
('几何证据怎样连接到留出评价','八点对照展示的是固定坐标度量下的最近点保障，完整训练集包含两类重叠。两种设置连起来解释了软间隔的作用：在保留较大间隔的同时，给无法达到单位间隔的样本分配损失。选参阶段用留出验证记录检查这一权衡是否改善了两类召回。'),
('从核函数选择到模型复核','RBF 配置通过课堂验证门槛后才进入保留测试。保留集上两个主要模型的差异集中在一条 AB 记录，线性模型同时获得较高的 AUC。若评价任务重视固定阈值下两类召回，报告 BA 与混淆计数；若评价跨阈值的排序，报告 AUC。'),
('输入扰动的解释','双输入和单输入扰动分别考察整组测量波动与一个指定测量的变化。单输入试验固定其他坐标，便于追踪模型对滑脱程度的响应。比较不同强度下的翻转曲线，可以观察分类在阈值附近的稳定性。')]:
    before(discussion,label,'Heading 2')
    before(discussion,txt)
titles=['两个预设输入的数据审计','八点子集的三条候选平行边界','固定标准化器的删点重训','同坐标反标签的软间隔对照','线性核的 C 路径','单位变换与训练内标准化','验证集分类表现','保留测试集分类表现']
headers=[
['输入','记录数','最小值','最大值','缺失数','训练 SD'],
['截距偏移','训练误分','最短带符号距离'],
['移除类型','记录 ID','权重差范数','截距绝对差','最大得分差'],
['C','误分数','总合页损失'],
['C','参考带宽','平均合页损失','训练误分','支持向量','验证 BA'],
['训练内标准化','第一输入尺度','验证 BA'],
['核','TN','FP','FN','TP','BA','AB 召回','NO 召回','AUC'],
['核','TN','FP','FN','TP','BA','AB 召回','NO 召回','AUC']]
fallback={'index':'输入','b_shift':'截距偏移','training_errors':'训练误分','min_signed_distance':'最短带符号距离','remove':'移除类型','sample_id':'记录 ID','delta_w':'权重差范数','delta_b':'截距绝对差','score_change_max':'最大得分差','errors':'误分数','total_hinge':'总合页损失'}
trans={'pelvic_incidence':'骨盆入射角','degree_spondylolisthesis':'滑脱程度','original':'原尺度','x1_times_100':'乘 100','True':'是','False':'否','linear':'线性','poly':'二次多项式','rbf':'RBF','non_sv':'非支持向量','sv':'支持向量'}
notes={0:'SD 为训练集标准差。输入保留来源数值尺度。',1:'距离以标准化空间为单位。',2:'得分差在原八条记录上计算。',4:'BA 为两类召回率的算术平均。线性参考带宽在标准化空间中计算。',6:'TN/FP 分别为正常记录的正确识别/误报数，FN/TP 分别为异常记录的漏判/正确识别数。AUC 指 ROC 曲线下面积。',7:'各核使用验证阶段冻结的配置。计数分母为 20 条正常和 42 条异常记录。'}
def add(parent,name,**attrs):
    x=OxmlElement('w:'+name)
    for k,v in attrs.items():x.set(qn('w:'+k),str(v))
    parent.append(x)
    return x
for i,table in enumerate(d.tables):
    table.style='Normal Table'
    table.alignment=WD_TABLE_ALIGNMENT.CENTER
    table.autofit=False
    cap=d.add_paragraph(f'表 {i+1}　{titles[i]}','Caption')
    table._tbl.addprevious(cap._p)
    cap.paragraph_format.keep_with_next=True
    for run in cap.runs:run.bold=True;run.font.color.rgb=RGBColor.from_string('173649')
    if i in notes:
        note=d.add_paragraph(notes[i])
        table._tbl.addnext(note._p)
        for run in note.runs:run.font.size=Pt(9);run.font.color.rgb=RGBColor.from_string('4C5B63')
    pr=table._tbl.tblPr
    borders=add(pr,'tblBorders')
    for edge in ['top','left','bottom','right','insideH','insideV']:
        add(borders,edge,val='single' if edge in ['top','bottom'] else 'nil',sz=9,color='254252')
    margins=add(pr,'tblCellMar')
    for edge in ['top','bottom','left','right']:add(margins,edge,w=75,type='dxa')
    count=len(table.columns)
    widths=([2.6,.9,.9,.9,.9,1.35,1.65,1.65,1.25] if count==9 else ([3.6]+[(16.6-3.6)/(count-1)]*(count-1)))
    for col,w in zip(table.columns,widths):col.width=Cm(w)
    for row_index,row in enumerate(table.rows):
        add(row._tr.get_or_add_trPr(),'cantSplit')
        if row_index==0:add(row._tr.get_or_add_trPr(),'tblHeader')
        for j,(cell,w) in enumerate(zip(row.cells,widths)):
            cell.width=Cm(w)
            cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if row_index==0:
                cell.text=headers[i][j] if len(headers[i])==count else fallback.get(cell.text,cell.text)
                add(add(cell._tc.get_or_add_tcPr(),'tcBorders'),'bottom',val='single',sz=5,color='82939B')
            else:cell.text=trans.get(cell.text,cell.text)
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.space_before=Pt(1)
                paragraph.paragraph_format.space_after=Pt(1)
                paragraph.paragraph_format.keep_with_next=row_index<len(table.rows)-1
                paragraph.alignment=WD_ALIGN_PARAGRAPH.LEFT if j==0 else (WD_ALIGN_PARAGRAPH.CENTER if row_index==0 else WD_ALIGN_PARAGRAPH.RIGHT)
                for run in paragraph.runs:
                    run.font.size=Pt(9)
                    run.bold=row_index==0
                    run.font.color.rgb=RGBColor.from_string('173649' if row_index==0 else '24343D')
target=root/'脊柱生物力学 SVM 实验报告（讨论与排版修订）.docx'
d.save(target)
check=Document(target)
assert len(check.tables)==8 and len(check.inline_shapes)==9
assert sum(p.text.startswith('表 ') for p in check.paragraphs)==8
print(target, len(check.paragraphs),len(check.tables),len(check.inline_shapes))
for table in check.tables:print([c.text for c in table.rows[0].cells])
