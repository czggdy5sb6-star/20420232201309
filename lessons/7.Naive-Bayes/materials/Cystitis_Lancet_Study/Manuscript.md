## 六项症状预测膀胱炎症标签：专家设计病例的朴素贝叶斯模型、概率质量与泛化边界

作者：待填写。研究性质：公开教学数据的可复现二次分析；本稿按The Lancet Articles的结构与双栏版式组织，未投稿，非该刊发表文章。

## Summary

Background 尿急、排尿痛与尿道灼痛可提示下尿路疾病，但高分预测是否反映可信临床能力仍取决于数据来源与验证设计。本研究评价六项症状预测专家给定膀胱炎症标签的表现及其适用边界。

Methods 仅使用项目data目录的Acute Inflammations数据，保留120条记录和固定72/24/24划分。体温≥38℃转为发热，与另外五症状组成Bernoulli输入。训练集加一平滑估计先验及似然；验证集按既定规则选阈值0.5；主模型不重训。复现两个notebook全部分析并在开发集增加按模式留组验证、逻辑回归对照、症状消融及平滑敏感性。

Findings 固定测试24条：TN=12、FP=0、FN=0、TP=12；accuracy=1.000，ROC-AUC=1.000，AP=1.000，log loss=0.07449，Brier=0.01264。 BernoulliNB row_stratified_5fold accuracy=1.000, log loss=0.124；BernoulliNB leave_profile_out accuracy=0.552, log loss=1.316；LogisticRegression row_stratified_5fold accuracy=1.000, log loss=0.147；LogisticRegression leave_profile_out accuracy=0.646, log loss=0.566

Interpretation 朴素贝叶斯适合作为下一轮离线方法比较的可解释基线。高固定测试分数主要支持已见模式中的专家标签重现，不支持真实患者诊断、因果解释或临床部署。

Funding 无外部资助信息；未声称存在资助。

## Research in context

Evidence before this study 2026年11月12日通过网络检索EAU、NICE、UCI及预测模型报告规范；检索词包括cystitis symptoms diagnosis、Acute Inflammations及TRIPOD+AI。这是定向背景检索，非系统综述。EAU强调症状史、阴道症状排除及系统性感染征象；NICE明确单一症状或组合并非完全可靠。[1–3]

Added value of this study 同时检查判别、阈值、概率损失与症状组合覆盖，完整保留两版notebook的不同查询和冗余实验，并将原教学材料转化为研究假设、分析规程与局限性证据。

Implications of all available evidence 应保留离线基线，优先验证新组合、测量误差和独立临床样本；不把专家设计病例上的完美分类解释为临床效果。

## Introduction

膀胱炎诊断需要把局部尿路症状放在具体临床背景中判断。EAU将发热、寒战、腰胁痛等系统表现与局限性膀胱炎区分，NICE强调其他病因与警示征象的排除。[1,2] 本数据没有性别、年龄、妊娠、阴道症状、尿培养或随访，因此研究对象是既有标签而非经培养确认的感染。

Acute Inflammations由专家设计潜在病例，用于专家系统测试。[3] 对这类小数据，模型既可能学习症状与标签的规则关系，也可能因训练测试共享少数模式而高估泛化。本研究将“能否拟合标签”与“是否值得信任”作为相连但不同的问题，重点评价信息压缩、条件独立与验证单位。

## Methods

Study design and data 仅读取data/student的训练、验证、测试特征及data/teacher的测试标签，按sample_id一对一关联。三个集合ID无交集，保留重复记录；不从assets读取实验数据，不引入其他疾病数据。原始连续体温保留用于审计，但六输入模型只用其发热派生项。

Model and statistical analysis 对类别c，πc=nc/n，θjc=(njc+1)/(nc+2)，后验正比于πc乘以各项θjc^xj(1−θjc)^(1−xj)。这是计数型生成模型，不是以梯度优化交叉熵训练。阈值将后验映射为标签。评价accuracy、sensitivity、specificity、precision、F1、ROC-AUC、AP、log loss和Brier，明确各自分母与含义。

Validation and robustness 固定测试此前已被教材作者查看，本研究为回顾性复现，不宣称前瞻冻结或盲测。Wilson区间仅作二项近似演示。新增探索限于96条开发记录：五折分层验证及按六位症状模式留一组验证，固定C=1逻辑回归对照；单项消融及alpha敏感性不用于替换主模型。没有估计因果效应或开展多重症状显著性筛选。

Ethics and role of funding 使用本地公开专家设计数据，无新增受试者招募。未虚构伦理审批号、患者同意、试验注册或资助方。

## Results

Data audit 120条中膀胱炎症标签阳性59、阴性61；训练阳性35/72，验证和测试各12/24。完整原始输入有99种组合，体温二值化后仅9种。测试24/24条的二元模式均在训练出现。重复不是自动泄漏的证明，却限制了可推论的独立信息量。

Model fitting and predictive performance 查询000111及旧版000110的后验均在全实验附录列出，手算与程序一致。主模型在验证集优于先验基线；阈值路径显示敏感度与特异度的取舍。固定测试24条：TN=12、FP=0、FN=0、TP=12；accuracy=1.000，ROC-AUC=1.000，AP=1.000，log loss=0.07449，Brier=0.01264。 当24/24分类正确时Wilson准确率下限约86.2%；12/12时敏感度或特异度下限约75.8%，而独立抽样假设仍未得到保证。

![](figures\01_validation.png)

Figure 1 验证集ROC、PR与可靠性图。气泡大小对应箱内记录数；校准图不是外部概率验证。

Probability and dependence 严格递增概率变换保留排序，改变概率损失。腰痛副本与恶心副本在不同实验中分别检查，均不代表新增信息。64种向量穷举为模型设计空间审计。原notebook交叉熵、MSE与低患病率示例只作数学论证，不计入120条样本。

Additional exploratory analyses BernoulliNB row_stratified_5fold accuracy=1.000, log loss=0.124；BernoulliNB leave_profile_out accuracy=0.552, log loss=1.316；LogisticRegression row_stratified_5fold accuracy=1.000, log loss=0.147；LogisticRegression leave_profile_out accuracy=0.646, log loss=0.566。该比较直接检查随机分行与新模式预测是否产生不同结论。单项消融结果见Figure 3及附表，改变特征会改变模型结构，不能据此宣称症状有独立病因作用。

![](figures\02_robustness.png)

Figure 2 测量误差下准确率均值和5%–95%模拟分位，以及开发集折外验证。两种验证难度不同，均非外部患者队列。

![](figures\03_ablation.png)

Figure 3 留一症状消融的验证log loss；所有拟合仅使用原72条训练记录。

## Discussion

本研究最明确的发现是：六症状模型能够重现既有专家标签，但固定测试表现与信任范围并不等价。二值化使99种原始组合压缩为9种，测试模式全部已见，因此测试主要考察已见组合的重复而非新组合。高AUC不能证明概率已校准，准确率也无法体现低患病率场景的阳性预测负担。

条件独立是建模近似，不是数据已证明的事实。复制症状会重复计入似然信息；其损害不必在一次复制时表现在accuracy上，却可以改变概率。保留NB作为可解释基线有助于对照更复杂模型；新增逻辑回归和留组验证提供方法线索，但没有给出部署授权。

局限包括样本小、专家生成、患者独立性未知、只有9种二元模式、同源开发与固定测试以及缺少临床参照标准。无法开展按年龄、性别或中心的公平性评价，不能估计治疗收益或患者预后。重复记录使经典区间可能过窄，模拟翻转概率也不等于真实测量误差率。新增探索属于事后分析，未进行独立外部确认。

下一步应优先收集明确人群、连续入组、独立参照标准的真实病例，预先规定样本量、模型、阈值和缺失值处理，再作时间或中心外部验证；同时检查未见症状组合、校准及临床净获益。本地结果支持继续离线比较与验证，不足以支持症状自动诊断。

## Contributors / Declaration of interests / Data sharing

作者信息和利益冲突声明待实际作者核实填写；不虚构署名。全部本地分析代码、CSV数值、图和notebook复现记录随稿提供。数据来源为UCI Acute Inflammations，转换为发热二元项并保留原有行划分。[3]

## References

1 European Association of Urology. EAU Guidelines on Urological Infections. https://uroweb.org/guidelines/urological-infections/chapter/the-guideline (accessed Nov 12, 2026).

2 NICE. Quality statement 1: Diagnosing urinary tract infections in women under 65. https://www.nice.org.uk/guidance/qs90/chapter/Quality-statement-1-Diagnosing-urinary-tract-infections-in-women-under-65 (accessed Nov 12, 2026).

3 Czerniak J. Acute Inflammations. UCI Machine Learning Repository. doi:10.24432/C5V59S.

4 Collins GS, et al. TRIPOD+AI statement: updated guidance for reporting clinical prediction models that use regression or machine learning methods. BMJ 2024;385:e078378. doi:10.1136/bmj-2023-078378.

版式参照：用户提供四篇The Lancet PDF，PIIS0140673617327149、PIIS0140673619322330、PIIS0140673621006760、PIIS0140673622020785。只借鉴结构与版式，不沿用其疾病试验设计或结果。