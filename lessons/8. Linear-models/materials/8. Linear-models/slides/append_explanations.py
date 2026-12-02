from pathlib import Path
from pptx import Presentation
from pptx.util import Inches,Pt
from pptx.dml.color import RGBColor
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import numpy as np
base=Path('8. Linear-models'); out=base/'slides'; assets=base/'assets/pbl-linear-models-lda-logistic-regression'
p=Presentation(out/'linear-models-pbl-intro.pptx')
def box(s,x,y,w,h,text,size=22,color='243750'):
 t=s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)).text_frame;t.word_wrap=True
 for i,line in enumerate(text.split('\n')):
  q=t.paragraphs[0] if i==0 else t.add_paragraph();q.text=line;q.font.name='Microsoft YaHei';q.font.size=Pt(size);q.font.color.rgb=RGBColor.from_string(color);q.space_after=Pt(13)
 return t
def slide(title,body,eq=None,img=None):
 s=p.slides.add_slide(p.slide_layouts[0]);s.background.fill.solid();s.background.fill.fore_color.rgb=RGBColor.from_string('F5F7FB')
 box(s,.5,.25,12.3,.7,title,29,'123C61')
 if img:
  box(s,.55,1.1,4.05,5.5,body,19)
  s.shapes.add_picture(str(img),Inches(4.8),Inches(1.25),width=Inches(7.9))
 else:
  box(s,.65,1.2,12,4.7,body,23)
  if eq: box(s,.7,5.7,11.9,1.05,eq,23,'007F82')
 box(s,.6,7.06,12,.25,f'第8讲 · 补充讲解与问题解答                                      {len(p.slides):02d}  |  原15页完整保留',10)
 return s
x=np.linspace(-5,5,250); fig,ax=plt.subplots(1,3,figsize=(12,4))
ax[0].plot(x,.5+.65*x);ax[0].axhline(0,color='grey',ls=':');ax[0].axhline(1,color='grey',ls=':');ax[0].set_title('OLS: unrestricted output')
ax[1].plot(x,1/(1+np.exp(-x)));ax[1].axhline(1/6,color='orange',ls='--');ax[1].set_title('Logistic: sigmoid & cost threshold')
for m in [-1,1]: ax[2].plot(x,np.exp(-(x-m)**2/2)/np.sqrt(2*np.pi),label=f'mean={m}')
ax[2].legend();ax[2].set_title('LDA: class-conditional densities')
for a in ax:a.set_xlabel('score / feature');a.grid(alpha=.2)
fig.tight_layout();fig.savefig(out/'model-intuition.png',dpi=180);plt.close(fig)
slide('补充导读｜从线性评分到医学决策','阅读顺序：线性回归基础 → Logistic 推导 → LDA 推导 → 比较 → 八问解答与案例。\n统一记号：n 为样本数，d 为编码后特征数，K 为类别数；增广设计矩阵 X 含截距。\n图示是原理示意；后面的案例图来自本目录已有教学分析。',img=out/'model-intuition.png')
slides=[
('线性模型：线性究竟指什么？','对参数线性：ŷ=β₀+Σβⱼφⱼ(x)，φ 可以是原变量、平方项、样条或交互项。\n普通线性回归预测连续结局，如血压或药物浓度；LDA 与 Logistic 用于分类。\n在原始特征中使用线性项，分类边界为超平面；使用非线性特征后，原空间边界可以弯曲。','“线性”约束的是参数组合；并不要求每个输入都只能一次方。'),
('线性回归推导①｜从误差到最小二乘','设 y=Xβ+ε，E(ε|X)=0；最小化残差平方和，使整体预测偏差尽量小。\n展开：L=(y−Xβ)ᵀ(y−Xβ)。求导得 ∇L=−2Xᵀ(y−Xβ)。\n令梯度为零得到正规方程。满列秩时唯一解；秩不足时使用伪逆或正则化。','XᵀXβ̂=Xᵀy；  β̂=(XᵀX)⁻¹Xᵀy'),
('线性回归推导②｜概率、几何与推断','若 ε 独立且服从 N(0,σ²)，负对数似然等于常数加 SSE/(2σ²)，最大似然等价于最小二乘。\n几何上：ŷ 是 y 在 X 列空间的正交投影，残差与所有设计列正交。\n同方差下 Var(β̂|X)=σ²(XᵀX)⁻¹；异方差时用稳健标准误。\n正态误差用于有限样本精确推断，并非计算 OLS 或无偏性的必要条件。',None),
('线性回归的应用、限制与修复','应用：连续生理指标预测、调整协变量后的关联分析、可解释基线。\n限制：遗漏变量、异常值、异方差、共线性、外推和相关观测；重复测量需考虑相关结构。\nRidge 加 λ||β||²稳定共线性；Lasso 加 λ||β||₁可稀疏化；λ 在开发集内选择。\n把0/1标签直接做OLS会出现小于0或大于1的预测，且方差 p(1−p) 随输入变化。',None),
('Logistic 推导①｜为什么从 odds 出发？','二分类 Y|x~Bernoulli(p)。概率限制在0到1，odds=p/(1−p)在0到∞。\n令 log-odds 等于线性评分 z=β₀+xᵀβ，解方程得到 sigmoid。\n其假设是条件 log-odds 的函数形式；不要求每类 X 正态，也不要求 X 彼此独立。','log[p/(1−p)]=z  ⇒  p=eᶻ/(1+eᶻ)=σ(z)'),
('Logistic 推导②｜从似然到交叉熵','独立样本的条件似然为 Π pᵢʸⁱ(1−pᵢ)¹⁻ʸⁱ；取负对数把乘积变成求和。\n预测为阳性却给很小概率时，−log(p)产生大惩罚；置信而错误的预测尤其昂贵。\n最优系数同时平衡所有样本，通常没有闭式解。','L(β)=−Σ[yᵢlog pᵢ+(1−yᵢ)log(1−pᵢ)]'),
('Logistic 推导③｜梯度、曲率与求解','含截距的设计矩阵下：∇L=Xᵀ(p−y)，H=XᵀWX，Wᵢᵢ=pᵢ(1−pᵢ)。\nH 半正定，所以目标凸；Newton / IRLS 用局部曲率更新，实践中也用拟牛顿法。\n加入 L2 惩罚可稳定解，通常不惩罚截距；标准化有助于公平施加惩罚。\n完全分离时无惩罚 MLE 可发散；凸不保证一定存在有限且唯一的解。','βnew=βold−H⁻¹∇L；实际数值实现解线性方程而非显式求逆。'),
('Logistic 解释与适用边界','其他变量固定时，xⱼ增加Δ，odds 乘以 exp(βⱼΔ)。标准化后一个单位就是一个训练集标准差。\n例：OR=2，基线 p=0.20，则新 odds=0.50，新 p=1/3，而非0.40。\n适合风险概率、二分类基线和关联分析；非线性可加样条，交互效应需明确建模。\n小样本、高维、分离、标签偏差和分布漂移会影响估计与校准；OR不能直接解释为因果。',None),
('LDA 推导①｜先描述每类特征分布','假设 X|Y=k~N(μₖ,Σ)，各类共享正定协方差 Σ；πₖ=P(Y=k)。\n均值描述中心，协方差描述类内尺度和相关，先验描述观察某类的基准机会。\n先估计这些生成式参数，再把观察到的 x 对每类的支持程度转为后验。','P(Y=k|x)=πₖ fₖ(x) / Σⱼπⱼ fⱼ(x)'),
('LDA 推导②｜展开高斯密度','log[πₖfₖ(x)]=logπₖ−½log|Σ|−½(x−μₖ)ᵀΣ⁻¹(x−μₖ)+常数。\n展开得到 −½xᵀΣ⁻¹x+xᵀΣ⁻¹μₖ−½μₖᵀΣ⁻¹μₖ+logπₖ。\n共享Σ时，第一个二次项和行列式项对所有类别相同，比较时抵消。','δₖ(x)=xᵀΣ⁻¹μₖ−½μₖᵀΣ⁻¹μₖ+logπₖ'),
('LDA 推导③｜边界与 Logistic 的联系','二类时 log[P(1|x)/P(0|x)]=δ₁−δ₀=b+xᵀw。\nw=Σ⁻¹(μ₁−μ₀)；b=−½(μ₁ᵀΣ⁻¹μ₁−μ₀ᵀΣ⁻¹μ₀)+log(π₁/π₀)。\n因此 LDA 的二类 posterior 也等于 sigmoid(b+xᵀw)。\n同样的概率函数形式，参数估计来源不同；样本有限或假设偏离时结果不必相同。','边界：b+xᵀw=log[t/(1−t)]'),
('LDA 推导④｜参数怎样估计？','μ̂ₖ 为第 k 类样本均值，π̂ₖ=nₖ/n。\n合并类内协方差：S=ΣₖΣᵢ∈ₖ(xᵢ−μ̂ₖ)(xᵢ−μ̂ₖ)ᵀ/(n−K)。\n上述是常用无偏估计；高斯联合似然的协方差 MLE 分母为 n。\n高维或近共线时矩阵不稳定；用收缩 Σλ=(1−λ)S+λτI、降维或SVD求解。',None),
('LDA 的投影直觉与限制','Fisher 方向最大化类间差异/类内波动：(wᵀ(μ₁−μ₀))²/(wᵀSw)。\n其方向正比 S⁻¹(μ₁−μ₀)：中心差异大、类内噪声小的方向更有判别力。\n多分类最多有 K−1 个判别投影；这里的 LDA 是线性判别分析，不是主题模型。\n混合变量中的 one-hot 不可能严格服从连续多元高斯；仍可作近似预测，但须检验概率质量。',None),
('共享协方差不成立：QDA 与参数代价','QDA 给每类一个 Σₖ，二次项不能抵消，边界一般为二次曲面。\nLogistic：K=2 时 d+1 个参数。LDA：2d+d(d+1)/2+1。\nQDA：2d+d(d+1)+1；更灵活也更耗样本，不能仅凭灵活性断言更好。\n这些是分布模型自由参数数目；收缩影响有效复杂度，不能直接等同于过拟合程度。',None),
('三类方法对比｜目标决定选择','线性回归：建模 E(Y|X)，最小化平方损失；连续结局，可用 RMSE/MAE。\nLogistic：建模 P(Y|X)，最小化交叉熵；系数直接决定条件 log-odds。\nLDA：建模 P(X|Y) 与先验，再由 Bayes 得到分类概率；估计均值和共享协方差。\nLDA 假设可信时可以有效利用分布结构；Logistic少规定X的分布，但仍可能函数形式错误。',None),
('核心问题1—2｜对象、评分和边界','对象：Logistic直接拟合条件标签概率；LDA先拟合各类别的特征分布。\n共同评分 z=β₀+xᵀβ；阈值 t 对应 z=logit(t)，改变阈值平移边界而不重新拟合系数。\n比较系数前先明确单位、标准化、分类参照和其他协变量；不能按绝对值直接排名重要性。\n两种方法都能输出概率，也都可以有线性边界；这两点不能用来区分建模思想。',None),
('核心问题3｜one-hot 后到底多少参数？','按配套字典：6个连续/数值变量（含major_vessels）+3个二元变量。\n四组分类变量 chest_pain / resting_ecg / st_slope / thal 的水平数为4/3/3/3。\n每组丢一个参照：d=6+3+(3+2+2+2)=18；Logistic为19个系数（含截距）。\n二类LDA：36个均值+171个协方差+1个先验=208；QDA为379。\n完整one-hot加截距会线性依赖；折内缺失水平、编码策略或数值秩改变时应重新核对。',None),
('核心问题4｜概率从哪里来？假设如何承压？','Logistic：输入→线性logit→sigmoid；检查连续变量logit线性、交互和分离问题。\nLDA：输入→类条件密度×先验→归一化；检查类内偏态、异常值、协方差差异与矩阵条件。\n可用变换、收缩、样条或QDA做敏感性对照，并在相同开发协议下比较。\n假设偏离不等于立刻弃用；要看偏离怎样影响区分、概率、错误代价及稳定性。',None),
('核心问题5｜评价不能只报一个分数','ROC-AUC衡量随机阳性排在随机阴性前的概率；PR指标更关注阳性检出，受患病率影响。\nBrier=mean((p−y)²)，log loss惩罚自信错误；二者反映综合概率质量，不能单独证明校准。\n校准曲线看预测概率与观察频率的一致性；灵敏度、特异度与混淆矩阵依赖阈值。\nBootstrap给内部不确定性；模型差异宜同一批样本配对重采样，不能据微小差值宣布胜负。',None),
('核心问题6｜推导漏诊代价对应的阈值','预测阳性的条件期望代价为 C_FP(1−p)；预测阴性为 C_FN p。\n当 C_FP(1−p)<C_FN p 时选择阳性，故 t=C_FP/(C_FP+C_FN)。\n本例 C_FN=5、C_FP=1，理想阈值为1/6≈0.167；需要目标人群概率已校准、代价固定。\n实际用开发集OOF概率选择阈值并冻结；经验最优阈值可不同于1/6，且有抽样不确定性。','降低阈值一般减少FN、增加FP；不改变原始概率、排序和AUC。'),
('核心问题7｜稳定性与系数解释','两个高度相关特征可以互相替代：权重分配大幅变化，总评分却接近。\n用开发集bootstrap观察系数符号、区间与预测表现；预处理也要在重采样中重新拟合。\n正则化可提高数值稳定性，但引入收缩，不能消除混杂或证明机制。\nOR须说明单位、参照、其他变量固定；关联受选择偏差、测量误差和混杂影响。',None),
('核心问题8｜临床与因果边界','本案例是270条教学数据：120阳性、150阴性；内部结果不能代表真实部署获益。\n不从OR推导致病机制；不从一个LDA posterior推导个体必然结局。\n临床推广还需独立时空外部验证、目标人群校准、亚组分析及实际决策效益评估。\n因果问题须另行定义干预、混杂控制和识别假设；预测准确率无法替代这些条件。',None),
('案例协议｜怎样避免泄漏？','分层80/20，random_state=2026：开发216例，最终测试54例（24阳性、30阴性）。\n每个CV训练折拟合标准化与one-hot→训练模型→仅转换验证折→得到OOF预测。\n开发集比较模型、选择阈值；冻结预处理、超参数和指标后，测试集只作最终评价。\nID和结局列不可作为输入；先用全数据标准化也使用了验证/测试信息，属于泄漏。',None),
]
for a,b,c in slides:slide(a,b,c)
for title,img,body in [
 ('案例证据①｜开发集模型比较','packet-b-model-comparison.png','图为已有开发集教学分析。\n同时观察AUC、Brier和log loss；不能用单一排名替代假设判断。\n重复CV各折并非独立样本，误差线不自动等于独立外部验证区间。'),
 ('案例证据②｜系数与阈值','packet-c-coefficients-and-thresholds.png','图为配套已生成结果。\n系数解释需结合尺度、参照和共线性。\n阈值选择发生在development，选择后冻结；低阈值体现漏诊代价更高。'),
 ('案例证据③｜测试区分与概率','packet-d-roc-calibration-confusion.png','图为已有locked-test结果，非本次重新训练。\n54例测试集较小，曲线和分箱会波动。\n混淆矩阵必须与模型各自冻结阈值一起解读。')]:
 slide(title,body,img=assets/img)
slide('测试数值解答｜为什么准确率不能决定选择？','Logistic：AUC 0.908，Brier 0.111，阈值0.14；TN/FP/FN/TP=15/15/1/23，代价20。\nLDA：AUC 0.906，Brier 0.116，阈值0.11；TN/FP/FN/TP=18/12/1/23，代价17。\nGaussian NB：准确率0.852最高，但FN=4、FP=4，代价24，高于前两者。\nLDA在这次测试代价较低，但单次小测试集无法证明普遍优越；AUC相差约0.003更不足以排名。','来源：packet-d-locked-test.csv；代价=5×FN+FP，未在测试集重新选阈值。')
slide('示范 CERB｜把答案组织成证据链','Claim：两模型都有合理使用条件，目前证据不足以排除其中一个。\nEvidence：测试AUC接近；LDA此次代价17、Logistic20；Logistic的Brier略低。\nReasoning：共享线性边界不代表同一估计过程；生成式假设、参数量与概率质量共同影响决策。\nBoundary：结果限定为本教学划分与预设代价；不能上升为临床或因果结论。')
slide('复习与资料｜推导和结果的出处','原PPT第1–15页：课程问题与实验协议；student-worksheet.md：任务1–9。\nteacher-reference.md：核心答案；assets/.../analysis-design.json：实验设计。\n案例图：packet-b / packet-c / packet-d PNG；测试数字：packet-d-locked-test.csv。\n进一步阅读：Hastie, Tibshirani & Friedman, The Elements of Statistical Learning，第3–4章；James等，An Introduction to Statistical Learning，回归与分类章节。\n本补充中的推导为标准模型推导；案例图与数值沿用本地配套产物，没有虚构新实验。')
target=out/'linear-models-pbl-intro_详细解答与推导补充版.pptx';p.save(target)
check=Presentation(target)
print('OUTPUT',target.resolve());print('SLIDES',len(check.slides));print('IMAGES',sum(1 for s in list(check.slides)[15:] for sh in s.shapes if sh.shape_type==13))

