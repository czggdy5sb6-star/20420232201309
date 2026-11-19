# -*- coding: utf-8 -*-
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

root = Path(__file__).parent
prs = Presentation(root / 'multiple-test-pbl.pptx')
pages = [
('知识地图：从单项检验到可信发现', ['① 定义家族与假设 → ② 计算单项 p 值 → ③ 选择错误控制目标', '④ Bonferroni / BH 校正 → ⑤ 报告效应、区间与不确定性', '⑥ 预先锁定候选 → 留出验证 → 外部独立验证', '下面各页依次给出定义、推导、手算和本课实验解释。']),
('假设检验与 p 值', ['H₀：μAML − μALL = 0；双侧 H₁：μAML − μALL ≠ 0。', '构造统计量 T = (估计差值 − 0) / 标准误；观察值为 t。', '双侧 p = P₀(|T| ≥ |t|)：以 H₀ 和检验模型成立为条件计算尾部概率。', '例：若 T 近似标准正态且 t=2，p = 2[1−Φ(2)] ≈ 0.0455。', 'p 不是 H₀ 为真的概率；α=0.05 是事先设定的单项拒绝阈值。']),
('两独立样本的 Welch 检验', ['记两组样本量 n₁、n₂，均值 x̄₁、x̄₂，样本方差 s₁²、s₂²。', '差值估计 Δ̂=x̄₁−x̄₂；独立时 Var(Δ̂) 的估计为 s₁²/n₁+s₂²/n₂。', 'SE=√(s₁²/n₁+s₂²/n₂)，t=Δ̂/SE。', '自由度 ν≈(s₁²/n₁+s₂²/n₂)² / [(s₁²/n₁)²/(n₁−1)+(s₂²/n₂)²/(n₂−1)]。', '双侧 p=2[1−Fₜ,ν(|t|)]；依赖独立样本和合理的分布近似。']),
('Welch 检验：手算例子', ['假设 AML：n₁=10，均值 8，方差 4；ALL：n₂=10，均值 6，方差 4。', 'Δ̂=8−6=2；SE=√(4/10+4/10)=0.894。', 't=2/0.894≈2.236；Welch 自由度 ν=18。', '查 t 分布得双侧 p≈0.038；这是单项检验结果，尚未多重校正。', '例子是假设数据，不能作为白血病数据的实际结论。']),
('多重检验与假阳性期望', ['令 Iᵢ=1 表示第 i 个真实零假设被错误拒绝，否则为 0；V=ΣIᵢ。', '由期望的线性性 E[V]=ΣP(Iᵢ=1)≤m₀α；精确水平为 α 时等号成立。', '例：m₀=1,000，α=0.05，E[V]=50；50 是长期平均，不是每次恰好 50。', '这一期望不要求检验相互独立。p 值保守时，期望可小于 50。', '检验家族须结合研究问题预先定义，不能看结果后只保留最显著者。']),
('至少一次假阳性：FWER', ['FWER=P(V>0)=1−P(V=0)。', '若 m 个检验均为真零、相互独立、每项错误率恰为 α：', 'P(V=0)=(1−α)ᵐ，因此 FWER=1−(1−α)ᵐ。', '例：m=20，α=0.05，FWER=1−0.95²⁰≈0.642；m=1,000 时约为 1。', '相关检验不能直接套用该乘法公式；FWER 和平均假阳性数是不同的量。']),
('V、S、R、FDP 与 FDR', ['V：假发现数；S：真发现数；R=V+S 为总发现数。', '一次实验 FDP=V/max(R,1)；若 R=0，则 FDP=0。', 'FDR=E[FDP]，是重复实验中 FDP 的平均；FWER=P(V>0)。', '例：两次实验分别 (V,R)=(1,10)、(0,0)，FDP 为 0.1、0；平均 FDP=0.05。', '但平均 V/平均 R=0.5/5=0.1，一般不等于 FDR。全零时 FDR=FWER。']),
('Bonferroni：公式与证明', ['对 m 个检验都采用阈值 α/m；等价于 pᵢ,adj=min(1, m pᵢ)≤α。', '令 Aᵢ 为第 i 个真实零假设被错误拒绝。由并集上界：', 'FWER=P(∪Aᵢ)≤ΣP(Aᵢ)≤m₀α/m≤α。', '要求单项 p 值有效；不要求检验之间独立。通常代价是检出力降低。', '例：m=5、α=0.05，单项阈值 0.01；p=0.008 → 调整值 0.04，显著。']),
('BH：排序与逐步计算', ['例：m=5、q=0.05，排序后的 p 为 0.001、0.008、0.020、0.040、0.080。', '对应阈值 iq/m：0.010、0.020、0.030、0.040、0.050。', '最大满足 p₍ᵢ₎≤iq/m 的位置 k=4，因此拒绝前 4 项。', 'BH 是先找最大 k 再纳入前 k 项，不是逐项独立判定后简单拼接。', '在有效单项 p 值以及独立或适当正依赖等条件下，FDR≤(m₀/m)q≤q。']),
('BH adjusted p：手算', ['排序后先计算 aᵢ=mp₍ᵢ₎/i，再从右往左取累计最小并截断到 1。', 'p：0.001、0.008、0.020、0.040、0.080。', 'a：0.005、0.020、0.0333、0.050、0.080。', 'p₍ᵢ₎,BH=min[1, minⱼ≥ᵢ(mp₍ⱼ₎/j)]，本例为 0.005、0.020、0.0333、0.050、0.080。', '最后映射回原检验顺序；调整值≤0.05 与 BH 在 q=0.05 的拒绝结果一致。']),
('原始 p、adjusted p、q-value', ['raw p：在指定零假设和模型下，当前或更极端结果的概率。', 'adjusted p：指定方法和完整家族下，使该项被拒绝所需的最小显著性水平。', '例：raw p=0.008，m=5，Bonferroni adjusted p=0.040。', 'q-value 常指将某项纳入发现所需的最小估计 FDR 水平；具体定义依方法而异。', 'Storey 方法估计真零比例 π₀；本课 BH adjusted p 不自动等于 Storey q-value。']),
('效应大小与置信区间', ['均值差 Δ̂=x̄AML−x̄ALL；正负号表示方向。Cohen d=Δ̂/sₚ。', '合并标准差 sₚ=√[((n₁−1)s₁²+(n₂−1)s₂²)/(n₁+n₂−2)]。', 'Welch 逐项 95% CI：Δ̂ ± t₀.₉₇₅,ν × SE。', '接上例：sₚ=2，d=1；t₀.₉₇₅,₁₈≈2.101，CI≈2±2.101×0.894=[0.12, 3.88]。', '逐项 CI 不保证所有区间同时覆盖；按显著性选择后，覆盖解释还需考虑选择偏倚。']),
('检出力、模拟与重复', ['第一类错误：真实 H₀ 被拒绝；第二类错误：真实差异存在却未拒绝 H₀。', 'power=P(拒绝 H₀ | 指定备择情形)，模拟中每次估计 S/m₁。', '例：100 个真实信号检出 30 个，则该次检出比例 30/100=0.30。', '全零情形 m₁=0，power 无定义，应记 N/A；真实数据中的 V 和 S 通常未知。', '重复 B 次：FWER 估计=Σ1(Vᵦ>0)/B；FDR 估计=ΣFDPᵦ/B。']),
('模拟 A/B：如何解读结果', ['A：1,000 个独立全零变量，n=27 与 11；正态、等方差，做双侧等方差 t 检验。', '独立全零时 V~Binomial(1000,0.05)，均值 50，标准差 √(1000×0.05×0.95)≈6.89。', 'B：100 个真信号，δ=1 时参考结果 BH：平均 R=30.094、V=1.445，FDR≈0.046，FWER≈0.754。', 'FDR 是每次 FDP 的平均；较高 FWER 与较低 FDR 可以同时成立。', 'δ 减小通常降低检出力；固定随机种子用于复现，重复运行用于估计长期表现。']),
('真实数据：完整家族计算', ['发现集：ALL 27、AML 11；对 7,129 个探针分别作双侧 Welch 检验。', '阈值 0.05：raw 发现 1,694；Bonferroni 发现 26；BH 发现 535。', 'Bonferroni 阈值=0.05/7129≈7.014×10⁻⁶。', 'BH 的 k=535：p₍₅₃₅₎≈0.00374664 ≤ 535×0.05/7129≈0.00375228。', '真实假阳性数未知，不能把 1,694−535 解释为假发现数。探针不等同独立基因。']),
('家族选择与候选验证', ['先从 7,129 项中按 p 选前 20，再令 m=20 校正，会忽略选择机会。', '正确做法：对事先定义的 7,129 项完整校正，再按预定规则选择候选。', '发现后锁定 10 个候选：验证集 ALL 20、AML 14；验证家族阈值 0.05/10=0.005。', '同时要求验证差值与发现方向一致；本课 10 个候选中 7 个满足预定判据。', '不显著不等于零效应；同研究的历史留出数据不是外部独立队列。']),
('从统计结果到研究结论', ['实例探针 U22376_cds2_s_at：发现均值差 AML−ALL≈−3160.93。', '逐项 95% CI≈[−3977.85, −2344.02]；Cohen d≈−1.85；方向为 AML 较低。', '报告样本量、差值和尺度、CI、原始与校正 p、完整家族、方法及验证结果。', '小 p 不代表效应大或临床重要；筛选后估计可能夸大，逐项 CI 不是同时 CI。', '这些结果是探索性证据，仍需质量控制、探针注释及独立研究；不能直接推断因果。']),
('方法选择与复习', ['确认性研究、假阳性代价高：预先定义家族，考虑控制 FWER 的 Bonferroni。', '大规模探索性筛选：可考虑 BH；核查单项 p 值有效性与依赖条件。', '多重校正不能修复混杂、模型失配、无效 p 值或事后选择性报告。', '复习：为什么 E[V] 不要求独立，而 1−(1−α)ᵐ 需要独立？', '复习：为什么 FDR≤0.05 不保证本次 FDP≤0.05，也不表示每项 95% 为真？'])
]

for number, (title, lines) in enumerate(pages, 1):
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor.from_string('F7F9FA')
    band = slide.shapes.add_shape(1, 0, 0, prs.slide_width, Inches(0.16))
    band.fill.solid(); band.fill.fore_color.rgb = RGBColor.from_string('137F79'); band.line.fill.background()
    def box(x, y, w, h, text, size, color, bold=False):
        shape = slide.shapes.add_textbox(x, y, w, h)
        tf = shape.text_frame; tf.word_wrap = True
        tf.margin_left = tf.margin_right = Inches(0.03)
        p = tf.paragraphs[0]; p.text = text; p.font.name = 'Microsoft YaHei'; p.font.size = Pt(size); p.font.bold = bold; p.font.color.rgb = RGBColor.from_string(color)
        return shape
    box(Inches(0.65), Inches(0.34), prs.slide_width-Inches(1.3), Inches(0.34), '知识梳理与数学推导  /  '+str(number).zfill(2), 12, '137F79', True)
    box(Inches(0.65), Inches(0.78), prs.slide_width-Inches(1.3), Inches(0.65), title, 26, '172B32', True)
    y = 1.62
    for line in lines:
        shape = box(Inches(0.82), Inches(y), prs.slide_width-Inches(1.65), Inches(0.78), '•  '+line, 17, '263C43')
        y += 0.85
    box(Inches(0.65), prs.slide_height-Inches(0.42), prs.slide_width-Inches(1.3), Inches(0.25), '第 6 讲  |  多重检验校正  |  推导与例题', 10, '687D80')

out = root / 'multiple-test-知识梳理与数学推导.pptx'
prs.save(out)
print(out, len(prs.slides))
