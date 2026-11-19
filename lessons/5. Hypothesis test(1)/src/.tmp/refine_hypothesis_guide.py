from pptx import Presentation
from pathlib import Path
p=Path('V3/slides/hypothesis-test-pbl-study.pptx')
prs=Presentation(str(p))
updates={
    'Welch t = −12.633，df ≈ 837.18，双侧 p ≈ 1.30×10⁻³³；α=0.05 下拒绝 Δ=0。':'SE = √(s₁²/n₁+s₀²/n₀) ≈ 1.63；t=Δ̂/SE=−12.633，df≈837.18，双侧 p≈1.30×10⁻³³。',
    'MCAR、MAR、MNAR 对方法和可信度影响不同；机制通常不能由数据直接证明。':'MCAR：缺失与已观测/未观测值都无关；MAR：给定已观测信息后无关；MNAR：仍依赖未观测值。机制通常不能被直接证明。',
    '年龄、性别可能同时关联疾病组别与心率；用药、运动能力、检测方案可能未测量。':'若某因素同时关联疾病组别与心率，它可能造成混杂。年龄、性别、中心是候选因素；用药和运动能力可能未测量。',
    '控制家族错误率。Bonferroni 阈值为 0.05/m；Holm 逐步校正，通常更有力。':'控制整组比较中至少一次假阳性的风险。Bonferroni 阈值为 0.05/m；Holm 逐步校正，通常更有力。'
}
found=set()
for slide in prs.slides:
    for sh in slide.shapes:
        if not getattr(sh,'has_text_frame',False): continue
        old=sh.text
        if old in updates:
            p0=sh.text_frame.paragraphs[0]
            if p0.runs:
                p0.runs[0].text=updates[old]
                for extra in p0.runs[1:]: extra.text=''
            else: sh.text=updates[old]
            found.add(old)
assert found==set(updates), (len(found),len(updates),set(updates)-found)
prs.save(str(p))
check=Presentation(str(p)); assert len(check.slides)==36
alltext='\n'.join(sh.text for sl in check.slides for sh in sl.shapes if getattr(sh,'has_text_frame',False))
assert 'SE = √(s₁²/n₁+s₀²/n₀)' in alltext and 'MCAR：缺失与已观测/未观测值都无关' in alltext
print('refined calculation, missingness definitions, confounding, multiplicity; saved',p.stat().st_size)
