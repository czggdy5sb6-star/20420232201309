from pptx import Presentation
from pathlib import Path
src=Presentation('V3/slides/hypothesis-test-pbl.pptx')
out_path=Path('V3/slides/hypothesis-test-pbl-study.pptx')
out=Presentation(str(out_path))
assert len(src.slides)==19 and len(out.slides)==36
for i in range(19):
    before=[sh.text for sh in src.slides[i].shapes if getattr(sh,'has_text_frame',False)]
    after=[sh.text for sh in out.slides[i].shapes if getattr(sh,'has_text_frame',False)]
    assert before==after, f'original slide {i+1} changed'
for i,sl in enumerate(out.slides,1):
    for sh in sl.shapes:
        assert sh.left>=0 and sh.top>=0 and sh.left+sh.width<=out.slide_width+1000 and sh.top+sh.height<=out.slide_height+1000, (i,sh.name)
visible='\n'.join(sh.text for sl in list(out.slides)[19:] for sh in sl.shapes if getattr(sh,'has_text_frame',False))
notes='\n'.join(sl.notes_slide.notes_text_frame.text for sl in list(out.slides)[19:])
for term in ['H₀','H₁','p-value','Power','Welch','95% CI','SE = √','MCAR：','混杂','多重比较','−20.54','Logistic']:
    assert term in visible,term
assert '???' not in visible and '�' not in visible and '???' not in notes and '�' not in notes
assert all(sl.notes_slide.notes_text_frame.text.strip() for sl in list(out.slides)[19:])
print('Validated:',out_path.resolve())
print('Original slides preserved:',len(src.slides),'| New teaching slides:',len(out.slides)-len(src.slides),'| Total:',len(out.slides),'| Size:',out_path.stat().st_size,'bytes')
print('Added slide titles:')
for i,sl in enumerate(list(out.slides)[19:],20):
    title=next(sh.text for sh in sl.shapes if getattr(sh,'has_text_frame',False) and sh.top>500000 and sh.top<1100000)
    print(i,title)
