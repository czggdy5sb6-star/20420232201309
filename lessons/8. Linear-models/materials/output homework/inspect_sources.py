from pathlib import Path
import fitz,json
out=Path('output homework')
files=list(Path(r'D:/张振翼/生物医药前沿交叉学院/人工智能/5. Hypothesis test(1)').glob('PIIS*.pdf'))+[Path('UCI CTG 片段分类中集成学习方法的性能与预测稳定性比较.pdf')]
for f in files:
 try:
  d=fitz.open(f); text='\n'.join(p.get_text() for p in d);(out/(f.stem+'.txt')).write_text(text,encoding='utf8');print(f.name,len(d),text[:650])
 except Exception as e:print(f,e)
for f in Path('8. Linear-models').glob('**/*.ipynb'):
 n=json.loads(f.read_text(encoding='utf8'));(out/(f.parent.name+'_code.txt')).write_text('\n\n'.join(''.join(c['source']) for c in n['cells'] if c['cell_type']=='code'),encoding='utf8')
