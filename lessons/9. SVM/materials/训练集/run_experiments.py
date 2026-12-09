import os, sys, runpy, shutil
from pathlib import Path
out=Path(__file__).resolve().parent
src=out.parent/'9. SVM'
os.environ['MPLCONFIGDIR']=str(out/'matplotlib-cache')
sys.path.insert(0,str(src/'scripts'))
import matplotlib
matplotlib.use('Agg')
p=src/"scripts/teacher_analysis.py"
code=p.read_text(encoding="utf-8").replace("REPO = BASE.parents[2]", "REPO = Path(__output__)").replace("REPO/" + chr(39) + ".tmp/svm/feasibility" + chr(39), "REPO/" + chr(39) + "Notebook实验" + chr(39))
scope={"__file__":str(p),"__output__":str(out),"__name__":"experiment"}
exec(compile(code,str(p),"exec"),scope)
scope["run"]()
packet=runpy.run_path(str(src/"scripts/pbl-svm-margin-build.py"))
art=out/"Packet实验"
shutil.copytree(src/"assets/pbl-svm-margin/source-data",art/"source-data",dirs_exist_ok=True)
packet["analyze"].__globals__.update(AS=art,REVIEW=art)
a=packet["analyze"]()
for k in ["deletions","sim","best","test","stress"]: print(k,a[k])

