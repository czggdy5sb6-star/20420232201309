# -*- coding: utf-8 -*-
"""Execute every original notebook code cell, changing paths only, and save outputs."""
from pathlib import Path
import os,json,io,contextlib,base64,traceback
HERE=Path(__file__).resolve().parent
os.environ['MPLCONFIGDIR']=str(HERE/'.mplconfig')
os.environ['MPLBACKEND']='Agg'
import matplotlib.pyplot as plt
import pandas as pd
from analysis_golub_article import BASE,OUT

nb=json.loads((BASE/'notebooks/multiple-test-lab.ipynb').read_text(encoding='utf-8'))
nb['cells'][1]['source']=[
 'from pathlib import Path\n','import os, json, platform, hashlib\n',
 'import numpy as np\n','import pandas as pd\n','import scipy\n',
 'from scipy import stats\n','import matplotlib.pyplot as plt\n',
 'from IPython.display import display\n',f'ROOT = Path({str(BASE)!r})\n',
 f'OUT = Path({str(OUT / "notebook-original")!r})\n',
 'OUT.mkdir(parents=True, exist_ok=True)\n',
 "versions = {'python': platform.python_version(), 'numpy': np.__version__, 'pandas': pd.__version__, 'scipy': scipy.__version__}\n",
 "(OUT / 'versions.json').write_text(json.dumps(versions, indent=2), encoding='utf-8')\n",
 "print('Versions:', versions)\n", "print('Output:', OUT)\n"]
env={};counter=0;current=[]
def display(value):
 if isinstance(value,pd.DataFrame):
  current.append({'output_type':'display_data','data':{'text/plain':[value.to_string()], 'text/html':[value.to_html()]},'metadata':{}})
 else: current.append({'output_type':'display_data','data':{'text/plain':[str(value)]},'metadata':{}})
def show():
 for num in plt.get_fignums():
  b=io.BytesIO();plt.figure(num).savefig(b,format='png',dpi=150,bbox_inches='tight')
  current.append({'output_type':'display_data','data':{'image/png':base64.b64encode(b.getvalue()).decode()},'metadata':{}})
 plt.close('all')
for cell in nb['cells']:
 if cell['cell_type']!='code':continue
 counter+=1; current=[]; capture=io.StringIO()
 with contextlib.redirect_stdout(capture), contextlib.redirect_stderr(capture):
  exec(compile(''.join(cell['source']),f'original_notebook_cell_{counter}','exec'),env)
 # Inject notebook display capture after its import cell; calculations unchanged.
 env['display']=display;plt.show=show
 if capture.getvalue():current.insert(0,{'output_type':'stream','name':'stdout','text':capture.getvalue().splitlines(keepends=True)})
 cell['outputs']=current;cell['execution_count']=counter
(OUT/'multiple-test-lab_全部实验_已执行.ipynb').write_text(json.dumps(nb,ensure_ascii=False,indent=1),encoding='utf-8')
original=pd.read_csv(OUT/'notebook-original/discovery.csv');ours=pd.read_csv(OUT/'discovery.csv')
pd.testing.assert_frame_equal(original,ours)
pd.testing.assert_frame_equal(pd.read_csv(OUT/'notebook-original/replication.csv'),pd.read_csv(OUT/'replication.csv'))
print(f'Executed all {counter} code cells. Discovery and replication match original notebook exactly.')
