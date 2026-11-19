# -*- coding: utf-8 -*-
"""Export with Word's own pagination using late-bound COM (no generated typelib)."""
from pathlib import Path
import pythoncom
from win32com.client import dynamic

root=Path(__file__).resolve().parent
pythoncom.CoInitialize()
app=dynamic.Dispatch('Word.Application')
app.Visible=False
app.DisplayAlerts=0
document=None
try:
 document=app.Documents.Open(str(root/'Golub白血病差异表达_完整论文_嵌入图表.docx'),ReadOnly=True,AddToRecentFiles=False)
 document.Repaginate()
 print('Word pages:',document.ComputeStatistics(2))
 document.ExportAsFixedFormat(str(root/'Golub白血病差异表达_期刊排版.pdf'),17)
finally:
 if document is not None:document.Close(False)
 app.Quit()
 pythoncom.CoUninitialize()
