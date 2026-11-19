from zipfile import ZipFile, ZIP_DEFLATED
from pathlib import Path
from xml.etree import ElementTree as ET

src = Path(__file__).with_name('高维白血病表达数据中的距离集中与分类泛化_中文研究文稿.docx')
dst = Path(__file__).with_name('高维白血病表达数据中的距离集中与分类泛化_中文研究文稿_修复版.docx')
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'; P='http://schemas.openxmlformats.org/package/2006/relationships'; R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'; C='http://schemas.openxmlformats.org/package/2006/content-types'
with ZipFile(src) as z: e={n:z.read(n) for n in z.namelist()}
ET.register_namespace('',P); ET.register_namespace('w',W); ET.register_namespace('r',R)
root=ET.Element('{%s}Relationships'%P)
for rid,typ,target in [('rId1',R+'/officeDocument','word/document.xml'),('rId2',P+'/metadata/core-properties','docProps/core.xml'),('rId3',R+'/extended-properties','docProps/app.xml')]: ET.SubElement(root,'{%s}Relationship'%P,{'Id':rid,'Type':typ,'Target':target})
e['_rels/.rels']=ET.tostring(root,encoding='utf-8',xml_declaration=True)
root=ET.Element('{%s}Relationships'%P)
for rid,typ,target in [('rId1',R+'/styles','styles.xml'),('rId2',R+'/numbering','numbering.xml'),('rId3',R+'/settings','settings.xml'),('rId4',R+'/webSettings','webSettings.xml'),('rId5',R+'/fontTable','fontTable.xml'),('rId6',R+'/theme','theme/theme1.xml'),('rId7',R+'/image','media/A-distance-distributions.png'),('rId8',R+'/image','media/B-generalization.png')]: ET.SubElement(root,'{%s}Relationship'%P,{'Id':rid,'Type':typ,'Target':target})
e['word/_rels/document.xml.rels']=ET.tostring(root,encoding='utf-8',xml_declaration=True)
ct=ET.Element('{%s}Types'%C); ET.SubElement(ct,'{%s}Default'%C,{'Extension':'rels','ContentType':'application/vnd.openxmlformats-package.relationships+xml'}); ET.SubElement(ct,'{%s}Default'%C,{'Extension':'xml','ContentType':'application/xml'})
for part,kind in [('/word/document.xml','application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'),('/word/styles.xml','application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml'),('/word/numbering.xml','application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml'),('/word/settings.xml','application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml'),('/word/webSettings.xml','application/vnd.openxmlformats-officedocument.wordprocessingml.webSettings+xml'),('/word/fontTable.xml','application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml'),('/word/theme/theme1.xml','application/vnd.openxmlformats-officedocument.theme+xml'),('/docProps/core.xml','application/vnd.openxmlformats-package.core-properties+xml'),('/docProps/app.xml','application/vnd.openxmlformats-officedocument.extended-properties+xml'),('/word/media/A-distance-distributions.png','image/png'),('/word/media/B-generalization.png','image/png')]: ET.SubElement(ct,'{%s}Override'%C,{'PartName':part,'ContentType':kind})
e['[Content_Types].xml']=ET.tostring(ct,encoding='utf-8',xml_declaration=True)
keep=['[Content_Types].xml','_rels/.rels','word/document.xml','word/_rels/document.xml.rels','word/styles.xml','word/numbering.xml','word/settings.xml','word/webSettings.xml','word/fontTable.xml','word/theme/theme1.xml','docProps/core.xml','docProps/app.xml','word/media/A-distance-distributions.png','word/media/B-generalization.png']
with ZipFile(dst,'w',ZIP_DEFLATED) as z:
 for n in keep:z.writestr(n,e[n])
with ZipFile(dst) as z:
 assert z.testzip() is None
 for n in z.namelist():
  if n.endswith('.xml') or n.endswith('.rels'):ET.fromstring(z.read(n))
print(dst)
