from zipfile import ZipFile
from pathlib import Path
from defusedxml.minidom import parseString
base=Path(__file__).parent
with ZipFile(base/'preview.pptx') as source,ZipFile(base.parent/'07-让Agent自动化操作浏览器.pptx','w') as out:
    for entry in source.infolist():
        data=source.read(entry)
        if entry.filename.startswith('ppt/slides/slide') and entry.filename.endswith('.xml'):
            doc=parseString(data)
            for node in doc.getElementsByTagName('p:cTn'):
                if node.getAttribute('presetID')=='22':
                    node.setAttribute('presetSubtype','8')
                    node.getElementsByTagName('p:animEffect')[0].setAttribute('filter','wipe(left)')
            data=doc.toxml(encoding='utf-8')
        if entry.filename in ('ppt/slides/slide2.xml','ppt/slides/slide11.xml'):
            doc=parseString(data)
            interval,=doc.getElementsByTagName('p:tmAbs')
            interval.setAttribute('val','125')
            data=doc.toxml(encoding='utf-8')
        out.writestr(entry,data)


