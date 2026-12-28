from zipfile import ZipFile
from pathlib import Path
from defusedxml.minidom import parseString
from re import fullmatch

base=Path(__file__).parent
with ZipFile(base/'raw.pptx') as source,ZipFile(base/'source.pptx','w') as out:
    for entry in source.infolist():
        data=source.read(entry)
        page=fullmatch(r'ppt/slides/slide(\d+)\.xml',entry.filename)
        if page and 3<=int(page[1])<=10:
            quadrant=(int(page[1])-3)%4
            doc=parseString(data)
            fill,=doc.getElementsByTagName('p:blipFill')
            crop=doc.createElementNS('http://schemas.openxmlformats.org/drawingml/2006/main','a:srcRect')
            for attr,side in zip('ltrb',(quadrant%2,quadrant//2,1-quadrant%2,1-quadrant//2)):
                crop.setAttribute(attr,str(50000*side))
            fill.insertBefore(crop,fill.getElementsByTagName('a:stretch')[0])
            data=doc.toxml(encoding='utf-8')
        out.writestr(entry,data)
