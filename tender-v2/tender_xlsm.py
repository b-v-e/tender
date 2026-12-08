"""Package the bot's own clean openpyxl output with two Excel Form buttons.
Only fixed server-owned assets, never macros/controls from a contractor workbook.
"""
import hashlib
import os
import posixpath
import tempfile
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from xml.dom import minidom as xml

MAIN='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
DOC='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG='http://schemas.openxmlformats.org/package/2006/relationships'
CT='http://schemas.openxmlformats.org/package/2006/content-types'
XMLNS='http://www.w3.org/2000/xmlns/'
VB='http://schemas.microsoft.com/office/2006/relationships/vbaProject'
VPATH='xl/vbaProject.bin'
VT='application/vnd.ms-office.vbaProject'
SIGN_REL='xl/_rels/vbaProject.bin.rels'

def take(z,p):return xml.parseString(z.read(p))
def nodes(doc,ns,tag):return list(doc.getElementsByTagNameNS(ns,tag))
def add(doc,ns,tag,**attrs):
    n=doc.createElementNS(ns,tag)
    for k,v in attrs.items():n.setAttribute(k,v)
    doc.documentElement.appendChild(n);return n

def make(src,dest,assetdir,*,approved=True):
    """Inputs are trusted deployment assets plus locally generated access-controlled intermediate."""
    a=Path(assetdir); t=a/'review-template.xlsm'; vml=(a/'buttons.vml').read_bytes(); raw=t.read_bytes()
    if approved:
        pin=os.environ.get('TENDER_APPROVED_TEMPLATE_SHA256','')
        if len(pin)!=64 or hashlib.sha256(raw).hexdigest()!=pin:raise ValueError('Не утверждён шаблон XLSM')
    from io import BytesIO
    with ZipFile(BytesIO(raw)) as template, ZipFile(src) as z:
        assert VPATH in template.namelist()
        if any('vbaproject' in n.lower() for n in z.namelist()):raise ValueError('Ожидалась чистая книга без макросов')
        extra={VPATH:template.read(VPATH)}; ct=take(z,'[Content_Types].xml'); wr=take(z,'xl/_rels/workbook.xml.rels'); wb=take(z,'xl/workbook.xml'); changes={}
        add(ct,CT,'Override',PartName='/'+VPATH,ContentType=VT)
        for n in nodes(ct,CT,'Override'):
            if n.getAttribute('PartName')=='/xl/workbook.xml':n.setAttribute('ContentType','application/vnd.ms-excel.sheet.macroEnabled.main+xml')
        if SIGN_REL in template.namelist():
            sigrels=take(template,SIGN_REL); tct=take(template,'[Content_Types].xml'); sigtypes={n.getAttribute('PartName').lstrip('/'):n.getAttribute('ContentType') for n in nodes(tct,CT,'Override')}; extra[SIGN_REL]=template.read(SIGN_REL)
            for rel in nodes(sigrels,PKG,'Relationship'):
                tg=rel.getAttribute('Target'); part=posixpath.normpath(posixpath.join('xl',tg)) if not tg.startswith('/') else tg.lstrip('/')
                if not part.startswith('xl/vbaProjectSignature') or not part.endswith('.bin') or part not in sigtypes:raise ValueError('Неподдерживаемая подпись VBA')
                extra[part]=template.read(part); add(ct,CT,'Override',PartName='/'+part,ContentType=sigtypes[part])
        elif approved: raise ValueError('В рабочем шаблоне отсутствует подпись VBA')
        byid={n.getAttribute('Id'):n.getAttribute('Target') for n in nodes(wr,PKG,'Relationship')}
        ref=[n for n in nodes(wb,MAIN,'definedName') if n.getAttribute('name')=='TrestPriceReviewRange' and not n.hasAttribute('localSheetId')];
        if len(ref)!=1:raise ValueError('Не найден однозначный лист решений')
        name=ref[0].firstChild.data.rsplit('!',1)[0].strip("'").replace("''", "'"); sheets=nodes(wb,MAIN,'sheet'); entry=next(n for n in sheets if n.getAttribute('name')==name)
        target=byid[entry.getAttributeNS(DOC,'id')]; sp=target.lstrip('/') if target.startswith('/') else posixpath.join('xl',target); sd=take(z,sp)
        if nodes(sd,MAIN,'legacyDrawing'):raise ValueError('На листе решений уже есть элементы управления')
        dv='xl/drawings/tenderButtons.vml'; sr=posixpath.join(posixpath.dirname(sp),'_rels',posixpath.basename(sp)+'.rels'); srxml=take(z,sr) if sr in z.namelist() else xml.parseString(f'<Relationships xmlns="{PKG}"/>');
        if dv in z.namelist():raise ValueError('Повторная сборка кнопок')
        def rid(d):
            ids={r.getAttribute('Id') for r in nodes(d,PKG,'Relationship')}; i=1
            while 'rId'+str(i) in ids:i+=1
            return 'rId'+str(i)
        vi=rid(srxml);add(srxml,PKG,'Relationship',Id=vi,Type=DOC+'/vmlDrawing',Target=posixpath.relpath(dv,posixpath.dirname(sp))); ld=add(sd,MAIN,'legacyDrawing');ld.setAttributeNS(XMLNS,'xmlns:r',DOC);ld.setAttributeNS(DOC,'r:id',vi)
        add(wr,PKG,'Relationship',Id=rid(wr),Type=VB,Target='vbaProject.bin'); nodes(wb,MAIN,'workbookPr')[0].setAttribute('codeName','ThisWorkbook')
        if not any(n.getAttribute('Extension')=='vml' for n in nodes(ct,CT,'Default')):add(ct,CT,'Default',Extension='vml',ContentType='application/vnd.openxmlformats-officedocument.vmlDrawing')
        changes.update({k:v.toxml(encoding='UTF-8') for k,v in [(sr,srxml),(sp,sd),('xl/workbook.xml',wb),('xl/_rels/workbook.xml.rels',wr),('[Content_Types].xml',ct)]});changes.update(extra);changes[dv]=vml
        fd,tmp=tempfile.mkstemp(dir=Path(dest).parent,suffix='.xlsm');os.close(fd)
        try:
            with ZipFile(tmp,'w',ZIP_DEFLATED) as out:
                for n in z.namelist():
                    if n not in changes:out.writestr(n,z.read(n))
                for n,b in changes.items():out.writestr(n,b)
            os.replace(tmp,dest)
        finally:
            if os.path.exists(tmp):os.unlink(tmp)
