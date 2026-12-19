"""本地文档拆分。页码一律从 1 开始，范围包含两端。"""
from __future__ import annotations
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED, is_zipfile
from collections import defaultdict, Counter
from copy import deepcopy
from contextlib import contextmanager
from dataclasses import dataclass
import base64, hashlib, io, os, posixpath, re, shutil, tempfile, time, unicodedata
from urllib.parse import unquote
from lxml import etree as ET
import olefile
import pymupdf as fitz
import pikepdf as pk

class Halt(Exception): pass

@dataclass
class Piece:
    a:int
    b:int
    title:str=''

def plan(mode,s,n,toc):
    if n<1: raise ValueError('文件中没有页面。')
    s=unicodedata.normalize('NFKC',str(s)).strip()
    if mode=='each':mode,s='step','1'
    if mode=='step':
        if not re.fullmatch(r'[1-9][0-9]{0,6}',s):raise ValueError('请输入每份页数，最小为 1。')
        v=int(s)
        return [Piece(a,min(a+v-1,n)) for a in range(1,n+1,v)]
    if mode=='outline':
        if s not in ('1','2','3','4','5','6','7','8','9'):raise ValueError('请选择标题层级。')
        starts={}
        for lv,title,page,*_ in toc:
            if lv<=int(s) and 1<=page<=n:starts.setdefault(page,title.strip())
        if not starts:raise ValueError('没有找到该级别的书签或标题。请改用页码范围。')
        starts.setdefault(1,'前置部分')
        points=sorted(starts)+[n+1]
        return [Piece(a,b-1,starts[a]) for a,b in zip(points,points[1:])]
    if mode!='ranges':raise ValueError('无法识别拆分方式。')
    out=[]
    for st in re.split(r'\s*[,;、\n]\s*',s):
        q=re.fullmatch(r'(\d{1,7})\s*(?:[-—–~至]\s*(\d{1,7}|末页))?',st)
        if not q:raise ValueError('页码示例  1-5, 8, 10-末页  ·  每段单独生成一份。')
        a=int(q[1])
        b=(n if q[2]=='末页' else int(q[2])) if q[2] else a
        if not 1<=a<=b<=n:raise ValueError(f'“{st}” 不在 1 至 {n} 页内，或起止页顺序有误。')
        out.append(Piece(a,b))
    return out

def tidy(s,limit=45):
    return re.sub(r'[\x00-\x1f<>:"/\\|?*]+','_',re.sub(r'\s+',' ',s)).strip()[:limit].rstrip(' .') or '文档'

def digest(data):return hashlib.sha256(data).hexdigest()
def filehash(path):
    with open(path,'rb') as f:return hashlib.file_digest(f,'sha256').hexdigest()
def page_id(k,x):
    return f'{k:03}  ·  p{x.a:03}'+(f'-{x.b:03}' if x.a!=x.b else '')+('  '+tidy(x.title) if x.title else '')
def pagelist(nums):
    return '、'.join(str(p) for p in nums) or '无'

from pdfcopy import split_pdf,Index

def viewhash(p,zoom=1.35):
    scale=min(zoom,2400/max(1,p.rect.width,p.rect.height))
    pix=p.get_pixmap(matrix=fitz.Matrix(scale,scale),alpha=False,annots=True)
    return pix.width,pix.height,hashlib.sha256(pix.samples_mv).digest()

W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
R='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
PK='{http://schemas.microsoft.com/office/2006/xmlPackage}'
CT='{http://schemas.openxmlformats.org/package/2006/content-types}'
DOC='word/document.xml'
REL='word/_rels/document.xml.rels'
def parse(b):
    return ET.fromstring(b,ET.XMLParser(resolve_entities=False,no_network=True,load_dtd=False,huge_tree=True))
def serial(x):return ET.tostring(x,encoding='UTF-8',xml_declaration=True,standalone=True)
def resolve(part,target):
    return posixpath.normpath(posixpath.join(posixpath.dirname(part),unquote(target))).lstrip('/')
def relfile(part):
    dr,base=posixpath.split(part)
    return posixpath.join(dr,'_rels',base+'.rels')
def native(data):
    if not data.startswith(b'\xd0\xcf\x11\xe0'):return None
    try:
        with olefile.OleFileIO(io.BytesIO(data)) as ole:
            if ole.exists('Equation Native'):return digest(ole.openstream('Equation Native').read())
    except Exception:pass
    return None

class Original:
    def __init__(self,z):
        self.z=z
        self.types=parse(z.read('[Content_Types].xml'))
        self.defs={t.get('Extension').lower():t.get('ContentType') for t in self.types if t.get('Extension')}
        self.ovr={t.get('PartName').lstrip('/'):t.get('ContentType') for t in self.types if t.get('PartName')}
        self.relationships={t.get('Id'):t for t in parse(z.read(REL))}
        root=parse(z.read(DOC))
        self.root=root
        self.keys=defaultdict(list)
        for j,block in enumerate(root.find(W+'body')):
            key=blockkey(block)
            if len(key[1])>=5:self.keys[key].append(j)
        self.sections=root.xpath('//w:body/w:p/w:pPr/w:sectPr | //w:body/w:sectPr',namespaces={'w':W[1:-1]})
        self.headers=[]
        current={}
        for section in self.sections:
            for ref in section:
                if ref.tag in (W+'headerReference',W+'footerReference'):current[ref.tag,ref.get(W+'type')]=ref
            self.headers.append(dict(current))
        hashes={}
        self.media=set()
        self.ole={}
        for name in z.namelist():
            if name.startswith('word/media/'):
                hashes[name]=digest(z.read(name))
                self.media.add(hashes[name])
            if name.startswith('word/embeddings/'):
                data=z.read(name)
                self.ole[digest(data)]=name
                key=native(data)
                if key:self.ole[key]=name
        self.hashes=hashes
        self.inline,self.pic_type=inline_index(root,self.relationships,hashes)
        self.count=len(root.findall('.//{*}OLEObject'))
        self.revision=any(root.find('.//'+W+el) is not None for el in ['ins','del','moveFrom','moveTo'])
    def ctype(self,name):
        return self.ovr.get(name) or self.defs[name.rsplit('.',1)[1].lower()]

def unpack_flat(s,original):
    parts,types={},{}
    root=parse(s.encode('utf-8'))
    for el in root:
        name=el.get(PK+'name').lstrip('/')
        if '..' in name.split('/') or '\\' in name:raise ValueError('Word 部件路径异常。')
        types[name]=el.get(PK+'contentType')
        obj=el[0]
        if obj.tag==PK+'binaryData':
            data=base64.b64decode(obj.text or '')
            if name.startswith('word/embeddings/'):
                target=original.ole.get(digest(data)) or original.ole.get(native(data))
                if target:data=original.z.read(target)
            parts[name]=data
        else:parts[name]=serial(obj[0])
    return parts,types

def restore_layout(parts,types,orig,first,last,number,continued,inpara,trailing,notes):
    doc=parse(parts[DOC])
    body=doc.find(W+'body')
    rel=parse(parts[REL])
    # Replace Word's synthetic final section and materialize inherited header/footer links.
    sections=body.xpath('./w:p/w:pPr/w:sectPr | ./w:sectPr',namespaces={'w':W[1:-1]})
    if len(sections)>1 and len(sections)>last-first+1 and len(body)>2:
        p=body[-2]
        if p.tag==W+'p' and not p.xpath('.//*[local-name()="t" or local-name()="drawing" or local-name()="object" or local-name()="oMath"]') and p.find(W+'pPr/'+W+'sectPr') is None:
            body.remove(p)
        if body[-2].tag==W+'p' and sections[-2].getparent().getparent()==body[-2]:
            sections[-2].getparent().remove(sections[-2])
            sections.pop(-2)
    if not sections or not 0<=first<=last<len(orig.sections):raise ValueError('节与纸张信息不完整。')
    if len(sections)!=last-first+1:notes.append('跨节数量与 Word 范围不同，请检查分节符和页面方向。')
    oldrels={r.get('Id'):r for r in rel if r.get('Type','').endswith(('/header','/footer'))}
    for r in oldrels.values():rel.remove(r)
    imports={}
    def getpart(name):
        if name in imports:return imports[name]
        newname=posixpath.join(posixpath.dirname(name),'split_'+posixpath.basename(name))
        while newname in parts:newname=posixpath.join(posixpath.dirname(newname),'s_'+posixpath.basename(newname))
        imports[name]=newname
        types[newname]=orig.ctype(name)
        parts[newname]=orig.z.read(name)
        rf=relfile(name)
        if rf in orig.z.namelist():
            rdoc=parse(orig.z.read(rf))
            for item in rdoc:
                if item.get('TargetMode')=='External':continue
                sub=getpart(resolve(name,item.get('Target')))
                item.set('Target',posixpath.relpath(sub,posixpath.dirname(newname)))
            parts[relfile(newname)]=serial(rdoc)
            types[relfile(newname)]=orig.ctype(rf)
        return newname
    mapped={}
    for ix,old in enumerate(sections):
        idx=min(first+ix,last) if ix!=len(sections)-1 else last
        sec=deepcopy(orig.sections[idx])
        for c in list(sec):
            if c.tag in (W+'headerReference',W+'footerReference'):sec.remove(c)
        on=lambda el:el is not None and el.get(W+'val','1') not in ('off','false','0')
        usefirst=on(sec.find(W+'titlePg')) and not (ix==0 and continued)
        useeven=on(parse(parts['word/settings.xml']).find(W+'evenAndOddHeaders')) if 'word/settings.xml' in parts else False
        for ref in reversed(list(orig.headers[idx].values())):
            if ref.get(W+'type')=='first' and not usefirst:continue
            if ref.get(W+'type')=='even' and not useeven:continue
            rr=deepcopy(ref)
            rid=ref.get(R+'id')
            if rid not in mapped:
                r=deepcopy(orig.relationships[rid])
                name=getpart(resolve(DOC,r.get('Target')))
                new='rIdSplit'+str(len(mapped)+1)
                mapped[rid]=new
                r.set('Id',new)
                r.set('Target',posixpath.relpath(name,'word'))
                rel.append(r)
            rr.set(R+'id',mapped[rid])
            sec.insert(0,rr)
        if ix==0:
            if continued and (tp:=sec.find(W+'titlePg')) is not None:sec.remove(tp)
            page=sec.find(W+'pgNumType')
            if page is None:
                page=ET.Element(W+'pgNumType')
                nxt=next((j for j,child in enumerate(sec) if ET.QName(child).localname in ('cols','formProt','vAlign','noEndnote','titlePg','textDirection','bidi','rtlGutter','docGrid','printerSettings','sectPrChange')),len(sec))
                sec.insert(nxt,page)
            page.set(W+'start',str(max(number,0)))
        for el in sec.findall(W+'printerSettings'):sec.remove(el)
        old.getparent().replace(old,sec)
    if len(body)>2 and body[-3].tag==W+'tbl' and body[-2].tag==W+'p' and len(body[-2])==1 and body[-2][0].tag==W+'pPr':
        pp=body[-2][0]
        pp.clear()
        ET.SubElement(pp,W+'spacing',{W+'before':'0',W+'after':'0',W+'line':'20',W+'lineRule':'exact'})
        ET.SubElement(ET.SubElement(pp,W+'rPr'),W+'sz',{W+'val':'2'})
    if body[0].tag==W+'p':
        pp=body[0].find(W+'pPr')
        if pp is None:
            pp=ET.Element(W+'pPr');body[0].insert(0,pp)
        if (e:=pp.find(W+'pageBreakBefore')) is not None:pp.remove(e)
        if continued and (spacing:=pp.find(W+'spacing')) is not None:
            spacing.set(W+'before','0');spacing.set(W+'beforeLines','0')
            spacing.set(W+'beforeAutospacing','0')
        if inpara:
            ind=pp.find(W+'ind')
            if ind is None:
                ind=ET.Element(W+'ind');pp.insert(0,ind)
            for key in ('hanging','hangingChars'):ind.attrib.pop(W+key,None)
            for key in ('firstLine','firstLineChars'):ind.set(W+key,'0')
    if trailing and len(body)>2 and body[-2].tag==W+'p':
        p=body[-2]
        if not p.xpath('.//*[local-name()="t" or local-name()="drawing" or local-name()="object" or local-name()="oMath" or local-name()="fldChar" or local-name()="sectPr" or local-name()="pict"]') and body[-3].tag==W+'p':
            body.remove(p)
    # Preserve cached results of references whose targets were outside the selection.
    locked=0
    fields=[]
    for el in doc.iter():
        if el.tag==W+'fldChar':
            kind=el.get(W+'fldCharType')
            if kind=='begin':fields.append([el,''])
            if kind=='end' and fields:fields.pop()
        elif el.tag==W+'instrText' and fields:
            fields[-1][1]+=el.text or ''
            if re.match(r'(?i)\s*(?:STYLEREF|SEQ|TOC|AUTONUM|LISTNUM|PAGEREF|REF|NOTEREF|NUMPAGES|SECTIONPAGES)\b',fields[-1][1]) and not fields[-1][0].get(W+'fldLock'):
                fields[-1][0].set(W+'fldLock','1');locked+=1
    if locked:notes.append(f'已锁定 {locked} 处编号、目录或引用域，保留原显示结果。')
    # Unused Word header assets should never leak to a new file.
    parts[DOC]=serial(doc)
    used={v for e in doc.iter() for k,v in e.attrib.items() if k.startswith(R)}
    for link in list(rel):
        if link.get('Type','').split('/')[-1] in ('image','oleObject','package','hyperlink','chart') and link.get('Id') not in used:rel.remove(link)
    parts[REL]=serial(rel)
    keep=set()
    def retain(name):
        if name in keep:return
        if name and name not in parts:raise ValueError('Word 中缺少关联部件 '+name)
        keep.add(name)
        rf=relfile(name)
        if rf in parts:
            keep.add(rf)
            for e in parse(parts[rf]):
                if e.get('TargetMode')!='External':retain(resolve(name,e.get('Target')))
    retain('')
    for k in list(parts):
        if k not in keep:parts.pop(k)
    return doc

def write_docx(dest,parts,types):
    tt=ET.Element(CT+'Types',nsmap={None:CT[1:-1]})
    ET.SubElement(tt,CT+'Default',Extension='rels',ContentType='application/vnd.openxmlformats-package.relationships+xml')
    with ZipFile(dest,'w',compression=ZIP_DEFLATED,compresslevel=3) as z:
        for k,v in parts.items():
            if not k.endswith('.rels'):ET.SubElement(tt,CT+'Override',PartName='/'+k,ContentType=types[k])
            z.writestr(k,v)
        z.writestr('[Content_Types].xml',serial(tt))

def audit_docx(dest,orig):
    counts=Counter()
    notes=[]
    with ZipFile(dest) as z:
        if bad:=z.testzip():raise ValueError('文件校验失败 '+bad)
        doc=parse(z.read(DOC))
        rels={i.get('Id'):i for i in parse(z.read(REL))}
        for o in doc.findall('.//{*}OLEObject'):
            rid=o.get(R+'id')
            relation=rels.get(rid)
            if relation is None:raise ValueError('OLE 对象引用丢失。')
            if relation.get('TargetMode')=='External':
                notes.append('含外链 OLE 对象，编辑依赖外部文件。');continue
            data=z.read(resolve(DOC,relation.get('Target')))
            mt=o.get('ProgID','').lower().startswith(('equation.','mathtype'))
            if mt:
                if not native(data) or digest(data) not in orig.ole:raise ValueError('公式嵌入数据与原文件不一致。')
                counts['mt']+=1
            else:
                counts['others']+=1
                if digest(data) not in orig.ole:notes.append('其他 OLE 对象由 Word 重新封装，请核对。')
        counts['math']=len(doc.findall('.//{*}oMath'))
        for el in doc.xpath('//*[local-name()="blip" or local-name()="imagedata"]'):
            rid=el.get(R+'embed') or el.get(R+'id')
            if not rid or rid not in rels or rels[rid].get('TargetMode')=='External':
                notes.append('有外链或特殊图片，请检查显示。');continue
            data=z.read(resolve(DOC,rels[rid].get('Target')))
            if digest(data) not in orig.media:notes.append('部分图像或预览由 Word 重新编码，请检查清晰度。')
            else:counts['same']+=1
            if not any(a.tag==W+'object' for a in el.iterancestors()):counts['fig']+=1
        return counts,list(dict.fromkeys(notes))


def printed_labels(src,x):
    result=defaultdict(set)
    for j in range(x.a-1,x.b):
        for line in src[j].get_text().splitlines():
            mat=re.match(r'^\s*(\d+(?:\.\d+)*[.、)]?)\s*(\D.*)$',line)
            if mat:result[normal(mat[2])].add(mat[1])
    return result

def numbering(parts,root,rng,src,x):
    labels=printed_labels(src,x)
    chosen=set()
    confirmed={}
    index=0
    if not all(k in parts for k in ('word/numbering.xml','word/styles.xml')):return {}
    styles=parse(parts['word/styles.xml'])
    num=parse(parts['word/numbering.xml'])
    def info(node):
        pid=node.find(W+'pPr/'+W+'numPr/'+W+'numId')
        if pid is not None:return pid.get(W+'val')
    styles={st.get(W+'styleId'):info(st) for st in styles.findall(W+'style')}
    for p in root.find(W+'body'):
        if p.tag!=W+'p':
            index+=sum(1 for el in p.iter(W+'p') if not any(t.tag==W+'txbxContent' for t in el.iterancestors()))
            continue
        index+=1
        ps=p.find(W+'pPr/'+W+'pStyle')
        ident=info(p) or (styles.get(ps.get(W+'val')) if ps is not None else None)
        if not ident or ident=='0':continue
        title=normal(''.join(t.text or '' for t in p.iter(W+'t')))
        label=''
        if len(labels.get(title,()))==1:
            label=next(iter(labels[title]))
            if len(title)>=3:confirmed[title]=label
        if ident in chosen:continue
        if not label:
            try:
                para=rng.Paragraphs.Item(index).Range
                if title and normal(para.Text).startswith(title[:24]):label=str(para.ListFormat.ListString)
            except Exception:continue
        if not re.fullmatch(r'\d+(?:\.\d+)*[.、)]?',label):continue
        nums=re.findall(r'\d+',label)
        scheme=next((n for n in num.findall(W+'num') if n.get(W+'numId')==ident),None)
        if scheme is None:continue
        aid=scheme.find(W+'abstractNumId').get(W+'val')
        abstract=next((a for a in num.findall(W+'abstractNum') if a.get(W+'abstractNumId')==aid),None)
        for lvl,val in enumerate(nums):
            if abstract is not None:
                item=next((level for level in abstract.findall(W+'lvl') if level.get(W+'ilvl')==str(lvl)),None)
                if item is not None:
                    start=item.find(W+'start')
                    if start is None:
                        start=ET.Element(W+'start')
                        item.insert(0,start)
                    start.set(W+'val',val)
            override=next((n for n in scheme.findall(W+'lvlOverride') if n.get(W+'ilvl')==str(lvl)),None)
            if override is None:override=ET.SubElement(scheme,W+'lvlOverride',{W+'ilvl':str(lvl)})
            sv=override.find(W+'startOverride')
            if sv is None:
                sv=ET.Element(W+'startOverride');override.insert(0,sv)
            sv.set(W+'val',val)
        chosen.add(ident)
        parts['word/numbering.xml']=serial(num)
    return confirmed

def word_open(w,path):
    return w.Documents.Open(str(path),False,True,False,'!no-password!','',False,'!no-password!','',0,0,False,False,0,True)
def word_pdf(d,path):
    d.ExportAsFixedFormat(str(path),17,False,0,0,1,1,0,False,False,1,True,True,False)

@contextmanager
def office():
    import pythoncom,win32com.client
    pythoncom.CoInitialize()
    w=None
    try:
        try:w=win32com.client.DispatchEx('Word.Application')
        except Exception as e:raise ValueError('可编辑拆分需要安装 Microsoft Word 桌面版。') from e
        w.Visible=False;w.DisplayAlerts=0;w.AutomationSecurity=3
        yield w
    finally:
        if w is not None:
            try:w.Quit(0)
            except Exception:pass
        pythoncom.CoUninitialize()

def normal(s):
    return re.sub(r'[\s\x00-\x1f\u200b\u00ad\u3000]+','',s or '')
def clip_toc(parts,before,notes):
    if b'TOC ' not in parts[DOC]:return
    root=parse(parts[DOC])
    body=root.find(W+'body')
    nodes=list(body)[:-1]
    if not nodes or not any(re.match(r'(?i)\s*TOC\b',e.text or '') for e in body.iter(W+'instrText')):return
    para=lambda p:normal(''.join(e.text or '' for e in p.iter(W+'t')))
    values=[para(p) for p in nodes]
    full=''.join(values)
    if not before or before==full:return
    if full.count(before)!=1:
        if len(full)>len(before)+100:raise ValueError('目录跨越拆分边界，无法安全确定目录项。请尝试选取完整目录。')
        return
    lo=full.index(before);hi=lo+len(before)
    cursor=0
    for n,s in zip(nodes,values):
        if (cursor<lo or cursor>=hi) and (s or lo>0 and cursor==0):body.remove(n)
        cursor+=len(s)
    # Partial TOC is kept as formatted paragraphs. Strip only the enclosing TOC field.
    stack=[]
    for e in list(body.iter()):
        if e.tag==W+'fldChar':
            k=e.get(W+'fldCharType')
            if k=='begin':stack.append([e,False])
            elif k=='separate' and stack and stack[-1][1]:e.getparent().remove(e)
            elif k=='end':
                if not stack or stack.pop()[1]:e.getparent().remove(e)
        if e.tag==W+'instrText' and re.match(r'(?i)\s*TOC\b',e.text or '') and stack:
            beg=stack[-1][0];beg.getparent().remove(beg);stack[-1][1]=True
            e.getparent().remove(e)
    notes.append('只选取了目录中的部分条目，已保留其排版和页码，移除外层目录域。')
    parts[DOC]=serial(root)

def table_edge(d,pos):
    if pos<=0 or pos>=d.Content.End:return None
    point=d.Range(pos,pos)
    if not point.Information(12):return None
    try:
        row=point.Rows(1).Range
        if row.Start==pos:return None
        result=[]
        for c in row.Cells:
            cell=[]
            for paragraph in c.Range.Paragraphs:
                pp=paragraph.Range
                first=pp.Characters.First.Information(3)
                last=pp.Characters(max(1,pp.Characters.Count-1)).Information(3)
                cell.append((first,last,pp.Start,pp.End,pp.InlineShapes.Count,pp.OMaths.Count))
            result.append(cell)
        return row.Start,row.End,result
    except Exception as e:raise ValueError('分页落在含合并单元格的表格行内，请把选择范围扩展到完整表格。') from e

def clip_rows(parts,x,edges):
    root=parse(parts[DOC])
    drop=[0,0]
    body=root.find(W+'body')
    for edge,idx in zip(edges,(0,-1)):
        if edge is None:continue
        if idx<0 and edge==edges[0]:continue
        row=body.findall(W+'tbl')[idx].findall(W+'tr')[idx]
        cells=row.findall(W+'tc')
        if len(cells)!=len(edge[2]):raise ValueError('表格跨页列数不一致，请扩展至完整表格。')
        for tc,cell in zip(cells,edge[2]):
            pp=tc.findall(W+'p')
            if len(pp)!=len(cell):raise ValueError('复杂表格行未能安全拆分。')
            for p,(f,l,_,__,fig,math) in zip(pp,cell):
                if l<x.a or f>x.b:
                    if not fig and not math and not any(k.tag in (W+'t',W+'fldChar',W+'drawing',W+'object',W+'pict') for k in p.iter()):continue
                    tc.remove(p)
                    drop[0]+=fig;drop[1]+=math
                elif f<x.a or l>x.b:raise ValueError('同一单元格的段落跨页，请扩大至完整段落。')
            if not tc.findall(W+'p'):ET.SubElement(tc,W+'p')
    parts[DOC]=serial(root)
    return drop

def sync_display(parts,root,src,x,continued,notes):
    if continued and len(root.findall('.//'+W+'sectPr'))==1:
        headers=[]
        for j in range(x.a-1,min(x.b,x.a+2)):
            pg=src[j]
            headers+=[b[4].strip() for b in pg.get_text("blocks") if b[1]<pg.rect.height*.089 and b[3]<pg.rect.height*.1 and len(b[4].strip())>1]
        known=[normal(k[1]) for k in src.get_toc() if k[0]==1 and k[2]<=x.a]
        for name in list(parts):
            if 'header' not in name or not name.endswith('.xml') or b'STYLEREF' not in parts[name]:continue
            hdr=parse(parts[name])
            for p in hdr.iter(W+'p'):
                instr=''.join(e.text or '' for e in p.iter(W+'instrText')).strip()
                if not re.fullmatch(r'(?i)STYLEREF\s+"?1"?',instr):continue
                spans=list(p.iter(W+'t'))
                if not spans:continue
                saved=normal(''.join(e.text or '' for e in spans))
                match=next((t for t in headers if normal(t)==saved),None)
                if match is None and known:match=next((t for t in headers if len(normal(t))>=3 and known[-1].endswith(normal(t))),None)
                if match and normal(match)!=saved:
                    spans[0].text=match
                    for e in spans[1:]:e.text=''
                if match or saved:
                    for e in p.iter(W+'fldChar'):
                        if e.get(W+'fldCharType')=='begin':e.set(W+'fldLock','1')
                    parts[name]=serial(hdr)
                    if not match:notes.append('动态页眉未能与本页对应，已保留原稿缓存，请检查。')
    if b'PAGEREF' not in parts[DOC]:return
    changed=0
    lines=defaultdict(set)
    for j in range(x.a-1,x.b):
        for line in src[j].get_text().splitlines():
            m=re.fullmatch(r'(.+?)\.{3,}(\d+)',normal(line))
            if m:lines[m[1]].add(m[2])
    for p in root.iter(W+'p'):
        if not any('PAGEREF' in (k.text or '') for k in p.iter(W+'instrText')):continue
        spans=list(p.iter(W+'t'))
        if len(spans)<2 or not (spans[-1].text or '').isdecimal():continue
        key=normal(''.join(k.text or '' for k in spans[:-1]))
        if key in lines and len(lines[key])==1 and spans[-1].text not in lines[key]:
            spans[-1].text=next(iter(lines[key]));changed+=1
    if changed:
        parts[DOC]=serial(root)
        notes.append(f'有 {changed} 处目录页码缓存与整稿导出不同，已按整稿显示值同步。')

# Variants are rendered in a staging directory. Only changes that bring the
# edited document closer to Word's export of the original are committed.
V='{urn:schemas-microsoft-com:vml}'
WP='{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'

def inline_index(root,rels,hashes):
    """Index simple, unambiguous legacy inline pictures. Never transplant an OLE preview."""
    entries={}
    kind=next((s for s in root.iter(V+'shapetype') if s.get('id')=='_x0000_t75'),None)
    if kind is not None and any(i.tag not in {V+'shapetype',V+'stroke',V+'formulas',V+'f',V+'path','{urn:schemas-microsoft-com:office:office}lock'} or
                                any(key.startswith(R) for key in i.attrib) for i in kind.iter()):
        kind=None
    def media(rid):
        rel=rels.get(rid)
        if rel is not None and rel.get('TargetMode')!='External':
            return hashes.get(resolve(DOC,rel.get('Target')))
    # Reused images with different layouts must never be matched by hash alone.
    for blip in root.findall('.//{*}blip'):
        entries[media(blip.get(R+'embed'))]=None
    for pic in root.iter(W+'pict'):
        shape=pic.find(V+'shape')
        if shape is None or len(shape)!=1 or shape[0].tag!=V+'imagedata':continue
        img=shape[0]
        key=media(img.get(R+'id'))
        if not key:continue
        if key in entries:
            entries[key]=None;continue
        entries[key]=None
        if shape.get('type')!='#_x0000_t75' or set(shape.attrib)-{'id','style','type'}:continue
        if pic.getparent().tag!=W+'r' or any(n.tag.endswith('}AlternateContent') for n in pic.iterancestors()):continue
        if set(img.attrib)-{R+'id','{urn:schemas-microsoft-com:office:office}title','cropleft','croptop','cropright','cropbottom'} or len(img):continue
        dims=re.fullmatch(r'width:([\d.]+)(pt|in);height:([\d.]+)(pt|in);?',shape.get('style','').replace(' ',''))
        if not dims:continue
        try:
            size=tuple(round(float(dims[j])*(12700 if dims[j+1]=='pt' else 914400)) for j in (1,3))
            crop=tuple(round(int(img.get('crop'+side,'0').removesuffix('f'))*100000/65536) for side in ('left','top','right','bottom'))
        except (ValueError,OverflowError):continue
        entries[key]=(size,crop,shape)
    return entries,kind

def original_pictures(doc,parts,o):
    if not o.inline:return 0
    rels={r.get('Id'):r for r in parse(parts[REL])}
    used={v for el in doc.iter(V+'shape') if (v:=el.get('id'))}
    typ=next((s for s in doc.iter(V+'shapetype') if s.get('id')=='_x0000_t75'),None)
    n=0
    for drawing in list(doc.iter(W+'drawing')):
        inline=drawing.find(WP+'inline')
        if inline is None or drawing.getparent().tag!=W+'r':continue
        if any(el.tag.endswith('}AlternateContent') for el in drawing.iterancestors()):continue
        images=drawing.findall('.//{*}blip')
        if len(images)!=1:continue
        rid=images[0].get(R+'embed')
        r=rels.get(rid)
        if r is None or r.get('TargetMode')=='External':continue
        data=parts.get(resolve(DOC,r.get('Target')))
        match=o.inline.get(digest(data)) if data else None
        if not match:continue
        size,crop,shape=match
        ext=inline.find(WP+'extent')
        rect=inline.find('.//{*}srcRect')
        if ext is None:continue
        try:
            if any(abs(int(ext.get(k))-v)>635 for k,v in zip(('cx','cy'),size)):continue
            if any(abs((int(rect.get(k,'0')) if rect is not None else 0)-v)>2 for k,v in zip('ltrb',crop)):continue
        except (TypeError,ValueError):continue
        legacy=deepcopy(shape)
        if not legacy.get('id') or legacy.get('id') in used:
            sid=1025
            while f'_x0000_i{sid}' in used:sid+=1
            legacy.set('id',f'_x0000_i{sid}')
        used.add(legacy.get('id'))
        legacy[0].set(R+'id',rid)
        pic=ET.Element(W+'pict')
        if typ is None and o.pic_type is not None:
            typ=deepcopy(o.pic_type)
            pic.append(typ)
        pic.append(legacy)
        drawing.getparent().replace(drawing,pic)
        n+=1
    return n

def toc_format(doc,parts):
    # Inside a Word TOC the hyperlink style is suppressed by the enclosing
    # field. A partial TOC no longer has that field. Keep its actual links.
    if 'word/styles.xml' not in parts:return 0
    styles=parse(parts['word/styles.xml'])
    ids={s.get(W+'styleId') for s in styles.findall(W+'style')
         if s.find(W+'name') is not None and s.find(W+'name').get(W+'val','').casefold() in ('hyperlink','followedhyperlink','超链接','已访问的超链接')}
    found=0
    for link in doc.iter(W+'hyperlink'):
        if not link.get(W+'anchor') or link.get(R+'id'):continue
        if not any('PAGEREF' in (t.text or '') for t in link.getparent().iter(W+'instrText')):continue
        for style in link.findall('./'+W+'r/'+W+'rPr/'+W+'rStyle'):
            if style.get(W+'val') in ids:
                style.getparent().remove(style)
                found+=1
    return found

def section_tail(doc,o,ei,inpara):
    # A selection ending immediately before a section break excludes the
    # paragraph mark. Word can then silently substitute Normal paragraph settings.
    par=o.sections[ei].getparent()
    if par.tag!=W+'pPr':return False
    body=doc.find(W+'body')
    if len(body)<2 or body[-2].tag!=W+'p' or (inpara and len(body)==2):return False
    p=body[-2]
    if p.find(W+'pPr/'+W+'sectPr') is not None:return False
    text=lambda q:''.join(e.text or '' for e in q.iter(W+'t'))
    if not text(p) or text(p)!=text(par.getparent()):return False
    old=p.find(W+'pPr')
    # Keep local styles, numbering, embedded-object references and run properties.
    allowed={W+k for k in ('jc','ind','spacing','tabs','adjustRightInd','snapToGrid','contextualSpacing','textAlignment','bidi','suppressAutoHyphens')}
    if not any(q.tag in allowed for q in par):return False
    if old is None:
        old=ET.Element(W+'pPr');p.insert(0,old)
    for el in list(old):
        if el.tag in allowed:old.remove(el)
    for el in par:
        if el.tag in allowed and not any(k.startswith(R) for sub in el.iter() for k in sub.attrib):
            insert_property(old,deepcopy(el))
    return True

def tail_properties(d,end,doc,parts,inpara):
    """Read formatting across the cut. Do not copy text, sections or objects."""
    body=doc.find(W+'body')
    if len(body)<2 or body[-2].tag!=W+'p' or end<=0:return False
    p=body[-2]
    if p.find(W+'pPr/'+W+'sectPr') is not None:return False
    r=d.Range(end-1,end)
    if r.Information(12):return False
    whole=r.Paragraphs.First.Range
    if whole.End<=end:return False
    flat=parse(whole.WordOpenXML.encode('utf8'))
    docs={e.get(PK+'name'):e[0][0] for e in flat if e[0].tag==PK+'xmlData' and len(e[0])}
    full=docs.get('/'+DOC)
    if full is None:return False
    src=full.find(W+'body/'+W+'p')
    if src is None:return False
    bodytext=lambda para:''.join(e.text or '' for e in para.iter(W+'t'))
    txt=bodytext(p)
    if not txt or txt not in bodytext(src):return False
    pp=src.find(W+'pPr')
    if pp is None:return False
    old=p.find(W+'pPr')
    if old is None:
        old=ET.Element(W+'pPr');p.insert(0,old)
    single=body[0]==p and inpara
    first=serial(old)
    allowed={W+k for k in ('jc','ind','spacing','tabs','adjustRightInd','snapToGrid','contextualSpacing','textAlignment','bidi','suppressAutoHyphens','wordWrap','kinsoku','autoSpaceDE','autoSpaceDN')}
    ps=pp.find(W+'pStyle')
    if ps is not None and '/word/styles.xml' in docs and 'word/styles.xml' in parts:
        sid=ps.get(W+'val')
        def style_name(styles):
            tag=next((s.find(W+'name') for s in styles.findall(W+'style') if s.get(W+'styleId')==sid),None)
            return tag.get(W+'val') if tag is not None else None
        name=style_name(docs['/word/styles.xml'])
        if name and name==style_name(parse(parts['word/styles.xml'])):allowed.add(W+'pStyle')
    for el in pp:
        if el.tag not in allowed or any(k.startswith(R) for sub in el.iter() for k in sub.attrib):continue
        prop=deepcopy(el)
        if single and el.tag==W+'ind':
            for k in ('hanging','hangingChars'):prop.attrib.pop(W+k,None)
            for k in ('firstLine','firstLineChars'):prop.set(W+k,'0')
        if single and el.tag==W+'spacing':
            for k in ('before','beforeLines','beforeAutospacing'):prop.set(W+k,'0')
        prev=old.find(el.tag)
        if prev is not None:old.replace(prev,prop)
        else:insert_property(old,prop)
    return first!=serial(old)


def insert_property(pp,node):
    order='pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange'.split()
    rank={W+k:i for i,k in enumerate(order)}
    j=next((i for i,e in enumerate(pp) if rank.get(e.tag,100)>rank.get(node.tag,100)),len(pp))
    pp.insert(j,node)

def set_leading(doc,twips):
    first=doc.find(W+'body')[0]
    if first.tag!=W+'p':return False
    pp=first.find(W+'pPr')
    if pp is None:
        pp=ET.Element(W+'pPr');first.insert(0,pp)
    gap=pp.find(W+'spacing')
    if gap is None:
        gap=ET.Element(W+'spacing');insert_property(pp,gap)
    gap.set(W+'beforeLines','0')
    gap.set(W+'beforeAutospacing','0')
    gap.set(W+'before',str(twips))
    return True

def vertical_shift(page,copy):
    """Use multiple text lines as anchors. Ignore fixed headers and footers."""
    def anchors(p):
        rows={}
        for b in p.get_text('dict',flags=0)['blocks']:
            for line in b.get('lines',[]):
                if line.get('dir')!=(1.,0.) or not line['spans']:continue
                txt=normal(''.join(s['text'] for s in line['spans']))
                if not txt:continue
                xy=line['spans'][0]['origin']
                rows[txt]=xy if txt not in rows else None
        return rows
    ref,other=anchors(page),anchors(copy)
    offsets=[]
    for key,a in ref.items():
        b=other.get(key)
        if a is None or b is None or abs(a[0]-b[0])>0.55:continue
        if a[1]>.94*page.rect.height:continue
        dy=b[1]-a[1]
        if abs(dy)>.18:offsets.append((a[1],dy))
    offsets.sort()
    if not offsets or offsets[0][0]>page.rect.height*.45:return 0.
    values=[dy for _,dy in offsets[:12]]
    center=sorted(values)[len(values)//2]
    if sum(abs(v-center)<.24 for v in values)<len(values)*.7:return 0.
    if len(values)<2 and len(ref)>3 and offsets[0][0]>.28*page.rect.height:return 0.
    return center

def render_distance(p,q):
    """Sum absolute RGB differences at 1x and 2x. Zero means both renders match."""
    import numpy as np
    if p.rect!=q.rect or p.rotation!=q.rotation:return 10**12
    total=0
    for zoom in (1.,2.):
        z=min(zoom,2400/max(p.rect.width,p.rect.height,1))
        m=fitz.Matrix(z,z)
        u=p.get_pixmap(matrix=m,alpha=False,annots=True)
        v=q.get_pixmap(matrix=m,alpha=False,annots=True)
        if (u.width,u.height)!=(v.width,v.height):return 10**12
        a=np.frombuffer(u.samples_mv,dtype=np.uint8)
        b=np.frombuffer(v.samples_mv,dtype=np.uint8)
        if not np.array_equal(a,b):
            # Chunking avoids a large temporary buffer for oversized pages.
            for j in range(0,a.size,1048576):
                sl=slice(j,j+1048576)
                total+=int(np.abs(a[sl].astype(np.int16)-b[sl]).sum())
    return total

@dataclass
class WordReview:
    path:Path
    count:int
    textdiff:list
    distance:list
    after:str
    space:float
    shift:float
    def improves(self,prev,target,source_text):
        # Word reports certain inline DrawingML pictures as "/" and VML
        # pictures as a control character. Accept restoration only when the
        # read-back matches the source or previous version exactly.
        if self.after!=prev.after and self.after!=source_text:return False
        if not set(self.textdiff).issubset(prev.textdiff):return False
        if self.count!=prev.count:
            return self.count==target and not self.textdiff
        if any(a>b for a,b in zip(self.distance,prev.distance)):return False
        return self.textdiff!=prev.textdiff or self.distance!=prev.distance

def review_word(w,path,original,x,expect,folder):
    expected,maths,floating=expect
    check=folder/'review.pdf'
    test=word_open(w,path)
    try:
        test.Repaginate()
        actual=test.InlineShapes.Count
        if floating is not None and test.Shapes.Count!=floating:raise ValueError('浮动图形数量与原选区不符，请选择包含对象锚点的完整页面。')
        if expected!=actual or maths!=test.OMaths.Count:
            raise ValueError(f'选区与回读的嵌入对象数量不一致（行内对象 {expected} → {actual}，原生公式 {maths} → {test.OMaths.Count}），可能切在表格或域内。')
        after=normal(test.Content.Text)
        try:space=float(test.Paragraphs.First.SpaceBefore)
        except Exception:space=0.
        word_pdf(test,check)
    finally:test.Close(0)
    distance=[];textdiff=[];shift=0.
    with fitz.open(check) as final:
        count=len(final)
        for j,p in enumerate(final):
            src=original[x.a-1+j] if j<=x.b-x.a else None
            rendered=normal(p.get_text())
            orig=normal(src.get_text()) if src is not None else ''
            if rendered!=orig:textdiff.append(j+1)
            if any(e in rendered and e not in orig for e in ('错误!','错误！','Error!','未找到引用源','找不到引用源')):
                raise ValueError(f'第 {j+1} 页出现新的域错误，请扩大至完整章节。')
            distance.append(render_distance(src,p) if src is not None else 10**12)
            if j==0 and distance[0] and src is not None:shift=vertical_shift(src,p)
    return WordReview(path,count,textdiff,distance,after,space,shift)

def blockkey(el):
    return el.tag,''.join(t.text or '' for t in el.iter(W+'t')),sum(1 for t in el.iter(W+'object'))

def original_slice(o,parts):
    # Word supplies physical-page boundaries and a minimal set of related parts.
    # Crop the original body to a unique contiguous interval. Keep Word's
    # partial paragraphs, section boundaries, remapped fields and table edges.
    boundary=parse(parts[DOC])
    segment=boundary.find(W+'body')
    original=o.root.find(W+'body')
    offsets=Counter()
    for i,block in enumerate(segment):
        found=o.keys.get(blockkey(block),[])
        if len(found)==1:offsets[found[0]-i]+=1
    if not offsets:return None
    pair=offsets.most_common(2)
    if len(pair)==2 and pair[0][1]==pair[1][1]:return None
    start=pair[0][0]
    end=start+len(segment)-1
    if start<0 or end>len(original)-1:return None
    if segment[-1].tag!=W+'sectPr':return None
    # Materialize only the retained interval to avoid copying unrelated binary data.
    dst=ET.Element(o.root.tag,attrib=dict(o.root.attrib),nsmap=o.root.nsmap)
    body=ET.SubElement(dst,W+'body')
    for node in original[start:end]:body.append(deepcopy(node))
    body.append(deepcopy(segment[-1]))
    selected={r.get('Id'):r for r in parse(parts[REL])}
    def refs(node):
        return [(e,k,v) for e in node.iter() for k,v in e.attrib.items() if k.startswith(R)]
    def restore(a,b):
        if blockkey(a)!=blockkey(b) or a.tag not in (W+'p',W+'tbl'):return False
        unsafe={'bookmarkStart','bookmarkEnd','fldChar','fldSimple','instrText','sectPr','commentRangeStart','footnoteReference','endnoteReference','sdt','customXml','hyperlink','altChunk'}
        for node in (a,b):
            if any(ET.QName(e).localname in unsafe for e in node.iter() if isinstance(e.tag,str)):return False
        def detail(t):
            return [(v.tag,v.get(W+'val'),v.text) for v in t.iter() if v.tag in (W+'pStyle',W+'rStyle',W+'numId',W+'br',W+'tab',W+'tblStyle',W+'t','{http://schemas.openxmlformats.org/officeDocument/2006/math}t')]
        if detail(a)!=detail(b):return False
        rel_a,rel_b=refs(a),refs(b)
        if len(rel_a)!=len(rel_b):return False
        for (el,k,rid),(other,key,alt) in zip(rel_a,rel_b):
            old=o.relationships.get(rid);new=selected.get(alt)
            if k!=key or el.tag!=other.tag or old is None or new is None or old.get('Type')!=new.get('Type'):return False
            if old.get('TargetMode')=='External' or new.get('TargetMode')=='External':return False
            source=resolve(DOC,old.get('Target'));target=resolve(DOC,new.get('Target'))
            if target not in parts:return False
            key=o.hashes.get(source) or (digest(o.z.read(source)) if source.startswith('word/embeddings/') else None)
            if not key or key!=digest(parts[target]):return False
            el.set(k,alt)
        return True
    n=0
    for i in range(len(segment)-1):
        a,b=body[i],segment[i]
        if (i in (0,len(segment)-2) and b.tag==W+'tbl') or not restore(a,b):
            body.replace(a,deepcopy(b))
        else:
            if i==0 and b.tag==W+'p':
                pp=a.find(W+'pPr');new=b.find(W+'pPr')
                if pp is not None:a.remove(pp)
                if new is not None:a.insert(0,deepcopy(new))
            n+=1
    if n:return serial(dst),n

def align_word(w,o,src,x,dest,parts,types,expect,ei,section_end,partial_toc,inpara,progress,before,d,tail):
    stats,warn=audit_docx(dest,o)
    target=x.b-x.a+1
    applied=[]
    native=None
    try:
        crop=original_slice(o,parts)
        if crop:
            xml,n=crop
            folder=dest.parent/'native'
            folder.mkdir()
            cand=folder/dest.name
            write_docx(cand,{**parts,DOC:xml},types)
            counts,alerts=audit_docx(cand,o)
            if counts==stats and not set(alerts)-set(warn):
                native=review_word(w,cand,src,x,expect,folder)
    except Halt:raise
    except Exception:native=None
    def exact(test):return test.count==target and not test.textdiff and not any(test.distance)
    if native is not None and exact(native) and native.after==before:
        os.replace(native.path,dest)
        os.replace(native.path.parent/'review.pdf',dest.parent/'review.pdf')
        return native,stats,warn,[f'原稿直接裁取 {n} 个完整段落或表格']
    baseline=review_word(w,dest,src,x,expect,dest.parent)
    best=baseline
    if native is not None and (native.improves(baseline,target,before) or
            (native.after==baseline.after and native.count==baseline.count and native.textdiff==baseline.textdiff and native.distance==baseline.distance)):
        best=native
        parts[DOC]=xml
        applied.append(f'原稿直接裁取 {n} 个完整段落或表格')
    def done():return exact(best)
    if best is baseline and done():return best,stats,warn,[]
    serialno=0
    # This also protects literal slashes, spaces, field codes and native math
    # text independently of Word's representation of inline pictures.
    def content(xml):
        return [(i.tag,i.text) for i in parse(xml).iter() if i.text and isinstance(i.tag,str) and ET.QName(i).localname in ('t','instrText','delText')]
    saved=content(parts[DOC])
    def attempt(xml,labels):
        nonlocal best,serialno,applied
        if xml==parts[DOC] or content(xml)!=saved:return False
        serialno+=1
        progress('正在按原稿校准 Word 排版并回读验证')
        folder=dest.parent/f'check{serialno}'
        folder.mkdir()
        candidate=folder/dest.name
        try:
            write_docx(candidate,{**parts,DOC:xml},types)
            counts,alerts=audit_docx(candidate,o)
            if counts!=stats or set(alerts)-set(warn):return False
            trial=review_word(w,candidate,src,x,expect,folder)
            if not trial.improves(best,target,before):return False
        except Halt:raise
        except Exception:
            # A failed trial must not replace a validated original extraction.
            return False
        parts[DOC]=xml
        best=trial
        applied+=labels
        return True
    if not done() and tail is not None and best.distance[-1]:
        cropped=parse(parts[DOC])
        try:changed=tail_properties(d,tail,cropped,parts,inpara)
        except Exception:changed=False
        if changed:attempt(serial(cropped),['跨页段落格式'])
    if not done() and section_end and best.distance[-1]:
        base=parse(parts[DOC])
        if section_tail(base,o,ei,inpara):attempt(serial(base),['分节处段落格式'])
    if not done() and stats['fig']:
        base=parse(parts[DOC])
        pics=original_pictures(base,parts,o)
        if pics:attempt(serial(base),[f'{pics} 张插图的原始排版'])
    if not done() and best.shift and 0<=best.space<1000:
        # Quantize only when the measured difference is within Word PDF's
        # coordinate rounding interval of a whole point.
        def probe(current,dy):
            value=max(0,current-dy)
            if abs(value-round(value))<.089:value=round(value)
            return round(value*20)
        initial=probe(best.space,best.shift)
        tried=set()
        for step in range(3):
            if done() or not best.shift:break
            twips=initial if step==0 else probe(best.space,best.shift)
            if twips in tried:twips=0
            if twips in tried or twips>31680:break
            tried.add(twips)
            doc=parse(parts[DOC])
            if not set_leading(doc,twips):break
            attempt(serial(doc),['首段段前间距'])
    if not done() and partial_toc:
        doc=parse(parts[DOC])
        if toc_format(doc,parts):attempt(serial(doc),['目录文字样式'])
    if best is not baseline:
        os.replace(best.path,dest)
        os.replace(best.path.parent/'review.pdf',dest.parent/'review.pdf')
    return best,stats,warn,list(dict.fromkeys(applied))



def word_piece(w,d,o,src,x,dest,tmp,progress):
    notes=[]
    a=d.GoTo(1,1,x.a).Start if x.a>1 else 0
    b=d.GoTo(1,1,x.b+1).Start if x.b<len(src) else d.Content.End
    if b<=a:raise ValueError('空白页由 Word 自动补齐，没有可提取正文。')
    first=d.Range(a,a)
    if first.Information(3)!=x.a:notes.append('起始页为空白页或自动补齐页。')
    si=first.Information(2)-1
    number=first.Information(1)
    continued=a>d.Sections(si+1).Range.Start
    prev=d.Range(max(a-1,0),a).Text
    inpara=bool(prev and prev not in '\r\f\x07\x0b')
    edges=table_edge(d,a),table_edge(d,b)
    at_table=any(edges)
    if at_table:notes.append('拆分边界在表格内，请对照表头、合并单元格和续行。')
    if inpara:notes.append('从段落中部起页，首段已取消首行缩进。')
    end=b
    if end>a and d.Range(end-1,end).Text=='\x0c':end-=1
    if end<=a:raise ValueError('空白页仅含分页符。')
    trailing=d.Range(end-1,end).Text=='\r'
    ei=d.Range(max(a,end-1),max(a,end-1)).Information(2)-1
    r=d.Range(edges[0][0] if edges[0] else a,edges[1][1] if edges[1] else end)
    try:floating=r.ShapeRange.Count
    except Exception:floating=None
    expected=r.InlineShapes.Count
    maths=r.OMaths.Count
    before=normal(r.Text)
    parts,types=unpack_flat(r.WordOpenXML,o)
    if at_table:
        lost,om=clip_rows(parts,x,edges)
        expected-=lost;maths-=om
    clip_toc(parts,before,notes)
    root=restore_layout(parts,types,o,si,ei,number,continued,inpara,trailing,notes)
    sync_display(parts,root,src,x,continued,notes)
    labels={}
    try:labels=numbering(parts,root,r,src,x)
    except Exception:notes.append('自动编号需检查。')
    write_docx(dest,parts,types)
    progress('正在用 Word 回读公式、图片和分页')
    result,stats,warn,aligned=align_word(w,o,src,x,dest,parts,types,(expected,maths,floating),ei,
                                         end<b,any(v.startswith('只选取了目录') for v in notes),inpara,progress,before,d,
                                         end if not trailing and end==b and not edges[1] else None)
    notes.extend(warn)
    after,count,textdiff=result.after,result.count,result.textdiff
    if labels and textdiff:
        with fitz.open(dest.parent/'review.pdf') as res:
            check_labels=printed_labels(res,Piece(1,len(res)))
            for title,label in labels.items():
                if label not in check_labels.get(title,set()):
                    raise ValueError(f'自动编号 {label} 回读有变化，请扩大至完整章节或使用原样 PDF。')
    if at_table:
        notes.append('已按单元格内各段落的实际页码分开跨页行。')
    elif before!=after and not any('目录页码缓存' in note for note in notes) and before.replace('/','')!=after.replace('/',''):
        notes.append(f'正文或域结果变化，去除空白与控制符后为 {len(before)} → {len(after)} 字符。')
    if aligned:notes.append('已校准'+'、'.join(aligned)+'，已回读检查。')
    if count!=x.b-x.a+1:notes.append(f'Word 重新分页，原 {x.b-x.a+1} 页，现 {count} 页。')
    if textdiff:notes.append('可提取文字、顺序或编号存在差异的片段页码为 '+pagelist(textdiff)+'。')
    diff=[j+1 for j,v in enumerate(result.distance) if v]
    if diff:notes.append('与整稿的渲染像素有差异的片段页码为 '+pagelist(diff)+'。请对照图文位置、公式与页眉。')
    if not textdiff and count==x.b-x.a+1:
        notes.insert(0,'页数相同，逐页提取的文字去空白后相同。'+('两档渲染比对均逐像素一致。' if not diff else ''))
    msg=f'Word 回读 {count} 页。正文 MathType / Equation {stats["mt"]} 个，原生公式 {stats["math"]} 个，其他 OLE {stats["others"]} 个，插图引用 {stats["fig"]} 个。原始字节匹配的图片及预览 {stats["same"]} 个。'
    return msg,notes

def validate_word(path):
    if path.suffix.lower()!='.docx':return
    if not is_zipfile(path):raise ValueError('文件已加密或不是有效的 DOCX，请先在 Word 另存为普通 DOCX。')
    with ZipFile(path) as z:
        if DOC not in z.namelist():raise ValueError('没有找到 Word 正文。')
        if any(name.lower().endswith('vbaproject.bin') for name in z.namelist()):raise ValueError('请先在 Word 另存为无宏 DOCX。')
        for k in z.namelist():
            if not k.endswith('.rels'):continue
            for r in parse(z.read(k)):
                if r.get('TargetMode')=='External' and not r.get('Type','').endswith('/hyperlink'):
                    raise ValueError('发现外部链接的模板、图片或嵌入对象。请在 Word 中先把外部资源嵌入文档再拆分。')
        instructions=' '.join(e.text or '' for e in parse(z.read(DOC)).iter(W+'instrText'))
        if re.search(r'(?i)\b(?:DDEAUTO|DDE|INCLUDETEXT|INCLUDEPICTURE)\b',instructions):raise ValueError('文档含外部数据域，请先在本地 Word 内处理外链。')

def prepare_pdf(src):
    if not src.is_pdf or src.needs_pass or (src.metadata or {}).get('encryption'):raise ValueError('不支持加密或受限 PDF。请使用有权处理的未加密副本。')
    if src.is_repaired:raise ValueError('PDF 结构损坏，阅读器已尝试修复。请先重新导出完整文件。')
    if src.is_form_pdf or src.get_sigflags()>0 or src.xref_get_key(src.pdf_catalog(),'Perms')[0]!='null':raise ValueError('检测到表单或数字签名。为避免破坏填写信息，请使用无表单、无签名的 PDF 副本。')
    if not len(src):raise ValueError('文件没有可用页。')

def newdir(parent,stem,kind='拆分'):
    parent.mkdir(parents=True,exist_ok=True)
    stamp=time.strftime('%Y%m%d_%H%M%S')
    for j in range(10000):
        dest=parent/(tidy(stem,36)+'_'+kind+'_'+stamp+(f'_{j+1}' if j else ''))
        try:dest.mkdir()
        except FileExistsError:continue
        return dest
    raise FileExistsError('无法创建输出目录。')

class Session:
    def __init__(self,path,progress=lambda s:None):
        self.path=Path(path).resolve(strict=True)
        self.progress=progress
        self.word=self.path.suffix.lower() in ('.docx','.doc')
        if not self.path.is_file() or (not self.word and self.path.suffix.lower()!='.pdf'):raise ValueError('请打开 PDF、DOCX 或 DOC 文件。')
        if self.path.name.startswith('~$'):raise ValueError('这是 Word 锁文件，请选择原文档。')
        self.stack=None
        self.cached=None
    def __enter__(self):
        from contextlib import ExitStack
        self.stack=ExitStack()
        try:
            self.tmp=Path(self.stack.enter_context(tempfile.TemporaryDirectory(prefix='DocCut_'))).resolve()
            self.progress('正在核对源文件')
            self.sha=filehash(self.path)
            self.copy=self.tmp/('input'+self.path.suffix.lower())
            shutil.copyfile(self.path,self.copy)
            if filehash(self.copy)!=self.sha:raise ValueError('源文件正在变化，请保存后重试。')
            ref=self.copy
            if self.word:
                validate_word(self.copy)
                self.progress('正在启动独立的 Word 实例并打开副本')
                self.w=self.stack.enter_context(office())
                self.doc=word_open(self.w,self.copy)
                self.stack.callback(self.doc.Close,0)
                if self.doc.ProtectionType!=-1:raise ValueError('受保护文档请先在 Word 中解除限制。')
                if self.copy.suffix=='.doc':
                    self.copy=self.tmp/'converted.docx'
                    self.doc.SaveAs2(str(self.copy),16,False,'',False,'',False,False,False,False,False)
                self.progress('Word 正在排版并生成整稿预览，长文档可能需要几分钟')
                self.doc.Repaginate()
                ref=self.tmp/'ref.pdf'
                word_pdf(self.doc,ref)
                self.orig=None
            self.ref=ref;self.cached=None
            try:
                handle=self.stack.enter_context(ref.open('rb'))
                raw=self.stack.enter_context(pk.Pdf.open(handle,attempt_recovery=False))
            except pk.PasswordError:raise ValueError('不支持加密或受限 PDF。请使用有权处理的未加密副本。')
            except pk.PdfError:raise ValueError('PDF 文件无效、结构损坏或不完整，请重新导出。')
            if raw.is_encrypted:raise ValueError('不支持加密或受限 PDF。请使用有权处理的未加密副本。')
            try:self.src=self.stack.enter_context(fitz.open(ref))
            except (fitz.FileDataError,fitz.EmptyFileError):raise ValueError('PDF 文件无效、损坏或不完整，请重新导出。')
            prepare_pdf(self.src)
            self.src._native_index=Index(raw)
            import enhance
            self.supported=self.word or enhance.is_word_pdf(self.src)
            self.toc=self.src.get_toc(False)
            self.n=len(self.src)
            return self
        except BaseException:
            self.__exit__(None,None,None);raise
    def __exit__(self,*args):
        if self.stack:
            self.doc=None
            self.stack.close()
            self.stack=None
    def render(self,page,width,height):
        p=self.src[page-1]
        fit=min(width/p.rect.width,height/p.rect.height,3)
        return p.get_pixmap(matrix=fitz.Matrix(fit,fit),alpha=False).tobytes('ppm')
    def enhanced(self,quality,paired):
        if quality not in ('plain','formula','hd'):raise ValueError('请选择 PDF 处理方式。')
        if filehash(self.path)!=self.sha:raise ValueError('源文件已变动，请重新打开。')
        if quality=='plain':return None
        import enhance
        other=None
        wordpath=None
        wordsha=''
        if quality=='hd':
            if self.word:
                other=self.copy
                wordpath=self.path if self.path.suffix.lower()=='.docx' else self.copy
            else:
                if not paired:raise ValueError('高清修复需要该 PDF 导出时使用的 DOCX 原稿。')
                other=Path(paired).resolve(strict=True)
                if other.suffix.lower()!='.docx' or not is_zipfile(other):raise ValueError('请选择对应的 DOCX 原稿。')
                wordpath=other
            wordsha=filehash(other)
        key=(quality,other,wordsha)
        if self.cached and self.cached[0]==key:
            self.progress('复用本次已核验的整稿')
            return self.cached[1]
        self.progress('开始核对整稿')
        stage=self.tmp/'enhanced.pdf'
        self.cached=None
        result=enhance.improve(self.ref,stage,other,lambda pc,s:self.progress(f'{int(pc)}%    {s}'),
                 from_word=self.word,display_pdf=Path(self.path.stem+'_Word导出.pdf') if self.word else self.path,
                 display_word=wordpath)
        if filehash(self.path)!=self.sha or (other and filehash(other)!=wordsha):raise ValueError('源文件有变化，请重新打开。')
        self.cached=(key,result)
        return result
    def process(self,pieces,parent,fmt='both',whole=False,quality='plain',paired=None,status=lambda *args:None):
        if self.word and not whole and fmt=='docx':quality='plain'
        if not self.word and fmt=='docx':raise ValueError('PDF 不能直接拆为可编辑 Word。')
        if whole and not self.word and quality=='plain':raise ValueError('请选择“仅修公式”或“公式 + 高清图”。')
        result=self.enhanced(quality,paired)
        if whole:
            status(1,1,0)
            if not self.word and not result.changed:
                return '',0,result.notes,'无需重复生成。'+result.summary
            self.progress('正在保存整份 PDF 和核对记录')
            folder=newdir(Path(parent).resolve(),self.path.stem,kind='导出' if self.word else '修复')
            source=result.path if result else self.ref
            suffix={'plain':'Word导出','formula':'公式字距修复版','hd':'公式与高清图片修复版'}[quality]
            filename=tidy(self.path.stem,65)+'_'+suffix+'.pdf'
            docsha=filehash(source)
            summary=result.summary if result else f'整稿 {self.n} 页，书签 {len(self.toc)} 条'
            report=(result.report if result else summary+'\nWord 原样导出，未调整公式字距或替换图片。\n')
            report+=f'\n输入文件  {self.path.name}\n输入文件 SHA-256  {self.sha}\n输出文件  {filename}\n输出文件 SHA-256  {docsha}\n'
            if self.word:report+='Word 先导出整稿，公式和插图检查基于本次导出的 PDF。\n'
            with tempfile.TemporaryDirectory(dir=folder,prefix='.save_') as td:
                staged=Path(td)/filename
                shutil.copyfile(source,staged)
                if filehash(staged)!=docsha:raise ValueError('输出文件校验失败。')
                if filehash(self.path)!=self.sha:raise ValueError('源文件已变动，请重新载入。')
                (folder/'核对记录.txt').write_text(report,encoding='utf-8-sig')
                os.rename(staged,folder/filename)
            return str(folder),1,result.notes if result else 0,summary
        out,count,warnings=self.split(pieces,parent,fmt,status,improved=result)
        msg=f'生成 {count} 个文件'
        expected=len(pieces)* (2 if self.word and fmt=='both' else 1)
        if count<expected:msg=f'仅生成 {count} / {expected} 个文件，{expected-count} 个未输出'
        if result:msg+=f'，整稿修正 {result.objects} 处字距'+(f'、恢复 {result.restored} 张图' if quality=='hd' else '')
        if warnings or (result and result.notes):msg+='，请查看核对记录'
        return out,count,warnings+int(bool(result and result.notes)),msg


    def split(self,pieces,parent,fmt='both',status=lambda *args:None,improved=None):
        if improved:
            with fitz.open(improved.path) as source,pk.Pdf.open(improved.path,attempt_recovery=False) as native_doc:
                prepare_pdf(source)
                source._native_index=Index(native_doc)
                return self._emit(pieces,parent,fmt,status,improved,source)
        return self._emit(pieces,parent,fmt,status,None,self.src)
    def _emit(self,pieces,parent,fmt,status,improved,source):
        toc=source.get_toc(False)

        if not pieces:raise ValueError('没有选择要拆分的页。')
        if filehash(self.path)!=self.sha:raise ValueError('源文件已变动，请重新载入。')
        editable=self.word and fmt in ('both','docx')
        pdf=not self.word or fmt in ('both','pdf')
        if editable and self.orig is None:
            self.progress('正在索引原始图片和嵌入公式')
            self.orig=Original(self.stack.enter_context(ZipFile(self.copy)))
        if editable and self.orig.revision:raise ValueError('文档含未处理的修订，请先处理副本中的修订，或选择只输出 PDF。')
        outdir=newdir(Path(parent).resolve(),self.path.stem)
        log=outdir/'核对记录.txt'
        lines=['拆分核对记录',self.path.name,'源文件 SHA-256  '+self.sha,f'物理页数 {self.n}，第 1 页从封面算起。','仅对范围内的书签和普通内部跳转进行重定位。分卷不继承文档级结构标签及文档级附件。页内附件批注仍保留。拆分不能代替脱敏。']
        if self.word:
            lines+=['以 Microsoft Word 本次整稿排版为准。可编辑 DOCX 与整稿原始导出比对，拆分 PDF 与所选处理后的整稿比对。','DOCX 按正文统计图片和公式。已核验的 MathType 对象保留原始嵌入数据，跨页图表、域与编号请对照检查。']
            if self.path.suffix.lower()=='.doc':lines+=['旧 DOC 先转为 DOCX，数据比对以转换后的文件为基准。']
        if improved:
            lines+=['整稿处理结果（覆盖全书，非选页计数）  '+improved.summary,'整稿异常字距所在页  '+pagelist(improved.pages),'详见同一目录的《整稿修复明细.txt》，其中的对象号与 SHA-256 指向拆分前的临时整稿。']
            (outdir/'整稿修复明细.txt').write_text(improved.report,encoding='utf-8-sig')
        elif pdf:lines.append('按原样拆分，未进行公式或插图修复。')
        issues=0
        items=0
        def save():
            log.write_text('\n'.join(lines)+'\n',encoding='utf-8-sig')
        def progress(s):
            self.progress(f'{k} / {len(pieces)}    {s}')
        try:
            for k,x in enumerate(pieces,1):
                name=page_id(k,x)
                lines.extend(['',name])
                problems=[]
                for ext,enabled in [('pdf',pdf),('docx',editable)]:
                    if not enabled:continue
                    progress(f'正在提取第 {x.a} 至 {x.b} 页的 {ext.upper()}')
                    try:
                        with tempfile.TemporaryDirectory(dir=outdir,prefix='.part_') as stage:
                            target=Path(stage)/(name+'.'+ext)
                            if ext=='pdf':
                                info,warns=split_pdf(source,toc,x,target,progress)
                                if improved and any(x.a<=p<=x.b for p in improved.pages):
                                    info+=' 已处理继承字距，原页码 '+pagelist([p for p in improved.pages if x.a<=p<=x.b])+'。'
                            else:info,warns=word_piece(self.w,self.doc,self.orig,self.src,x,target,self.tmp,progress)
                            os.rename(target,outdir/target.name)
                        lines.append(info)
                        problems+=warns
                        items+=1
                    except Halt:raise
                    except Exception as e:
                        problems.append(ext.upper()+' 未输出。'+friendly(e))
                lines.extend('  · '+s for s in problems)
                if any(not p.startswith(('已校准','页数相同','已锁定','从段落中部','已按单元格','只选取了目录')) for p in problems):issues+=1
                status(k,len(pieces),issues)
                save()
        except Halt:
            lines.append('已取消后续任务，已完成的文件保留。');save();raise Halt(str(outdir))
        lines+=['',f'计划 {len(pieces)*(int(pdf)+int(editable))} 个文档，共生成 {items} 个文档，{issues} 组有提示或未完成。','原件 SHA-256 复核  '+('一致' if filehash(self.path)==self.sha else '源文件在处理期间发生了变动。')]
        save()
        return str(outdir),items,issues

def friendly(e):
    text=str(e)
    if isinstance(e,fitz.FileDataError):return 'PDF 文件无效、损坏或不完整，请重新导出。'
    if isinstance(e,PermissionError):return '无法读写文件，请检查文件占用或保存目录权限。'
    if isinstance(e,FileNotFoundError):return '未找到文件或路径过长，请改用短路径。'
    if hasattr(e,'excepinfo') and e.excepinfo and e.excepinfo[2]:return str(e.excepinfo[2])
    return text or e.__class__.__name__

