"""Copy PDF page objects as-is. Do not convert native PDF coordinates to display coordinates."""
import warnings,re
from collections import Counter
import pikepdf as p
import pymupdf as m

def walk_tree(node,leaf,seen=None):
    if seen is None:seen=set()
    if node.is_indirect:
        if node.objgen in seen:raise ValueError('PDF 导航树含循环。')
        seen.add(node.objgen)
    items=node.get(leaf,[])
    for k in range(0,len(items)-1,2):yield items[k],items[k+1]
    for kid in node.get('/Kids',[]):yield from walk_tree(kid,leaf,seen)

def txtkey(v):
    return str(v).lstrip('/') if isinstance(v,p.Name) else str(v)

def coords(arr):
    return tuple(str(x) if isinstance(x,p.Name) else None if x is None else round(float(x),5) for x in list(arr)[1:])

def linkrect(item):
    return tuple(round(float(n),5) for n in item.get('/Rect',[]))

def clone(out,a):
    if a is None:return None
    if isinstance(a,p.Object):
        if a.is_indirect:return out.copy_foreign(a)
        if isinstance(a,p.Array):return p.Array([clone(out,i) for i in a])
        if isinstance(a,p.Dictionary):return p.Dictionary({k:clone(out,i) for k,i in a.items()})
        if isinstance(a,p.String):return p.String(bytes(a))
        if isinstance(a,p.Name):return p.Name(str(a))
    return a

class Index:
    def __init__(self,pdf):
        self.pdf=pdf
        self.pages={pg.objgen:i for i,pg in enumerate(pdf.pages)}
        cat=pdf.Root
        self.dests={str(k).removeprefix('/'):v for k,v in cat.get('/Dests',{}).items()}
        names=cat.get('/Names',{})
        if '/Dests' in names:
            self.dests.update((txtkey(k),v) for k,v in walk_tree(names['/Dests'],'/Names'))
        self.labels=sorted(walk_tree(cat.PageLabels,'/Nums'),key=lambda x:int(x[0])) if '/PageLabels' in cat else []
        self.bookmarks=[]
        self.outline_seen=set()
        if '/Outlines' in cat:self.outline(cat.Outlines,1)
    def target(self,obj):
        dst=obj.get('/Dest',None)
        if dst is None:
            act=obj.get('/A',{})
            if str(act.get('/S',''))!='/GoTo':return None
            dst=act.get('/D')
        if isinstance(dst,(p.Name,p.String)):dst=self.dests.get(txtkey(dst))
        if isinstance(dst,p.Dictionary):dst=dst.get('/D')
        if not isinstance(dst,p.Array) or len(dst)<2:return None
        first=dst[0]
        num=self.pages.get(first.objgen) if isinstance(first,p.Object) else first
        if not isinstance(num,int) or not 0<=num<len(self.pages):return None
        return num,dst
    def outline(self,parent,level):
        if level>120:raise ValueError('PDF 书签嵌套过深。')
        item=parent.get('/First')
        while item is not None:
            if item.is_indirect:
                if item.objgen in self.outline_seen:raise ValueError('PDF 书签含循环。')
                self.outline_seen.add(item.objgen)
            self.bookmarks.append((level,item,self.target(item)))
            if '/First' in item:self.outline(item,level+1)
            item=item.get('/Next')
    def page_labels(self,start,end):
        nums=p.Array()
        for i,(offset,item) in enumerate(self.labels):
            offset=int(offset)
            limit=int(self.labels[i+1][0]) if i+1<len(self.labels) else len(self.pages)
            if limit<=start or offset>=end:continue
            rule=p.Dictionary()
            if '/P' in item:rule.P=p.String(bytes(item.P))
            if '/S' in item:
                rule.S=p.Name(str(item.S))
                rule.St=int(item.get('/St',1))+max(start-offset,0)
            nums.extend([max(offset-start,0),rule])
        return nums
    def signatures(self):
        toc=[(lvl,str(node.get('/Title','')),dest[0],coords(dest[1])) for lvl,node,dest in self.bookmarks if dest is not None]
        labels=[(int(off),str(item.get('/P','')),str(item.get('/S','')),int(item.get('/St',1))) for off,item in self.labels]
        return toc,labels

def native_dest(out,target,start):
    number,old=target
    return p.Array([out.pages[number-start].obj,*[clone(out,v) for v in list(old)[1:]]])

def put_outline(idx,out,start,end,notes):
    top=out.make_indirect(p.Dictionary(Type=p.Name.Outlines))
    stack=[(0,top)]
    expected=[]
    for level,old,t in idx.bookmarks:
        while stack[-1][0]>=level:stack.pop()
        if t is None:continue
        if not start<=t[0]<end:continue
        parent=stack[-1][1]
        title=str(old.get('/Title',''))
        node=out.make_indirect(p.Dictionary(Title=p.String(title),Parent=parent,Dest=native_dest(out,t,start)))
        for k in ('/C','/F'):
            if k in old:node[k]=clone(out,old[k])
        if '/Last' in parent:
            node.Prev=parent.Last
            parent.Last.Next=node
        else:parent.First=node
        parent.Last=node
        for _,obj in stack:obj.Count=int(obj.get('/Count',0))+1
        expected.append((len(stack),title,t[0]-start,coords(t[1])))
        stack.append((level,node))
    if expected:out.Root.Outlines=top
    if any(dest is None for _,_,dest in idx.bookmarks):notes.append('非页内书签或无有效目标的书签未移入分卷；有效子书签单独保留。')
    return expected

def link_sig(idx,item):
    dst=idx.target(item)
    if dst is not None:return ('GoTo',linkrect(item),dst[0],coords(dst[1]))
    action=item.get('/A',{})
    return (str(action.get('/S','')),linkrect(item),str(action.get('/URI','')))

def clean_pages(idx,out,start,end,notes):
    expected=[];skipped=0;attachments=0;special=0;remote=0
    for j in range(end-start):
        orig=idx.pdf.pages[start+j]
        pg=out.pages[j]
        annots=pg.get('/Annots',[])
        old=orig.get('/Annots',[])
        if len(old)!=len(annots):raise ValueError('批注复制数量不符。')
        kept=p.Array()
        links=[]
        for item,source in zip(annots,old):
            typ=str(source.get('/Subtype',''))
            if '/P' in item:item.P=pg.obj
            if typ=='/FileAttachment':attachments+=1
            act=source.get('/A',{})
            kind=str(act.get('/S',''))
            if typ=='/Link' or '/Dest' in source or kind=='/GoTo':
                t=idx.target(source)
                if kind=='/Named':
                    go={'/NextPage':start+j+1,'/PrevPage':start+j-1,'/FirstPage':0,'/LastPage':len(idx.pages)-1}.get(str(act.get('/N','')))
                    if go is not None:t=go,[None,p.Name.Fit]
                if t is not None:
                    if not start<=t[0]<end:
                        skipped+=1
                        if typ=='/Link':continue
                        for k in ('/Dest','/A'):
                            if k in item:del item[k]
                    else:
                        if '/A' in item:del item['/A']
                        item.Dest=native_dest(out,t,start)
                        if typ=='/Link':links.append(('GoTo',linkrect(source),t[0]-start,coords(t[1])))
                elif kind in ('/URI','/GoToR','/SetOCGState'):
                    if kind!='/URI':remote+=1
                    if typ=='/Link':links.append(link_sig(idx,source))
                else:
                    special+=1
                    if typ=='/Link':continue
            kept.append(item)
        if '/Annots' in pg:pg.Annots=kept
        if '/B' in pg:del pg['/B']
        expected.append((links,len(kept)))
    if attachments:notes.append(f'选中页面包含 {attachments} 个文件附件批注，原样保留。分发前请检查附件。')
    if remote:notes.append(f'已保留 {remote} 个跨文件或图层操作，外部目标须在阅读器中核对。')
    if special:notes.append(f'有 {special} 个特殊或无效操作无法迁移，未保留。')
    return expected,skipped

def check_native(dest,expected,labels,annots,oc,base):
    with p.Pdf.open(dest,attempt_recovery=False) as doc:
        idx=Index(doc)
        if str(doc.Root.get('/URI',{}).get('/Base',''))!=base:raise ValueError('PDF 相对网址的根地址发生变化。')
        if len(doc.pages)!=len(annots):raise ValueError('PDF 页数异常。')
        if idx.signatures()!=(expected,labels):raise ValueError('书签落点、缩放或页码标签核验失败。')
        if oc!=len(doc.Root.get('/OCProperties',{}).get('/OCGs',[])):raise ValueError('图层数量异常。')
        for i,(links,n) in enumerate(annots):
            items=doc.pages[i].get('/Annots',[])
            if len(items)!=n or [link_sig(idx,v) for v in items if str(v.get('/Subtype',''))=='/Link']!=links:
                raise ValueError(f'分卷第 {i+1} 页的链接位置、目标或批注核验失败。')

def verify_pixels(src,cut,start,progress):
    # A page must compare exactly in independently initialized rendering stores.
    # The same raster can be downscaled differently after another page warms a cache.
    if cut.is_repaired:raise ValueError('PDF 回读结构异常。')
    m.TOOLS.store_shrink(100)
    for j,b in enumerate(cut):
        a=src[start+j];num=start+j+1
        progress(f'正在核对 PDF 第 {num} 页')
        if a.rect!=b.rect or a.rotation!=b.rotation or a.read_contents()!=b.read_contents():
            raise ValueError(f'第 {num} 页的内容、尺寸或方向核验失败。')
        def render(page,scale):
            scale=min(scale,2400/max(1,page.rect.width,page.rect.height))
            px=page.get_pixmap(matrix=m.Matrix(scale,scale),annots=True,alpha=False)
            return px.width,px.height,px.samples
        if render(a,1.35)!=render(b,1.35):
            for zoom in (1.35,2.):
                m.TOOLS.store_shrink(100);orig=render(a,zoom)
                m.TOOLS.store_shrink(100);part=render(b,zoom)
                if orig!=part:raise ValueError(f'第 {num} 页独立渲染检查仍有差异，未输出这份 PDF。')

def split_pdf(src,toc,x,dest,progress):
    start,end=x.a-1,x.b
    notes=[]
    idx=getattr(src,'_native_index',None)
    if idx is None:
        doc=p.Pdf.open(src.name,attempt_recovery=False)
        try:return copy_range(Index(doc),src,start,end,dest,progress,notes)
        finally:doc.close()
    return copy_range(idx,src,start,end,dest,progress,notes)

def copy_range(idx,src,start,end,dest,progress,notes):
    progress('正在复制原始 PDF 页面和跳转目标')
    with p.Pdf.new() as out:
        with warnings.catch_warnings():
            warnings.simplefilter('ignore',p.PageCopyWarning)
            out.pages.extend(idx.pdf.pages[start:end])
        cat=idx.pdf.Root
        for key in ('/Lang','/OCProperties','/OutputIntents','/URI'):
            if key in cat:out.Root[key]=clone(out,cat[key])
        if '/EmbeddedFiles' in cat.get('/Names',{}) or '/AF' in cat:
            notes.append('原文件含文档级附件，未随分卷迁移。页面附件批注单独保留。')
        oc=len(cat.get('/OCProperties',{}).get('/OCGs',[]))
        toc=put_outline(idx,out,start,end,notes)
        nums=idx.page_labels(start,end)
        if len(nums):out.Root.PageLabels=p.Dictionary(Nums=nums)
        labels=[(int(nums[i]),str(nums[i+1].get('/P','')),str(nums[i+1].get('/S','')),int(nums[i+1].get('/St',1))) for i in range(0,len(nums),2)]
        annots,skipped=clean_pages(idx,out,start,end,notes)
        out.remove_unreferenced_resources()
        out.save(dest,min_version=idx.pdf.pdf_version,compress_streams=True)
    check_native(dest,toc,labels,annots,oc,str(cat.get('/URI',{}).get('/Base','')))
    with m.open(dest) as chk:
        if len(chk)!=end-start:raise ValueError('PDF 回读页数异常。')
        verify_pixels(src,chk,start,progress)
    return f'{end-start} 页均通过内容流、尺寸、方向与渲染比对。已核对书签 {len(toc)} 条、链接 {sum(len(v[0]) for v in annots)} 个、图层 {oc} 个。范围外跳转 {skipped} 个不保留。',notes

