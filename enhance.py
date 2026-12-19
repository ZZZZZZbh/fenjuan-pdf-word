from __future__ import annotations
import argparse
import collections
import hashlib
import io
import math
import os
from pathlib import Path
import posixpath
import queue
import re
import shutil
import sys
import tempfile
import threading
import zipfile
from dataclasses import dataclass
from urllib.parse import unquote
import numpy as np
import pikepdf as pk
import pymupdf as m
from PIL import Image,ImageChops,ImageFilter
from lxml import etree as ET
PREFIX = b"BT 0 Tc ET\n"
NS = {"a":"http://schemas.openxmlformats.org/drawingml/2006/main",
      "r":"http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "w":"http://schemas.openxmlformats.org/wordprocessingml/2006/main",
      "wp":"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
      "v":"urn:schemas-microsoft-com:vml"}
def tag(key):
    pref, name = key.split(":")
    return "{"+NS[pref]+"}"+name

# 延用原工具的 MathType 检测。仅处理从正文继承非零字距的 Meta 表单。
def is_word_pdf(doc):
    return bool(re.match(r'(?i)^Microsoft(?:®|\s*\(R\))?\s+(?:Office\s+)?Word\b',str((doc.metadata or {}).get('producer','')).strip()))

def affected(path,skipped=None):
    found={}
    with pk.Pdf.open(path) as pdf:
        for page_no,page in enumerate(pdf.pages,1):
            if '/XObject' not in page.Resources:continue
            cs=0
            stack=[]
            for ins in pk.parse_content_stream(page,operators='q Q Tc Do'):
                op=str(ins.operator)
                if op=='q':stack.append(cs)
                elif op=='Q':cs=stack.pop()
                elif op=='Tc':cs=float(ins.operands[0])
                elif op=='Do' and abs(cs)>0.00001:
                    name=str(ins.operands[0])
                    if not re.fullmatch(r'/Meta\d+',name):continue
                    x=page.Resources.XObject.get(name)
                    if x is None or x.get('/Subtype')!='/Form':continue
                    live=True
                    saves=[]
                    fonts=x.get('/Resources',{}).get('/Font',{})
                    if not fonts:continue
                    font=None
                    runs=[];used_fonts=set();sizes=[];ys=[];size=0;baseline=0
                    for rec in pk.parse_content_stream(x,operators='q Q Tc Tf Tm Tj TJ'):
                        act=str(rec.operator)
                        if act=='q':saves.append((live,font,size,baseline))
                        elif act=='Q':live,font,size,baseline=saves.pop()
                        elif act=='Tc':live=False
                        elif act=='Tf':font=str(rec.operands[0]);size=abs(float(rec.operands[1]))
                        elif act=='Tm':baseline=float(rec.operands[5])
                        elif act in ('Tj','TJ') and font:
                            st=rec.operands[0]
                            a=[st] if act=='Tj' else st
                            stream=b''.join(bytes(k) for k in a if isinstance(k,pk.String))
                            typ=fonts.get(font,{})
                            namefont=str(typ.get('/BaseFont',''))
                            num=len(stream)//(2 if typ.get('/Subtype')=='/Type0' else 1)
                            if num:used_fonts.add(namefont);sizes.append(size);ys.append(baseline)
                            if live and num>=2:runs.append((namefont,num))
                    if runs:
                        names=' '.join(used_fonts)
                        mathfont=bool(re.search(r'(?i)symbol|math|mtextra|euclid|cmsy|cmmi|cmex',names))
                        if not mathfont:
                            script=(len(ys)>1 and min(ys)!=max(ys) and sizes and max(sizes)>0
                                    and .34<=min(sizes)/max(sizes)<=.75 and re.search('Italic|Bold',names,re.I))
                            if not script:
                                if skipped is not None:skipped.append(f'第 {page_no} 页图形 {name} 缺少公式特征，保留原字距。')
                                continue
                        found.setdefault(x.objgen[0],[]).append((page_no,name,cs,runs))
            if stack:raise ValueError('invalid graphics stack')
    return found


def sha(p):
    with Path(p).open("rb") as file:
        return hashlib.file_digest(file, "sha256").hexdigest()

def xml(z, name):
    if z.getinfo(name).file_size > 128*1024**2:
        raise ValueError("Word 文档结构过大。")
    parser=ET.XMLParser(resolve_entities=False, load_dtd=False, no_network=True)
    body=ET.fromstring(z.read(name),parser)
    if body.getroottree().docinfo.doctype:
        raise ValueError("不支持含外部声明的 Word 文件。")
    return body

def fraction(t):
    if t.endswith('f'): return int(t[:-1])/65536
    if t.endswith('%'): return float(t[:-1])/100
    return float(t)

def points(style, key):
    v=re.search(r'(?:^|;)\s*'+key+r'\s*:\s*([\d.]+)(pt|in|cm|mm|px)\b',style)
    return 0 if not v else float(v[1])*{"pt":1,"in":72,"cm":72/2.54,"mm":72/25.4,"px":.75}[v[2]]

def region(im,c):
    w,h=im.size
    l,t,r,b=c
    if min(c)<0 or l+r>=1 or t+b>=1:
        raise ValueError("裁剪范围不受支持")
    return round(w*l),round(h*t),round(w*(1-r)),round(h*(1-b))

def pixels(im):
    return hashlib.sha256(im.convert("RGBA").tobytes()).hexdigest()

def feature(im):
    # 仅将缩略图用于内容比对。PDF 始终写入原图可见区域的完整像素。
    if im.mode!="RGBA": im=im.convert("RGBA")
    sm=im.resize((80,64),Image.Resampling.BOX)
    bg=Image.new("RGB",sm.size,"white")
    bg.paste(sm,mask=sm.getchannel("A"))
    v=np.asarray(bg,dtype=np.float32).ravel()
    avg=float(v.mean())
    v-=avg
    rms=float(np.sqrt(np.mean(v*v)))
    return v/max(1e-6,float(np.linalg.norm(v))),avg,rms

@dataclass
class Source:
    name:str
    box:tuple
    size:tuple
    frame:tuple
    original:tuple
    vec:object
    avg:float
    rms:float
    @property
    def cropped(self):
        return self.size!=self.original

def open_source(z, name, crop=None, box=None):
    if z.getinfo(name).file_size>256*1024**2: raise ValueError("图像文件过大")
    with z.open(name) as stream, Image.open(stream) as im:
        if im.format not in ("PNG","JPEG","BMP","TIFF") or im.mode not in ("RGB","RGBA","L","P","1","LA"):
            raise ValueError("特殊色彩模式或格式")
        if im.width*im.height>65000000 or getattr(im,"n_frames",1)!=1:
            raise ValueError("超大图或多帧图片")
        if im.getexif().get(274,1)!=1 or im.info.get('icc_profile'):
            raise ValueError("含特殊色彩配置或旋转信息")
        if box is None: box=region(im,crop)
        visible=im.crop(box)
        return visible.convert("RGBA"),box,im.size

def source_image(z,s):
    return open_source(z,s.name,box=s.box)[0]

def read_word(z,progress):
    rels={x.get('Id'):x.get('Target') for x in xml(z,'word/_rels/document.xml.rels')
          if x.get('Type','').endswith('/image') and x.get('TargetMode','Internal')=='Internal'}
    body=xml(z,'word/document.xml')
    tasks=[]
    skipped=[]
    for node in body.xpath('//a:blip | //v:imagedata',namespaces=NS):
        vml=node.tag==tag("v:imagedata")
        rid=node.get(tag("r:id" if vml else "r:embed"))
        if rid not in rels: continue
        name=posixpath.normpath(posixpath.join('word',unquote(rels[rid]))).lstrip('/')
        if not name.startswith("word/media/") or Path(name).suffix.lower() not in ('.png','.jpg','.jpeg','.bmp','.tiff','.tif'):continue
        if any(a.tag in (tag('w:object'),tag('w:del')) for a in node.iterancestors()):continue
        try:
            if vml:
                style=node.getparent().get('style','')
                if any(x in style.lower() for x in ('flip:', 'rotation:')) or any(x in node.attrib for x in ('gain','blacklevel','grayscale','bilevel','chromakey','gamma')):
                    raise ValueError("旋转、翻转或图片效果")
                frame=tuple(points(style,k) for k in ('width','height'))
                crop=tuple(fraction(node.get('crop'+k,'0')) for k in ('left','top','right','bottom'))
            else:
                if any(y.tag!=tag("a:extLst") for y in node):
                    raise ValueError("图片含额外效果")
                shape=next(node.iterancestors(tag("w:drawing")),None)
                if shape is None: raise ValueError("未识别的绘图对象")
                tx=shape.find('.//'+tag('a:xfrm'))
                if tx is not None and any(tx.get(k,'0') not in ('0','false') for k in ('flipH','flipV','rot')):
                    raise ValueError("图片有旋转或翻转")
                e=shape.find('.//'+tag('wp:extent'))
                frame=tuple(float(e.get(k))/12700 for k in ('cx','cy')) if e is not None else (0,0)
                box=node.getparent().find(tag('a:srcRect'))
                crop=tuple(int(box.get(k,'0'))/100000 if box is not None else 0 for k in 'ltrb')
            tasks.append((name,crop,frame))
        except (TypeError,ValueError) as e:
            skipped.append(f"{Path(name).name}  {e}")
    out=[]
    for k,(name,crop,frame) in enumerate(tasks):
        if k%5==0:progress(8+21*k/max(1,len(tasks)),f"核对 Word 原图和裁剪范围    {k+1} / {len(tasks)}")
        try:
            im,box,original=open_source(z,name,crop=crop)
            out.append(Source(name,box,im.size,frame,original,*feature(im)))
            del im
        except (ValueError,OSError,KeyError,Image.DecompressionBombError) as e:
            skipped.append(f"{Path(name).name}  {e}")
    return out,skipped

def pdf_image(doc,xref):
    # 原始 RGB 与透明度分开解码，避免预乘透明度造成 RGB 的舍入误差。
    def plane(n):
        get=lambda k:doc.xref_get_key(n,k)[1]
        if get("Filter")=="/FlateDecode" and get("DecodeParms")=="null" and get("BitsPerComponent")=="8" and get("Decode")=="null":
            mode={"/DeviceRGB":"RGB","/DeviceGray":"L"}.get(get("ColorSpace"))
            if mode:
                size=(int(get("Width")),int(get("Height")))
                raw=doc.xref_stream(n)
                if len(raw)==size[0]*size[1]*len(mode):
                    return Image.frombytes(mode,size,raw)
        img=doc.extract_image(n)
        if not img: raise ValueError("PDF 图像无法解码")
        with Image.open(io.BytesIO(img["image"])) as im:
            return im.copy()
    a=plane(xref).convert('RGBA')
    kind,mask=doc.xref_get_key(xref,'SMask')
    if kind=='xref':
        alpha=plane(int(mask.split()[0])).convert('L')
        if a.size!=alpha.size: raise ValueError("透明蒙版尺寸不一致")
        a.putalpha(alpha)
    return a

@dataclass
class Target:
    ref:int
    page:int
    size:tuple
    frame:tuple
    vec:object
    avg:float
    rms:float
    source:object=None
    score:float=0.
    state:str="待匹配"
    digest:str=""
    @property
    def write(self):
        return self.state in ("恢复分辨率","恢复同尺寸原图")
    @property
    def accepted(self):
        return self.write or self.state=="已与原图一致"

def read_pdf(doc,progress):
    records=[]
    seen={};uses=collections.defaultdict(list);nested=set()
    for k,pg in enumerate(doc):
        if k%5==0:progress(29+12*k/len(doc),f"读取 PDF 中的插图    {k+1} / {len(doc)} 页")
        images=pg.get_images(full=True)
        nested.update(a[0] for a in images if a[-1]!=0)
        refs={a[0] for a in images if min(a[2:4])>=12}
        if not refs:continue
        for item in pg.get_image_info(xrefs=True):
            ref=item['xref']
            if ref not in refs:continue
            a,b,c,d,_,_=item['transform']
            frame=(math.hypot(a,b),math.hypot(c,d))
            uses[ref].append((k+1,tuple(round(v,2) for v in (a,b,c,d))))
            if ref in seen:continue
            seen[ref]=1
            size=(item["width"],item["height"])
            try:
                if abs(b)>.01 or abs(c)>.01 or min(a,d)<=0:
                    raise ValueError("旋转或翻转的图片")
                if any(doc.xref_get_key(ref,key)[0]!='null' for key in ('Mask','Decode','SMaskInData','Alternates','Metadata','OC','StructParent','ImageMask')):
                    raise ValueError("特殊图片对象")
                if doc.xref_get_key(ref,'ColorSpace')[1] not in ('/DeviceRGB','/DeviceGray'):
                    raise ValueError("特殊色彩空间")
                im=pdf_image(doc,ref)
                if im.size!=size:raise ValueError("PDF 源图尺寸异常")
                records.append(Target(ref,k+1,size,frame,*feature(im)))
                del im
            except (ValueError, OSError) as e:
                records.append(Target(ref,k+1,size,frame,None,0.,0.,state="跳过 · "+str(e)))
    for rec in records:
        used=uses[rec.ref]
        if rec.ref in nested or len({transform for page,transform in used})>1:
            rec.vec=None
            rec.state='跳过 · 图片位于嵌套图形内或共用图片变换不同'
        if len(used)>1:rec.page='、'.join(str(j) for j in sorted(set(n for n,t in used)))
    return records

def compatible(s,t):
    w,h=s.frame
    if min(w,h)>0 and any(abs(a-b)>max(4,.045*b) for a,b in zip(t.frame,s.frame)): return False
    return True

def local_check(src,candidate):
    # Verify fine details in both directions at the actual PDF pixel grid.
    # A one-pixel displacement may result from different resamplers.
    def flatten(rgba):
        out=Image.new("RGB",rgba.size,"white")
        out.paste(rgba,mask=rgba.getchannel('A'))
        return out
    a=flatten(src.convert("RGBA"))
    b=flatten(candidate.convert("RGBA").resize(a.size,Image.Resampling.BICUBIC))
    diff=ImageChops.difference(a,b)
    maxima=max(v for u,v in diff.getextrema())
    if maxima==0:return True
    # A localized change to an otherwise identical original is suspicious
    # even when both glyphs have similar edges.
    if maxima>12:
        r=np.asarray(diff).max(axis=2)
        area=r.size
        count=np.count_nonzero(r)
        if 0<count<=max(24,area*.002):return False
        # Compare spatial concentration of the largest residuals to typical noise.
        if maxima>=40:
            y,x=np.where(r>max(32,min(90,float(np.quantile(r,.995))*3)))
            if len(x)>=3 and (int(x.max())-int(x.min())+1)*(int(y.max())-int(y.min())+1)<area*.006:return False
    if maxima<=48:return True
    def strong(x,y):
        hi=ImageChops.subtract(x,y.filter(ImageFilter.MaxFilter(3)))
        lo=ImageChops.subtract(y.filter(ImageFilter.MinFilter(3)),x)
        q=np.asarray(ImageChops.lighter(hi,lo))
        return int(q.max())>=128 or np.count_nonzero(q>96)>=3
    x,y=a.convert('L'),b.convert('L')
    if strong(x,y) or strong(y,x):return False
    # JPEG chroma is often sampled at half luminance resolution.
    if maxima>96:
        for left,right in zip(a.convert('YCbCr').split()[1:],b.convert('YCbCr').split()[1:]):
            x=left.reduce(2);y=right.reduce(2)
            if strong(x,y) or strong(y,x):return False
    return True

def match_images(z,src,words,targets,progress,*,same_export=False):
    if not words or not targets:
        raise ValueError("没有找到可以核对的正文位图。请提供同一稿件的 DOCX 和 Word 导出的 PDF。")
    matrix=np.stack([s.vec for s in words])
    # 对每张图独立检索，不按文件名、媒体序号或 PDF 的绘制顺序强制配对。
    for start in range(0,len(targets),64):
        group=[t for t in targets[start:start+64] if t.vec is not None]
        if not group:continue
        corrs=np.stack([t.vec for t in group])@matrix.T
        for t,row in zip(group,corrs):
            rivals=[(float(row[i]),i) for i,s in enumerate(words) if compatible(s,t)]
            if not rivals:
                t.state="跳过 · 排版尺寸不符"
                continue
            rivals.sort(reverse=True)
            score,idx=rivals[0]
            s=words[idx]
            t.score=min(1.,score)
            if (score<.974 or abs(t.avg-s.avg)>6 or min(s.rms,t.rms)<1
                    or abs(t.rms-s.rms)>max(7,.24*max(s.rms,t.rms))):
                t.state="跳过 · 内容不够相似"
                continue
            other=next((v for v,i in rivals if (words[i].name,words[i].box)!=(s.name,s.box)), -1.)
            # 排除图像差异小到接近重采样误差的候选项。
            if score-other < max(.00042,.43*(1-score)):
                t.state="跳过 · 多幅相似图无法区分"
                continue
            t.source=s
    assignments=collections.defaultdict(list)
    for t in targets:
        if t.source:assignments[t.source.name,t.source.box].append(t)
    counts=collections.Counter((s.name,s.box) for s in words)
    for key,group in assignments.items():
        if len(group)>counts[key]:
            for t in group:
                t.state="跳过 · 同一原图存在引用冲突"
                t.source=None
    for i,t in enumerate(targets):
        if i%15==0:progress(41+5*i/len(targets),f"比对插图内容与排版尺寸    {i+1} / {len(targets)}")
        if t.source is None:continue
        s=t.source
        if t.size==s.size:
            check=pixels(source_image(z,s))
            if pixels(pdf_image(src,t.ref))==check:
                t.state="已与原图一致"
                t.digest=check
            else:t.state="恢复同尺寸原图"
        elif all(a>=b for a,b in zip(s.size,t.size)):
            t.state="恢复分辨率"
        else:
            t.state="跳过 · PDF 像素更多或尺寸冲突"
        if t.write and not same_export and not local_check(pdf_image(src,t.ref),source_image(z,s)):
            t.state='跳过 · 局部像素差异异常，疑似图中文字或数据变动'
    if not same_export and sum(t.accepted for t in targets)<.8*len(targets):
        reasons=collections.Counter(t.state for t in targets if not t.accepted)
        raise ValueError("两份文件的图片未能充分对应，已停止，未写入新 PDF。请确认是同一稿件的相同版本。\n"+
                         "\n".join(f"{k} {v} 张" for k,v in reasons.items()))
    return targets

def set_image(doc,xref,im):
    if doc.xref_get_key(xref,"Subtype")[1]!="/Image":raise RuntimeError("图像对象类型改变。")
    w,h=im.size
    mask=im.getchannel("A")
    extra=''
    if mask.getextrema()!=(255,255):
        # 独立软蒙版，无旧 /Matte。保留未预乘的完整 RGBA 数据。
        nr=doc.get_new_xref()
        doc.update_object(nr,f"<</Type/XObject/Subtype/Image/Width {w}/Height {h}/ColorSpace/DeviceGray/BitsPerComponent 8>>")
        doc.update_stream(nr,mask.tobytes(),compress=True)
        extra=f"/SMask {nr} 0 R"
    # 保持原 XObject 编号及页面变换，在原位写入无损 RGB；不栅格化整个页面。
    doc.update_object(xref,f"<</Type/XObject/Subtype/Image/Width {w}/Height {h}/ColorSpace/DeviceRGB/BitsPerComponent 8/Interpolate false{extra}>>")
    doc.update_stream(xref,im.convert("RGB").tobytes(),compress=True)

def verify_pages(src,dest,hits,progress):
    if dest.is_repaired or len(src)!=len(dest) or src.get_toc(False)!=dest.get_toc(False):
        raise RuntimeError("输出的页数或书签与原件不符。")
    links=0
    for k,(a,b) in enumerate(zip(src,dest)):
        if k%25==0:progress(76+5*k/len(src),f"复核页面、书签和链接    {k+1} / {len(src)}")
        al=a.get_links()
        if a.read_contents()!=b.read_contents() or al!=b.get_links() or a.rect!=b.rect or a.rotation!=b.rotation:
            raise RuntimeError(f"第 {k+1} 页页面数据或链接未通过复核。")
        links+=len(al)
    for x in hits:
        if dest.xref_stream(x)!=PREFIX+src.xref_stream(x):
            raise RuntimeError("公式字距指令未通过复核。")
    return links

# 全角数字与全角空格在常用中文字体中等宽，文件名和状态不参与尺寸对齐。
_FULL_DIGITS = str.maketrans("0123456789 ", "０１２３４５６７８９\u3000")


def change_text(before, after):
    if before == after:
        return "1.00 倍（不变）"
    ratio = after / before
    percent = (after - before) * 100 / before
    # 小幅变化自动增加小数位，避免非零增量显示成 1.00 倍或 +0.0%。
    digits = max(2, 2 - math.floor(math.log10(abs(percent))))
    return f"{ratio:.{digits}f} 倍（{percent:+.{max(1, digits-2)}f}%）"



def image_detail_lines(targets):
    # 未采用的候选图仅供排查，不能用它计算输出像素和倍率。
    pairs = [(t, t.source.size if t.write else t.size) for t in targets]
    sizes = [t.size for t in targets]
    for t in targets:
        if t.source:
            sizes.extend((t.source.original, t.source.size))
    width, height = (max(len(str(n)) for n in axis) for axis in zip(*sizes))

    def dimensions(size):
        w, h = size
        return f"{w:>{width}} × {h:>{height}}".translate(_FULL_DIGITS)

    def pdf_line(label, size, points):
        ppi = f"{size[0] * 72 / points:.1f} PPI" if points > 0 else "PPI 未知"
        return f"  {label}  {dimensions(size)}    {ppi}"

    increased = sum(math.prod(out) > math.prod(t.size) for t, out in pairs)
    decreased = sum(math.prod(out) < math.prod(t.size) for t, out in pairs)
    yield f"按总像素统计   增加 {increased} 张，持平 {len(pairs)-increased-decreased} 张，减少 {decreased} 张。"
    yield "输入和输出均为 PDF，原稿指 Word。尺寸为宽 × 高，单位为像素。"
    yield "倍率为输出 ÷ 输入，括号内为增幅。横向 PPI 按相同排版宽度比较，总像素为宽 × 高。"
    yield "像素倍率不等于视觉清晰度的提升倍数。跳过的图片保留输入像素。"
    for t, out in pairs:
        src = t.source
        points = t.frame[0]
        yield ""
        state = "未配对，保留原图" if t.state == "待匹配" else t.state
        yield f"第 {t.page} 页  ·  PDF 对象 {t.ref}  ·  {state}"
        yield pdf_line("输入像素", t.size, points)
        yield pdf_line("输出像素", out, points)
        if src:
            crop = "    已裁剪" if src.cropped else ""
            candidate = "（候选图，未采用）" if not t.accepted else ""
            name = " ".join(Path(src.name).name.splitlines()).replace("\t", " ")
            yield f"  原稿全图  {dimensions(src.original)}    {name}{candidate}"
            yield f"  原稿可见  {dimensions(src.size)}{crop}"
        else:
            yield "  原稿图片  未确认匹配"
        horizontal = change_text(t.size[0], out[0]) if points > 0 else "无法计算"
        area = change_text(math.prod(t.size), math.prod(out))
        yield f"  横向 PPI  {horizontal}    总像素  {area}"
        score = f"{t.score:.5f}" if src or t.score else "—"
        yield f"  相似度    {score}"


def emit_report(pdf,word,hp,hw,output,src,hits,fpages,targets,notes,links):
    qty=collections.Counter(t.state for t in targets)
    restored=sum(t.write for t in targets)
    same=qty["已与原图一致"]
    failed=len(targets)-restored-same
    summary=f"公式字距   {len(hits)} 个对象，涉及 {len(fpages)} 页"
    if word:
        summary+=f"\n图片   恢复 {restored} 张，原已一致 {same} 张，未替换待核 {failed} 张"
        if notes:summary+=f"\n另有 {len(notes)} 个 Word 图片引用不支持，请查阅记录。"
    stats=[summary,f"页面   {len(src)} 页，{len(src.get_toc())} 条书签，{links} 个链接",
           "页面内容流、页面尺寸、书签和链接与输入一致。已复查公式字距指令。"]
    known=[t for t in targets if t.accepted]
    if word:
        stats += [f"恢复分辨率 {qty['恢复分辨率']} 张，同尺寸替换 {qty['恢复同尺寸原图']} 张。"
                  f"全尺寸 RGBA 像素校验通过 {len(known)} 张，其中含裁剪 {sum(t.source.cropped for t in known)} 张。",
                  "原图指 DOCX 内保存的图片。裁剪按照 Word 可见范围取整到像素。PPI 按 PDF 图片横向排版宽度计算。"]
        raised=[t for t in known if t.state=="恢复分辨率" and t.frame[0]>0]
        if raised:
            med=lambda seq:float(np.median(list(seq)))
            stats.append(f"恢复分辨率的插图横向 PPI 中位数由 {med(t.size[0]*72/t.frame[0] for t in raised):.1f} 提升至 "
                         f"{med(t.source.size[0]*72/t.frame[0] for t in raised):.1f}。")
        stats.append("外配原图会复核局部像素，压缩或缩小可能隐藏细小的版本差异。请确认配对文件为同一版。")
        stats.append("仅核对可识别的页面位图对象，按 PDF 对象去重。图像相似度用于匹配，不代表清晰度。")
    pages="、".join(map(str,fpages)) or "无"
    stats += ["","PDF 物理页码从封面开始计算。","修正字距的页码   "+pages,
              "公式检查仅限继承正文非零字距的对象，不审查公式内容或推导。","",
              "输入 PDF   "+pdf.name,"SHA-256   "+hp]
    if word: stats+=["输入 Word   "+word.name,"SHA-256   "+hw]
    if output:stats+=["输出 PDF 的 SHA-256   "+sha(output)]
    if notes:stats+=["","未纳入的 Word 图片引用",*notes]
    if targets:
        stats += ["", "插图核对明细", *image_detail_lines(targets)]
    return summary,"Word PDF  |  公式字距与插图复核记录\n\n"+"\n".join(stats)+"\n"


# 来源为用户提供的“Word转PDF_公式字距与高清图片修复.pyw”。
# 上方图像内容匹配、公式检查及校验逻辑保留，以下阶段只产生工作区内的结果。
@dataclass
class Enhanced:
    path:Path
    mode:str
    changed:bool
    summary:str
    report:str
    notes:int
    pages:list
    restored:int
    same:int
    objects:int

def improve(pdf,work,word,progress,*,from_word=False,display_pdf=None,display_word=None):
    hp=sha(pdf)
    hw=sha(word) if word else ''
    with m.open(pdf) as src:
        if not src.is_pdf or src.needs_pass or src.is_repaired or src.get_sigflags()>0 or src.xref_get_key(-1,'Encrypt')[0]!='null':
            raise ValueError('仅支持无加密、未签名且结构正常的 PDF。')
        if not from_word and not is_word_pdf(src):
            raise ValueError('修复适用于 Microsoft Word 直接导出的 PDF。其他 PDF 可选择“原样”拆分。')
        progress(3,'正在检查公式对象继承的字符间距')
        uncertain=[]
        hits=affected(pdf,uncertain)
        pages=sorted({r[0] for data in hits.values() for r in data})
        targets=[];notes=[];fallback=''
        shutil.copyfile(pdf,work)
        if sha(work)!=hp:raise RuntimeError('文件在复制过程中有变化，请重新载入。')
        with m.open(work) as doc:
            if not doc.can_save_incrementally():raise ValueError('当前 PDF 不支持保留原结构的增量保存。')
            for ref in hits:
                if doc.xref_get_key(ref,'Subtype')[1]!='/Form':raise ValueError('公式对象类型异常。')
                doc.update_stream(ref,PREFIX+doc.xref_stream(ref))
            if word:
                with zipfile.ZipFile(word) as z:
                    words,notes=read_word(z,progress)
                    targets=read_pdf(src,progress)
                    if not words or not targets:
                        if not from_word and (words or targets):
                            raise ValueError('PDF 和 DOCX 中可用的位图无法配对。请核实版本，或改为仅修公式。')
                        fallback='没有可配对的正文位图，保留导出图像。'
                    else:
                        # Only the directly exported document has verified provenance.
                        # Keep individual content, geometry and ambiguity tests for both paths.
                        match_images(z,src,words,targets,progress,same_export=from_word)
                        todo=[t for t in targets if t.write]
                        for ix,t in enumerate(todo):
                            if ix%3==0:progress(46+28*ix/len(todo),f'正在恢复 Word 原图    {ix+1} / {len(todo)}')
                            im=source_image(z,t.source)
                            t.digest=pixels(im)
                            set_image(doc,t.ref,im)
                            del im
            changed=bool(hits or any(t.write for t in targets))
            if changed:
                progress(75,'正在写入临时副本')
                doc.saveIncr()
        with m.open(work) as dest:
            links=verify_pages(src,dest,hits,progress)
            for i,t in enumerate(targets):
                if i%5==0:progress(81+15*i/len(targets),f'逐像素复核插图    {i+1} / {len(targets)}')
                if t.accepted:
                    im=pdf_image(dest,t.ref)
                    if im.size!=t.source.size or pixels(im)!=t.digest:
                        raise RuntimeError(f'第 {t.page} 页图片 {t.ref} 像素校验未通过。')
                    del im
                elif dest.xref_stream_raw(t.ref)!=src.xref_stream_raw(t.ref):
                    raise RuntimeError('没有匹配的图片被意外更改。')
        progress(97,'复查公式、书签、链接和源文件')
        if affected(work):raise RuntimeError('仍有公式继承非零字距，已停止输出。')
        if sha(pdf)!=hp or (word and sha(word)!=hw):raise RuntimeError('源文件在处理期间发生变化，请重新打开。')
        _,report=emit_report(display_pdf or pdf,(display_word or word) if word else None,hp,hw,work,src,hits,pages,targets,notes,links)
        if uncertain:report+='\n未处理的图形文字\n'+'\n'.join(dict.fromkeys(uncertain))+'\n'
        skipped=sum(not t.accepted for t in targets)
        restored=sum(t.write for t in targets)
        same=sum(t.state=='已与原图一致' for t in targets)
        msg=f'公式字距 {len(hits)} 处'
        if word:msg+=f'，恢复原图 {restored} 张，已一致 {same} 张'
        if uncertain:msg+=f'，保留 {len(uncertain)} 处无法确认的图形文字'
        warning=len(uncertain)+skipped+len(notes)+(1 if fallback and targets else 0)
        if skipped or notes:msg+=f'，待核 {skipped+len(notes)} 项'
        if fallback:
            report=fallback+'\n'+report
            if targets:msg+='，图像未替换'
        progress(100,'整稿复核完成')
        return Enhanced(work,'hd' if word else 'formula',changed,msg,report,warning,pages,restored,same,len(hits))

