"""桌面端与命令行入口。"""
import os,sys,threading,queue,ctypes,traceback,time
from pathlib import Path
from engine import Session,Halt,plan,page_id,friendly
import tkinter as tk
from tkinter import filedialog,ttk,messagebox
from tkinterdnd2 import TkinterDnD,DND_FILES
TITLE='分卷  ·  PDF 与 Word 拆分修复'
import re
from engine import Piece
BG='#f3f6f9'
PAPER='#ffffff'
INK='#17344c'
MUTE='#597084'
TEAL='#007866'
SOFT='#dff4ee'
LINE='#d9e3e9'
RED='#a74a20'

def run_cli():
    import argparse
    p=argparse.ArgumentParser(description=TITLE)
    p.add_argument('path')
    p.add_argument('--out',required=True)
    group=p.add_mutually_exclusive_group(required=True)
    group.add_argument('--whole',action='store_true')
    p.add_argument('--quality',choices=('plain','formula','hd'))
    p.add_argument('--word',help='高清修复所用的同版 DOCX')
    group.add_argument('--ranges')
    group.add_argument('--step')
    group.add_argument('--outline')
    p.add_argument('--format',choices=('pdf','docx','both'))
    p.add_argument('--status')
    args=p.parse_args(sys.argv[2:])
    if args.status:
        if Path(args.status).suffix.lower() not in ('.txt','.log'):return 1
        try:Path(args.status).touch(exist_ok=False)
        except OSError:return 1
    def log(s):
        if sys.stdout:print(s,flush=True)
        if args.status:
            with open(args.status,'a',encoding='utf-8') as f:f.write(str(s)+'\n')
    try:
        if args.status and Path(args.status).resolve()==Path(args.path).resolve():return 1

        with Session(args.path,log) as src:
            if (not src.word or args.whole) and args.format in ('docx','both'):raise ValueError('该操作只能输出 PDF，请使用 PDF 格式。')
            if args.word and args.quality in ('plain','formula'):raise ValueError('配对原稿仅用于高清修复。')
            if args.format=='docx' and args.quality in ('formula','hd'):raise ValueError('仅输出 Word 时无法进行 PDF 修复。')
            pieces=[]
            if not args.whole:
                mode,val=next((k,getattr(args,k)) for k in ('ranges','step','outline') if getattr(args,k))
                pieces=plan(mode,val,src.n,src.toc)
            if args.word and src.word:raise ValueError('Word 输入自动使用自身原图，不需另选 DOCX。')
            quality=args.quality or ('hd' if src.word or args.word else 'formula' if args.whole else 'plain')
            out,items,issues,summary=src.process(pieces,args.out,args.format or ("both" if src.word and not args.whole else "pdf"),args.whole,quality,args.word)
            if out:log(out)
            log(summary)
            return 1 if out and not items else (2 if issues else 0)
    except Exception as e:log(friendly(e));return 1

class Worker:
    def __init__(self):
        self.tasks=queue.Queue()
        self.events=queue.Queue()
        self.stop=threading.Event()
        threading.Thread(target=self.run,daemon=False).start()
    def send(self,*msg):self.tasks.put(msg)
    def event(self,*msg):self.events.put(msg)
    def progress(self,s):
        if self.stop.is_set():raise Halt()
        self.event('progress',s)
    def run(self):
        src=None
        while True:
            msg=self.tasks.get()
            try:
                op,*args=msg
                if op in ('close','load'):
                    if src:
                        try:src.__exit__(None,None,None)
                        finally:src=None
                    if op=='close':self.event('exit');return
                    with_path=Session(args[0],self.progress)
                    src=with_path.__enter__()
                    self.event('ready',src.path,src.word,src.n,[row[:3] for row in src.toc],src.supported)
                elif op=='render' and src:
                    if self.tasks.empty():self.event('image',args[0],src.render(*args[:3]),args[3])
                elif op=='split' and src:
                    self.event('done',*src.process(*args,status=lambda i,n,w:self.event('count',i,n,w)))
            except Halt as e:self.event('cancel',str(e),op)
            except Exception as e:
                if op=='close':self.event('exit');return
                self.event('error',friendly(e),op)

def label(parent,text='',size=14,fg=INK,bold=False,**kw):
    return tk.Label(parent,text=text,bg=kw.pop('bg',parent['bg']),fg=fg,bd=0,font=('Microsoft YaHei UI',-size,'bold' if bold else 'normal'),**kw)
def button(parent,text,cmd,style='normal',size=14,**kw):
    colors={'normal':(PAPER,INK,'#eaf1f6'),'main':(TEAL,PAPER,'#006957'),'link':(parent['bg'],TEAL,SOFT),'nav':(parent['bg'],INK,'#dae7ee'),'segment':('#edf2f6',MUTE,'#e2ebf1')}
    bg,fg,hot=colors[style]
    b=tk.Button(parent,text=text,command=cmd,bg=bg,fg=fg,bd=0,highlightthickness=0,disabledforeground='#a4b4c0',relief='flat',overrelief='flat',cursor='hand2',activebackground=hot,activeforeground=fg,font=('Microsoft YaHei UI',-size,'bold' if style=='main' else 'normal'),**kw)
    b.bind('<Enter>',lambda e:b.configure(bg=hot) if b['state']!='disabled' and style!='segment' else None)
    b.bind('<Leave>',lambda e:b.configure(bg=bg) if style!='segment' else None)
    return b
def frame(parent,bg=None,**kw):return tk.Frame(parent,bg=bg or parent['bg'],bd=0,**kw)

class App:
    def __init__(self,root,filename=None):
        self.r=root
        root.configure(bg=BG)
        root.title(TITLE)
        try:root.iconbitmap(str(Path(__file__).with_name('page.ico')))
        except Exception:pass
        root.geometry(f'{min(root.winfo_screenwidth()-50,1080)}x{min(root.winfo_screenheight()-88,794)}')
        root.minsize(920,654)
        root.option_add('*Font','{Microsoft YaHei UI} -14')
        self.worker=Worker()
        self.busy=False;self.closing=False;self.file=None;self.n=0;self.toc=[];self.word=False;self.page=1
        self.supported=True;self.generation=0;self.large=None
        self.whole=False;self.quality='plain';self.paired=None;self.pending=None;self.mode='ranges';self.fmt='both';self.target=None;self.pieces=[];self.lastdir=None;self.later=None
        self.values=dict(ranges='',step='10',outline='1',each='1')
        style=ttk.Style(root)
        style.theme_use('clam')
        style.configure('Treeview',font=('Microsoft YaHei UI',-13),background=PAPER,foreground=INK,fieldbackground=PAPER,rowheight=30,borderwidth=0,relief='flat')
        style.layout('Treeview',[('Treeview.treearea',{'sticky':'nswe'})])
        style.map('Treeview',background=[('selected',SOFT)],foreground=[('selected',TEAL)])
        style.configure('Horizontal.TProgressbar',borderwidth=0,background=TEAL,troughcolor='#dce6ed',thickness=3,lightcolor=TEAL,darkcolor=TEAL)
        style.configure('Vertical.TScrollbar',gripcount=0,arrowsize=12,background='#c8d5de',troughcolor=BG,borderwidth=0)
        head=frame(root,INK,height=62);head.pack(fill='x');head.pack_propagate(False)
        logo=tk.Canvas(head,width=40,height=40,bg=INK,highlightthickness=0)
        logo.pack(side='left',padx=(24,12))
        for x in (2,22):
            logo.create_rectangle(x,5,x+15,34,fill='#edfbff',outline='')
            for y in (13,18,23):logo.create_line(x+3,y,x+12,y,fill='#237784',width=2)
        logo.create_line(19.5,2,19.5,37,dash=(3,3),width=2,fill='#49ddba')
        label(head,'分卷',23,PAPER,True).pack(side='left')
        label(head,'PDF  /  Word    拆分与修复',15,'#c4d9e7').pack(side='left',padx=17)
        self.openbtn=button(head,'  选择文件   Ctrl+O  ',self.openfile,padx=8,pady=7)
        self.openbtn.pack(side='right',padx=(0,24))
        label(head,'仅在本机处理',13,'#a8d4d3').pack(side='right',padx=20)
        self.bar=ttk.Progressbar(root,mode='determinate')
        self.bar.pack(side='bottom',fill='x')
        bottom=frame(root,PAPER,height=72);bottom.pack(side='bottom',fill='x');bottom.pack_propagate(False)
        self.start=button(bottom,'开始拆分',self.execute,'main',16,padx=30,pady=10)
        self.start.pack(side='right',padx=(10,24))
        self.openout=button(bottom,'查看结果',lambda:self.showout(),'link',pady=7,padx=10)
        self.logs=button(bottom,'核对记录',lambda:self.showout(True),'link',pady=7,padx=10)
        self.state=label(bottom,'请选择文件，或将文件拖入窗口',14,INK,True,anchor='w',justify='left')
        self.state.pack(fill='x',padx=(26,8),pady=(13,3))
        row=frame(bottom);row.pack(fill='x',padx=(26,5))
        self.folder=label(row,'保存到原文件所在目录下的新文件夹',13,MUTE,anchor='w')
        self.folder.pack(side='left')
        self.change=button(row,'更改目录',self.choose,'link',13,padx=8,pady=0)
        self.change.pack(side='left',padx=5)
        area=frame(root);area.pack(fill='both',expand=True,padx=20,pady=13)
        area.rowconfigure(0,weight=1)
        area.columnconfigure(0,weight=46,uniform='c');area.columnconfigure(1,weight=54,uniform='c')
        left=frame(area,'#e4ebf1',highlightthickness=1,highlightbackground=LINE)
        left.grid(row=0,column=0,sticky='nsew',padx=(0,9))
        top=frame(left,PAPER,height=48);top.pack(fill='x');top.pack_propagate(False)
        self.info=label(top,'原页预览',14,INK,True,anchor='w')
        self.info.pack(side='left',padx=16,fill='x',expand=True)
        self.meta=label(top,'',12,MUTE)
        self.meta.pack(side='right',padx=12)
        nav=frame(left,PAPER,height=46);nav.pack(side='bottom',fill='x');nav.pack_propagate(False)
        group=frame(nav);group.pack(expand=True)
        button(group,'‹',lambda:self.go(self.page-1),'nav',23,padx=12,pady=0).pack(side='left')
        self.pedit=tk.Entry(group,width=5,font=('Segoe UI',-14),fg=INK,justify='center',relief='flat',bg=BG)
        self.pedit.pack(side='left',ipady=3,padx=5)
        self.pedit.bind('<Return>',lambda e:self.go(self.pedit.get()))
        self.pmax=label(group,'/   —',14,MUTE);self.pmax.pack(side='left',padx=5)
        button(group,'›',lambda:self.go(self.page+1),'nav',23,padx=12,pady=0).pack(side='left')
        self.canvas=tk.Canvas(left,bg=left['bg'],highlightthickness=0,cursor='hand2')
        self.canvas.pack(expand=True,fill='both')
        self.canvas.bind('<Configure>',self.redraw)
        self.canvas.bind('<Button-1>',lambda e:self.openfile() if not self.file else self.preview())
        self.canvas.bind('<MouseWheel>',lambda e:self.go(self.page+(-1 if e.delta>0 else 1)))
        right=frame(area,PAPER,highlightthickness=1,highlightbackground=LINE)
        right.grid(row=0,column=1,sticky='nsew',padx=(9,0))
        panel=frame(right);panel.pack(fill='both',expand=True,padx=22,pady=(6,12))
        self.actions=self.segments(panel,[('split','拆分文档'),('whole','整份修复  /  Word 转 PDF')],self.action)
        self.actionrow=self.actions['split'].master
        self.splits=frame(panel)
        self.splits.pack(fill='x')
        self.intro=frame(panel)
        label(self.intro,'保留整份 PDF',18,INK,True).pack(anchor='w',pady=(22,5))
        self.explain=label(self.intro,'',14,MUTE,anchor='w',justify='left',wraplength=420)
        self.explain.pack(fill='x',pady=(0,12))
        label(self.splits,'拆分方式',15,INK,True).pack(anchor='w',pady=(11,0))
        self.tabs=self.segments(self.splits,[('ranges','指定页码'),('step','固定页数'),('each','逐页拆分'),('outline','书签 / 标题')],self.setmode)
        self.param=frame(self.splits,highlightthickness=1,highlightbackground='#b6c9d6',height=35)
        self.param.pack(fill='x',pady=(8,0));self.param.pack_propagate(False)
        self.prefix=label(self.param,'页码',13,MUTE)
        self.prefix.pack(side='left',padx=(12,8))
        self.sval=tk.StringVar()
        self.edit=tk.Entry(self.param,textvariable=self.sval,relief='flat',bd=0,fg=INK,bg=PAPER,font=('Microsoft YaHei UI',-15),disabledbackground=PAPER,disabledforeground=MUTE)
        self.edit.pack(side='left',padx=5,fill='both',expand=True)
        self.sval.trace_add('write',self.refresh)
        self.hint=label(self.splits,'',13,MUTE,anchor='w')
        self.hint.pack(fill='x',pady=(4,6))
        self.formats=frame(self.splits);self.formats.pack(fill='x')
        label(self.formats,'输出格式',15,INK,True).pack(anchor='w',pady=(3,0))
        self.types=self.segments(self.formats,[('both','Word + PDF'),('docx','仅 Word'),('pdf','仅 PDF')],self.setfmt)
        self.qualities=frame(panel)
        self.qualities.pack(fill='x')
        label(self.qualities,'PDF 处理',15,INK,True).pack(anchor='w',pady=(11,0))
        self.qbuttons=self.segments(self.qualities,[('plain','原样'),('formula','仅修公式字距'),('hd','公式 + 高清图')],self.setquality)
        self.pairrow=frame(self.qualities,BG)
        self.pairbtn=button(self.pairrow,'选择对应 DOCX',self.pairfile,'link',13,padx=6,pady=4)
        self.pairbtn.pack(side='right')
        self.pairname=label(self.pairrow,'',13,MUTE,anchor='w')
        self.pairname.pack(side='left',padx=9,fill='x',expand=True)
        self.note=label(panel,'',13,MUTE,anchor='w',justify='left',wraplength=460)
        self.note.pack(fill='x',pady=(7,9))
        line=frame(panel,LINE,height=1);line.pack(fill='x')
        summ=frame(panel);summ.pack(fill='x',pady=(9,5))
        self.caption=label(summ,'拆分清单',15,INK,True)
        self.caption.pack(side='left')
        self.summary=label(summ,'',13,TEAL,True);self.summary.pack(side='right')

        self.listbox=frame(panel,BG,highlightthickness=1,highlightbackground=LINE)
        self.listbox.pack(fill='both',expand=True)
        self.tree=ttk.Treeview(self.listbox,columns=('k','caption','count'),show='',selectmode='browse',height=3)
        for col,width,anchor,grow in [('k',50,'center',False),('caption',205,'w',True),('count',70,'center',False)]:
            self.tree.column(col,width=width,anchor=anchor,stretch=grow,minwidth=36)
        sb=ttk.Scrollbar(self.listbox,orient='vertical',command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        sb.pack(side='right',fill='y')
        self.tree.pack(fill='both',expand=True)
        self.tree.bind('<<TreeviewSelect>>',self.pick)
        self.tree.tag_configure('odd',background='#f5f8fa')
        self.tree.tag_configure('hint',foreground=MUTE)
        root.bind('<Control-o>',lambda e:self.openfile())
        root.bind('<Control-Return>',lambda e:self.execute())
        root.bind('<Prior>',lambda e:self.go(self.page-1))
        root.bind('<Next>',lambda e:self.go(self.page+1))
        root.drop_target_register(DND_FILES)
        root.dnd_bind('<<Drop>>',self.drop)
        root.protocol('WM_DELETE_WINDOW',self.close)
        self.setmode('ranges');self.action('split');self.setfmt('both')
        root.after(50,self.poll)
        if filename:root.after(120,lambda:self.load(filename))

    def segments(self,parent,labels,fn):
        group=frame(parent,'#edf2f6')
        group.pack(fill='x',pady=(6,0))
        result={}
        for i,(id,caption) in enumerate(labels):
            group.columnconfigure(i,weight=1,uniform='segment')
            b=button(group,caption,lambda k=id:fn(k),'segment',14,pady=5)
            b.grid(row=0,column=i,sticky='ew',padx=1,pady=1);result[id]=b
        return result
    def select(self,buttons,key):
        for id,b in buttons.items():b.configure(bg=SOFT if id==key else '#edf2f6',fg=TEAL if id==key else MUTE,font=('Microsoft YaHei UI',-14,'bold' if id==key else 'normal'))
    def setmode(self,key):
        if self.busy:return
        self.mode=key;self.select(self.tabs,key)
        self.prefix.configure(text={'ranges':'页码','step':'每份页数','each':'逐页','outline':'拆至第几级'}[key])
        self.edit.configure(state='disabled' if key=='each' else 'normal')
        self.sval.set('每页生成一份独立文件' if key=='each' else self.values[key])
    def action(self,key):
        if self.busy:return
        if key=='whole' and not self.supported:return
        if self.whole and key=='split' and not self.word:self.quality='plain'
        self.whole=key=='whole'
        self.select(self.actions,key)
        self.splits.pack_forget();self.intro.pack_forget()
        (self.intro if self.whole else self.splits).pack(after=self.actionrow,fill='x')
        self.explain.config(text=('直接从所选 Word 生成整本 PDF。处理完成后核对页面、书签和链接，原稿保持不变。' if self.word else '选择 Word 导出的 PDF 修复整本，也可以直接打开 DOCX 生成整本高清 PDF。无需设置拆分页码。'))
        self.caption.config(text='整稿输出' if self.whole else '拆分清单')
        self.formats.pack_forget()
        if self.word or not self.file:self.formats.pack(fill='x')
        self.setquality(self.quality)
    def pairfile(self):
        if self.busy:return
        f=filedialog.askopenfilename(title='选择制作这份 PDF 时所用的 DOCX',initialdir=self.file.parent if self.file else None,filetypes=[('Word 原稿','*.docx')])
        if f:self.paired=Path(f);self.setquality('hd')
    def setquality(self,key):
        if self.busy:return
        if not self.supported:key='plain'
        if not self.word and self.whole and key=='plain':key='formula'
        self.quality=key
        self.qbuttons['plain'].config(state='disabled' if not self.word and self.whole else 'normal')
        self.select(self.qbuttons,key)
        self.qualities.pack_forget()
        no_pdf=not self.whole and self.fmt=='docx'
        if not no_pdf:self.qualities.pack(before=self.note,fill='x')
        self.pairrow.pack_forget()
        if not self.word and key=='hd':
            self.pairrow.pack(fill='x',pady=(7,0))
            self.pairname.config(text=self.shorten(self.paired.name,26) if self.paired else '需要导出这份 PDF 时的原稿')
        if no_pdf:msg='保留可编辑的公式和图片。不会输出 PDF。'
        elif key=='hd' and self.word:msg='直接使用这份 Word 的原图，保留无法可靠匹配的图片。'
        elif key=='hd':msg='请确认 PDF 与 DOCX 为同一版本。相似的图片也可能有数据变化。'
        elif key=='formula':msg='仅检查从正文继承异常字距的公式对象，图片保持原样。'
        elif self.word:msg='Word 按本机设置导出 PDF，不修复字距或恢复原图。'
        elif not self.supported:msg='可原样拆分。公式和高清图修复仅支持 Word 直接导出的 PDF。'
        else:msg='直接提取 PDF 原页，不替换图像或调整公式。'
        self.note.config(text=msg)
        self.refresh()
    def setfmt(self,key):
        if self.busy:return
        self.fmt=key;self.select(self.types,key)
        self.setquality(self.quality)
    def btntext(self):
        return ('导出 PDF' if self.word else '开始修复') if self.whole else '开始拆分'

    def refresh(self,*args):
        if not hasattr(self,'tree'):return
        if self.mode!='each':self.values[self.mode]=self.sval.get()
        hint={'ranges':'示例  1-5, 8, 10-末页    每段一份，从封面第 1 页算起。','step':'从第 1 页开始连续拆分，最后不足一组的单独保留。','each':'从封面起逐页输出，页数较多时请留意磁盘空间。','outline':'按标题起始页拆分，同页标题合并。1 为最高级。'}[self.mode]
        self.pieces=[];err=''
        if self.file:
            try:self.pieces=[Piece(1,self.n,'整份 PDF')] if self.whole else plan(self.mode,self.values[self.mode],self.n,self.toc)
            except ValueError as e:err=str(e)
        self.hint.config(text=err or hint,fg=RED if err else MUTE)
        self.tree.delete(*self.tree.get_children())
        for i,x in enumerate(self.pieces):
            title=f'第 {x.a} 页' if x.a==x.b else f'第 {x.a} – {x.b} 页'
            if x.title:title+='    '+x.title
            self.tree.insert('','end',iid=str(i),values=(f'{i+1:02}',title,f'{x.b-x.a+1} 页'),tags=('odd',) if i%2 else ())
        if not self.pieces:self.tree.insert('','end',values=('', '输入有效页码后显示清单' if self.file else '打开文件后可预览每份的起止页',''),tags=('hint',))
        self.summary.config(text=f'{len(self.pieces)} 份   ·   {len(self.pieces)*(2 if self.fmt=="both" and not self.whole else 1)} 个文件' if self.pieces else '')
        if not self.busy:self.start.config(text=self.btntext(),state='normal' if self.pieces else 'disabled')


    def pick(self,event):
        sel=self.tree.selection()
        if sel and sel[0].isdecimal() and int(sel[0])<len(self.pieces):self.go(self.pieces[int(sel[0])].a)
    def redraw(self,event=None):
        if self.later:self.r.after_cancel(self.later)
        self.later=self.r.after(130,self.draw)
    def draw(self):
        self.later=None
        w,h=self.canvas.winfo_width(),self.canvas.winfo_height()
        if self.file:
            if not self.busy and self.large is None:
                self.generation+=1
                self.worker.send('render',self.page,max(100,w-32),max(120,h-28),self.generation)
            return
        c=self.canvas;c.delete('all')
        x,y=w//2,h//2-34
        for dx,dy,col in [(13,-9,'#b1c8d7'),(6,-4,'#cbdce7'),(0,0,'white')]:
            c.create_rectangle(x-48+dx,y-67+dy,x+39+dx,y+53+dy,fill=col,outline='#b7cbd8')
        c.create_rectangle(x-33,y-49,x-2,y-44,fill='#21657e',outline='')
        for k in range(3):c.create_rectangle(x-33,y-35+8*k,x+22-15*(k==2),y-32+8*k,fill='#a0b9c9',outline='')
        c.create_line(x-59,y-6,x+48,y-6,fill=TEAL,width=2,dash=(5,4))
        c.create_polygon(x-32,y+34,x-14,y+11,x-4,y+21,x+5,y+10,x+22,y+34,fill='#71b6ac',outline='')
        c.create_oval(x+10,y+19,x+55,y+64,fill=TEAL,outline='')
        c.create_line(x+32,y+30,x+32,y+53,fill=PAPER,width=3)
        c.create_line(x+21,y+41,x+43,y+41,fill=PAPER,width=3)
        c.create_text(x,y+99,text='正在准备预览' if self.busy else '拖入文件，或点击选择',font=('Microsoft YaHei UI',-18,'bold'),fill=INK)
        c.create_text(x,y+130,text='PDF     /     DOCX     /     DOC',font=('Segoe UI',-14),fill=MUTE)
    def go(self,num):
        if not self.file or self.busy:return
        try:self.page=min(self.n,max(1,int(num)))
        except (ValueError,TypeError):pass
        self.pedit.delete(0,'end');self.pedit.insert(0,str(self.page))
        self.redraw()
    def preview(self):
        if self.busy or not self.file:return
        if self.large is not None:return
        self.generation+=1
        win=tk.Toplevel(self.r)
        win.title(f'第 {self.page} 页  ·  {self.file.name}')
        win.geometry(f'{min(950,self.r.winfo_screenwidth()-80)}x{self.r.winfo_screenheight()-110}')
        win.configure(bg='#cbd7e2')
        self.large=tk.Canvas(win,bg='#cbd7e2',highlightthickness=0)
        self.large.pack(fill='both',expand=True)
        def finish(*_):
            if self.large is None:return
            self.generation+=1;self.large=None;win.destroy();self.redraw()
        win.protocol('WM_DELETE_WINDOW',finish)
        win.bind('<Escape>',finish)
        self.large.bind('<Button-1>',finish)
        def configure(event):
            self.generation+=1
            serial=self.generation
            def render():
                if self.large is None or self.generation!=serial:return
                w,h=self.large.winfo_width(),self.large.winfo_height()
                if w>40 and h>40:self.worker.send('render',self.page,w-28,h-28,serial)
            self.r.after(90,render)
        self.large.bind('<Configure>',configure)
        win.grab_set()
    def openfile(self):
        if self.busy:return
        f=filedialog.askopenfilename(title='选择要拆分的文档',filetypes=[('PDF 和 Word','*.pdf *.docx *.doc'),('PDF','*.pdf'),('Word','*.docx *.doc')])
        if f:self.load(f)
    def drop(self,e):
        files=self.r.tk.splitlist(e.data)
        if self.busy:return
        if len(files)==2 and {Path(p).suffix.lower() for p in files}=={'.pdf','.docx'}:
            self.pending=next(Path(f) for f in files if f.lower().endswith('.docx'))
            self.load(next(f for f in files if f.lower().endswith('.pdf')))
        elif len(files)==1:self.load(files[0])
        else:messagebox.showinfo(TITLE,'请拖入一份文件，或同版本的 PDF 和 DOCX 各一份。')
    def loading(self,b):
        self.busy=b
        self.openbtn.configure(state='disabled' if b else 'normal')
        self.change.configure(state='disabled' if b else 'normal')
        self.edit.configure(state='disabled' if b or self.mode=='each' else 'normal')
        self.start.configure(text='取消' if b else self.btntext(),state='normal' if b or self.pieces else 'disabled')
        if b:
            self.worker.stop.clear();self.bar.configure(mode='indeterminate');self.bar.start(12)
        else:
            self.bar.stop();self.bar.configure(mode='determinate',value=0)
            self.refresh()
    def load(self,f):
        if self.busy:return
        self.lastdir=None
        self.openout.pack_forget();self.logs.pack_forget()
        self.generation+=1
        self.file=None;self.n=0;self.toc=[];self.page=1
        self.info.configure(text=self.shorten(Path(f).name,30));self.meta.configure(text='')
        self.state.config(text='正在打开文档副本',fg=INK)
        self.pmax.config(text='/   —');self.pedit.delete(0,'end')
        self.loading(True);self.refresh();self.draw();self.worker.send('load',f)
    def choose(self):
        p=filedialog.askdirectory(title='选择保存目录',initialdir=self.target or (self.file.parent if self.file else None))
        if p:self.target=Path(p);self.folder.config(text=self.shorten(str(self.target),41))
    def shorten(self,s,n):
        return s if len(s)<=n else s[:n//2-1]+'…'+s[-n//2:]
    def execute(self):
        if self.busy:
            self.worker.stop.set();self.state.config(text='正在等待 Word 或当前页面处理结束',fg=MUTE)
            self.start.config(state='disabled')
            return
        if self.pieces and self.file:
            if not self.word and self.quality=='hd':
                if not self.paired or not self.paired.is_file():
                    self.pairfile()
                    if not self.paired or not self.paired.is_file():return
                msg='请确认以下两份文件内容一致。即使图中只有一个数字不同，自动匹配也可能无法识别。'
                if self.paired.stat().st_mtime>self.file.stat().st_mtime:
                    msg='注意，Word 的修改时间晚于 PDF。\n'+msg
                if not messagebox.askyesno(TITLE,msg+'\n\n'+str(self.file)+'\n'+str(self.paired)+'\n\n确定用这份 DOCX 的原图修复 PDF 吗？',default='no'):return
            self.loading(True);self.lastdir=None;self.openout.pack_forget();self.logs.pack_forget()
            self.worker.send('split',self.pieces[:],self.target or self.file.parent,self.fmt,self.whole,self.quality,self.paired)
    def showout(self,log=False):
        if self.lastdir:
            try:os.startfile(str(Path(self.lastdir)/'核对记录.txt') if log else self.lastdir)
            except OSError as e:messagebox.showerror(TITLE,friendly(e))
    def links(self,folder):
        self.lastdir=folder
        self.openout.pack(side='right',before=self.state)
        self.logs.pack(side='right',before=self.state)
    def close(self):
        if self.closing:return
        self.closing=True
        self.worker.stop.set()
        self.worker.send('close')
        self.r.withdraw()
    def poll(self):
        try:
            while not self.worker.events.empty():
                op,*args=self.worker.events.get_nowait()
                if op=='exit':self.r.destroy();return
                if self.closing:continue
                if op=='progress':
                    if not self.worker.stop.is_set():self.state.config(text=args[0],fg=INK)
                elif op=='count':
                    self.bar.stop();self.bar.config(mode='determinate',value=args[0]/args[1]*100)
                elif op=='ready':
                    self.file,self.word,self.n,self.toc,self.supported=args
                    if not self.supported:
                        self.pending=None;self.whole=False
                    for btn in [self.actions['whole'],self.qbuttons['formula'],self.qbuttons['hd']]:
                        btn.config(state='normal' if self.supported else 'disabled')
                    self.loading(False)
                    self.values['ranges']=f'1-{self.n}'
                    self.setmode('ranges')
                    for key in ('docx','both'):self.types[key].config(state='normal' if self.word else 'disabled')
                    self.paired=None
                    if not self.word:
                        self.paired=self.pending
                        if not self.paired:
                            for base in (self.file.stem,re.sub(r'_(?:公式字距|公式与高清图片)修复版(?:_\d+)?$','',self.file.stem)):
                                candidate=self.file.with_name(base+'.docx')
                                if candidate.is_file():self.paired=candidate;break
                    self.quality='hd' if self.word or self.pending else 'formula' if self.whole else 'plain'
                    if self.pending:self.whole=True
                    self.pending=None
                    self.setfmt('both' if self.word else 'pdf')
                    self.action('whole' if self.whole else 'split')
                    self.meta.config(text=f'{self.n} 页  ·  {len(self.toc)} 个书签')
                    self.pmax.config(text=f'/   {self.n}')
                    self.state.config(text='已就绪，左侧显示修复前的页面',fg=TEAL)
                    self.go(1)
                    if not self.whole:self.edit.focus_set();self.edit.selection_range(0,'end')
                elif op=='image' and self.file and args[0]==self.page and args[2]==self.generation:
                    c=getattr(self,'large',None) or self.canvas
                    if c.winfo_exists():
                        c.photo=tk.PhotoImage(data=args[1],format='PPM')
                        c.delete('all');c.create_image(c.winfo_width()//2,c.winfo_height()//2,image=c.photo)
                elif op=='done':
                    folder,items,issues,message=args
                    self.loading(False)
                    if folder:self.links(folder)
                    self.bar.config(value=100)
                    self.state.config(text=message,fg=RED if issues else TEAL)
                elif op in ('error','cancel'):
                    msg,what=args
                    if what=='load':self.pending=None
                    self.loading(False)
                    self.state.config(text='已取消' if op=='cancel' else '未能完成操作，请检查提示',fg=RED)
                    if not self.file:self.info.config(text='原页预览');self.redraw()
                    if op=='error':messagebox.showerror(TITLE,msg[:900])
                    elif msg:self.links(msg)
        finally:
            if op_if_alive(self.r):self.r.after(70,self.poll)

def op_if_alive(r):
    try:return bool(r.winfo_exists())
    except tk.TclError:return False

def gui():
    try:ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:pass
    root=TkinterDnD.Tk()
    inputs=[Path(v) for v in sys.argv[1:]]
    if len(inputs)==2 and {v.suffix.lower() for v in inputs}=={'.pdf','.docx'}:
        app=App(root,next(v for v in inputs if v.suffix.lower()=='.pdf'))
        app.pending=next(v for v in inputs if v.suffix.lower()=='.docx')
    else:app=App(root,inputs[0] if inputs else None)
    root.mainloop()
if __name__=='__main__':
    if sys.argv[1:2]==['--cli']:sys.exit(run_cli())
    gui()

