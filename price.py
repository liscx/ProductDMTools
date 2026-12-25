from validator import check_excel_file
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
import textwrap
from unit_check import audit

def report(book,a,status,lines,summary):
    ws=book.create_sheet('格式校验')
    ws.sheet_properties.tabColor='168268' if status=='通过' else 'D88622'
    ws.freeze_panes='A3'
    ws.column_dimensions['A'].width=108
    def line(text,heading=False):
        for part in textwrap.wrap(ILLEGAL_CHARACTERS_RE.sub('',str(text)),width=50) or ['']:
            r=ws.max_row+1 if ws['A1'].value else 1
            c=ws.cell(r,1,part)
            c.data_type='s'
            c.font=Font(name='Microsoft YaHei',size=11,bold=heading,color='FFFFFF' if heading else '203753')
            c.fill=PatternFill('solid',fgColor='23518A' if heading else ('EFF5FC' if r%2 else 'FFFFFF'))
            c.alignment=Alignment(vertical='center',wrap_text=True,indent=1)
            ws.row_dimensions[r].height=36
    line('交付格式校验  ·  '+status,True)
    line(summary)
    line('源文件  '+a.name)
    line('校验范围  原文件全部工作表  ·  匹配前')
    for msg in lines:
        for t in msg.splitlines(): line(t,t.startswith('【'))
    return ws.title

from copy import copy
import os,sys,tempfile,threading,queue,ctypes
from pathlib import Path
import tkinter as tk
from tkinter import filedialog,messagebox,ttk
from openpyxl import load_workbook
from zipfile import BadZipFile

def key(x):
    return '' if x is None else str(x).strip()

def tables(book,field):
    found=False
    for sheet in book:
        rows=sheet.iter_rows(values_only=True)
        for n,row in enumerate(rows,1):
            labels=[''.join(key(v).split()).upper() for v in row]
            if '寻源询价ID' in labels and (not field or field in labels):
                if labels.count(field)>1 or labels.count('寻源询价ID')>1:
                    raise ValueError(f'{sheet.title} 存在重复列名，请检查表头。')
                found=True
                yield sheet,n,labels.index('寻源询价ID'),(labels.index(field) if field else None),rows
                break
            if n>=20: break
    if not found and not field: raise ValueError("交付表前 20 行未找到「寻源询价ID」表头。")
    if not found: raise ValueError(f'未找到同时包含「寻源询价ID」和「{field}」的表头，请检查文件顺序及前 20 行。')

def check(p):
    with p.open('rb') as f:
        if f.read(15).startswith(b'%ONEDLP'):
            raise ValueError(p.name+' 受 OneDLP 保护，请提供可读取的 .xlsx 文件。')

def index(files):
    prices={}
    conflicts=set()
    for b in files:
        check(b)
        src=load_workbook(b,read_only=True,data_only=True)
        try:
            for s,n,i,j,rows in tables(src,'脱敏价格'):
                for row in rows:
                    if len(row)<=max(i,j): continue
                    k,v=key(row[i]),row[j]
                    if not k or not key(v) or k=='寻源询价ID' or key(v).startswith('#'): continue
                    if k in prices and prices[k]!=v: conflicts.add(k)
                    prices[k]=v
        finally: src.close()
    if not prices: raise ValueError('价格表中没有可用价格。')
    return prices,conflicts

def run(a,prices,conflicts,status,lines):
    check(a)
    original=a.stat()
    book=load_workbook(a)
    hit=miss=bad=0
    for s,n,i,j,rows in tables(book,None):
        labels=[key(c.value) for c in s[n]]
        outputs=['匹配价格','单价','核验结果','是否需要人工核验']
        if '匹配价格' in labels:
            col=labels.index('匹配价格')+1
            tail=labels[col-1:]
            while tail and not tail[-1]:
                tail.pop()
            if tail!=outputs[:len(tail)] or any(v in outputs for v in labels[:col-1]):
                raise ValueError(f'{s.title} 已有结果列顺序不符，为防止覆盖其他数据，未修改文件。')
            for row in s.iter_rows(min_row=n,min_col=col,max_col=col+len(tail)-1):
                for cell in row:
                    cell.value=None
                    cell._style=None
        else:
            if any(v in outputs[1:] for v in labels):
                raise ValueError(f'{s.title} 已存在同名列，请检查表头。')
            col=s.max_column+1
        header=s.cell(n,col,'匹配价格')
        header._style=copy(s.cell(n,col-1)._style)
        ref=next((c.column for c in s[n] if key(c.value)=='本周价格'),None)
        s.column_dimensions[header.column_letter].width=16
        for r,row in enumerate(rows,n+1):
            k=key(row[i])
            if not k or k=='寻源询价ID': continue
            if k in conflicts: bad+=1
            elif k not in prices: miss+=1
            else:
                c=s.cell(r,col)
                if ref: c._style=copy(s.cell(r,ref)._style)
                c.value=prices[k]
                if isinstance(prices[k],str): c.data_type='s'
                hit+=1
        audit(s,n,col)
    summary=f'已匹配 {hit} 行    未匹配 {miss} 行    冲突 {bad} 行'
    # title=report(book,a,status,lines,summary)
    with tempfile.NamedTemporaryFile(dir=a.parent,suffix='.xlsx',delete=False) as f: tmp=Path(f.name)
    try:
        book.save(tmp)
        saved=load_workbook(tmp,read_only=True)
        try:
            if saved.sheetnames!=book.sheetnames:
                raise ValueError('工作表校验失败，原文件未修改。')
            for sheet in saved:
                for _ in sheet.values:
                    pass
        finally:
            saved.close()
        book.close()
        current=a.stat()
        if (original.st_mtime_ns,original.st_size)!=(current.st_mtime_ns,current.st_size):
            raise ValueError('处理期间文件已变化，未覆盖。')
        if a.with_name('~$'+a.name).exists():
            raise PermissionError('请关闭 Excel 中的交付表后再试。')
        os.replace(tmp,a)
    finally: tmp.unlink(missing_ok=True)
    return a,summary
    # return out,summary+f'\n格式校验：{status}    详见「{title}」工作表'

ctypes.windll.user32.SetProcessDPIAware()
root=tk.Tk()
root.withdraw()
root.title('价格匹配与单价核验 v1.3.2')
root.resizable(False,False)
bg='#F3F6FA'
ink='#162C46'
blue='#1859CD'
font='Microsoft YaHei UI'
root.configure(bg=bg)
paths=[None,None]
names=[]
buttons=[]
q=queue.Queue()
def label(parent,t,size,color=ink,bold=False):
    return tk.Label(parent,text=t,font=(font,size,'bold' if bold else 'normal'),bg=parent['bg'],fg=color,anchor='w')
def button(parent,t,fn,primary=False):
    b=tk.Button(parent,text=t,command=fn,relief='flat',bd=0,cursor='hand2',font=(font,11,'bold'),bg=blue if primary else '#EBF2FF',fg='white' if primary else blue,activebackground='#D8E7FF',activeforeground=blue,padx=16,pady=8)
    buttons.append(b)
    return b
def choose(i):
    p=filedialog.askopenfilenames(title='选择'+titles[i],filetypes=[('Excel 工作簿','*.xlsx')])
    if p:
        paths[i]=list(map(Path,p))
        t=paths[i][0].name if len(p)==1 else f'已选择 {len(p)} 个文件'
        names[i].config(text=t if len(t)<28 else t[:12]+'…'+t[-12:],fg=ink)
        status.config(text='文件已就绪' if all(paths) else '请继续选择另一份文件')
def batch(inputs,refs,progress):
    if any(a.samefile(b) for a in inputs for b in refs): raise ValueError('交付表和价格表不能选择同一个文件。')
    data=index(refs)
    results=[]
    for n,a in enumerate(inputs,1):
        progress(n,a)
        try:
            valid,lines=check_excel_file(a)
            status='通过' if valid else '未通过'
            if lines and lines[0].startswith('读取异常'): status='校验异常'
        except Exception as e:
            status,lines='校验异常',[str(e)]
        try: results.append(run(a,*data,status,lines))
        except BadZipFile: results.append((None,a.name+'：无法读取，请检查文件格式和加密状态。'))
        except Exception as e: results.append((None,a.name+'：'+str(e)+'\n格式校验：'+status+'\n'+'\n'.join(lines)))
    return results

def work():
    try: q.put(batch(*paths,lambda n,a:q.put((n,a))))
    except BadZipFile: q.put('价格表无法读取，请检查格式及加密状态。')
    except Exception as e: q.put(str(e))

def poll():
    if q.empty(): root.after(120,poll); return
    result=q.get()
    if isinstance(result,tuple):
        status.config(text=f'正在校验与匹配   {result[0]} / {len(paths[0])}')
        root.after(50,poll)
        return
    bar.stop()
    bar.pack_forget()
    for b in buttons: b.config(state='normal')
    start.config(text='匹配并写回原表')
    if isinstance(result,str):
        status.config(text='请检查文件后重试')
        messagebox.showerror('无法完成匹配',result)
    else:
        ok=[out for out,msg in result if out]
        title=f'已更新 {len(ok)} 份    失败 {len(result)-len(ok)} 份'
        status.config(text=title)
        win=tk.Toplevel(root)
        win.title('匹配结果')
        win.transient(root)
        win.grab_set()
        label(win,title,12,bold=True).pack(anchor='w',padx=18,pady=12)
        from tkinter.scrolledtext import ScrolledText
        box=ScrolledText(win,width=64,height=min(17,5*len(result)+1),font=(font,10),wrap='char',relief='flat',padx=12,pady=8)
        box.pack(fill='both',expand=True,padx=18)
        for out,msg in result:
            box.insert('end',(str(out)+'\n' if out else '失败   ')+msg+'\n\n')
        box.config(state='disabled')
        label(win,'未匹配和冲突行的匹配价格留空',9).pack(side='left',padx=18,pady=14)
        if ok: tk.Button(win,text='打开首个结果目录',command=lambda:os.startfile(ok[0].parent)).pack(side='right',padx=18)
def begin():
    if not all(paths): return choose(paths.index(None))
    for b in buttons: b.config(state='disabled')
    start.config(text='正在匹配…')
    status.config(text='正在读取与核对数据，请稍候')
    bar.pack(fill='x',padx=30,before=status)
    bar.start()
    threading.Thread(target=work).start()
    root.after(120,poll)
label(root,'价格匹配',21,bold=True).pack(anchor='w',padx=30,pady=(24,3))
label(root,'按询价 ID 匹配价格，自动计算单价并标记异常。',10,'#536883').pack(anchor='w',padx=30,pady=(0,18))
titles=['交付结果表','价格脱敏表']
for i,t in enumerate(titles):
    card=tk.Frame(root,bg='white',padx=18,pady=13)
    card.pack(fill='x',padx=30,pady=5)
    button(card,'选择文件',lambda i=i:choose(i)).pack(side='right',padx=(18,0))
    label(card,t,11,bold=True).pack(anchor='w')
    name=label(card,'可多选 .xlsx 文件',10,'#748399')
    name.config(width=39)
    name.pack(anchor='w')
    names.append(name)
label(root,'直接更新交付原表，重复运行会刷新已有结果列',10,'#536883').pack(anchor='w',padx=30,pady=13)
start=button(root,'匹配并写回原表',begin,True)
start.pack(fill='x',padx=30)
bar=ttk.Progressbar(root,mode='indeterminate')
ttk.Style().configure('Horizontal.TProgressbar',thickness=3)
status=label(root,'价格脱敏表只读，处理前请关闭交付表',9,'#536883')
status.pack(pady=(10,17))
root.update_idletasks()
if len(sys.argv)>=4 and sys.argv[1]=='--test':
    assert not bar.winfo_manager()
    args=sys.argv[2:]
    split=args.index('--refs') if '--refs' in args else 1
    results=batch(list(map(Path,args[:split])),list(map(Path,args[split+1 if '--refs' in args else split:])),lambda *args:None)
    assert all(o for o,m in results),results
    root.destroy()
else:
    root.protocol('WM_DELETE_WINDOW',lambda:root.destroy() if str(start['state'])=='normal' else None)
    root.deiconify()
    root.mainloop()
