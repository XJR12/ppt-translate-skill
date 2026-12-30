"""Offline PPTX translation queue. No network calls or API keys."""
import argparse, csv, datetime, os, shutil, subprocess, sys, uuid
from slides import *
from PIL import Image,ImageDraw,ImageOps

BASE=Path(__file__).resolve().parent
JOBS=BASE/'jobs'
REFERENCE=BASE/'reference.tsv'
def pairs(data):
    result={}
    for key,val in data:
        require(key not in result,'重复 JSON 键 '+key)
        result[key]=val
    return result
def read(path):
    try:return json.loads(path.read_text('utf-8-sig'),object_pairs_hook=pairs)
    except (OSError,ValueError) as exc:raise ValueError(str(path)+': '+str(exc)) from exc
def dump(d):return json.dumps(d,ensure_ascii=False,indent=2)+'\n'
def save(path,data):
    tmp=path.with_name('.'+uuid.uuid4().hex+'.tmp')
    tmp.write_text(data if isinstance(data,str) else dump(data),'utf8')
    tmp.replace(path)
def fingerprint(*items):
    return hashlib.sha256(dump(items).encode('utf8')).hexdigest()
def valid(name):
    require(re.fullmatch(r'[a-zA-Z0-9_\-一-鿿]{1,48}',name or ''),'名称仅可用字母、数字、中文、下划线或短横线')
    return name
def job(key):return JOBS/valid(key)
def jobs():
    return sorted((d.parent for d in JOBS.glob('*/manifest.json') if not d.parent.name.startswith('.')),key=lambda d:d.name.casefold())
def manifest(d):return read(d/'manifest.json')
def settings():
    path=BASE/'project.json'
    return read(path) if path.exists() else {}
def source(d,m):
    if 'legacy' in m:
        require(digest(d/m['legacy'])==m['legacy_sha256'],'旧版 PPT 原件已变化')
    path=(d/m['source']).resolve()
    require(digest(path)==m['sha256'],'原件已变化，请换项目名重新清点')
    return path
def refs():
    if not REFERENCE.exists():return {}
    with REFERENCE.open(encoding='utf-8-sig') as f:
        it=csv.reader(f,delimiter='\t')
        header=next(it,[])
        require(len(header) in (2,3),'reference.tsv 应包含表头和两列原文、译文，可在最前面附加来源列')
        result={}
        for row in it:
            if not row:continue
            require(len(row)==len(header) and all(v.strip() for v in row[-2:]),f'词表第 {it.line_num} 行格式错误')
            s,t=row[-2:]
            k=compact(s)
            require(k not in result or result[k]==t,f'词表第 {it.line_num} 行存在冲突译文')
            result[k]=t
        return result
def render(src,dest,count,res,images=None):
    dest.mkdir(parents=True,exist_ok=True)
    if images is not None:
        provided=Path(images).resolve()
        require(provided!=dest.resolve(),'外部图片目录请放在工作目录之外')
        verify_images(provided,count,res)
        for i in range(1,count+1):shutil.copyfile(provided/f'{i}.png',dest/f'{i}.png')
    else:
        require(os.name=='nt','自动导出需要 PowerPoint 桌面版，或用 --images 指定外部逐页 PNG 目录')
        subprocess.run(['powershell.exe','-NoProfile','-File',str(BASE/'export.ps1'),str(src),str(dest)],check=True)
    verify_images(dest,count,res)
def verify_images(dest,count,res):
    numbered={p.name for p in dest.glob('*.png') if p.stem.isdigit()}
    require(numbered=={f'{p}.png' for p in range(1,count+1)},f'需要按页完整提供 1.png 至 {count}.png，目录 {dest}')
    for p in range(1,count+1):
        with Image.open(dest/f'{p}.png') as f:
            require(f.format=='PNG' and f.size==tuple(res),f'第 {p} 页须为 {res[0]} × {res[1]} PNG')
            f.verify()
    return fingerprint(*(digest(dest/f'{p}.png') for p in range(1,count+1)))
def sheet(folder,pages,out,other=None):
    with Image.open(folder/f'{pages[0]}.png') as img:
        w=400 if other is None else 560
        h=round(w*img.height/img.width)
    cols=3 if other is None else 2
    rows=(len(pages)+cols-1)//cols if other is None else len(pages)
    canvas=Image.new('RGB',(cols*w,(h+22)*rows),'#d6d9dd')
    draw=ImageDraw.Draw(canvas)
    for i,p in enumerate(pages):
        for j,base in enumerate([folder] if other is None else [folder,other]):
            x=(i%cols if other is None else j)*w
            y=(i//cols if other is None else i)*(h+22)
            draw.text((x+6,y+1),str(p)+('  original' if other and j==0 else '  draft' if j else ''),fill='black',font_size=16)
            with Image.open(base/f'{p}.png') as img:
                canvas.paste(img.convert('RGB').resize((w,h),Image.Resampling.LANCZOS),(x,y+22))
    canvas.save(out,quality=87)
def packet(d,code,rows):
    p=d/code;p.mkdir()
    lines=''.join(json.dumps(r,ensure_ascii=False)+'\n' for r in rows)
    save(p/'input.jsonl',lines)
    save(p/'answer.json',{str(r['id']):'' for r in rows})
    save(p/'notes.md','')
    if code.startswith('I'):sheet(d/'original',[r['id'] for r in rows],p/'contact.jpg')
    return {'count':len(rows),'from':rows[0]['page'],'to':rows[-1]['page'],'input':digest(p/'input.jsonl')}
def relative(src,d):
    return os.path.relpath(src,d) if src.drive==d.drive else str(src)
def init(key,src,focus='',images=None,converted=None,expected=None):
    target=job(key)
    src=Path(src).resolve(strict=True)
    require(src.suffix.lower() in ('.ppt','.pptx'),'需要 .ppt 或 .pptx 文件')
    require(not target.exists(),'已有项目或任务，请勿覆盖 '+key)
    JOBS.mkdir(parents=True,exist_ok=True)
    # A sibling has the same relative paths. Interrupted runs never expose half a job.
    # Inherit the shared workspace's permissions, including on Windows.
    d=JOBS/('.init-'+uuid.uuid4().hex)
    d.mkdir()
    try:
        original=digest(src)
        require(not expected or original==expected,'原件与批次清单不符')
        extra={}
        if src.suffix.lower()=='.ppt':
            extra=dict(legacy=relative(src,d),legacy_sha256=original)
            copy=d/(src.stem+'.pptx')
            if converted:
                shutil.copyfile(converted,copy)
            else:
                require(os.name=='nt','旧 PPT 需要 PowerPoint 或另存为 PPTX 后提供 --converted')
                subprocess.run(['powershell.exe','-NoProfile','-File',str(BASE/'export.ps1'),
                                str(src),str(d),'-ConvertTo',str(copy)],check=True)
            require(digest(src)==original,'转换时原件发生变化')
            src=copy
            original=digest(src)
        else:require(not converted,'仅 .ppt 使用 --converted')
        config=settings()
        extra['fonts']=[config.get('zh','微软雅黑'),config.get('en','Arial')]
        _init(d,key,src,focus,images,extra)
        require(digest(src)==original,'初始化期间原件发生变化')
        d.rename(target)
    finally:
        if d.exists():shutil.rmtree(d)
def _init(d,key,src,focus,images,extra):
    paths,dim,_,recs,_,pages=scan(src)
    res=[round(900*dim[0]/dim[1]),900]
    tm=refs()
    require(paths,'没有找到可处理的幻灯片')
    render(src,d/'original',len(paths),res,images)
    blocks={};batch=[];serial=1;length=0;hits=0
    for idx,r in recs.items():
        pn=r['refs'][0].split('.')[0]
        page=int(pn) if pn.isdigit() else len(paths)
        if batch and (len(batch)>=65 or length+len(r['src'])>6400 or page-batch[0]['page']>=24):
            blocks[f'T{serial:02d}']=packet(d,f'T{serial:02d}',batch)
            batch=[];serial+=1;length=0
        row=dict(id=idx,page=page,**r)
        hint=tm.get(compact(TAG.sub('',r['src'])))
        if hint:row['example']=hint;hits+=1
        batch.append(row);length+=len(r['src'])
    if batch:blocks[f'T{serial:02d}']=packet(d,f'T{serial:02d}',batch)
    for j,a in enumerate(range(1,len(paths)+1,12),1):
        group=[dict(id=n,page=n,**{k:v for k,v in pages[n].items() if k!='items'})
               for n in range(a,min(a+12,len(paths)+1))]
        blocks[f'I{j:02d}']=packet(d,f'I{j:02d}',group)
    save(d/'pages.json',pages)
    save(d/'tune.json',{'overrides':{},'sizes':{},'labels':{}})
    save(d/'manifest.json',dict(source=relative(src,d),**extra,
        sha256=digest(src),count=len(paths),dim=dim,res=res,focus=focus,items=len(recs),examples=hits,
        originals=verify_images(d/'original',len(paths),res),index=fingerprint(recs),tasks=blocks))
    save(d/'README.md',f'# {key} · {src.name}\n\n{len(paths)} 页，原图 {res[0]} × {res[1]}。{focus}\n\n'
         '从[工具说明](../../README.md)领取任务。T 开头做正文，I 开头做图注。只改自己包的 answer.json 和 notes.md。\n\n'
         '| 任务 | 起止页（按首次出现） | 数量 |\n|---|---|---|\n'+''.join(
         f'| [{code}]({code}/input.jsonl) | {v["from"]}–{v["to"]} | {v["count"]} |\n' for code,v in blocks.items()))
    print(key,len(paths),'页',len(recs),'条',hits,'条词表提示',len(blocks),'个包')

def taskpath(arg):
    seg=arg.replace('\\','/').split('/')
    require(len(seg)==2 and re.fullmatch('[TI][0-9]+',seg[1]),'任务格式如 demo/T01')
    d=job(seg[0]);m=manifest(d)
    require(seg[1] in m['tasks'],'找不到任务 '+arg)
    return d/seg[1],m
def owner(p):return (p/'owner.txt').read_text('utf8').strip() if (p/'owner.txt').exists() else ''
def checksum(p):
    return fingerprint(*(digest(p/f) for f in ['input.jsonl','answer.json','notes.md']))
def state(p):
    if (p/'done.json').exists():return '已提交' if read(p/'done.json')['hash']==checksum(p) else '已变更'
    if (p/'owner.txt').exists():return '进行中'
    return '可领取'
def status(key=None):
    if not key and not jobs():print('当前没有项目，用 init 新建任务。')
    for d in ([job(key)] if key else jobs()):
        m=manifest(d);sizes={}
        for letter in 'TI':
            items={k:state(d/k) for k in m['tasks'] if k.startswith(letter)}
            sizes[letter]=str(list(items.values()).count('已提交'))+'/'+str(len(items))
            if key: print(' '.join(k+' '+v+(' '+owner(d/k) if v=='进行中' else '') for k,v in items.items()))
        print(d.name,m['count'],'页 正文',sizes['T'],'图注',sizes['I'],
              ' '.join(k+' '+state(d/k)+' '+owner(d/k) for k in m['tasks'] if state(d/k) in ('进行中','已变更')))
def claim(role,worker,key,code):
    valid(worker)
    require(code and code.startswith(role),'请指定匹配的任务包号')
    p,m=taskpath(valid(key)+'/'+code)
    require(not (p/'done.json').exists(),'已提交，请查看 status')
    try:
        with (p/'owner.txt').open('x',encoding='utf8') as f:f.write(worker)
    except FileExistsError:
        raise ValueError('已被领取，请查看 status，保留其他人的进行中任务') from None
    v=m['tasks'][code]
    print('已领取',key+'/'+code,worker,'\n',p,'\n',m['focus'],'\n',v['from'],'至',v['to'],'页',v['count'],'项',m['res'])
def check_label(row,m,anim):
    require(isinstance(row,list) and len(row) in (8,9),'图注需 8 或 9 项')
    x,y,w,h,t,pt,bg,fg=row[:8]
    require(all(type(n) in (int,float) for n in (x,y,w,h,pt)) and x>=0 and y>=0 and w>0 and h>0 and
            x+w<=m['res'][0] and y+h<=m['res'][1] and 4<=pt<=48,'图注越界或字号不合适')
    require(isinstance(t,str) and t.strip() and not re.search(r'[\x00-\x09\x0b-\x1f]',t),'无效图注正文')
    require(all(isinstance(c,str) and re.fullmatch('[A-Fa-f0-9]{6}',c) for c in ([fg] if bg=='' else [bg,fg])),'颜色需 6 位十六进制')
    if len(row)==9:require(row[8] in anim,'随图 ID 不在 animPic 中')
def image_answer(v,m,anim):
    if isinstance(v,str):
        require(v.startswith(('留：','疑：')) and v[2:].strip(),'无标注时写 留：理由 或 疑：原因')
    else:
        require(isinstance(v,list) and v,'需要图注列表')
        for row in v:check_label(row,m,anim)
def taskdata(p,m,partial=False,answer_path=None):
    meta=m['tasks'][p.name]
    require(digest(p/'input.jsonl')==meta['input'],'任务原文被修改 '+p.name)
    rows={str(r['id']):r for r in map(json.loads,(p/'input.jsonl').read_text('utf8').splitlines())}
    ans=read(answer_path or p/'answer.json')
    require(isinstance(ans,dict),p.name+' 答案须为 JSON 对象')
    require(set(rows)==set(ans),p.name+' 编号缺失或多余 '+str(set(rows)^set(ans))[:180])
    errors=[]
    for idx,r in rows.items():
        v=ans[idx]
        if partial and v=='':continue
        try:
            if p.name.startswith('T'):split_result(r['src'],r['lock'],v)
            else:image_answer(v,m,r['animPic'])
        except ValueError as exc:errors.append(idx+' '+str(exc))
    require(not errors,p.name+f' 有 {len(errors)} 项未通过\n'+'\n'.join(errors[:12]))
    return ans
def operate(action,arg,worker):
    p,m=taskpath(arg)
    if action=='check':
        taskdata(p,m);print(arg,'格式检查通过');return
    valid(worker)
    if action=='reopen':
        require((p/'done.json').exists(),'未提交的包不能重新打开')
        save(p/'owner.txt',worker)
        (p/'done.json').rename(p/('previous-'+uuid.uuid4().hex+'.json'))
        print(arg,'已重开',worker);return
    require(owner(p)==worker and not (p/'done.json').exists(),'领取人不符或已经提交')
    if action=='release':
        (p/'owner.txt').unlink();print(arg,'已释放，保留答案');return
    before=checksum(p)
    taskdata(p,m)
    require(before==checksum(p),'检查时答案被改动，重试')
    save(p/'done.json',dict(worker=worker,hash=before))
    print(arg,'已提交')
