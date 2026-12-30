"""Assemble from submitted packets, render for review, publish after sign-off."""
from flow import *

def snapshot(d,m):
    require(all(state(d/k)=='已提交' for k in m['tasks']),'还有未提交或变更的任务，先看 status')
    return fingerprint(digest(d/'manifest.json'),digest(d/'tune.json'),{k:checksum(d/k) for k in m['tasks']})
def risk(r,v):
    src=TAG.sub('',r['src']);plain=TAG.sub('',v)
    flags=[]
    if v.startswith(KEEP_PREFIX):
        if re.search('[a-zA-Z]{4,} [a-zA-Z]{3,}',src):flags.append('整句保留')
    else:
        data=r'[-+−–]?\d+(?:[.,]\d+)*%?|[%℃°Δη±⇌→←≤≥]|(?<![a-zA-Z])(?:[A-Z]{2,}|[mkMG]?(?:W|J|Pa|V|Hz|Wh|A|mol|g|s|m|L))(?![a-zA-Z])'
        if Counter(re.findall(data,src))!=Counter(re.findall(data,plain)):flags.append('数字/单位/符号变化')
        if re.search('[a-zA-Z]{4,} [a-zA-Z]{3,}',plain) or not ZH.search(plain):flags.append('检查英文')
        units=lambda s:sum(1 if ord(c)<128 else 1.85 for c in s)
        if units(plain)>max(10,1.18*units(src)):flags.append('可能过长')
    if r['hints'] or r['lock']:flags.append('上下标/链接/锁定')
    if r['role']=='表格':flags.append('表格')
    return flags

def build(key,partial=False):
    d=job(key);m=manifest(d);src=source(d,m)
    faces=m.get('fonts',DEFAULT_FONTS)
    token=None if partial else snapshot(d,m)
    paths,dim,roots,recs,bindings,pages=scan(src)
    require(fingerprint(recs)==m['index'] and len(paths)==m['count'],'清点结果改变，请核查原件或程序版本')
    answers={};images={};notes=[]
    for k in m['tasks']:
        p=d/k
        if partial and state(p)!='已提交':continue
        a=taskdata(p,m)
        (answers if k.startswith('T') else images).update(a)
        note=(p/'notes.md').read_text('utf-8-sig').strip()
        if note:notes.append('## '+k+'\n\n'+note)
    if not partial:
        require(set(answers)==set(recs) and set(images)==set(map(str,pages)),'覆盖不完整')
    tune=read(d/'tune.json')
    require(set(tune)=={'overrides','sizes','labels'} and all(isinstance(x,dict) for x in tune.values()),'tune 格式错误')
    require((set(tune['sizes'])|set(tune['overrides']))<=set(bindings),'tune 引用了不存在的段落')
    require(set(tune['labels'])<=set(map(str,pages)),'图注页码错误')
    images.update(tune['labels'])
    changed={};label_count=0;risks=[];pairs_out=[];image_notes=[];flags={}
    for ref,(idx,path,groups) in bindings.items():
        r=recs[idx];v=tune['overrides'].get(ref,answers.get(idx))
        if v is None and partial:continue
        require(isinstance(v,str),f'{idx} {ref} 缺少译文')
        try:parts=split_result(r['src'],r['lock'],v)
        except ValueError as exc:raise ValueError(f'{idx} {ref} {exc}') from exc
        size=tune['sizes'].get(ref)
        if size is not None:require(type(size) in (int,float) and 4<=size<=64 and parts is not None,'无效字号或保留项 '+ref)
        if parts is not None:
            replace(groups,parts,r['role'],size,faces)
            changed[path]=roots[path]
        why=risk(r,v)
        if ref in tune['overrides'] or size:why.append('人工调整')
        row=[ref,idx,'、'.join(why),r['src'],v]
        pairs_out.append(row)
        if why:
            risks.append(row)
            flags.setdefault(ref.split('.')[0],set()).update(why)
    for pn,v in images.items():
        n=int(pn);path=paths[n-1];info=pages[n]
        image_answer(v,m,info['animPic'])
        if isinstance(v,str):
            image_notes.append([pn,v])
            if v.startswith('疑：') or not info['items']:flags.setdefault(pn,set()).add('疑点或无普通英文')
        else:
            image_notes.append([pn,dump(v).replace('\n','')])
            add_labels(roots[path],v,dim,m['res'],faces)
            changed[path]=roots[path];label_count+=len(v)
            flags.setdefault(pn,set()).add('图注')
            if info['animPic']:flags[pn].add('动画')
        if info['math'] or info['graphics']:flags.setdefault(pn,set()).add('数学对象/图表')
    out=d/('preview' if partial else 'review')
    out.mkdir(exist_ok=True)
    tmp=out/(uuid.uuid4().hex+'.pptx')
    try:
        write(src,tmp,changed);verify(src,tmp,label_count)
        if not partial:require(token==snapshot(d,m),'构建期间任务改变，请重新运行')
        tmp.replace(out/'draft.pptx')
    finally:tmp.unlink(missing_ok=True)
    def tsv(file,head,rows):
        with (out/file).open('w',encoding='utf-8-sig',newline='') as f:
            w=csv.writer(f,delimiter='\t');w.writerow(head);w.writerows(rows)
    header=['位置','编号','复核项','原文','答案']
    tsv('pairs.tsv',header,pairs_out);tsv('risks.tsv',header,risks)
    tsv('images.tsv',['页','图内翻译或保留理由'],image_notes)
    save(out/'notes.md','\n\n'.join(notes))
    save(out/'pages.md','# '+key+' 复核索引\n\n'+m['focus']+'\n\n'+
         '\n'.join('- '+k+'　'+'、'.join(sorted(v)) for k,v in flags.items())+'\n')
    data=dict(token=token,sha256=digest(out/'draft.pptx'),answers=len(answers),images=len(images),labels=label_count,risks=len(risks))
    save(out/'build.json',data)
    print(out,'\n',data)
    return out
def current(d,m):
    out=d/'review';record=read(out/'build.json')
    source(d,m)
    require(record['token']==snapshot(d,m) and record['sha256']==digest(out/'draft.pptx'),'任务或初稿已变化，重新 build')
    return out,record
def proof(key,images=None):
    d=job(key);m=manifest(d)
    out,record=current(d,m)
    require(verify_images(d/'original',m['count'],m['res'])==m['originals'],'原页预览与初始化记录不符')
    target=out/'proof'/fingerprint(record)
    target.mkdir(parents=True,exist_ok=True)
    # Only mark complete after a successful full export and sheet generation.
    (out/'proof.json').unlink(missing_ok=True)
    render(out/'draft.pptx',target,m['count'],m['res'],images)
    stamp=fingerprint(record,verify_images(target,m['count'],m['res']))
    for a in range(1,m['count']+1,4):
        sheet(d/'original',list(range(a,min(a+4,m['count']+1))),target/f'compare-{a:03d}.jpg',target)
    require(current(d,m)[1]==record,'渲染期间初稿发生变化')
    save(out/'proof.json',dict(stamp=stamp,pages=m['count'],directory=target.name,mode='external' if images else 'PowerPoint'))
    form=out/'acceptance.md'
    if not form.exists():
        save(form,'# '+key+' 验收记录\n\n- 审核人和日期\n- 校样版本\n- 对照检查页段及抽样依据\n- 公式、数据与术语\n- 图注、表格、链接与动画\n- 已修正问题和复查结果\n- 原稿疑点、保留项与未验证项\n- 结论\n')
    print('校样位置',target,'\n通过后在 acceptance.md 独立一行写入 通过 '+stamp)
def publish(key,output=None):
    d=job(key);m=manifest(d)
    out,record=current(d,m)
    evidence=read(out/'proof.json');directory=fingerprint(record)
    require(evidence.get('directory')==directory and evidence.get('pages')==m['count'],'校样过期')
    require(verify_images(d/'original',m['count'],m['res'])==m['originals'],'原页预览与初始化记录不符')
    stamp=fingerprint(record,verify_images(out/'proof'/directory,m['count'],m['res']))
    require(evidence.get('stamp')==stamp,'校样已改变，请重新 proof')
    note=(out/'acceptance.md').read_text('utf-8-sig')
    require('通过 '+stamp in note.splitlines(),'缺少对应校样的人工验收记录')
    src=source(d,m)
    verify(src,out/'draft.pptx',record['labels'])
    output=output or settings().get('output')
    folder=Path(output).resolve() if output else BASE/'output'
    folder.mkdir(exist_ok=True,parents=True)
    path=folder/(src.stem+'（中文版）.pptx')
    with (out/'draft.pptx').open('rb') as f,path.open('xb') as dst:shutil.copyfileobj(f,dst)
    require(digest(path)==record['sha256'],'复制不完整')
    print('已发布',path)
