"""PowerPoint 原位文本与图注。只编辑明确选中的部件。"""
import copy, hashlib, json, posixpath, re, zipfile
from collections import Counter
from pathlib import Path
from lxml import etree as E

P='{http://schemas.openxmlformats.org/presentationml/2006/main}'
A='{http://schemas.openxmlformats.org/drawingml/2006/main}'
R='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
TAG=re.compile(r'⟦(\d+)⟧')
ZH=re.compile('[一-鿿]')
def require(ok,msg):
    if not ok: raise ValueError(msg)
def digest(path):
    with open(path,'rb') as f: return hashlib.file_digest(f,'sha256').hexdigest()
def xml(data):
    return E.fromstring(data,E.XMLParser(resolve_entities=False,no_network=True))
def relpaths(z):
    pr=xml(z.read('ppt/presentation.xml'))
    rel={v.get('Id'):posixpath.normpath(posixpath.join('ppt',v.get('Target'))).lstrip('/')
         for v in xml(z.read('ppt/_rels/presentation.xml.rels'))}
    return [rel[s.get(R+'id')] for s in pr.find(P+'sldIdLst')],tuple(int(pr.find(P+'sldSz').get(a)) for a in ('cx','cy'))
def compact(t): return ' '.join(t.split())
def signature(r):
    pr=r.find(A+'rPr')
    if pr is None:return ((),())
    # Keep colors, hyperlinks, emphasis, size and scripts. Ignore spelling/proofing noise.
    return (tuple(sorted((k,v) for k,v in pr.items() if k not in ('lang','altLang','dirty','smtClean','err','smtId'))),
            tuple((e.tag,tuple(sorted(e.items())),tuple((x.tag,tuple(sorted(x.items()))) for x in e.iterdescendants()))
                  for e in pr if e.tag not in (A+'ea',A+'cs',A+'extLst')))
def symbol(run):
    t=run.findtext(A+'t','')
    return bool(re.search('[\ue000-\uf8ff]',t) or any(
        re.match('symbol|wingdings|webdings|mt extra|cambria math',f.get('typeface',''),re.I)
        for f in run.findall('./'+A+'rPr/'+A+'latin')))
def chunks(para):
    # Fields, equations and manual line breaks stay at their original boundary.
    group=[]
    for r in list(para)+[None]:
        if r is not None and r.tag==A+'r' and r.find(A+'t') is not None:
            if not group or signature(group[-1][0])!=signature(r) or symbol(group[-1][0])!=symbol(r):
                group.append([])
            group[-1].append(r)
        elif group:
            if any(run.findtext(A+'t','') for g in group for run in g):yield group
            group=[]
def get_text(g):return ''.join(x.findtext(A+'t','') for x in g)
def tokens(groups):
    texts=[get_text(g) for g in groups]
    locks=[]; hints=[]
    for i,g in enumerate(groups,1):
        pr=g[0].find(A+'rPr')
        base=int(pr.get('baseline','0').rstrip('%')) if pr is not None else 0
        mixed=bool(re.search('[\ue000-\uf8ff]',texts[i-1]) and re.search('[a-zA-Z]{2,}',texts[i-1]))
        if base or (symbol(g[0]) and not mixed) or not texts[i-1].strip():locks.append(i)
        if mixed:hints.append(str(i)+'保留特殊符号')
        if base:hints.append(str(i)+('上标' if base>0 else '下标'))
        if pr is not None and pr.find(A+'hlinkClick') is not None:hints.append(str(i)+'链接')
    marked=''.join(('⟦%d⟧'%(j+1) if len(texts)>1 else '')+t for j,t in enumerate(texts))
    return marked,locks,hints
KEEP_PREFIX='保留：'
def split_result(src,locks,result):
    require(isinstance(result,str) and result.strip() and not re.search(r'[\x00-\x08\x0a-\x1f]',result),'缺译文或含换行')
    if result.startswith(KEEP_PREFIX):
        require(result[len(KEEP_PREFIX):].strip() and not TAG.search(result),'保留时填写具体原因，不附样式标记')
        return None
    require(result.strip()!=src.strip(),'原样保留时请填写 保留：具体原因')
    def parts(t):
        a=TAG.split(t)
        if len(a)==1:return [(1,t)]
        require(not a[0],'首标记之前有文字')
        return [(int(i),v) for i,v in zip(a[1::2],a[2::2])]
    old=dict(parts(src)); new=parts(result)
    require(sorted(TAG.findall(src))==sorted(TAG.findall(result)),'样式标记缺失或重复')
    require(sorted(i for i,_ in new)==sorted(old),'标记不符')
    for i,v in new:
        require(re.findall('[\ue000-\uf8ff]',v)==re.findall('[\ue000-\uf8ff]',old[i]),'特殊符号变化')
        if v=='∅':
            require(old[i].strip().lower() in ('st','nd','rd','th') and i in locks and i>1
                    and re.search(r'\d$',old[i-1].rstrip()),'仅允许省去英语序数词尾')
        elif i in locks:require(v==old[i],f'锁定片段 {i} 被修改')
        elif old[i].strip():require(v.strip(),f'样式片段 {i} 不能为空')
    return new
DEFAULT_FONTS=('微软雅黑','Arial')
def fonts(pr,faces):
    zh,en=faces
    for tag,font,before in [('latin',en,('ea','cs','sym','hlinkClick','hlinkMouseOver','rtl','extLst')),
                            ('ea',zh,('cs','sym','hlinkClick','hlinkMouseOver','rtl','extLst'))]:
        child=pr.find(A+tag)
        if child is None:
            child=E.Element(A+tag)
            pr.insert(next((i for i,e in enumerate(pr) if e.tag in {A+a for a in before}),len(pr)),child)
        child.attrib.clear();child.set('typeface',font)
def replace(groups,parts,kind,size=None,faces=DEFAULT_FONTS):
    if parts is None:return
    parent=groups[0][0].getparent()
    pos=parent.index(groups[0][0])
    for g in groups:
        for r in g:parent.remove(r)
    for i,t in parts:
        r=copy.deepcopy(groups[i-1][0])
        r.find(A+'t').text='' if t=='∅' else t
        pr=r.find(A+'rPr')
        if pr is None:pr=E.Element(A+'rPr');r.insert(0,pr)
        if not symbol(r) or (ZH.search(t) and pr.find(A+'sym') is not None):
            fonts(pr,faces)
            pr.set('lang','zh-CN' if ZH.search(t) else 'en-US')
        if size is not None:pr.set('sz',str(round(size*100)))
        elif 'sz' in pr.attrib:
            pt=int(pr.get('sz'))/100
            cap={'标题':29,'正文':22,'表格':18,'模板':16}[kind]
            if pt>=16:pr.set('sz',str(round(min(pt*.94,cap)*2)*50))
        parent.insert(pos,r);pos+=1

def scan(src):
    roots={};records={};index={};bindings={};pages={}
    with zipfile.ZipFile(src) as z:
        paths,dimensions=relpaths(z)
        extra=sorted(p for p in z.namelist() if re.fullmatch('ppt/(slideMasters/slideMaster|slideLayouts/slideLayout)[0-9]+.xml',p))
        for n,path in enumerate(paths+extra,1):
            template=n>len(paths)
            root=roots[path]=xml(z.read(path))
            if not template:
                tree=root.find('.//'+P+'spTree')
                animated={e.get('spid') for e in root.findall('.//'+P+'spTgt')}
                pics=[];boxes={}
                for pic in tree.findall(P+'pic'):
                    pid=pic.find('./'+P+'nvPicPr/'+P+'cNvPr').get('id')
                    if pid in animated:
                        xf=pic.find('./'+P+'spPr/'+A+'xfrm')
                        if xf is None or xf.find(A+'off') is None or xf.find(A+'ext') is None:continue
                        pics.append(int(pid))
                        boxes[pid]=[round(int(xf.find(A+tag).get(attr))*900/dimensions[1])
                                    for tag,attr in [('off','x'),('off','y'),('ext','cx'),('ext','cy')]]
                pages[n]={'title':'','pic':len(root.findall('.//'+P+'pic')),
                          'graphics':len(root.findall('.//'+P+'graphicFrame')),
                          'math':len(root.findall('.//{*}oMath')),'animPic':pics,'animBox':boxes,'items':[]}
            for j,para in enumerate(root.iter(A+'p'),1):
                owner=para.getparent().getparent()
                ph=owner.find('./'+P+'nvSpPr/'+P+'nvPr/'+P+'ph')
                role=ph.get('type','') if ph is not None else ''
                if template and ph is not None and role not in ('ftr','hdr'):continue
                kind='模板' if template else '表格' if owner.tag==A+'tc' else '标题' if role in ('title','ctrTitle') else '正文'
                raw=compact(''.join(t.text or '' for t in para.iter(A+'t')))
                if not template and raw and (not pages[n]['title'] or kind=='标题'):pages[n]['title']=raw[:90]
                for k,g in enumerate(chunks(para),1):
                    text=compact(''.join(get_text(b) for b in g))
                    if not re.search(r'[a-zA-Z]{2}',text) or re.fullmatch(r'(?:https?://|www\.)\S+|[\w.+-]+@[\w.-]+',text):continue
                    marked,locks,hints=tokens(g)
                    if len(locks)==len(g):continue
                    if len(g)==1:marked=marked.strip()
                    key=(kind,marked,tuple(locks),tuple(hints))
                    idx=index.setdefault(key,'T%04d'%(len(index)+1))
                    ref=('M'+str(n-len(paths)) if template else str(n))+f'.{j}.{k}'
                    rec=records.setdefault(idx,dict(role=kind,src=marked,lock=locks,hints=hints,refs=[]))
                    rec['refs'].append(ref)
                    bindings[ref]=(idx,path,g)
                    if not template:pages[n]['items'].append(idx)
    return paths,dimensions,roots,records,bindings,pages

def label_shape(i,row,dim,res,faces):
    x,y,w,h,t,pt,bg,fg=row[:8]
    s=E.Element(P+'sp')
    nv=E.SubElement(s,P+'nvSpPr')
    E.SubElement(nv,P+'cNvPr',id=str(i),name='译注 '+t[:32])
    E.SubElement(nv,P+'cNvSpPr',txBox='1');E.SubElement(nv,P+'nvPr')
    pr=E.SubElement(s,P+'spPr');xf=E.SubElement(pr,A+'xfrm')
    def unit(v,a):return str(round(v*dim[a]/res[a]))
    E.SubElement(xf,A+'off',x=unit(x,0),y=unit(y,1))
    E.SubElement(xf,A+'ext',cx=unit(w,0),cy=unit(h,1))
    E.SubElement(E.SubElement(pr,A+'prstGeom',prst='rect'),A+'avLst')
    if bg:E.SubElement(E.SubElement(pr,A+'solidFill'),A+'srgbClr',val=bg)
    else:E.SubElement(pr,A+'noFill')
    E.SubElement(E.SubElement(pr,A+'ln'),A+'noFill')
    tx=E.SubElement(s,P+'txBody')
    body=E.SubElement(tx,A+'bodyPr',wrap='none',lIns='0',rIns='0',tIns='0',bIns='0',anchor='ctr')
    E.SubElement(body,A+'noAutofit');E.SubElement(tx,A+'lstStyle')
    for line in t.split('\n'):
        p=E.SubElement(tx,A+'p');E.SubElement(p,A+'pPr',algn='ctr')
        r=E.SubElement(p,A+'r');rp=E.SubElement(r,A+'rPr',lang='zh-CN',sz=str(round(pt*100)))
        E.SubElement(E.SubElement(rp,A+'solidFill'),A+'srgbClr',val=fg)
        fonts(rp,faces);E.SubElement(r,A+'t').text=line
    return s
def add_labels(root,rows,dim,res,faces=DEFAULT_FONTS):
    tree=root.find('.//'+P+'spTree')
    last=max(int(e.get('id')) for e in root.iter(P+'cNvPr'))
    groups={}
    for row in rows:
        dest=tree
        if len(row)==9:
            pid=str(row[8])
            if pid not in groups:
                pic=next(pic for pic in tree.findall(P+'pic') if pic.find('./'+P+'nvPicPr/'+P+'cNvPr').get('id')==pid)
                pos=tree.index(pic);tree.remove(pic);last+=1
                pic.find('./'+P+'nvPicPr/'+P+'cNvPr').set('id',str(last))
                group=groups[pid]=E.Element(P+'grpSp')
                nv=E.SubElement(group,P+'nvGrpSpPr')
                E.SubElement(nv,P+'cNvPr',id=pid,name='随图译注 '+pid)
                E.SubElement(nv,P+'cNvGrpSpPr');E.SubElement(nv,P+'nvPr')
                xf=E.SubElement(E.SubElement(group,P+'grpSpPr'),A+'xfrm')
                # Identity mapping in slide coordinates; bound to the actual picture.
                old=pic.find('./'+P+'spPr/'+A+'xfrm')
                for a,b in [('off','off'),('ext','ext'),('chOff','off'),('chExt','ext')]:
                    E.SubElement(xf,A+a,**dict(old.find(A+b).attrib))
                group.append(pic);tree.insert(pos,group)
            dest=groups[pid]
        last+=1
        shape=label_shape(last,row,dim,res,faces)
        end=dest.find(P+'extLst')
        if end is None:dest.append(shape)
        else:dest.insert(dest.index(end),shape)

def write(src,out,changed):
    with zipfile.ZipFile(src) as z,zipfile.ZipFile(out,'x',compression=zipfile.ZIP_DEFLATED,compresslevel=2) as w:
        for p in z.namelist():
            w.writestr(p,E.tostring(changed[p],encoding='UTF-8',xml_declaration=True,standalone=True) if p in changed else z.read(p))
def verify(src,out,nlabels):
    with zipfile.ZipFile(src) as z,zipfile.ZipFile(out) as w:
        require(w.testzip() is None and z.namelist()==w.namelist() and relpaths(z)==relpaths(w),'包结构或页序变化')
        added=0
        for p in z.namelist():
            a,b=z.read(p),w.read(p)
            if a==b:continue
            require(re.fullmatch('ppt/(slides/slide|slideMasters/slideMaster|slideLayouts/slideLayout)[0-9]+.xml',p),p+' 非目标部件变化')
            a,b=xml(a),xml(b)
            def values(root):
                return [(e.tag,sorted(e.items()),e.text) for e in root.iter()]
            for tag in [P+'timing',P+'transition',A+'fld',A+'tblGrid','{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath']:
                require(list(map(values,a.iter(tag)))==list(map(values,b.iter(tag))),p+' '+tag+' 变化')
            for tag in [P+'pic',A+'tbl',A+'tc',P+'oleObj']:
                require(len(list(a.iter(tag)))==len(list(b.iter(tag))),p+' 丢失对象')
            for tag in [A+'hlinkClick',A+'hlinkMouseOver']:
                links=lambda r:{tuple(sorted(el.items())) for el in r.iter(tag)}
                require(links(a)==links(b),p+' 链接变化')
            def coords(r):
                return [values(e) for q in [A+'xfrm',P+'xfrm'] for e in r.iter(q)]
            remaining=Counter(map(str,coords(a)))-Counter(map(str,coords(b)))
            require(not remaining,p+' 坐标变化')
            ids=lambda r:Counter(e.get('id') for e in r.iter(P+'cNvPr'))
            before,after=ids(a),ids(b)
            require(not before-after and all(v==1 and i not in before for i,v in (after-before).items()),p+' ID 异常')
            added+=len(list(b.iter(P+'sp')))-len(list(a.iter(P+'sp')))
        require(added==nlabels,'图注数不符')
