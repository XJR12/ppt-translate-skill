"""Read-only structural comparison for a returned PPTX and its original."""
import argparse, json, posixpath, sys, zipfile
from pathlib import Path
from urllib.parse import unquote
from slides import A, P, R, digest, relpaths, verify, xml

def inventory(path):
    with zipfile.ZipFile(path) as z:
        damaged=z.testzip()
        if damaged: raise ValueError("ZIP 损坏 "+damaged)
        pages,dim=relpaths(z)
        tally=dict(text_shapes=0,pictures=0,native_tables=0,math_objects=0)
        warnings=[]
        names=set(z.namelist())
        for n,part in enumerate(pages,1):
            root=xml(z.read(part))
            for tag,key in [(P+'sp','text_shapes'),(P+'pic','pictures'),(A+'tbl','native_tables'),
                            ('{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath','math_objects')]:
                tally[key]+=sum(1 for _ in root.iter(tag))
            base,leaf=posixpath.split(part)
            relfile=f'{base}/_rels/{leaf}.rels'
            ids=set()
            if relfile in names:
                for rel in xml(z.read(relfile)):
                    rid=rel.get('Id')
                    ids.add(rid)
                    if rel.get('TargetMode')=='External':continue
                    target=unquote(rel.get('Target','').split('#')[0])
                    resolved=posixpath.normpath(posixpath.join(base,target)).lstrip('/')
                    if resolved not in names:
                        warnings.append(f'p{n} {rid} 缺少内部目标 {target}')
            for e in root.iter():
                for key,rid in e.attrib.items():
                    if key in (R+'id',R+'embed',R+'link') and rid not in ids:
                        warnings.append(f'p{n} {e.tag.split("}")[-1]} 关系编号 {rid!r} 不存在')
        return dict(name=path.name,sha256=digest(path),pages=len(pages),dimensions=dim,
                    counts=tally,slide_warnings=warnings)

def compare(original,candidate,expected=None):
    a,b=inventory(original),inventory(candidate)
    added=b['counts']['text_shapes']-a['counts']['text_shapes']
    result=dict(original=a,candidate=b,shape_delta=added,expected_labels=expected,
                new_slide_warnings=sorted(set(b['slide_warnings'])-set(a['slide_warnings'])))
    try:
        verify(original,candidate,expected if expected is not None else added)
        result['strict_comparison']='matched'
    except ValueError as e:
        result['strict_comparison']=str(e)
    return result

if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('source',type=Path)
    p.add_argument('candidate',type=Path)
    p.add_argument('--labels',type=int,help='独立报告中的预期新增框数，未知时省略')
    args=p.parse_args()
    result=compare(args.source,args.candidate,args.labels)
    print(json.dumps(result,ensure_ascii=False,indent=2))
    if result['new_slide_warnings'] or result['strict_comparison']!='matched':
        sys.exit(2)
