from review import *
def main():
    p=argparse.ArgumentParser(description='离线 PPTX 原位翻译')
    sub=p.add_subparsers(dest='action',required=True)
    s=sub.add_parser('init');s.add_argument('deck');s.add_argument('file');s.add_argument('--focus',default='')
    s.add_argument('--images',help='外部导出的原件逐页 PNG 文件夹')
    s=sub.add_parser('status');s.add_argument('deck',nargs='?')
    s=sub.add_parser('claim');s.add_argument('kind',choices=['T','I']);s.add_argument('worker')
    s.add_argument('deck',nargs='?');s.add_argument('code',nargs='?')
    for k in ('check','submit','release','reopen'):
        s=sub.add_parser(k);s.add_argument('task')
        if k!='check':s.add_argument('worker')
    for k in ('build','preview','proof','publish'):
        s=sub.add_parser(k);s.add_argument('deck')
        if k=='proof':s.add_argument('--images',help='外部导出的当前工作稿逐页 PNG 文件夹')
        if k=='publish':s.add_argument('--output',help='发布目录，默认写入工具下的 output')
    a=p.parse_args()
    if a.action=='init':init(a.deck,a.file,a.focus,a.images)
    elif a.action=='claim':claim(a.kind,a.worker,a.deck,a.code)
    elif a.action=='status':status(a.deck)
    elif a.action in ('build','preview'):build(a.deck,a.action=='preview')
    elif a.action=='proof':proof(a.deck,a.images)
    elif a.action=='publish':publish(a.deck,a.output)
    else:operate(a.action,a.task,getattr(a,'worker',None))
if __name__=='__main__':
    try:main()
    except (ValueError,OSError,subprocess.CalledProcessError,zipfile.BadZipFile) as exc:
        print('未通过',exc,file=sys.stderr);sys.exit(1)
