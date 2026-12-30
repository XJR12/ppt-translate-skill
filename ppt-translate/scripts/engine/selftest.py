"""Offline workflow test using a synthetic XML fixture, not an Office rendering test."""
from concurrent.futures import ThreadPoolExecutor
from contextlib import redirect_stdout
import io
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
import zipfile

from PIL import Image

import flow
import review
from slides import A, P, R, digest, xml


def fixture(src):
    # Minimal OOXML parts exercise the reader and writer only. No external files.
    ns=f'xmlns:p="{P[1:-1]}" xmlns:a="{A[1:-1]}" xmlns:r="{R[1:-1]}"'
    with zipfile.ZipFile(src,'x') as z:
        z.writestr('ppt/presentation.xml',
                   f'<p:presentation {ns}><p:sldIdLst><p:sldId id="256" r:id="rId3"/>'
                   '</p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>')
        z.writestr('ppt/_rels/presentation.xml.rels',
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId3" Target="slides/slide8.xml"/></Relationships>')
        z.writestr('ppt/slides/slide8.xml',
                   f'<p:sld {ns}><p:cSld><p:spTree><p:sp><p:nvSpPr>'
                   '<p:cNvPr id="2" name="body"/></p:nvSpPr><p:spPr>'
                   '<a:xfrm><a:off x="100" y="200"/><a:ext cx="900000" cy="100000"/></a:xfrm>'
                   '</p:spPr><p:txBody>'
                   '<a:p><a:r><a:t>Overview</a:t></a:r></a:p>'
                   '<a:p><a:r><a:t>Overview</a:t></a:r></a:p>'
                   '<a:p><a:r><a:t>Area in m</a:t></a:r>'
                   '<a:r><a:rPr baseline="30000"/><a:t>2</a:t></a:r></a:p>'
                   '<a:p><a:r><a:t>= length × width</a:t></a:r></a:p>'
                   '<a:p><a:r><a:t>ISO</a:t></a:r></a:p>'
                   '</p:txBody></p:sp></p:spTree></p:cSld></p:sld>')


class TestTool(unittest.TestCase):
    def test_keep_and_equals(self):
        record={'src':'= original value','hints':[],'lock':[],'role':'正文'}
        self.assertEqual(flow.split_result(record['src'],[],'= 2 × 3'),[(1,'= 2 × 3')])
        self.assertIn('数字/单位/符号变化',review.risk(record,'= 2 × 3'))
        self.assertIsNone(flow.split_result(record['src'],[],'保留：原始定义'))
        self.assertIn('整句保留',review.risk(record,'保留：原始定义'))
        self.assertRaises(ValueError,flow.split_result,record['src'],[],'保留：  ')

    def test_workflow(self):
        with tempfile.TemporaryDirectory() as tmp, redirect_stdout(io.StringIO()):
            root=Path(tmp)
            with patch.object(flow,'JOBS',root/'jobs'),patch.object(review,'BASE',root),patch.object(flow,'REFERENCE',root/'reference.tsv'):
                self.workflow(root)

    def workflow(self,root):
        src=root/'示例.pptx'
        fixture(src)
        before=digest(src)
        self.assertEqual(flow.refs(),{})
        flow.save(flow.REFERENCE,'原文\t译文\nOverview\t概览\n')
        raw=root/'raw'
        raw.mkdir()
        Image.new('RGB',(1200,900),'white').save(raw/'1.png')
        flow.init('demo',src,images=raw)
        d=flow.job('demo')
        m=flow.manifest(d)
        self.assertEqual((m['items'],m['examples']),(4,1))
        self.assertRaises(ValueError,flow.init,'demo',src,images=raw)

        # Two workers race for one packet. Exactly one claim succeeds.
        def compete(worker):
            try:flow.claim('T',worker,'demo','T01')
            except ValueError:return None
            return worker
        with ThreadPoolExecutor(2) as pool:
            winners=list(filter(None,pool.map(compete,('a','b'))))
        self.assertEqual(winners,[flow.owner(d/'T01')])
        who=winners[0]
        self.assertRaises(ValueError,flow.operate,'submit','demo/T01',who)
        answers={'T0001':'概览','T0002':'⟦1⟧面积单位 m⟦2⟧3','T0003':'= 长 × 宽','T0004':'保留：机构缩写'}
        flow.save(d/'T01'/'answer.json',answers)
        self.assertRaises(ValueError,flow.operate,'submit','demo/T01',who)
        answers['T0002']='⟦1⟧面积单位 m⟦2⟧2'
        flow.save(d/'T01'/'answer.json',answers)
        flow.operate('submit','demo/T01',who)
        self.assertRaises(ValueError,review.build,'demo')
        flow.claim('I','pic','demo','I01')
        flow.save(d/'I01'/'answer.json',{'1':[[300,200,120,36,'图注',12,'','001122']]})
        flow.operate('submit','demo/I01','pic')
        out=review.build('demo')
        with zipfile.ZipFile(out/'draft.pptx') as z:
            slide=xml(z.read('ppt/slides/slide8.xml'))
            self.assertEqual([r.text for r in slide.iter(A+'t')],['概览','概览','面积单位 m','2','= 长 × 宽','ISO','图注'])
            self.assertEqual({r.get('typeface') for r in slide.iter(A+'ea')},{'微软雅黑'})
            self.assertEqual({r.get('typeface') for r in slide.iter(A+'latin')},{'Arial'})
        rendered=root/'rendered'
        rendered.mkdir()
        Image.new('RGB',(1200,900),'beige').save(rendered/'1.png')
        review.proof('demo',images=rendered)
        self.assertRaises(ValueError,review.publish,'demo')
        proof=flow.read(out/'proof.json')
        flow.save(out/'acceptance.md','仅测试\n通过 '+proof['stamp']+'\n')
        review.publish('demo')
        self.assertEqual(digest(out/'draft.pptx'),digest(root/'output'/'示例（中文版）.pptx'))
        self.assertRaises(FileExistsError,review.publish,'demo')
        Image.new('RGB',(1200,900),'gray').save(out/'proof'/proof['directory']/'1.png')
        self.assertRaises(ValueError,review.publish,'demo')
        flow.save(d/'T01'/'notes.md','修改记录')
        self.assertEqual(flow.state(d/'T01'),'已变更')
        self.assertRaises(ValueError,review.build,'demo')
        self.assertEqual(before,digest(src))


if __name__=='__main__':
    unittest.main(verbosity=2)
