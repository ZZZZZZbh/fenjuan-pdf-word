"""排版校准与 PDF 拆分回归测试。只在临时目录生成样本。"""
import unittest
import tempfile
from pathlib import Path
import pymupdf as fitz
from engine import Session,plan,filehash,WordReview,render_distance,vertical_shift
class Checks(unittest.TestCase):
    def test_accept_only_improvements(self):
        def result(delta,txt='A/B',different=()):
            return WordReview(Path('out.docx'),len(delta),list(different),delta,txt,0.,0.)
        prev=result([300,0])
        self.assertTrue(result([0,0]).improves(prev,2,'A/B'))
        self.assertFalse(result([0,1]).improves(prev,2,'A/B'))
        self.assertFalse(result([0,0],'AB').improves(prev,2,'A/B'))
        self.assertFalse(result([0,0],'A/B',[1]).improves(prev,2,'A/B'))
        self.assertFalse(result([0,0,0]).improves(prev,2,'A/B'))
        self.assertTrue(result([0,0]).improves(result([1,0],'A//B'),2,'A/B'))
    def test_displacement(self):
        with fitz.open() as doc:
            for shift in (0,24,0):
                page=doc.new_page()
                page.insert_text((72,35),'Fixed header')
                for y in (85,105,135):
                    page.insert_text((72,y+shift),f'Row {y}')
            self.assertAlmostEqual(vertical_shift(doc[0],doc[1]),24,places=2)
            self.assertEqual(vertical_shift(doc[0],doc[2]),0.)
            self.assertGreater(render_distance(doc[0],doc[1]),0)
            self.assertEqual(render_distance(doc[0],doc[2]),0)
    def test_plan(self):
        def pieces(mode,raw):
            return [(x.a,x.b) for x in plan(mode,raw,10,[(1,'甲',2),(2,'乙',2),(1,'丙',5)])]
        self.assertEqual(pieces('ranges','1-3，5、8-末页'),[(1,3),(5,5),(8,10)])
        self.assertEqual(pieces('step','4'),[(1,4),(5,8),(9,10)])
        self.assertEqual(pieces('outline','2'),[(1,1),(2,4),(5,10)])
        self.assertEqual(len(pieces('each','')),10)
        for invalid in ['0','-1','7-5','10-11','1.2','', '2,','3-','3至','1,,,4']:
            with self.assertRaises(ValueError):pieces('ranges',invalid)
    def test_split(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp)
            source=root/'图文样本 01.pdf'
            with fitz.open() as d:
                for j in range(5):
                    p=d.new_page()
                    p.insert_text((50,70),f'Page {j+1}')
                    p.draw_circle((60,120),17,fill=(.1,.5,.3))
                    p.add_text_annot((55,165),'check')
                d[1].insert_link({'kind':1,'from':fitz.Rect(25,30,95,75),'page':2,'to':fitz.Point(56,75)})
                d[2].insert_link({'kind':2,'from':fitz.Rect(20,30,90,110),'uri':'https://example.com/'})
                d.set_toc([[1,'第一',1],[2,'进入',2],[2,'跳转',3],[1,'最后',5]])
                d.xref_set_key(d.pdf_catalog(),'Names',f'<</Dests <</Names [(foo) [{d[2].xref} 0 R /XYZ 56 767 0]]>>>>')
                for ref in [d[1].get_links()[0],d.get_toc(False)[2][3]]:
                    d.xref_set_key(ref['xref'],'A','<</S/GoTo/D(foo)>>')
                d.save(source)
            old=filehash(source)
            with Session(source) as s:
                items=plan('ranges','2-3,2,5',s.n,s.toc)
                folder,count,issues=s.split(items,root)
                again,_,_=s.split(items,root)
                self.assertNotEqual(folder,again)
                self.assertEqual((count,issues),(3,0))
                files=sorted(Path(folder).glob('*.pdf'))
                with fitz.open(files[0]) as d:
                    self.assertEqual(d.get_toc(),[[1,'进入',1],[1,'跳转',2]])
                    self.assertEqual(d[0].get_links()[0]['page'],1)
                    self.assertEqual(d[0].get_links()[0]['to'],fitz.Point(56,75))
                    self.assertEqual(d[1].get_links()[0]['uri'],'https://example.com/')
                with fitz.open(files[1]) as d:self.assertFalse(d[0].get_links())
            self.assertEqual(filehash(source),old)
if __name__=='__main__':unittest.main()

