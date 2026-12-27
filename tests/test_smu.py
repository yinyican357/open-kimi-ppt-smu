import sys, unittest, tempfile, subprocess, os
from pathlib import Path
from copy import deepcopy
from pptx import Presentation
from pptx.util import Pt
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from smu_layouts import BASE,CFG,read,save,specs,choose,BAR,FOOTER
from smu_check import preflight,audit
from update_progress import refresh

class LayoutCases(unittest.TestCase):
    def test_smu_defaults_and_examples(self):
        cfg=read(CFG)
        lines=(BASE/'SKILL.md').read_text(encoding='utf8').splitlines()
        self.assertIn('name: open-kimi-ppt-smu',lines[:4])
        for key,pt in dict(title=24,sub=18,body=16,dark=16,header=18,cell=16,key=16,caption=16,footer=12).items():
            self.assertEqual(cfg['styles'][key]['fontSize'],pt)
        with tempfile.TemporaryDirectory() as d:
            src=Path(d)/'demo.yaml'
            doc=(BASE/'reference/smu.md').read_text(encoding='utf8')
            src.write_text(doc.split('~~~yaml')[1].split('~~~')[0],encoding='utf8')
            plan=specs(src,cfg)
            self.assertEqual([p[2] for p in plan],['cover','formula','compare'])
            preflight(plan,cfg)
            save(src,[dict(title='分块讲解',layout='blocks',items=[['标题','正文']]*6,caption='图注'),
                      dict(title='四组说明',layout='formula',formula='x',items=[['标题','正文'*18]]*4),
                      dict(title='表格',layout='compare',columns=['列名','内容'],rows=[['测试','数据']]*8,caption='表注')])
            preflight(specs(src,cfg),cfg)

    def test_explicit_layout(self):
        items=[['标题','内容']]*4
        cases=[('formula',dict(layout='formula',formula='x + y')),
               ('compare',dict(layout='compare',columns=['名称','值'])),
               ('points',dict(layout='points',items=items)),
               ('blocks',dict(layout='blocks',items=items)),
               ('results',dict(layout='results',image='data.png')),
               ('gallery',dict(layout='gallery',images=[])),
               ('feature',dict(layout='feature',image='results.jpg',summary='测试')),
               ('cover',dict(type='cover',title='封面')),
               ('final',dict(type='final',title='结束页'))]
        for expected,p in cases:self.assertEqual(choose(p),expected)
        self.assertEqual(choose(dict(layout='多项操作规范',items=items)),'points')
        # Without an explicit layout, no content-based inference is performed.
        self.assertEqual(choose(dict(title='研究思路',items=items)),'points')
        self.assertEqual(choose(dict(title='实验结果',image='data.png',items=items)),'points')

    def test_points_and_styles(self):
        cfg=read(CFG)
        with tempfile.TemporaryDirectory() as d:
            path=Path(d)/'points.yaml'
            for n in [1,2,3,4,5,6,7]:
                items=[[f'内容{i}','正文'] for i in range(n)]
                save(path,[dict(title='规范',items=items)])
                plan=specs(path,cfg)
                preflight(plan,cfg)
                self.assertEqual(len(plan),1)
                self.assertEqual([e['content']['text'] for page,_,_ in plan for e in page['elements'] if e['elementId'].startswith('key')],[a for a,b in items])
            save(path,[dict(title='规范',items=[[f'内容{i}','正文'] for i in range(8)])])
            with self.assertRaises(ValueError):specs(path,cfg)
            cfg['progress']['runner']=False
            save(path,[dict(title='说明',layout='formula',formula='x',items=items[:4])])
            plan=specs(path,cfg)
            preflight(plan,cfg)
            e={x['elementId']:x for x in plan[0][0]['elements']}
            self.assertNotIn('smu-runner',e)
            for name,role in [('equation','body'),('key4','sub')]:
                for k,v in cfg['styles'][role].items():self.assertEqual(e[name]['content'][k],v)

    def test_blocks_layout(self):
        cfg=read(CFG)
        with tempfile.TemporaryDirectory() as d:
            path=Path(d)/'blocks.yaml'
            items=[['改进目的','将学校模板直接集成到 Skill 中，制作学校汇报时可直接调用，无需重复说明。'],
                   ['具体改进内容','固定校徽、校名及校训，保留学校原有主题配色，按页面类型选择背景。'],
                   ['实现方法','新增 assets/smu/agent/ 目录，由 smu_layouts.py 按页面类型加载背景图。'],
                   ['改进效果','无需每次重新上传模板，标题与正文等新增文字可以独立编辑。']]
            save(path,[dict(title='分块讲解',layout='blocks',items=items,caption='说明文字。')])
            plan=specs(path,cfg)
            preflight(plan,cfg)
            els=plan[0][0]['elements']
            self.assertFalse(any(e['elementType']=='table' for e in els))
            self.assertFalse(any(e['elementType']=='shape' and e['elementId'] not in ('smu-track','smu-progress') for e in els))
            self.assertIn('block-caption',[e['elementId'] for e in els])
            self.assertEqual([e['content']['text'] for e in els if e['elementId'].startswith('block-key')],[a for a,b in items])
            import shutil
            shutil.copyfile(BASE/'assets/smu/agent/content.png',Path(d)/'visual.png')
            save(path,[dict(title='左图右文',layout='blocks',image='visual.png',items=items[:3])])
            plan=specs(path,cfg)
            preflight(plan,cfg)
            self.assertIn('visual',[e['elementId'] for e in plan[0][0]['elements']])

    def test_bounds_and_overflow(self):
        with tempfile.TemporaryDirectory() as d:
            f=Path(d)/'a.yaml'
            save(f,[{'title':'说明','items':[['标题','正文']]}])
            cfg=read(CFG)
            plan=specs(f,cfg)
            preflight(plan,cfg)
            for attr,val in [('x',945),('overlap',True),('bar',5),('text','很长的文字'*200)]:
                p=deepcopy(plan)
                e=p[0][0]['elements']
                if attr=='x':e[0]['bounds'][0]=val
                if attr=='overlap':e[4]['bounds']=e[3]['bounds']
                if attr=='bar':e[-1]['bounds'][2]=val
                if attr=='text':e[0]['content']['text']=val
                with self.assertRaises(ValueError):preflight(p,cfg)

class OutputCases(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp=tempfile.TemporaryDirectory()
        cls.root=Path(cls.tmp.name)
        cls.src=cls.root/'outline.yaml'
        save(cls.src,[dict(type='cover',title='说明'),dict(title='比较',layout='compare',columns=['分类','原理'],rows=[['A','中文 2026']]),
                      dict(title='公式',layout='formula',formula='y = x',items=[['变量','x 和 y']]),dict(type='final',title='谢谢')])
        cls.file=cls.root/'project/deck.pptx'
        cls.cfg=read(CFG)
        cls.plan=specs(cls.src,cls.cfg)
        subprocess.run([sys.executable,str(BASE/'scripts/smu.py'),'build',str(cls.src),str(cls.file.parent)],
                       check=True,env=dict(os.environ,PYTHONUTF8='1',PYTHONDONTWRITEBYTECODE='1'))
    @classmethod
    def tearDownClass(cls):cls.tmp.cleanup()

    def test_corruption(self):
        audit(self.file,self.plan,self.cfg)
        for attr in ('font','bar','position','table'):
            p=Presentation(self.file)
            s=p.slides[1]
            bar=next(sh for sh in s.shapes if sh.name==BAR)
            if attr=='font':s.shapes[0].text_frame.paragraphs[0].runs[0].font.size=Pt(36)
            if attr=='bar':bar.width+=Pt(20)
            if attr=='position':bar.left=Pt(12)
            if attr=='table':next(sh.table for sh in s.shapes if sh.has_table).cell(1,1).text='被替换'
            bad=self.root/(attr+'.pptx')
            p.save(bad)
            with self.assertRaises(ValueError):audit(bad,self.plan,self.cfg)

    def test_size_floor(self):
        for role in ['body','cell','key','caption']:
            cfg=deepcopy(self.cfg)
            cfg['styles'][role]['fontSize']=12
            with self.assertRaisesRegex(ValueError,'至少 16 磅'):
                preflight(specs(self.src,cfg),cfg)

    def test_small_cell_rejected(self):
        p=Presentation(self.file)
        cell=next(sh.table for sh in p.slides[1].shapes if sh.has_table).cell(1,1)
        cell.text_frame.paragraphs[0].runs[0].font.size=Pt(12)
        bad=self.root/'tiny.pptx'
        p.save(bad)
        with self.assertRaisesRegex(ValueError,'第 2 页 comparison-2-2 .*实际 12 磅，应为 16 磅'):
            audit(bad,self.plan,self.cfg)

    def test_edit_order(self):
        for change in ('insert','delete','reorder'):
            p=Presentation(self.file)
            ids=p.slides._sldIdLst
            if change=='insert':
                p.slides.add_slide(p.slide_layouts[0])
                ids.insert(2,ids[-1])
            if change=='delete':
                p.part.drop_rel(ids[1].rId)
                ids.remove(ids[1])
            if change=='reorder':ids.insert(1,ids[2])
            src=self.root/f'changed-{change}.pptx'
            dest=self.root/f'fixed-{change}.pptx'
            p.save(src)
            orig=src.read_bytes()
            refresh(src,dest)
            self.assertEqual(orig,src.read_bytes())
            with self.assertRaises(ValueError):refresh(src,dest)
            result=Presentation(dest)
            slides=result.slides
            for idx,slide in enumerate(slides,1):
                byname={s.name:s for s in slide.shapes}
                if idx==1:
                    self.assertNotIn(BAR,byname)
                    continue
                pic=byname['smu-runner']
                self.assertEqual(pic.image.blob,(BASE/'assets/smu/runner.gif').read_bytes())
                self.assertAlmostEqual(pic.left,min(byname[BAR].width-pic.width/2,result.slide_width-pic.width),delta=1)
                self.assertAlmostEqual(byname[BAR].width,result.slide_width*idx/len(slides),delta=1)
                if idx<len(slides):self.assertEqual(byname[FOOTER].text,f'{idx:02} / {len(slides):02}')

if __name__=='__main__':unittest.main()

