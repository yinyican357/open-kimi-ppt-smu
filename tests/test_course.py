"""Exercise the native exporter with all supported page types."""
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
from smu_layouts import CFG, read, save, specs
from smu_check import audit, preflight
from export_pptx import export


class CourseTests(unittest.TestCase):
    def test_sample(self):
        cfg = read(CFG)
        plan = specs(ROOT / 'examples/example.yaml', cfg)
        self.assertEqual(len(audit(ROOT / 'examples/example.pptx', plan, cfg)), 63)

    def test_layouts(self):
        with tempfile.TemporaryDirectory() as folder:
            outline = Path(folder) / 'demo.yaml'
            image = str(ROOT / 'assets/smu/default/cover.png')
            items = [['变量', '说明']]
            save(outline, [
                dict(title='封面', type='cover'),
                dict(title='要点', layout='points', items=items),
                dict(title='比较', layout='compare', columns=['分类','内容'], rows=items),
                dict(title='原理', layout='formula', formula='L = W × i / N', items=items),
                dict(title='分块', layout='blocks', image=image, items=items),
                dict(title='结果', layout='results', image=image, crop=[.1,0,.1,0], items=items),
                dict(title='图集', layout='gallery', images=[
                    dict(image=image, caption='图一'), dict(image=image, caption='图二')]),
                dict(title='展示', layout='feature', image=image, summary='成果'),
                dict(title='结束', type='final')])
            cfg = read(CFG)
            plan = specs(outline, cfg)
            preflight(plan, cfg)
            dest = Path(folder) / 'demo.pptx'
            export(plan, dest)
            self.assertTrue(audit(dest, plan, cfg))
