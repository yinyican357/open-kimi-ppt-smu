"""Verify the actual upstream document without downloading it."""
import hashlib
import re
import unittest
from pathlib import Path
import yaml

ROOT = Path(__file__).resolve().parents[1]
ORIGINAL_SHA256 = "73069a31f5ad2baeb2105ad9d864ed495b0f05eae6b36f2ac6f3345fab0747ca"
ENTRY = (ROOT / 'SKILL.md').read_text(encoding='utf-8')
_, FRONT, BODY = ENTRY.split('---\n', 2)


class SkillEntry(unittest.TestCase):
    def test_original_contents(self):
        metadata = [line[2:] for line in FRONT.splitlines()
                    if line.startswith(('# name: ', '# description: '))]
        self.assertEqual(len(metadata), 2)
        stripped = re.sub(r'\n<!-- SMU ([A-Z0-9 ]+) START -->\n.*?\n<!-- SMU \1 END -->\n',
                          '', BODY, flags=re.S)
        restored = '---\n' + '\n'.join(metadata) + '\n---\n' + stripped
        self.assertEqual(hashlib.sha256(restored.encode('utf-8')).hexdigest(), ORIGINAL_SHA256)

    def test_diy_positions(self):
        self.assertEqual(yaml.safe_load(FRONT)['name'], 'open-kimi-ppt-smu')
        sections = re.split(r'^### step\d+\.', BODY, flags=re.M)
        self.assertEqual(len(sections), 7)
        for step, label in ((0,'SETUP'),(1,'INPUT'),(2,'DIY 1'),(3,'TEMPLATE'),
                            (3,'DIY 2'),(3,'DIY 3'),(4,'DIY 4'),(5,'DELIVERY')):
            for end in ('START','END'):
                marker = f'<!-- SMU {label} {end} -->'
                self.assertEqual(BODY.count(marker), 1)
                self.assertIn(marker, sections[step+1])

    def test_local_links(self):
        for path in re.findall(r'\]\(([^)]+)\)', ENTRY):
            if '://' not in path:
                self.assertTrue((ROOT / path).exists(), path)
