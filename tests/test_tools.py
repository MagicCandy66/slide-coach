"""Offline smoke tests with a synthetic PPTX-shaped XML fixture. No private data."""
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile

TOOLS = Path(sys.argv[1]).resolve() if len(sys.argv)>1 else Path(__file__).resolve().parents[1]/'skills'/'slide-coach'
if len(sys.argv)>1:
    sys.argv.pop(1)


class Check(unittest.TestCase):
    def setUp(self):
        d = tempfile.TemporaryDirectory()
        self.addCleanup(d.cleanup)
        self.file = Path(d.name) / "deck.pptx"
        self.rules = Path(d.name) / "rules.json"
        with ZipFile(self.file, "w") as z:
            z.writestr("ppt/presentation.xml", '<doc xmlns:r="rel"><sldIdLst><sldId r:id="b"/><sldId r:id="a"/></sldIdLst></doc>')
            z.writestr("ppt/_rels/presentation.xml.rels", '<rels><r Id="a" Type="x/slide" Target="slides/s1.xml"/><r Id="b" Type="x/slide" Target="slides/s2.xml"/></rels>')
            z.writestr("ppt/slides/s2.xml", '<sld xmlns="urn:mock"><sp><p><t>让阅读</t></p><p><t>走进日常。</t></p></sp></sld>')
            z.writestr("ppt/slides/s1.xml", '<sld xmlns="urn:mock" show="0"><tbl><tr><tc><p><t>试办两周</t></p></tc></tr></tbl></sld>')

    def invoke(self, script, *args):
        return subprocess.run([sys.executable, "-B", str(TOOLS/"scripts"/script), str(self.file), *args], capture_output=True, encoding="utf-8")

    def verify(self, rules, expected):
        self.rules.write_text(json.dumps(rules), encoding="utf-8")
        out = self.invoke("check_claims.py", str(self.rules))
        self.assertEqual(out.returncode, expected, out.stderr + out.stdout)
        return out.stdout

    def test_pass(self):
        self.verify({"pages":2,"required":{"1":["让阅读走进日常。"],"2":["试办两周"]}},0)

    def test_old_copy_hidden(self):
        self.assertIn("P02 excluded", self.verify({"forbidden":["试办两周"]},1))

    def test_missing(self):
        self.assertIn("P01 missing", self.verify({"required":{"1":["让阅读走进日常！"]}},1))

    def test_count(self):
        self.verify({"pages":3},1)

    def test_bad_rule(self):
        for r in [{},{"required":{"01":["a"]}},{"forbidden":"a"},{"required":{"1":[" "]}}]:
            self.verify(r,2)

    def test_index(self):
        self.assertIn("P02 隐藏", self.invoke("slide_index.py","--pages","2").stdout)
        self.assertEqual(self.invoke("slide_index.py","--pages","7").returncode,2)


if __name__=="__main__":
    unittest.main()
