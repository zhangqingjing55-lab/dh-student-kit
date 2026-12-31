"""Local checks. Deliberately no image generator doubles, API keys or paid calls."""
from contextlib import redirect_stdout
import io
import json
from pathlib import Path
import runpy
import tempfile
import unittest
from unittest.mock import patch
from pptx import Presentation
from pptx.chart.data import ChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT/"skills/ppt-visual/scripts"
setup = runpy.run_path(str(ROOT/"setup_kit.py"))
v = runpy.run_path(str(SOURCE/"visuals.py"))
audit = runpy.run_path(str(SOURCE/"check_pptx.py"))["audit"]


class KitTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory(prefix="中文 课程 ")
        self.addCleanup(temp.cleanup)
        self.home = Path(temp.name).resolve()
        self.rules = self.home/"AGENTS.md"
        self.original = b"\xef\xbb\xbf# User\r\nmy instructions"
        self.rules.write_bytes(self.original)
        self.quiet = redirect_stdout(io.StringIO())
        self.quiet.__enter__()
        self.addCleanup(self.quiet.__exit__,None,None,None)

    def test_repeated_install_uninstall(self):
        setup["install"](self.home)
        after = self.rules.read_bytes()
        setup["install"](self.home)
        self.assertEqual(self.rules.read_bytes(),after)
        self.assertEqual(after.count(setup["START"]),1)
        backup = list((self.home/"student-kit-backups").glob("*/AGENTS.md.bak"))
        self.assertEqual([f.read_bytes() for f in backup],[self.original])
        setup["uninstall"](self.home)
        setup["uninstall"](self.home)
        self.assertEqual(self.rules.read_bytes(),self.original)
        self.assertFalse((self.home/"skills/ppt-visual").exists())

    def test_preserve_added_rules_and_other_skills(self):
        (self.home/"skills/foreign").mkdir(parents=True)
        setup["install"](self.home)
        with self.rules.open("ab") as f:
            f.write(b"\nnew notes")
        setup["uninstall"](self.home)
        self.assertIn(b"new notes",self.rules.read_bytes())
        self.assertNotIn(setup["START"],self.rules.read_bytes())
        self.assertTrue((self.home/"skills/foreign").is_dir())

    def test_refuse_conflicting_dir(self):
        (self.home/"skills/ppt-visual").mkdir(parents=True)
        with self.assertRaises(ValueError):
            setup["install"](self.home)
        self.assertEqual(self.rules.read_bytes(),self.original)

    def test_failed_postinstall_recovers(self):
        # Inject a verification failure after the final file swap, not a fake generation.
        verify = setup["verify"]
        def fail(path,manifest):
            verify(path,manifest)
            if path==self.home:
                raise OSError("post-install test")
        with patch.dict(setup["install"].__globals__,verify=fail):
            with self.assertRaises(OSError):
                setup["install"](self.home)
        self.assertEqual(self.rules.read_bytes(),self.original)
        self.assertFalse((self.home/"student-kit").exists())
        self.assertFalse(list((self.home/"skills").iterdir()))

    def test_invalid_budget_and_plan(self):
        for value in (-1,.15,True,"100"):
            with self.assertRaises(ValueError):
                v["amount"](value)
        with self.assertRaises(ValueError):
            v["inside"](self.home,"../escape")
        for rect in ([.1,0,1,1],[-1,0,1,1],[0,0,float("nan"),1]):
            with self.assertRaises(ValueError):
                v["validate"]([dict(kind="generate",prompt="a specific scene",box=rect)])

    def test_no_key_chart_and_strict_rejection(self):
        setup["install"](self.home)
        lib = runpy.run_path(str(self.home/"skills/ppt-visual/scripts/visuals.py"))
        self.assertEqual(lib["settings"](), (False,100,12))
        rows = [{"kind":"generate","prompt":"图书馆借阅区的午后阳光","box":[0,0,1,1]},
                {"kind":"chart"}]
        plan = {"slides":rows}
        d = self.home/v["IMAGE_DIR"]
        d.mkdir()
        lib["validate"](rows)
        report = lib["prepare"](self.home,plan,rows,d)
        self.assertEqual(report["reserved_fen"],0)
        self.assertEqual(report["pages"][0]["status"],"fallback")
        deck = Presentation()
        s=deck.slides.add_slide(deck.slide_layouts[6])
        for i,label in enumerate(("借阅统计练习","课堂练习数据")):
            s.shapes.add_textbox(Inches(1),Inches(1+i),Inches(8),Inches(1)).text=label
        s=deck.slides.add_slide(deck.slide_layouts[6])
        data=ChartData()
        data.categories=["甲","乙"]
        data.add_series("练习数据",[3,7])
        s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1), Inches(8), Inches(5),data)
        draft, out = self.home/"draft.pptx",self.home/"结果.pptx"
        deck.save(str(draft))
        lib["finish"](self.home,plan,rows,d,draft,out)
        self.assertEqual(audit(out)["errors"],[])
        self.assertTrue(audit(out,True)["errors"])
        self.assertEqual(list(Presentation(str(out)).slides[1].shapes[0].chart.series[0].values),[3,7])
        with self.assertRaises(ValueError):
            lib["finish"](self.home,plan,rows,d,draft,out)
        p = Presentation(str(out))
        p.slides[0].shapes[0].left = Inches(-2)
        p.slides[0].shapes[1].height = Pt(2)
        broken = self.home/"broken.pptx"
        p.save(str(broken))
        issues = audit(broken)
        self.assertTrue(any("越界" in x for x in issues["errors"]))
        self.assertTrue(any("溢出" in x for x in issues["warnings"]))

    def test_public_photo_is_not_ai(self):
        with self.assertRaises(ValueError):
            v["real_image"](self.home,"https://example.invalid/wikipedia/commons/other.jpg")
        with self.assertRaises(ValueError):
            v["real_image"](self.home,"https://upload.wikimedia.org@example.invalid/wikipedia/commons/other.jpg")

    def test_cache_and_reservations(self):
        setup["install"](self.home)
        lib = runpy.run_path(str(self.home/"skills/ppt-visual/scripts/visuals.py"))
        d=self.home/v["IMAGE_DIR"]
        d.mkdir()
        rows=[{"kind":"generate","prompt":"夜晚图书馆的台灯","box":[0,0,1,1]}]
        plan={"slides":rows}
        result=lib["prepare"](self.home,plan,rows,d)
        ident=result["pages"][0]["request_hash"]
        # Model a crash after persisting a reservation. No request is sent.
        v["dump"](d/"ledger.json",{"cap":100,"requests":{ident:{"status":"reserved","reserved_fen":12}}})
        result=lib["prepare"](self.home,plan,rows,d)
        self.assertEqual(result["reserved_fen"],12)
        self.assertIn("不重复",result["pages"][0]["reason"])
        self.assertEqual(result["pages"][0]["status"],"fallback")


if __name__ == "__main__":
    unittest.main(verbosity=2)
