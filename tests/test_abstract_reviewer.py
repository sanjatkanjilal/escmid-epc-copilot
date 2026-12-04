"""
Offline tests for the abstract review pipeline, run against synthetic fixtures
(tests/fixtures/sample_abstracts — invented abstracts, no real submission data).

    python -m unittest tests.test_abstract_reviewer -v
"""
import json, shutil, subprocess, sys, tempfile, unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
FIX = ROOT / "tests" / "fixtures"

import parse_abstracts as pa
import abstract_reviewer as ar


class TestParse(unittest.TestCase):
    def setUp(self):
        self.recs = {r["number"]: r for r in pa.load_abstracts(FIX / "sample_abstracts")}

    def test_fields(self):
        r = self.recs["99001"]
        self.assertIn("carbapenem resistance", r["title"])
        self.assertEqual(r["type_requested"], "Oral presentation")
        self.assertEqual(r["theme"], "04. Diagnostic microbiology")
        self.assertEqual(len(r["subcategories"]), 2)
        self.assertEqual([s["heading"] for s in r["sections"]], ["Background", "Methods", "Results", "Conclusions"])
        self.assertIn("AUROC of 0.91", r["body"])
        self.assertEqual(r["n_authors"], 2)
        self.assertEqual(r["presenter"], "Jane Doe")
        self.assertEqual(r["countries"], ["Netherlands", "Sweden"])
        self.assertEqual(r["figures"][0]["file"], "images/01_fig1.png")
        self.assertEqual(r["char_count"], 2412)
        self.assertTrue(any("conflict" in i["label"].lower() and i["value"] == "No" for i in r["items"]))

    def test_extra_affiliation_ignores_country_dropdown(self):
        aff = self.recs["99001"]["authors"][1]["affiliation"]
        self.assertNotIn("Afghanistan", aff)
        self.assertNotIn("Country", aff)
        self.assertIn("Institute of Examples", aff)
        self.assertIn("Second Example Clinic", aff)
        self.assertEqual(self.recs["99001"]["authors"][1]["country"], "Sweden")

    def test_poster_from_selected_option(self):
        self.assertEqual(self.recs["99002"]["type_requested"], "Poster")


class TestSignals(unittest.TestCase):
    def setUp(self):
        self.recs = pa.load_abstracts(FIX / "sample_abstracts")
        for a in self.recs:
            a["tags"] = ar.keyword_tags(a)
            a["checks"] = ar.checklist(a)
        ar.score(self.recs, json.loads((FIX / "sessions_sample.json").read_text()))
        self.by = {r["number"]: r for r in self.recs}

    def test_tags(self):
        self.assertIn("methods_Prediction modeling", self.by["99001"]["tags"])
        self.assertIn("methods_Large language models", self.by["99002"]["tags"])
        # 'Klebsiella pneumoniae' must not trigger pneumonia
        self.assertNotIn("syndrome_Lower respiratory tract infection", self.by["99001"]["tags"])

    def test_flags(self):
        f2 = " | ".join(f["text"] for f in self.by["99002"]["checks"]["flags"])
        self.assertIn("Results may be incomplete", f2)
        self.assertIn("conflict of interest", f2)
        f1 = [f for f in self.by["99001"]["checks"]["flags"] if f["level"] != "info"]
        self.assertEqual(f1, [])

    def test_novelty(self):
        a = self.by["99001"]
        self.assertTrue(0 <= a["score_novelty"] < 1)
        self.assertIn("MALDI-TOF", a["similar_past"][0]["title"])
        self.assertEqual(a["similar_batch"][0]["number"], "99002")


class TestScoring(unittest.TestCase):
    def test_weights_match_key4events(self):
        self.assertEqual([round(w, 2) for _, _, w, _ in ar.CRITERIA], [0.2, 0.3, 0.3, 0.1, 0.1])
        self.assertAlmostEqual(sum(w for _, _, w, _ in ar.CRITERIA), 1.0)
        self.assertEqual(ar.ORAL_THRESHOLD, 3.5)

    def test_weighted_average(self):
        keys = [k for k, *_ in ar.CRITERIA]
        self.assertEqual(ar.weighted_average(dict(zip(keys, [4, 3, 4, 5, 2]))), 3.6)
        self.assertEqual(ar.weighted_average(dict(zip(keys, [6, 6, 6, 6, 6]))), 6.0)
        self.assertIsNone(ar.weighted_average(dict(zip(keys[:4], [4, 4, 4, 4]))))


class TestEndToEnd(unittest.TestCase):
    def test_cli_offline(self):
        with tempfile.TemporaryDirectory() as td:
            out = Path(td) / "out"
            src = Path(td) / "abstracts"
            shutil.copytree(FIX / "sample_abstracts", src)
            subprocess.run([sys.executable, str(ROOT / "abstract_reviewer.py"), "--abstracts", str(src),
                            "--sessions", str(FIX / "sessions_sample.json"), "--output-dir", str(out)],
                           check=True, capture_output=True)
            html = (out / "Abstract_Review.html").read_text()
            import re
            # no external resources (scripts, styles, fonts, images) are loaded by the page
            self.assertIsNone(re.search(r'(?:src|href)\s*=\s*["\']https?://|url\(\s*["\']?https?://|@import', html))
            self.assertTrue((out / "Abstract_Review.xlsx").exists())
            self.assertTrue((out / "abstract_figures" / "99001" / "images" / "01_fig1.png").exists())
            self.assertIn('"img_base": "abstract_figures/"', html)
            self.assertIn('"oral_threshold": 3.5', html)
            self.assertIn("Scientific quality", html)
            # every tab has a pane, and showTab() switches all of them (v12 bug: Key4events tab blank)
            tabs = re.findall(r'data-tab="(\w+)"', html)
            shown = re.search(r'\[([^\]]*)\]\.forEach\(function\(p\)\{\$\("pane-"\+p\)', html).group(1)
            for t in tabs:
                self.assertIn(f'id="pane-{t}"', html)
                self.assertIn(f'"{t}"', shown)
            import openpyxl
            ws = openpyxl.load_workbook(out / "Abstract_Review.xlsx")["Abstracts"]
            heads = [c.value for c in ws[1]]
            self.assertIn("Methodology (30%)", heads)
            avg = ws.cell(row=2, column=heads.index("Weighted avg") + 1).value
            self.assertTrue(avg.startswith("=IF(COUNT("))

    def test_network_blocked(self):
        import socket
        saved = (socket.socket.connect, socket.socket.connect_ex, socket.create_connection, socket.getaddrinfo)
        try:
            ar._block_network()
            with self.assertRaises(RuntimeError):
                socket.create_connection(("example.org", 443), timeout=1)
        finally:
            socket.socket.connect, socket.socket.connect_ex, socket.create_connection, socket.getaddrinfo = saved


class TestServer(unittest.TestCase):
    def test_home_and_nav(self):
        import threading, urllib.request
        import copilot_server as cs
        with tempfile.TemporaryDirectory() as td:
            cs.OUTPUT = Path(td)
            (Path(td) / "Abstract_Review.html").write_text("<html><body><p>x</p></body></html>")
            (Path(td) / "abstract_figures" / "1").mkdir(parents=True)
            (Path(td) / "abstract_figures" / "1" / "f.png").write_bytes(b"png")
            srv = cs.make_server(0)
            self.assertEqual(srv.server_address[0], "127.0.0.1")
            port = srv.server_address[1]
            threading.Thread(target=srv.serve_forever, daemon=True).start()
            try:
                get = lambda p: urllib.request.urlopen(f"http://127.0.0.1:{port}{p}", timeout=5).read().decode()
                home = get("/")
                self.assertIn("Research abstract review", home)
                self.assertIn("Not built yet", home)          # other dashboards missing in temp dir
                page = get("/Abstract_Review.html")
                self.assertIn('id="copilot-bar"', page)
                self.assertIn('href="/"', page)
                self.assertLess(page.index('copilot-bar'), page.index('<p>x</p>'))
                self.assertEqual(get("/abstract_figures/1/f.png"), "png")
                # extension-less / .ashx figures are typed from their bytes so they open in a tab
                (Path(td) / "abstract_figures" / "1" / "01_GetImage.ashx").write_bytes(b"\x89PNG\r\n\x1a\n" + b"0" * 20)
                (Path(td) / "abstract_figures" / "1" / "02_img").write_bytes(b"\xff\xd8\xff\xe0" + b"0" * 20)
                ct = lambda p: urllib.request.urlopen(f"http://127.0.0.1:{port}{p}", timeout=5).headers["Content-Type"]
                self.assertEqual(ct("/abstract_figures/1/01_GetImage.ashx"), "image/png")
                self.assertEqual(ct("/abstract_figures/1/02_img"), "image/jpeg")
            finally:
                srv.shutdown(); srv.server_close()


if __name__ == "__main__":
    unittest.main()
