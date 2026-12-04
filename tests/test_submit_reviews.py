"""
Offline tests for submit_reviews.py against a mock Key4events API on 127.0.0.1.

    python -m unittest tests.test_submit_reviews -v
"""
import csv, json, subprocess, sys, tempfile, threading, unittest
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse, unquote

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
import submit_reviews as sr

# Real 2027 grid ids (from the --debug run): note the order is NOT ascending
QIDS = {"Relevance": "202", "Methodology": "199", "Scientific Quality": "201", "Novelty": "200",
        "Clarity and presentation": "197"}
WEIGHTS = {"202": .2, "199": .3, "201": .3, "200": .1, "197": .1}


def real_grid(cur=None, header="Evaluation grid for this abstract (0 to 6)"):
    """Same structure as Key4events' GetGrilleNotationNew response."""
    cur = cur or {}
    qs = []
    for i, (lab, qid) in enumerate(QIDS.items(), 1):
        opts = '<option value=""></option>' + "".join(
            f'<option{" selected=\"selected\"" if cur.get(qid) == str(v) else ""} value="{v}">{v}</option>'
            for v in range(7))
        qs.append(f'<div class="AbstractNoteQuestion AbstractNoteQuestion{qid}"><label>{i}- {lab} '
                  f'(Weight {int(WEIGHTS[qid]*100)}%)<font>*</font></label>'
                  f'<select title="{qid}" id="AbstractQ{qid}">{opts}</select></div>')
    return ('<table><tr><td><div class="AbstractNoteGroupeContainer">'
            f'<div class="AbstractNoteGroupe">{header}</div>' + "".join(qs) +
            '<div class="AbstractNoteComment"><label>Comments</label><textarea title="999"></textarea></div>'
            '</div></td></tr></table>')


class Mock(BaseHTTPRequestHandler):
    weird = False    # serve a grid the parser cannot read
    store = {}       # (id, reviewer) -> {"note": {...}, "comment", "type", "acc"}
    saves = []
    cois = []

    def log_message(self, *a):
        pass

    def _send(self, text, ctype="text/html"):
        b = text.encode()
        self.send_response(200); self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(b))); self.end_headers(); self.wfile.write(b)

    def _q(self):
        return {k: v[0] for k, v in parse_qs(urlparse(self.path).query).items()}

    def do_GET(self):
        q = self._q()
        if "abc" not in (self.headers.get("Cookie") or ""):
            return self._send('<form><input type="password"></form>')
        if q.get("op") == "GetGrilleNotationNew" and Mock.weird:
            return self._send('<table><tr><td><span>Secret abstract words here</span></td></tr>'
                              '<tr><td><input type="radio" name="q197" value="2"></td></tr></table>')
        if q.get("op") == "GetGrilleNotationNew":
            return self._send(real_grid(Mock.store.get((q["id"], q["reviewer"]), {}).get("note", {})))
        if q.get("op") == "SendCOI":
            Mock.cois.append(q)
            return self._send("1")
        if q.get("op") == "CheckAbstractNoteStatus":
            declared = any(c["abstractId"] == q.get("abstractId") for c in Mock.cois)
            return self._send("<b>COI</b>" if declared else "0")
        if q.get("op") == "AbstractListTypeSuggested":
            return self._send(json.dumps([{"ABSTRACT_TYPE_ID": 36, "ABSTRACT_TYPE_LABEL": "Oral presentation"},
                                          {"ABSTRACT_TYPE_ID": 37, "ABSTRACT_TYPE_LABEL": "Poster"},
                                          {"ABSTRACT_TYPE_ID": 38, "ABSTRACT_TYPE_LABEL": "Reject"}]), "application/json")
        self._send("?")

    def do_POST(self):
        q = self._q()
        body = parse_qs(self.rfile.read(int(self.headers["Content-Length"])).decode())
        note = dict(x.split("=") for x in unquote(body["note"][0]).split(";") if x)
        avg = round(sum(WEIGHTS.get(k, .2) * float(v) for k, v in note.items()), 2)
        if q.get("op") == "GetNotationScore":
            return self._send(f"{avg}")
        if q.get("op") == "SetGrilleNotation":
            Mock.saves.append((q, note, body.get("comment", [""])[0]))
            Mock.store[(q["id"], q["reviewer"])] = {"note": note}
            return self._send(f"{avg}/{avg}")
        self._send("?")


class TestSubmit(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.srv = ThreadingHTTPServer(("127.0.0.1", 0), Mock)
        threading.Thread(target=cls.srv.serve_forever, daemon=True).start()
        cls.base = f"http://127.0.0.1:{cls.srv.server_address[1]}/admin/"

    @classmethod
    def tearDownClass(cls):
        cls.srv.shutdown(); cls.srv.server_close()

    def setUp(self):
        Mock.store.clear(); Mock.saves.clear(); Mock.cois.clear(); Mock.weird = False
        self.td = tempfile.TemporaryDirectory()
        d = Path(self.td.name)
        for num, aid in (("00659", "48014"), ("00250", "47775"), ("00926", "47801")):
            (d / "abs" / num).mkdir(parents=True)
            (d / "abs" / num / "metadata.json").write_text(json.dumps(
                {"abstract_number": num, "abstract_id": aid, "reviewer_id": "2944", "title": "T " + num}))
        cols = ["number", "abstract_id", "title", "type_requested", "relevance", "methodology", "scientific_quality",
                "novelty", "clarity", "weighted_avg", "meets_oral_threshold", "suggested_type", "recommended_to",
                "coi", "comment", "notes"]
        rows = [
            ["00659", "48014", "T", "Oral presentation", 2, 2, 2, 2, 3, "", "", "Poster", "Accept", "",
             "Study design is unclear to me, and no description provided of the CDSS itself", "private!"],
            ["00250", "47775", "T", "Poster", 4, 4, "", "", "", "", "", "Poster", "", "", "", ""],      # incomplete
            ["00777", "47999", "T", "Poster", 3, 3, 3, 3, 3, "", "", "Poster", "", "", "", ""],         # no recommendation
            ["00926", "47801", "T", "Poster", 1, 1, 1, 1, 1, "", "", "Reject", "", "yes", "", ""],     # COI
        ]
        self.csv = d / "r.csv"
        with open(self.csv, "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f); w.writerow(cols); w.writerows(rows)
        self.abs = d / "abs"

    def tearDown(self):
        self.td.cleanup()

    def run_cli(self, *extra, cookie="x=1; .ASPXAUTH=abc"):
        env = {"K4_COOKIE": cookie, "PATH": "/usr/bin:/bin"}
        return subprocess.run([sys.executable, str(ROOT / "submit_reviews.py"), "--csv", str(self.csv),
                               "--abstracts", str(self.abs), "--base", self.base, "--delay", "0", *extra],
                              capture_output=True, text=True, env=env)

    def test_dry_run_sends_nothing(self):
        r = self.run_cli()
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(Mock.saves, [])
        self.assertIn("note=202%3D2%3B199%3D2%3B201%3D2%3B200%3D2%3B197%3D3%3B", r.stdout)
        self.assertIn("not fully scored", r.stdout)
        self.assertIn("marked COI", r.stdout)
        self.assertIn("no 'Recommended to'", r.stdout)
        self.assertIn("Key4events average for these scores: 2.10", r.stdout)

    def test_submit_matches_captured_request_and_verifies(self):
        r = self.run_cli("--submit")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(len(Mock.saves), 1)
        q, note, comment = Mock.saves[0]
        self.assertEqual((q["id"], q["reviewer"], q["typeSuggested"], q["acceptance"]), ("48014", "2944", "37", "1"))
        # relevance=2 → 202, clarity=3 → 197 (the v10 fallback had these swapped)
        self.assertEqual(note, {"202": "2", "199": "2", "201": "2", "200": "2", "197": "3"})
        self.assertTrue(comment.startswith("Study design is unclear"))
        self.assertNotIn("private", comment)
        self.assertIn("saved and verified", r.stdout)

    def test_unreadable_grid_refuses_to_send(self):
        Mock.weird = True
        r = self.run_cli("--submit")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertIn("could not match grid questions", r.stdout)
        self.assertEqual(Mock.saves, [])

    def test_question_ids_override(self):
        Mock.weird = True
        r = self.run_cli("--submit", "--question-ids",
                         "relevance=11,methodology=12,scientific_quality=13,novelty=14,clarity=15")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(Mock.saves[0][1], {"11": "2", "12": "2", "13": "2", "14": "2", "15": "3"})

    def test_debug_redacts_text(self):
        Mock.weird = True
        r = self.run_cli("--debug")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertIn('<input type="radio" name="q197" value="2">', r.stdout)
        self.assertNotIn("Secret", r.stdout)
        self.assertIn("GetNotationScore (acceptance=1)", r.stdout)
        self.assertEqual(Mock.saves, [])

    def test_expired_cookie_stops(self):
        r = self.run_cli("--submit", cookie="x=1")
        self.assertNotEqual(r.returncode, 0)
        self.assertIn("login page", r.stdout + r.stderr)
        self.assertEqual(Mock.saves, [])

    def test_cookie_never_sent_elsewhere(self):
        k = sr.K4("c=1", base=self.base)
        with self.assertRaises(RuntimeError):
            k._req("https://example.org/x")

    def test_parse_real_grid_structure(self):
        g = sr.parse_grid(real_grid({"202": "3", "199": "2", "201": "2", "200": "2", "197": "2"},
                                    header="Scientific quality and presentation of the work"))
        self.assertEqual({k: v["qid"] for k, v in g.items()},
                         {"relevance": "202", "methodology": "199", "scientific_quality": "201",
                          "novelty": "200", "clarity": "197"})
        self.assertEqual(g["relevance"]["label"], "1- Relevance (Weight 20%)")
        self.assertEqual(g["relevance"]["current"], "3")
        self.assertEqual(g["clarity"]["current"], "2")
        self.assertEqual(sr.score_value(g["novelty"], 5), "5")
        self.assertEqual(sr.DEFAULT_QIDS, {"relevance": "202", "methodology": "199", "scientific_quality": "201",
                                           "novelty": "200", "clarity": "197"})

    def test_parse_avg(self):
        self.assertEqual(sr.parse_avg("3.4"), 3.4)
        self.assertEqual(sr.parse_avg(' "3,4" '), 3.4)
        self.assertEqual(sr.parse_avg("2.1/2.1"), 2.1)
        self.assertIsNone(sr.parse_avg(""))

    def test_parse_grid_labels(self):
        g = sr.parse_grid('<div>1- Relevance (Weight 20%)</div><select title="197"><option value="a">0</option>'
                          '<option value="b" selected>1</option></select>'
                          '<div>3- Scientific Quality (Weight 30%)</div><select title="200"><option value="z">0</option></select>')
        self.assertEqual(g["relevance"]["qid"], "197")
        self.assertEqual(g["relevance"]["current"], "b")
        self.assertEqual(sr.score_value(g["relevance"], 1), "b")
        self.assertEqual(g["scientific_quality"]["qid"], "200")



class TestCopilotPanel(unittest.TestCase):
    """The Key4events tab: page -> copilot_server (127.0.0.1) -> mock Key4events."""

    @classmethod
    def setUpClass(cls):
        import copilot_server as cs
        cls.cs = cs
        cls.k4 = ThreadingHTTPServer(("127.0.0.1", 0), Mock)
        threading.Thread(target=cls.k4.serve_forever, daemon=True).start()
        cls.td = tempfile.TemporaryDirectory()
        d = Path(cls.td.name)
        (d / "out").mkdir()
        (d / "out" / "Abstract_Review.html").write_text("<html><body><p>x</p></body></html>")
        (d / "abs" / "00659").mkdir(parents=True)
        (d / "abs" / "00659" / "metadata.json").write_text(json.dumps(
            {"abstract_number": "00659", "abstract_id": "48014", "reviewer_id": "2944"}))
        cs.OUTPUT, cs.ABSTRACTS = d / "out", d / "abs"
        cs.K4_BASE = f"http://127.0.0.1:{cls.k4.server_address[1]}/admin/"
        cls.srv = cs.make_server(0)
        cls.port = cls.srv.server_address[1]
        threading.Thread(target=cls.srv.serve_forever, daemon=True).start()

    @classmethod
    def tearDownClass(cls):
        for s in (cls.srv, cls.k4):
            s.shutdown(); s.server_close()
        cls.td.cleanup()

    def setUp(self):
        Mock.store.clear(); Mock.saves.clear(); Mock.cois.clear(); Mock.weird = False
        self.cs._K4.update(cookie="", types={}, since=None)

    def call(self, path, body=None, token=True, origin="default", ctype="application/json"):
        import urllib.request, urllib.error
        url = f"http://localhost:{self.port}{path}"
        h = {}
        if token:
            h["X-Copilot-Token"] = self.cs.TOKEN if token is True else token
        if origin == "default":
            origin = f"http://localhost:{self.port}" if body is not None else None
        if origin:
            h["Origin"] = origin
        data = None
        if body is not None:
            data = json.dumps(body).encode(); h["Content-Type"] = ctype
        req = urllib.request.Request(url, data=data, headers=h, method="POST" if data else "GET")
        try:
            with urllib.request.urlopen(req, timeout=10) as r:
                return r.status, json.loads(r.read())
        except urllib.error.HTTPError as e:
            return e.code, json.loads(e.read() or b"{}")

    ROW = {"number": "00659", "abstract_id": "48014", "title": "T", "relevance": "2", "methodology": "2",
           "scientific_quality": "2", "novelty": "2", "clarity": "3", "suggested_type": "Poster",
           "recommended_to": "Accept", "coi": "", "comment": "Study design is unclear"}

    def test_page_gets_token(self):
        import urllib.request
        page = urllib.request.urlopen(f"http://localhost:{self.port}/Abstract_Review.html", timeout=5).read().decode()
        self.assertIn(f'<meta name="copilot-token" content="{self.cs.TOKEN}">', page)

    def test_guards(self):
        self.assertEqual(self.call("/api/k4/status", token=False)[0], 403)
        self.assertEqual(self.call("/api/k4/status", token="wrong")[0], 403)
        self.assertEqual(self.call("/api/k4/cookie", {"cookie": "a=abc"}, origin="https://evil.example")[0], 403)
        self.assertEqual(self.call("/api/k4/cookie", {"cookie": "a=abc"}, origin=None)[0], 403)
        self.assertEqual(self.call("/api/k4/cookie", {"cookie": "a=abc"}, ctype="text/plain")[0], 403)
        self.assertEqual(self.cs._K4["cookie"], "")

    def test_check_then_save(self):
        st, j = self.call("/api/k4/cookie", {"cookie": "Cookie: x=1; .ASPXAUTH=abc"})
        self.assertEqual((st, j["cookie"]), (200, True))
        self.assertNotIn("abc", json.dumps(j))                 # cookie is never echoed back
        st, j = self.call("/api/k4/check", {"row": self.ROW})
        self.assertEqual(st, 200, j)
        self.assertAlmostEqual(j["site_avg"], 2.1)
        self.assertFalse(j["mismatch"])
        self.assertEqual(Mock.saves, [])                       # check is read-only
        st, j = self.call("/api/k4/save", {"row": self.ROW})
        self.assertEqual(j["status"], "verified", j)
        self.assertEqual(Mock.saves[0][1], {"202": "2", "199": "2", "201": "2", "200": "2", "197": "3"})
        self.assertEqual(Mock.saves[0][0]["acceptance"], "1")

    def test_reject_without_type_uses_reject_type(self):
        self.call("/api/k4/cookie", {"cookie": "x=1; .ASPXAUTH=abc"})
        j = self.call("/api/k4/save", {"row": dict(self.ROW, suggested_type="", recommended_to="Reject")})[1]
        self.assertEqual(j.get("status"), "verified", j)
        self.assertEqual(j["type"], "Reject")
        self.assertEqual((Mock.saves[0][0]["typeSuggested"], Mock.saves[0][0]["acceptance"]), ("38", "2"))
        j = self.call("/api/k4/check", {"row": dict(self.ROW, suggested_type="", recommended_to="Accept")})[1]
        self.assertEqual(j["skip"], "no suggested type")

    def test_skips_and_refusals(self):
        self.call("/api/k4/cookie", {"cookie": "x=1; .ASPXAUTH=abc"})
        j = self.call("/api/k4/save", {"row": dict(self.ROW, recommended_to="")})[1]
        self.assertIn("Recommended to", j["skip"])
        Mock.weird = True
        j = self.call("/api/k4/save", {"row": self.ROW})[1]
        self.assertIn("could not match grid questions", j["error"])
        self.assertEqual(Mock.saves, [])

    def test_expired_cookie_is_forgotten(self):
        self.call("/api/k4/cookie", {"cookie": "x=1"})
        j = self.call("/api/k4/save", {"row": self.ROW})[1]
        self.assertTrue(j["auth"])
        self.assertFalse(self.call("/api/k4/status")[1]["cookie"])
        self.assertEqual(Mock.saves, [])

    def test_declare_coi(self):
        j = self.call("/api/k4/coi", {"number": "00659", "reason": "Advisor to the company"})[1]
        self.assertTrue(j["auth"])                                  # no cookie yet
        self.call("/api/k4/cookie", {"cookie": "x=1; .ASPXAUTH=abc"})
        j = self.call("/api/k4/coi", {"number": "00659", "reason": "  "})[1]
        self.assertIn("reason is required", j["error"])
        self.assertEqual(Mock.cois, [])
        j = self.call("/api/k4/coi", {"number": "00659", "reason": "Unpaid advisor & co-investigator"})[1]
        self.assertEqual(j.get("coi"), "sent", j)
        self.assertEqual(j["site_status"], "COI")                   # read back, tags stripped
        self.assertEqual(Mock.cois[0]["abstractId"], "48014")
        self.assertEqual(Mock.cois[0]["reviewerId"], "2944")
        self.assertEqual(Mock.cois[0]["comments"], "Unpaid advisor & co-investigator")
        self.assertEqual(Mock.saves, [])                            # a COI never saves scores
        j = self.call("/api/k4/coi", {"number": "99999", "reason": "x"})[1]
        self.assertIn("not found", j["error"])

    def test_coi_needs_token(self):
        self.call("/api/k4/cookie", {"cookie": "x=1; .ASPXAUTH=abc"})
        self.assertEqual(self.call("/api/k4/coi", {"number": "00659", "reason": "r"}, token=False)[0], 403)
        self.assertEqual(Mock.cois, [])

    def test_no_cookie(self):
        j = self.call("/api/k4/check", {"row": self.ROW})[1]
        self.assertTrue(j["auth"])


if __name__ == "__main__":
    unittest.main()
