#!/usr/bin/env python3
"""Offline unit & integration tests for src/diak_to_md.py (local mock HTTP server, no external API).

Run: python3 tests/test_diak_to_md.py
Requires: Pillow and poppler-utils (`pdftoppm`, `pdftotext`).
"""
import argparse
import base64
import contextlib
import importlib.util
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from PIL import Image

sys.dont_write_bytecode = True
ROOT = Path(__file__).resolve().parent.parent
V = str(ROOT / "src" / "diak_to_md.py")
sp = importlib.util.spec_from_file_location("diak_to_md", V)
v = importlib.util.module_from_spec(sp)
sys.modules["diak_to_md"] = v
sp.loader.exec_module(v)

st: dict = {}
passed = 0


def ok(name: str, cond: bool, info: object = "") -> None:
    global passed
    if not cond:
        raise SystemExit(f"FAIL: {name} {info}")
    passed += 1
    print("PASS:", name, flush=True)


class MockVisionHandler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, *a):
        pass

    def out(self, code: int, obj: dict) -> None:
        b = json.dumps(obj).encode()
        self.send_response(code)
        self.send_header("Content-Length", str(len(b)))
        self.end_headers()
        self.wfile.write(b)

    def do_GET(self) -> None:
        if st.get("get_codes"):
            return self.out(st["get_codes"].pop(0), {"error": "loading"})
        ids = [("text-only-demo", ["text"])] if st.get("text_only") else [("mock-vision", ["text", "image"])]
        self.out(200, {"data": [{"id": i, "architecture": {"input_modalities": m}} for i, m in ids]})

    def do_POST(self) -> None:
        p = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
        content = p["messages"][0]["content"]
        st["prompts"].append(content[0]["text"])
        st["last"] = p
        st["hdr"].append({k: w for k, w in self.headers.items() if k.lower().startswith("x-")})
        n = len(st["prompts"])
        raw = base64.b64decode(content[1]["image_url"]["url"].split(",", 1)[1])
        st["sizes"].append(Image.open(io.BytesIO(raw)).size)
        code, finish, text = st["plan"].get(n, (200, "stop", f"DEMO ANSWER {n}"))
        if code != 200:
            return self.out(code, {"error": "mock-error"})
        self.out(200, {"choices": [{"finish_reason": finish, "message": {"content": text}}]})


srv = ThreadingHTTPServer(("127.0.0.1", 0), MockVisionHandler)
threading.Thread(target=srv.serve_forever, daemon=True).start()
URL = f"http://127.0.0.1:{srv.server_address[1]}"
ENV = {
    k: w
    for k, w in os.environ.items()
    if k not in ("LLM_MODEL", "LLM_URL", "PDF_DPI", "IMAGE_FORMAT", "JPEG_QUALITY", "LLM_TIMEOUT")
}


def run(*a, plan=None, text_only=False, url=URL):
    st.update(prompts=[], hdr=[], sizes=[], plan=plan or {}, text_only=text_only)
    r = subprocess.run([sys.executable, "-B", V, "--url", url, *map(str, a)], capture_output=True, text=True, env=ENV)
    if "Traceback" in r.stderr:
        raise SystemExit("FAIL: Traceback\n" + r.stderr)
    return r


M = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def tex(x: str) -> str:
    return re.sub(r"\s+", " ", v.omml_to_latex(v.ET.fromstring(f'<m:oMath xmlns:m="{M}">{x}</m:oMath>'))).strip()


def r_(t: str) -> str:
    return f"<m:r><m:t>{t}</m:t></m:r>"


def e_(n: str, t: str) -> str:
    return f"<m:{n}>{r_(t)}</m:{n}>"


def make_demo_pdf(path: Path, n: int, texts=None) -> None:
    """Create a synthetic n-page PDF with real selectable text."""
    objs, kids = [], []
    objs.append(b"<< /Type /Catalog /Pages 2 0 R >>")
    objs.append(b"")
    objs.append(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>")
    for i in range(n):
        body = (
            "BT /F1 14 Tf 40 380 Td "
            + " ".join(f"({t}) Tj 0 -30 Td" for t in (texts[i] if texts else [f"demo page {i}"]))
            + " ET"
        )
        objs.append(f"<< /Length {len(body)} >>\nstream\n{body}\nendstream".encode())
        objs.append(
            f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 500 420] /Contents {len(objs)} 0 R "
            f"/Resources << /Font << /F1 3 0 R >> >> >>".encode()
        )
        kids.append(f"{len(objs)} 0 R")
    objs[1] = f"<< /Type /Pages /Count {n} /Kids [{' '.join(kids)}] >>".encode()
    out, off = b"%PDF-1.4\n", []
    for i, o in enumerate(objs, 1):
        off.append(len(out))
        out += f"{i} 0 obj\n".encode() + o + b"\nendobj\n"
    x = len(out)
    out += f"xref\n0 {len(objs)+1}\n0000000000 65535 f \n".encode() + b"".join(
        f"{o:010d} 00000 n \n".encode() for o in off
    )
    out += f"trailer << /Size {len(objs)+1} /Root 1 0 R >>\nstartxref\n{x}\n%%EOF\n".encode()
    Path(path).write_bytes(out)


def totals():
    return [h.get("X-Batch-Total") for h in st["hdr"]]


with tempfile.TemporaryDirectory() as tds:
    td = Path(tds)

    # 1. OMML math -> LaTeX extraction
    acc = '<m:acc><m:accPr><m:chr m:val="\u0305"/></m:accPr>%s</m:acc>'
    ok("1 overline", tex(acc % e_("e", "A∩B")) == r"\overline{A\cap B}")
    ok("1 brackets", tex('<m:d><m:dPr><m:begChr m:val="["/><m:endChr m:val="]"/></m:dPr>' + e_("e", "0, 1") + "</m:d>") == "[0, 1]")
    ok("1 open brace", tex('<m:d><m:dPr><m:begChr m:val="{"/><m:endChr m:val=""/></m:dPr>' + e_("e", "x") + "</m:d>") == r"\{x")
    ok("1 sup + frac", tex(f"<m:sSup>{e_('e','x')}{e_('sup','2')}</m:sSup><m:f>{e_('num','a')}{e_('den','b')}</m:f>") == r"{x}^{2}\frac{a}{b}")
    ok(
        "1 sqrt + sum",
        tex(
            f"<m:rad><m:radPr><m:degHide m:val='1'/></m:radPr><m:deg/>{e_('e','x')}</m:rad>"
            f"<m:nary><m:naryPr><m:chr m:val='∑'/></m:naryPr>{e_('sub','i=1')}{e_('sup','n')}{e_('e','i')}</m:nary>"
        )
        == r"\sqrt{x}\sum_{i=1}^{n} i",
    )
    para = v.ET.fromstring(
        f'<a:p xmlns:a="a" xmlns:m="{M}"><a:r><a:t>S: </a:t></a:r>'
        f'<m:oMath><m:phant>{e_("e","x")}</m:phant></m:oMath><a:r><a:rPr baseline="30000"/><a:t>2</a:t></a:r></a:p>'
    )
    ok("1 unknown formula masked", v._extract_para_text(para) == f"S: {v.FORMULA_PLACEHOLDER}^{{2}}")
    ok("1 pdftotext formula line masked", v.mask_formula_lines("DemoLaw:\nA∩B = A∪B\nend") == f"DemoLaw:\n{v.FORMULA_PLACEHOLDER}\nend")

    # 2. Truncated / empty / null response recovery
    k = td / "demo-images"
    k.mkdir()
    for i in range(1, 5):
        Image.new("RGB", (300, 200), (i * 40, 2, 3)).save(k / f"demo-{i}.png")

    for label, resp in (("truncated", (200, "length", "PARTIAL $x =")), ("empty", (200, "stop", "")), ("null", (200, "stop", None))):
        o = td / f"demo-{label}.md"
        r = run(k, o, plan={2: resp})
        t = o.read_text()
        ok(f"2 {label} marks HIBA", r.returncode == 1 and "## 2. dia — HIBA" in t and "PARTIAL" not in t and len(st["prompts"]) == 4, r.stderr)
        r = run(k, o)
        ok(f"2 {label} resume retries failed slide only", r.returncode == 0 and len(st["prompts"]) == 1 and "HIBA" not in o.read_text(), r.stderr)

    o = td / "demo-partial.md"
    run(k, o, plan={2: (200, "length", "x")})
    run(k, o, 3, 3)
    ok("2 HIBA preserved on partial range", "## 2. dia — HIBA" in o.read_text())

    # 3. Reasoning effort & limits
    run(k / "demo-1.png", td / "demo-e1.md")
    q = st["last"]
    ok("3 default effort medium, 8192 max_tokens", q["chat_template_kwargs"]["reasoning_effort"] == "medium" and q["max_tokens"] == 8192)
    ok("3 default timeout 900s", v.parse_args(["demo.pdf"])[0].timeout == 900)
    run(k / "demo-1.png", td / "demo-e2.md", "--effort", "low")
    ok("3 figure description enabled by default", "Minden ábráról" in st["prompts"][0])
    ok("3 --effort low applied", st["last"]["chat_template_kwargs"]["reasoning_effort"] == "low")

    class SlowClient:
        timeout, n, t = 900, 0, 0.0

        def post_json(self, *a):
            self.n += 1
            self.t += 600
            return 502, "timed out"

    slow, real_mono = SlowClient(), v.time.monotonic
    v.time.monotonic = lambda: slow.t
    kind = None
    try:
        v.call_slide_with_retry(slow, str(k / "demo-1.png"), "image/png", "m", "p", 10, False, "medium", 2)
        msg = ""
    except v.ServerTrouble as exc:
        msg, kind = str(exc), v.ServerTrouble
    except RuntimeError as exc:
        msg, kind = str(exc), RuntimeError
    finally:
        v.time.monotonic = real_mono
    ok("3 no blind retry after long timeout", slow.n == 1 and "600 mp" in msg, msg)
    ok("3 long timeout raises ServerTrouble", kind is v.ServerTrouble, kind)

    # 4. Source guard & legacy resume
    o = td / "demo-legacy.md"
    old = "<!-- 1. dia -->\n\nLEGACY CONTENT\n\n---\n\n"
    o.write_text(old)
    r = run(k, o)
    ok("4 unmarked legacy output stops safely", r.returncode == 1 and "--force-merge" in r.stderr and o.read_text() == old and not st["prompts"])
    r = run(k, o, "--force-merge")
    ok("4 --force-merge resumes cleanly", r.returncode == 0 and len(st["prompts"]) == 3 and "LEGACY CONTENT" in o.read_text())
    r = run(k / "demo-1.png", o)
    ok("4 different source stops safely", r.returncode == 1 and "másik forrásból" in r.stderr)

    # 5. HTTP 409, closed server, HTTP 500 retry, text-only rejection, notice banner strip
    o = td / "demo-409.md"
    r = run(k, o, plan={2: (409, "", "")})
    ok("5 HTTP 409 aborts cleanly", r.returncode == 1 and len(st["prompts"]) == 2 and "LEÁLLTAM" in r.stderr and "## 1. dia" in o.read_text() and "HIBA" not in o.read_text(), r.stderr)
    r = run(k, o)
    ok("5 resume after 409 succeeds", r.returncode == 0 and len(st["prompts"]) == 3)

    ENV["LLM_MODEL"] = "mock-vision"
    r = run(k, td / "demo-closed.md", "--retries", "0", url="http://127.0.0.1:1")
    del ENV["LLM_MODEL"]
    ok("5 unreachable API aborts cleanly", r.returncode == 1 and "Nem érem el" in r.stderr and not (td / "demo-closed.md").exists(), r.stderr)

    r = run(k, td / "demo-500.md", plan={1: (500, "", "")})
    ok("5 HTTP 500 retries and succeeds", r.returncode == 0 and len(st["prompts"]) == 5)
    r = run(k, td / "demo-textonly.md", text_only=True)
    ok("5 text-only model rejected", r.returncode == 1 and "nincs képolvasó" in r.stderr)
    r = run(k, td / "demo-banner.md", plan={1: (200, "stop", "OK SLIDE\n\n---\n[SZERVER] maintenance")})
    ok("5 server banner stripped", "SZERVER" not in (td / "demo-banner.md").read_text())

    # 6. Corrupt image & corrupt PDF resilience
    k2 = td / "demo-k2"
    shutil.copytree(k, k2)
    (k2 / "demo-2.png").write_bytes(b"not an image")
    o = td / "demo-k2.md"
    r = run(k2, o, "--accessible")
    ok("6 corrupt image isolates to its slide", r.returncode == 1 and len(st["prompts"]) == 3 and "## 2. dia — HIBA" in o.read_text() and "## 4. dia" in o.read_text(), r.stderr)

    (td / "demo-bad.pdf").write_bytes(b"%PDF-1.4 broken")
    Image.new("RGB", (1500, 1125), "white").save(td / "demo-good.pdf", resolution=150)
    r = run("--outdir", td / "demo-out", td / "demo-bad.pdf", td / "demo-good.pdf")
    ok("6 corrupt PDF does not block next file", r.returncode == 1 and (td / "demo-out/demo-good.md").exists() and "demo-bad.pdf" in r.stderr, r.stderr)

    # 7. DPI and max-side downscale
    got = []
    for dpi in (72, 150, 300):
        run(td / "demo-good.pdf", td / f"demo-dpi{dpi}.md", "--dpi", dpi)
        got.append(st["sizes"][0][0])
    ok("7 dpi and max-side downscale", got == [720, 1500, 1800], got)
    ok("7 invalid dpi rejected", run(td / "demo-good.pdf", "--dpi", 5).returncode == 2)
    big = td / "demo-big"
    big.mkdir()
    Image.new("RGB", (3600, 2400), "white").save(big / "demo.png")
    run(big, td / "demo-big.md")
    ok("7 large image downscaled", st["sizes"][0] == (1800, 1200))

    # 8. Batch mode & overwrite protection
    bp = td / "demo-batch"
    bp.mkdir()
    for n in ("demo-a.png", "demo-b.png", "demo-a.jpg"):
        Image.new("RGB", (80, 60), "white").save(bp / n)
    jobs_of = lambda *a: [(x[0], x[1]) for x in v.parse_args(list(a))[1]]
    A, B = str(bp / "demo-a.png"), str(bp / "demo-b.png")
    ok("8 batch outputs next to source", jobs_of("--batch", A, B) == [(A, str(bp / "demo-a.md")), (B, str(bp / "demo-b.md"))])
    ok("8 batch + outdir", jobs_of("--batch", "--outdir", "out", A, B) == [(A, "out/demo-a.md"), (B, "out/demo-b.md")])
    ok("8 batch collision disambiguation", jobs_of("--batch", A, str(bp / "demo-a.jpg")) == [(A, str(bp / "demo-a.png.md")), (str(bp / "demo-a.jpg"), str(bp / "demo-a.jpg.md"))])
    r = run("--batch", A, B)
    ok("8 batch executes cleanly", r.returncode == 0 and (bp / "demo-a.md").exists() and (bp / "demo-b.md").exists() and "Fájl 2/2" in r.stdout, r.stdout + r.stderr)
    ok("8 overwrite guard on source file", run(A, B, "--overwrite").returncode == 2 and Path(B).read_bytes().startswith(b"\x89PNG"))
    ok("8 overwrite guard on directory", run(A, str(bp), "--overwrite").returncode == 2)
    r = run(A, str(bp / "demo-info.md"), plan={1: (200, "stop", "OK SLIDE\n\n---\nℹ️ [INFO] 5 min break")})
    ok("8 [INFO] banner stripped to stderr", r.returncode == 0 and "[INFO]" not in (bp / "demo-info.md").read_text() and "[INFO]" in r.stderr)
    ok("8 non-int page arg rejected", run(A, str(bp / "x.md"), "abc").returncode == 2)
    ok("8 extra positional arg rejected", run(A, str(bp / "x.md"), "1", "2", "3").returncode == 2)

    # 9. v5.4 headings, legend, folder mode, counters, headers, footer filter, synthetic PPTX
    o = td / "demo-headings.md"
    run(k, o, plan={1: (200, "stop", "# Title\n\n## Sub\n\n```\n# code\n```\n#hashtag"), 2: (200, "stop", "### Ok")})
    x = o.read_text()
    ok("9 numbered ## N. dia headings", all(f"\n## {i}. dia\n" in x for i in range(1, 5)) and "dia -->" not in x)
    ok("9 inner headings demoted to ###, code intact", "\n### Title\n" in x and "\n#### Sub\n" in x and "\n# code\n" in x and "\n#hashtag" in x and "\n### Ok\n" in x, x)
    ok("9 demote_headings idempotent", v.demote_headings(v.demote_headings("# A\n## B")) == "### A\n#### B")
    ok("9 model-emitted '## 7. dia' demoted", v.demote_headings("## 7. dia\nx").startswith("### 7. dia"))

    # Synthetic legacy comment-style .md resume test (no old script dependency)
    lab, sha = v.short_source_hash(str(k))
    o_leg = td / "demo-v53-compat.md"
    o_leg.write_text(
        f"<!-- diak-to-md-source: {lab} | sha256:{sha} -->\n\n"
        + "".join(f"<!-- {i}. dia -->\n\nOLD {i}\n\n---\n\n" for i in range(1, 4))
    )
    r = run(k, o_leg)
    x = o_leg.read_text()
    ok("9 resumes legacy comment-style .md cleanly", r.returncode == 0 and len(st["prompts"]) == 1 and len(v.parse_existing_md(str(o_leg))[1]) == 4 and x.count("\n## ") == 4, r.stderr)

    run(k / "demo-1.png", td / "demo-leg1.md")
    a = st["prompts"][0]
    run(k / "demo-1.png", td / "demo-leg2.md", "--no-legend")
    b = st["prompts"][0]
    ok("9 formula legend default on, --no-legend disables", "where x is the input" in a and "where x is" not in b)
    ok("9 detailed figure description once", a.count("tengelyek") == 1 and "Figure:" in a and "Ábra:" in a)

    # Folder mode with natural sort (demo-2.pdf before demo-10.pdf)
    m = td / "demo-slides"
    (m / "sub").mkdir(parents=True)
    make_demo_pdf(m / "demo-10.pdf", 2)
    make_demo_pdf(m / "demo-2.pdf", 3)
    make_demo_pdf(m / "sub" / "demo-1.pdf", 1)
    make_demo_pdf(m / ".hidden.pdf", 1)
    make_demo_pdf(m / "~$demo-2.pdf", 1)
    Image.new("RGB", (80, 60)).save(m / "demo-img.png")
    r = run(m)
    ok(
        "9 folder mode: natural order, skips hidden/temp/img",
        r.returncode == 0
        and len(st["prompts"]) == 5
        and r.stdout.index("demo-2.pdf") < r.stdout.index("demo-10.pdf")
        and (m / "demo-2.md").exists()
        and not (m / "sub" / "demo-1.md").exists()
        and not list(m.glob("*hidden*.md")),
        r.stdout + r.stderr,
    )
    ok("9 per-slide line only with --verbose", "[1/" not in r.stdout and "[1/" in run(m / "demo-2.pdf", td / "demo-vb.md", "--verbose").stdout)
    rep_ = (m / v.REPORT_NAME).read_text()
    ok("9 report written", "Állapot: kész\n" in rep_ and "5 dia sikerült, 0 hibás" in rep_ and "demo-10.pdf: kész, 2 új dia" in rep_, rep_)

    # Batch headers contain counts only, NEVER filenames
    run(m, "--overwrite")
    h = st["hdr"]
    ok("9 batch counters accurate", totals() == [f"{i}/5" for i in range(1, 6)] and [q["X-Batch-File"] for q in h] == ["1/2"] * 3 + ["2/2"] * 2, h)
    ok("9 privacy: no filename in HTTP headers", not re.search(r"demo|pdf|slides", json.dumps(h), re.I) and all(set(q) == {"X-Batch-Id", "X-Batch-File", "X-Batch-Slide", "X-Batch-Total"} for q in h))
    ok("9 --no-batch-headers", run(m, "--overwrite", "--no-batch-headers").returncode == 0 and st["hdr"] == [{}] * 5)

    r = run(m, "--recursive", "--outdir", td / "demo-rec-out")
    ok("9 --recursive + --outdir preserves subdirs", r.returncode == 0 and (td / "demo-rec-out/sub/demo-1.md").exists() and (td / "demo-rec-out/demo-2.md").exists())
    r = run(m)
    ok("9 completed folder rerun makes 0 API calls", r.returncode == 0 and not st["prompts"])

    # Same-stem disambiguation (demo-1.pdf + demo-1.odp)
    n = td / "demo-same"
    n.mkdir()
    make_demo_pdf(n / "demo-1.pdf", 1)
    run(n)
    (n / "demo-1.odp").write_bytes(b"x")
    jobs = [(Path(q[0]).name, Path(q[1]).name) for q in v.parse_args([str(n)])[1]]
    ok("9 same stem keeps existing .md with original source", sorted(jobs) == [("demo-1.odp", "demo-1.odp.md"), ("demo-1.pdf", "demo-1.md")], jobs)

    # Repeated footer filter
    pg = [[f"Title {i}", f"unique content {i}", "shared middle", "x" * i, "Demo Department", f"Demo Deck   {i} / 6"] for i in range(1, 7)]
    make_demo_pdf(td / "demo-footer.pdf", 6, pg)
    run(td / "demo-footer.pdf", td / "demo-footer.md")
    q = st["prompts"][2]
    ok("9 repeated footer dropped, content kept", "Demo Department" not in q and "3 / 6" not in q and "Title 3" in q and "unique content 3" in q, q[-300:])

    # Synthetic PPTX inspection without LibreOffice when already complete
    NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
    NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
    NS_SLD = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"

    def make_demo_pptx(path: Path, count: int = 2) -> None:
        ids = "".join(f'<p:sldId id="{256+i}" r:id="rId{i+1}"/>' for i in range(count))
        rels = "".join(f'<Relationship Id="rId{i+1}" Type="{NS_SLD}" Target="slides/slide{i+1}.xml"/>' for i in range(count))
        sld = f'<p:sld xmlns:p="{NS_P}"><p:cSld><p:spTree></p:spTree></p:cSld></p:sld>'
        with zipfile.ZipFile(path, "w") as z:
            z.writestr("ppt/presentation.xml", f'<p:presentation xmlns:p="{NS_P}" xmlns:r="{NS_R}"><p:sldIdLst>{ids}</p:sldIdLst></p:presentation>')
            z.writestr("ppt/_rels/presentation.xml.rels", f'<Relationships xmlns="{NS_REL}">{rels}</Relationships>')
            for i in range(count):
                z.writestr(f"ppt/slides/slide{i+1}.xml", sld)

    px = td / "demo.pptx"
    make_demo_pptx(px, 2)
    lab, sha = v.short_source_hash(str(px))
    md = td / "demo.md"
    md.write_text(f"<!-- diak-to-md-source: {lab} | sha256:{sha} -->\n\n## 1. dia\n\nA\n\n---\n\n## 2. dia\n\nB\n\n---\n\n")
    lo_hits: list[int] = []
    real_lo = v.convert_office_to_pdf
    v.convert_office_to_pdf = lambda *a, **k: lo_hits.append(1) or (_ for _ in ()).throw(RuntimeError("LibreOffice disabled in test"))
    try:
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            rc_ok = v.main(["--url", URL, str(px), str(md)])
        ok("9 complete demo.pptx skips LibreOffice", rc_ok == 0 and lo_hits == [] and len(v.inspect_pptx_slides(str(px))) == 2)
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            rc_miss = v.main(["--url", URL, str(px), str(td / "demo-missing.md")])
        ok("9 incomplete demo.pptx invokes LibreOffice", rc_miss == 1 and lo_hits == [1])
    finally:
        v.convert_office_to_pdf = real_lo

srv.shutdown()
print(f"ALL OFFLINE TESTS PASSED ({passed})")
