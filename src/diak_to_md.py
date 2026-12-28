#!/usr/bin/env python3
"""PDF / PPT / PPTX / ODP / kép előadás-diák -> akadálymentes Markdown (+LaTeX) helyi Vision API-val (v5.4).

Főbb újdonságok a v5.4-ben (képernyőolvasó-használati visszajelzések alapján):
  - Minden dia számozott címsorral kezdődik: "## 5. dia". A dián belüli címsorok
    ### szinttől indulnak. A korábbi, megjegyzéses .md fájlok folytathatók.
  - A képletek után rövid, szavas jelmagyarázat (kikapcsolás: --no-legend).
  - Részletes ábraleírás alapból. Az --accessible már nem kell, de elfogadja.
  - Egész mappa: a benne lévő összes pptx, ppt, odp és pdf, előadásonként egy .md.
  - Kevesebb sor futás közben: fájlonként egy, és 10 percenként haladás a hátralévő
    idővel. Diánkénti sorok: --verbose.
  - Több fájlnál a diak-to-md-jelentes.txt minden dia után frissül, bármikor olvasható.
  - Az ismétlődő lábléc nem kerül a segédletbe.
  - Ha a szerver tartósan nem válaszol (például éjszakai leállás), a futás megáll,
    a kész diák megmaradnak, és ugyanaz a parancs onnan folytatja.

Adatvédelem: a kérések fejlécében számlálók mennek a szervernek (hányadik fájl és dia,
összesen mennyi), hogy ott is látszódjon a haladás. Fájlnév nem.
Kikapcsolás: --no-batch-headers.

Használat:
  diak_to_md.py demo.pptx
  diak_to_md.py demo.pptx demo.md 1 3
  diak_to_md.py demo-slides/
  diak_to_md.py demo-slides/ --recursive --outdir demo-notes/
  diak_to_md.py demo-images/ demo.md
  diak_to_md.py --batch demo-1.pptx demo-2.pptx
"""

from __future__ import annotations

import argparse
import base64
import datetime
import hashlib
import http.client
import json
import os
import pathlib
import posixpath
import re
import shutil
import subprocess
import sys
import tempfile
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
import uuid
import xml.etree.ElementTree as ET
import zipfile
from concurrent.futures import ThreadPoolExecutor
from typing import Any

LIBREOFFICE_EXTS = {".ppt", ".pptx", ".odp"}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp"}
PDF_EXTS = {".pdf"}
DECK_EXTS = PDF_EXTS | LIBREOFFICE_EXTS
SUPPORTED_FILE_EXTS = DECK_EXTS | IMAGE_EXTS
DEFAULT_MODEL = "default"  # csak akkor kell, ha a szerver modellistája nem olvasható; felülírás: LLM_MODEL
# Vesszővel elválasztott modellnevek, amelyek nem látnak képet (ha a szerver ezt nem jelzi magától)
TEXT_ONLY_MODELS = {m.strip() for m in os.environ.get("LLM_TEXT_ONLY_MODELS", "").split(",") if m.strip()}
HINT_MAX = 6000
NO_RETRY_AFTER_SEC = 240  # ennyi futas utan az ujrakezdes csak foglalna a szervert
FORMULA_PLACEHOLDER = "[képlet: a képről olvasd]"
MAX_SERVER_FAILS = 3      # ennyi egymas utani szerverhibas dia utan megall a futas
STATUS_EVERY_SEC = 600
REPORT_NAME = "diak-to-md-jelentes.txt"
VIDEO_NOTE = "Videó: ezen a dián beágyazott videó van, a tartalma nincs feldolgozva."
RETRYABLE_HTTP = {408, 429, 500, 502, 503, 504}
MIME_BY_EXT = {
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".webp": "image/webp",
}

SOURCE_MARKER_RE = re.compile(
    r"^<!--\s*diak-to-md-source:\s*(.*?)\s*\|\s*sha256:([0-9a-f]{12})\s*-->\s*$",
    re.MULTILINE,
)
SLIDE_BLOCK_RE = re.compile(
    r"^(?:<!--\s*(\d+)\.\s*dia\s*-->|##\s*(\d+)\.\s*dia\s*)$",
    re.MULTILINE,
)
ERR_BLOCK_RE = re.compile(
    r"^(?:<!--\s*(\d+)\.\s*dia:\s*HIBA\s*-->|##\s*(\d+)\.\s*dia\s*—\s*HIBA\s*)$",
    re.MULTILINE,
)

BASE_PROMPT = (
    "Alakítsd át ezt az előadás-diát tiszta, pontos Markdown formátumba. "
    "A kimenet nyelve egyezzen meg a dia nyelvével: ha a dia angol, a Markdown is angol; "
    "ha magyar, akkor magyar. Ne fordítsd a szöveget. "
    "Minden képletet, szimbólumot és egyenlőséget írj át szabványos LaTeX ($...$ / $$...$$) formátumba; "
    "egyik képletet se hagyd ki. "
    "Két- vagy többhasábos elrendezésnél hasábonként, fentről lefelé olvasd a diát. "
    "Minden definíciót a hozzá tartozó képlettel együtt, egyetlen blokkban tarts; "
    "ne párosítsd a bal hasáb címét vagy definícióját a jobb hasáb képletével. "
    "Az ismétlődő fejléceket, lábléceket (egyetem neve, dátum, oldalszám) hagyd ki. "
    "Minden ábráról, diagramról, grafikonról és kézzel rajzolt jegyzetről írj informatív leírást a dia nyelvén "
    "egy képernyőolvasóval tanuló hallgatónak (tengelyek, görbék vagy halmazok, nyilak, fő összefüggések, "
    "kulcsfeliratok), ábránként külön bekezdésben. A bekezdés angol dián így kezdődjön: Figure: — magyar dián így: Ábra: "
    "A leírást közvetlenül annak a fogalomnak a szövege és képletei után tedd, amelyet az ábra szemléltet, "
    "ne a dia végére gyűjtsd. Csak azt írd le, ami tényleg látszik; ha nincs ábra, ne írj ilyen bekezdést. "
)
LEGEND_PROMPT = (
    "Minden képlet vagy összetartozó képletcsoport után közvetlenül, egyetlen rövid mondatban magyarázd meg "
    "a benne szereplő jeleket a dia nyelvén, angol dián where, magyar dián ahol kezdettel. "
    "Példa: $f(x)=x^2$ where x is the input variable of the function. "
    "Csak olyan jelentést írj, amely a diából kiderül, vagy szokásos matematikai jel; "
    "amelyik jel jelentése bizonytalan, azt hagyd ki, ne találgass. "
    "Amit a dia vagy egy korábbi mondat már megmagyarázott, azt ne ismételd. "
    "Az ábraleírásokon és a jelmagyarázaton kívül csak a dián szereplő tartalmat add vissza, extra magyarázat nélkül."
)
NO_LEGEND_PROMPT = (
    "Az ábraleírásokon kívül csak a dián szereplő tartalmat add vissza, extra magyarázat nélkül."
)

class RunAborted(Exception):
    """Az egesz futast le kell allitani (modellvaltas, zart alagut, leallt szerver)."""


class ServerTrouble(RuntimeError):
    """A dia a szerver hibaja miatt maradt ki, nem a tartalma miatt."""


# ---------------------------------------------------------------------------
# Alapsegedek
# ---------------------------------------------------------------------------

def natural_key(name: str) -> list:
    return [int(p) if p.isdigit() else p.lower() for p in re.split(r"(\d+)", name)]


def format_ranges(nums: list[int]) -> str:
    ordered = sorted(set(nums))
    if not ordered:
        return ""
    pieces = []
    start = prev = ordered[0]
    for n in ordered[1:]:
        if n == prev + 1:
            prev = n
            continue
        pieces.append(f"{start}–{prev}" if start != prev else str(start))
        start = prev = n
    pieces.append(f"{start}–{prev}" if start != prev else str(start))
    return ", ".join(pieces)


# A szerver bannere emojival indul, pl. "⚠️ [SZERVER 23:30] ..."; betu nem allhat a jelolo elott (az ℹ a \w szerint betu)
BANNER_RE = re.compile(r"(?:[^\w\[]|ℹ){0,8}\[(?:SZERVER|INFO)\b")


def strip_notice_banner(text: str) -> str:
    """Csak az utolso, jelolovel kezdodo blokkot vagja le."""
    head, sep, tail = text.rpartition("\n\n---\n")
    if sep and BANNER_RE.match(tail.strip()):
        print(f"Szerver értesítés: {tail.strip()}", file=sys.stderr, flush=True)
        return head.strip()
    return text.strip()


def demote_headings(body: str) -> str:
    """A dian beluli cimsorok ### szinttol, az egymashoz viszonyitott szintek megtartasaval."""
    lines = body.split("\n")
    found: list[tuple[int, int]] = []
    fence = ""
    for i, ln in enumerate(lines):
        mark = re.match(r" {0,3}(```+|~~~+)", ln)
        if mark:
            if not fence:
                fence = mark.group(1)[:3]
            elif mark.group(1).startswith(fence):
                fence = ""
            continue
        m = re.match(r"(#{1,6})(?=\s)", ln)
        if m and not fence:
            found.append((i, len(m.group(1))))
    shift = 3 - min((lvl for _, lvl in found), default=3)
    if shift > 0:
        for i, lvl in found:
            lines[i] = "#" * min(6, lvl + shift) + lines[i][lvl:]
    return "\n".join(lines)


def human_time(sec: float) -> str:
    minutes = max(1, round(sec / 60))
    if minutes < 60:
        return f"{minutes} perc"
    return f"{minutes // 60} óra {minutes % 60} perc"


def normalize_math_unicode(text: str) -> str:
    """Pontos Unicode Mathematical Alphanumeric -> ASCII / gorog lekepezes."""
    out = []
    for ch in text:
        cp = ord(ch)
        if 0x1D400 <= cp <= 0x1D419:    # Bold A-Z
            out.append(chr(ord("A") + (cp - 0x1D400)))
        elif 0x1D41A <= cp <= 0x1D433:  # Bold a-z
            out.append(chr(ord("a") + (cp - 0x1D41A)))
        elif 0x1D434 <= cp <= 0x1D44D:  # Italic A-Z
            out.append(chr(ord("A") + (cp - 0x1D434)))
        elif 0x1D44E <= cp <= 0x1D467:  # Italic a-z
            out.append(chr(ord("a") + (cp - 0x1D44E)))
        elif 0x1D468 <= cp <= 0x1D481:  # Bold Italic A-Z
            out.append(chr(ord("A") + (cp - 0x1D468)))
        elif 0x1D482 <= cp <= 0x1D49B:  # Bold Italic a-z
            out.append(chr(ord("a") + (cp - 0x1D482)))
        elif 0x1D6E2 <= cp <= 0x1D6FA:  # Italic Greek upper Alpha-Omega
            out.append(chr(0x0391 + (cp - 0x1D6E2)))
        elif 0x1D6FC <= cp <= 0x1D714:  # Italic Greek lower alpha-omega (1D6FC=alpha, 1D702=eta, 1D707=mu, 1D70B=pi)
            out.append(chr(0x03B1 + (cp - 0x1D6FC)))
        elif cp == 0x1D715:
            out.append("∂")
        elif cp in (0x1D716, 0x1D750):
            out.append("ε")
        elif cp in (0x1D717, 0x1D751):
            out.append("ϑ")
        elif cp in (0x1D719, 0x1D753):
            out.append("φ")
        elif cp == 0x1D71B:
            out.append("ϖ")
        elif 0x1D736 <= cp <= 0x1D74E:  # Bold Italic Greek lower
            out.append(chr(0x03B1 + (cp - 0x1D736)))
        elif 0x1D7CE <= cp <= 0x1D7FF:  # Math digits (bold/double-struck/sans/mono)
            out.append(chr(ord("0") + ((cp - 0x1D7CE) % 10)))
        elif ch == "\u210e":
            out.append("h")
        elif ch == "\u00a0":
            out.append(" ")
        elif 0x1D400 <= cp <= 0x1D7FF:  # minden mas matematikai betustilus
            out.append(unicodedata.normalize("NFKC", ch))
        else:
            out.append(ch)
    return "".join(out)


def short_source_hash(src: str) -> tuple[str, str]:
    """(basename, sha256[:12]) fajlra vagy kepes mappara."""
    label = os.path.basename(src.rstrip("/\\"))
    h = hashlib.sha256()
    if os.path.isdir(src):
        for p in list_image_files(src):
            st = os.stat(p)
            h.update(f"{os.path.basename(p)}:{st.st_size}:{int(st.st_mtime)}\n".encode("utf-8"))
    else:
        with open(src, "rb") as fh:
            for chunk in iter(lambda: fh.read(1024 * 1024), b""):
                h.update(chunk)
    return label, h.hexdigest()[:12]


def check_pdftoppm_jpegopt() -> bool:
    try:
        res = subprocess.run(["pdftoppm", "-h"], capture_output=True, text=True, timeout=5)
        return "-jpegopt" in (res.stdout + res.stderr)
    except Exception:
        return False


def mime_for(path: str) -> str:
    return MIME_BY_EXT.get(os.path.splitext(path)[1].lower(), "application/octet-stream")


def list_image_files(dirpath: str) -> list[str]:
    found = []
    for name in os.listdir(dirpath):
        if name.startswith("."):
            continue
        p = os.path.join(dirpath, name)
        if os.path.isfile(p) and os.path.splitext(name)[1].lower() in IMAGE_EXTS:
            found.append(p)
    found.sort(key=lambda p: natural_key(os.path.basename(p)))
    return found


# ---------------------------------------------------------------------------
# PPTX XML (+oMath!) es pdftotext szoveghint (0 ekstra pip csomag!)
# ---------------------------------------------------------------------------

def _xml_local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


class UnsupportedMath(Exception):
    pass


LATEX_SYMBOLS = {
    "{": r"\{", "}": r"\}", "%": r"\%", "#": r"\#", "&": r"\&",
    "∈": r"\in ", "∉": r"\notin ", "∋": r"\ni ", "∪": r"\cup ", "∩": r"\cap ",
    "⊂": r"\subset ", "⊆": r"\subseteq ", "⊃": r"\supset ", "⊇": r"\supseteq ",
    "∅": r"\emptyset ", "Ø": r"\emptyset ", "∖": r"\setminus ",
    "∀": r"\forall ", "∃": r"\exists ", "¬": r"\neg ", "∧": r"\wedge ", "∨": r"\vee ",
    "≤": r"\le ", "≥": r"\ge ", "≠": r"\ne ", "≈": r"\approx ", "≡": r"\equiv ",
    "→": r"\to ", "⇒": r"\Rightarrow ", "⇔": r"\Leftrightarrow ", "↔": r"\leftrightarrow ",
    "↦": r"\mapsto ", "∞": r"\infty ", "∂": r"\partial ", "∇": r"\nabla ",
    "×": r"\times ", "⋅": r"\cdot ", "∙": r"\cdot ", "·": r"\cdot ", "∘": r"\circ ", "±": r"\pm ",
    "∑": r"\sum ", "∏": r"\prod ", "∫": r"\int ", "⋃": r"\bigcup ", "⋂": r"\bigcap ",
    "…": r"\dots ", "⋯": r"\cdots ", "−": "-",
    "⌈": r"\lceil ", "⌉": r"\rceil ", "⌊": r"\lfloor ", "⌋": r"\rfloor ",
    "⟨": r"\langle ", "⟩": r"\rangle ", "〈": r"\langle ", "〉": r"\rangle ", "‖": r"\| ",
    "α": r"\alpha ", "β": r"\beta ", "γ": r"\gamma ", "δ": r"\delta ", "ε": r"\varepsilon ",
    "ϵ": r"\epsilon ", "ζ": r"\zeta ", "η": r"\eta ", "θ": r"\theta ", "ϑ": r"\vartheta ",
    "ι": r"\iota ", "κ": r"\kappa ", "λ": r"\lambda ", "μ": r"\mu ", "µ": r"\mu ", "ν": r"\nu ",
    "ξ": r"\xi ", "π": r"\pi ", "ρ": r"\rho ", "σ": r"\sigma ", "τ": r"\tau ", "υ": r"\upsilon ",
    "φ": r"\varphi ", "ϕ": r"\phi ", "χ": r"\chi ", "ψ": r"\psi ", "ω": r"\omega ",
    "Γ": r"\Gamma ", "Δ": r"\Delta ", "∆": r"\Delta ", "Θ": r"\Theta ", "Λ": r"\Lambda ",
    "Ξ": r"\Xi ", "Π": r"\Pi ", "Σ": r"\Sigma ", "Φ": r"\Phi ", "Ψ": r"\Psi ", "Ω": r"\Omega ",
}
ACCENTS = {
    "\u0305": "overline", "\u0304": "overline", "\u00af": "overline", "\u203e": "overline",
    "\u0302": "hat", "^": "hat", "\u0303": "tilde", "~": "tilde",
    "\u0307": "dot", "\u0308": "ddot", "\u030c": "check", "\u20d7": "vec",
}
OMML_IGNORED = {"ctrlPr", "rPr", "argPr"}


def _latex_text(text: str) -> str:
    return "".join(LATEX_SYMBOLS.get(ch, ch) for ch in normalize_math_unicode(text))


def _child(elem: ET.Element, name: str) -> ET.Element | None:
    return next((c for c in elem if _xml_local(c.tag) == name), None)


def _prop(elem: ET.Element, prop: str, default: str) -> str:
    """Pl. <m:dPr><m:begChr m:val="["/></m:dPr>. A letezo, ures val is ertek."""
    pr = _child(elem, _xml_local(elem.tag) + "Pr")
    node = _child(pr, prop) if pr is not None else None
    if node is None:
        return default
    return next((v for k, v in node.attrib.items() if _xml_local(k) == "val"), default)


def _flag(elem: ET.Element, prop: str) -> bool:
    pr = _child(elem, _xml_local(elem.tag) + "Pr")
    return pr is not None and _child(pr, prop) is not None and _prop(elem, prop, "1") in ("1", "on", "true")


def _part(elem: ET.Element, name: str) -> str:
    node = _child(elem, name)
    if node is None:
        raise UnsupportedMath(f"{_xml_local(elem.tag)}/{name}")
    return omml_children(node).strip()


def omml_children(elem: ET.Element) -> str:
    return "".join(omml_to_latex(c) for c in elem if _xml_local(c.tag) not in OMML_IGNORED)


def omml_to_latex(elem: ET.Element) -> str:
    """OMML -> LaTeX. Ismeretlen elemnel UnsupportedMath: inkabb semmi, mint hamis keplet."""
    tag = _xml_local(elem.tag)
    if tag in ("oMath", "e", "box", "borderBox"):
        return "".join(
            omml_to_latex(c) for c in elem
            if _xml_local(c.tag) not in OMML_IGNORED | {"boxPr", "borderBoxPr"}
        )
    if tag == "oMathPara":
        return " ".join(omml_to_latex(c) for c in elem if _xml_local(c.tag) == "oMath")
    if tag == "r":
        out = []
        for c in elem:
            loc = _xml_local(c.tag)
            if loc == "t":
                out.append(_latex_text(c.text or ""))
            elif loc == "br":
                out.append(" ")
            elif loc != "rPr":
                raise UnsupportedMath(loc)
        return "".join(out)
    if tag == "d":
        beg, end = _prop(elem, "begChr", "("), _prop(elem, "endChr", ")")
        sep = _latex_text(_prop(elem, "sepChr", "|"))
        parts = [omml_children(c) for c in elem if _xml_local(c.tag) == "e"]
        return _latex_text(beg) + sep.join(parts) + _latex_text(end)
    if tag == "sSub":
        return f"{{{_part(elem, 'e')}}}_{{{_part(elem, 'sub')}}}"
    if tag == "sSup":
        return f"{{{_part(elem, 'e')}}}^{{{_part(elem, 'sup')}}}"
    if tag == "sSubSup":
        return f"{{{_part(elem, 'e')}}}_{{{_part(elem, 'sub')}}}^{{{_part(elem, 'sup')}}}"
    if tag == "sPre":
        return f"{{}}_{{{_part(elem, 'sub')}}}^{{{_part(elem, 'sup')}}}{{{_part(elem, 'e')}}}"
    if tag == "acc":
        mark = _prop(elem, "chr", "\u0302")
        if mark in ("\u033f", "\u2017"):  # kettos vonal, pl. kettos komplementer
            return f"\\overline{{\\overline{{{_part(elem, 'e')}}}}}"
        name = ACCENTS.get(mark)
        if not name:
            raise UnsupportedMath("acc")
        return f"\\{name}{{{_part(elem, 'e')}}}"
    if tag == "bar":
        name = "overline" if _prop(elem, "pos", "bot") == "top" else "underline"
        return f"\\{name}{{{_part(elem, 'e')}}}"
    if tag == "f":
        num, den = _part(elem, "num"), _part(elem, "den")
        kind = _prop(elem, "type", "bar")
        if kind == "noBar":
            return f"{{{num} \\atop {den}}}"
        if kind == "lin":
            return f"{{{num}}}/{{{den}}}"
        return f"\\frac{{{num}}}{{{den}}}"
    if tag == "rad":
        deg = _child(elem, "deg")
        degree = "" if deg is None or _flag(elem, "degHide") else omml_children(deg).strip()
        return f"\\sqrt{f'[{degree}]' if degree else ''}{{{_part(elem, 'e')}}}"
    if tag == "nary":
        out = _latex_text(_prop(elem, "chr", "∫")).strip()
        for name, mark in (("sub", "_"), ("sup", "^")):
            node = _child(elem, name)
            text = "" if node is None or _flag(elem, name + "Hide") else omml_children(node).strip()
            if text:
                out += f"{mark}{{{text}}}"
        return f"{out} {_part(elem, 'e')}"
    if tag == "func":
        return f"{_part(elem, 'fName')} {_part(elem, 'e')}"
    if tag == "limLow":
        return f"\\underset{{{_part(elem, 'lim')}}}{{{_part(elem, 'e')}}}"
    if tag == "limUpp":
        return f"\\overset{{{_part(elem, 'lim')}}}{{{_part(elem, 'e')}}}"
    if tag == "m":
        rows = [
            " & ".join(omml_children(e).strip() for e in row if _xml_local(e.tag) == "e")
            for row in elem if _xml_local(row.tag) == "mr"
        ]
        return "\\begin{matrix}" + r" \\ ".join(rows) + "\\end{matrix}"
    if tag == "eqArr":
        rows = [omml_children(e).strip() for e in elem if _xml_local(e.tag) == "e"]
        return "\\begin{matrix}" + r" \\ ".join(rows) + "\\end{matrix}"
    raise UnsupportedMath(tag)


def _walk(elem: ET.Element):
    """Melysegi bejaras az mc:Fallback agak (ketszerezett tartalom) nelkul."""
    yield elem
    for c in elem:
        if _xml_local(c.tag) != "Fallback":
            yield from _walk(c)


def _extract_para_text(para: ET.Element) -> str:
    """Egy a:p bekezdes szovege; a kepletek $...$ LaTeX-kent."""
    parts: list[str] = []

    def visit(node: ET.Element) -> None:
        for c in node:
            loc = _xml_local(c.tag)
            if loc in ("oMath", "oMathPara"):
                try:
                    tex = re.sub(r"\s+", " ", omml_to_latex(c)).strip()
                    tex = re.sub(r" (or|and|if|then|vagy|és|ha) (?=\S)", r"\\text{ \1 }", tex)
                    parts.append(f"${tex}$" if tex else "")
                except UnsupportedMath:
                    parts.append(FORMULA_PLACEHOLDER)
            elif loc in ("r", "fld"):
                if loc == "fld" and c.get("type") == "slidenum":
                    continue
                rpr, t = _child(c, "rPr"), _child(c, "t")
                text = normalize_math_unicode((t.text or "") if t is not None else "")
                shift = rpr.get("baseline", "0") if rpr is not None else "0"
                if text.strip() and shift.rstrip("%") not in ("0", ""):
                    text = f"{'_' if shift.startswith('-') else '^'}{{{text}}}"
                parts.append(text)
            elif loc == "br":
                parts.append("\n")
            elif loc not in ("Fallback", "pPr", "endParaRPr"):
                visit(c)

    visit(para)
    return "".join(parts).strip()


def _para_lines(root: ET.Element) -> list[str]:
    lines = [_extract_para_text(el) for el in _walk(root) if _xml_local(el.tag) == "p"]
    return [ln for ln in lines if ln]


def _slide_lines(root: ET.Element) -> list[str]:
    """A dia bekezdesei, a cim-helyorzo szovegevel az elejen."""
    title: list[str] = []
    footer: list[str] = []
    for sp in _walk(root):
        if _xml_local(sp.tag) != "sp":
            continue
        kinds = {x.get("type") for x in _walk(sp) if _xml_local(x.tag) == "ph"}
        if kinds & {"title", "ctrTitle"}:
            title += _para_lines(sp)
        elif kinds & {"ftr", "dt", "sldNum"}:
            footer += _para_lines(sp)
    rest = _para_lines(root)
    for ln in title:
        if ln in rest:
            rest.remove(ln)
    for ln in footer:  # hatulrol, hogy azonos szovegu tartalmi sor ne vesszen el
        if ln in rest:
            del rest[len(rest) - 1 - rest[::-1].index(ln)]
    return title + rest


def _has_drawn_shape(root: ET.Element) -> bool:
    """Beepitett alakzat (ellipszis, nyil, folyamatabra...) vagy kitoltott/keretezett ures teglalap."""
    for sp in _walk(root):
        if _xml_local(sp.tag) != "sp":
            continue
        props = _child(sp, "spPr")
        geom = _child(props, "prstGeom") if props is not None else None
        if geom is None:
            continue
        if geom.get("prst") != "rect":
            return True
        if not _para_lines(sp) and any(_child(props, n) is not None for n in ("solidFill", "gradFill", "ln")):
            return True
    return False


def _rels(z: zipfile.ZipFile, names: set[str], part: str) -> dict[str, tuple[str, str]]:
    """rId -> (tipus vege, teljes ut a zipben)."""
    base, fname = posixpath.split(part)
    rname = f"{base}/_rels/{fname}.rels"
    out: dict[str, tuple[str, str]] = {}
    if rname not in names:
        return out
    for r in ET.fromstring(z.read(rname)):
        if r.get("TargetMode") == "External":
            continue
        target = r.get("Target", "")
        path = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(base, target))
        out[r.get("Id", "")] = (r.get("Type", "").rsplit("/", 1)[-1], path)
    return out


def inspect_pptx_slides(pptx_path: str, include_hidden: bool = False) -> dict[int, dict[str, Any]]:
    """Diak a bemutato sorrendjeben, 1-tol szamozva (alapbol a rejtettek nelkul, mint a PDF-ben)."""
    info: dict[int, dict[str, Any]] = {}
    with zipfile.ZipFile(pptx_path) as z:
        names = set(z.namelist())
        pres_rels = _rels(z, names, "ppt/presentation.xml")
        order = []
        for el in ET.fromstring(z.read("ppt/presentation.xml")).iter():
            if _xml_local(el.tag) == "sldId":
                rid = next((v for k, v in el.attrib.items() if k.endswith("}id")), "")
                order.append(pres_rels[rid][1])
        for sname in order:
            xml_bytes = z.read(sname)
            root = ET.fromstring(xml_bytes)
            if root.get("show") in ("0", "false") and not include_hidden:
                continue
            xml_str = xml_bytes.decode("utf-8", "replace")
            has_math = "oMath" in xml_str
            has_pic = ("<p:pic" in xml_str) or (":blip " in xml_str) or ("oleObj" in xml_str)
            has_tbl = "<a:tbl" in xml_str
            has_chart = "drawingml/2006/chart" in xml_str
            has_diagram = "drawingml/2006/diagram" in xml_str
            # Vonal, nyil, szabadkezi alakzat: a sima szoveg nem adna vissza a tartalmat
            has_shape = ("<p:cxnSp" in xml_str) or ("<a:custGeom" in xml_str) or _has_drawn_shape(root)

            rels = _rels(z, names, sname)
            has_ink = any("/ink/" in path for _, path in rels.values())
            has_video = "videoFile" in xml_str or any(kind == "video" for kind, _ in rels.values())
            lines = _slide_lines(root)
            notes_lines: list[str] = []
            for kind, path in rels.values():
                if kind == "notesSlide" and path in names:
                    notes_lines = [t for t in _para_lines(ET.fromstring(z.read(path))) if not t.isdigit()]

            text = "\n".join(lines).strip()
            pure_text = (
                not (has_math or has_pic or has_ink or has_chart or has_diagram or has_tbl or has_shape)
                and len(text) >= 15
            )
            info[len(info) + 1] = {
                "part": sname,
                "text": text,
                "lines": lines,
                "notes": "\n".join(notes_lines).strip(),
                "has_math": has_math,
                "has_visual": has_pic or has_ink or has_chart or has_diagram or has_shape,
                "has_table": has_tbl,
                "has_video": has_video,
                "pure_text": pure_text,
            }
    return info


def mask_formula_lines(text: str) -> str:
    """A pdftotext elvesziti a felulvonast es az indexet, ezert a kepletgyanus sor kimarad."""
    out: list[str] = []
    for ln in text.splitlines():
        suspicious = any(
            unicodedata.category(ch) == "Sm" or 0x0370 <= ord(ch) <= 0x03FF
            or 0x1D400 <= ord(ch) <= 0x1D7FF or 0x0300 <= ord(ch) <= 0x036F
            or 0xE000 <= ord(ch) <= 0xF8FF
            for ch in ln
        )
        if not suspicious:
            out.append(ln)
        elif not out or out[-1] != FORMULA_PLACEHOLDER:
            out.append(FORMULA_PLACEHOLDER)
    return "\n".join(out)


def clip_hint(text: str) -> str:
    """Sorhataron vag, hogy ne maradjon felbevagott keplet."""
    if len(text) <= HINT_MAX:
        return text
    head = text[:HINT_MAX]
    return head[:head.rfind("\n") + 1] + "[a segédlet itt véget ér, a többit a képről olvasd]"


def pdf_page_texts(pdf_path: str) -> list[str]:
    """Az osszes oldal szovege, oldalankent."""
    if not shutil.which("pdftotext"):
        return []
    try:
        res = subprocess.run(
            ["pdftotext", "-layout", pdf_path, "-"],
            capture_output=True, text=True, errors="replace", timeout=120,
        )
    except (OSError, subprocess.SubprocessError):
        return []
    return res.stdout.split("\f")[:-1] if res.returncode == 0 else []


def _edge_lines(page: str) -> list[tuple[int, tuple[str, str]]]:
    """Az oldal elso 2 es utolso 3 rovid sora: (sorindex, (hely, szoveg))."""
    rows = page.splitlines()
    idx = [i for i, ln in enumerate(rows) if ln.strip()]
    out = []
    for place, chosen in (("fent", idx[:2]), ("lent", idx[-3:])):
        for i in chosen:
            text = re.sub(r"\s+", " ", rows[i]).strip()
            if len(text) <= 100:
                # oldalszam csak lent lehet; fent a "Pelda 1", "Pelda 2" cim nem ismetles
                out.append((i, (place, re.sub(r"\d+", "#", text) if place == "lent" else text)))
    return out


def drop_repeated_lines(pages: list[str]) -> list[str]:
    """Az a szelso sor, amely a diak legalabb 60%-an ugyanott ismetlodik, fejlec vagy lablec."""
    if len(pages) < 4:
        return pages
    count: dict[tuple[str, str], int] = {}
    for page in pages:
        for key in {k for _, k in _edge_lines(page)}:
            count[key] = count.get(key, 0) + 1
    repeated = {k for k, n in count.items() if n >= 0.6 * len(pages)}
    out = []
    for page in pages:
        drop = {i for i, k in _edge_lines(page) if k in repeated}
        out.append("\n".join(ln for i, ln in enumerate(page.splitlines()) if i not in drop))
    return out


def pdf_hint(page: str) -> str:
    return normalize_math_unicode(mask_formula_lines(page)).strip()


def fast_lines_to_md(lines: list[str]) -> str:
    if not lines:
        return ""
    out = [f"# {lines[0]}", ""]
    out.extend(f"* {ln}" for ln in lines[1:])
    return "\n".join(out)


# ---------------------------------------------------------------------------
# Kimeneti Markdown kezelese (forras-ellenorzes + atomi iras + rendezett diak)
# ---------------------------------------------------------------------------

def parse_existing_md(path: str) -> tuple[tuple[str, str] | None, dict[int, str], dict[int, str]]:
    """Visszaad: (source_meta_or_None, ok_slides, err_slides)."""
    text = pathlib.Path(path).read_text(encoding="utf-8", errors="replace")
    sm = SOURCE_MARKER_RE.search(text)
    meta = (sm.group(1).strip(), sm.group(2)) if sm else None

    # Keresd az osszes dia-blokkot (normal + HIBA)
    markers = []
    for m in SLIDE_BLOCK_RE.finditer(text):
        markers.append((m.start(), m.end(), int(m.group(1) or m.group(2)), False))
    for m in ERR_BLOCK_RE.finditer(text):
        markers.append((m.start(), m.end(), int(m.group(1) or m.group(2)), True))
    markers.sort(key=lambda x: x[0])

    ok_slides: dict[int, str] = {}
    err_slides: dict[int, str] = {}
    for i, (_, end_pos, snum, is_err) in enumerate(markers):
        nxt_start = markers[i + 1][0] if i + 1 < len(markers) else len(text)
        body = text[end_pos:nxt_start].strip()
        if body.endswith("---"):
            body = body[:-3].rstrip()
        if is_err:
            err_slides[snum] = body
        else:
            ok_slides[snum] = body
            err_slides.pop(snum, None)
    return meta, ok_slides, err_slides


def load_existing_state(
    path: str,
    overwrite: bool,
    force_merge: bool,
    src_meta: tuple[str, str],
) -> tuple[dict[int, str], dict[int, str]]:
    """(ok_slides, failed_placeholders) betoltese folytatashoz."""
    if overwrite or not os.path.isfile(path):
        return {}, {}
    text = pathlib.Path(path).read_text(encoding="utf-8", errors="replace")
    if not text.strip():
        return {}, {}
    old_meta, ok_slides, err_slides = parse_existing_md(path)
    if not ok_slides and not err_slides:
        raise RuntimeError(
            f"A kimeneti fájl már létezik, de nincs benne <!-- N. dia --> vagy ## N. dia jelölő: {path}\n"
            "Adj meg másik kimeneti nevet, vagy írd felül a --overwrite kapcsolóval."
        )
    if not force_merge:
        if old_meta is None:
            raise RuntimeError(
                f"A(z) {path} korábbi változattal (v1-v4) készült, ezért nem tudom ellenőrizni, "
                f"hogy ebből a forrásból való-e: {src_meta[0]}.\n"
                "Ha ugyanaz az előadás, folytasd a --force-merge kapcsolóval. "
                "Ha nem, adj meg másik kimeneti nevet."
            )
        if old_meta[1] != src_meta[1]:
            raise RuntimeError(
                f"A(z) {path} másik forrásból készült: "
                f"{old_meta[0]} (sha256:{old_meta[1]}), mostani: {src_meta[0]} (sha256:{src_meta[1]}).\n"
                "Ha szándékos: --force-merge. Újrakezdés: --overwrite."
            )
    return ok_slides, err_slides


def write_slides_atomic(
    path: str,
    ok_slides: dict[int, str],
    err_slides: dict[int, str],
    src_meta: tuple[str, str],
) -> None:
    dest = os.path.abspath(path)
    os.makedirs(os.path.dirname(dest), exist_ok=True)
    tmp = dest + ".tmp"
    all_nums = sorted(set(ok_slides) | set(err_slides))
    try:
        with open(tmp, "w", encoding="utf-8") as fh:
            fh.write(f"<!-- diak-to-md-source: {src_meta[0]} | sha256:{src_meta[1]} -->\n\n")
            for num in all_nums:
                if num in ok_slides:
                    hdr = f"## {num}. dia"
                    body = demote_headings(ok_slides[num].strip())
                else:
                    hdr = f"## {num}. dia — HIBA"
                    body = err_slides[num].strip()
                fh.write(f"{hdr}\n\n{body}\n\n---\n\n")
            fh.flush()
            os.fsync(fh.fileno())
        os.replace(tmp, dest)
    except Exception:
        try:
            if os.path.exists(tmp):
                os.unlink(tmp)
        except OSError:
            pass
        raise


# ---------------------------------------------------------------------------
# Modellfelismeres & Keep-Alive kliens
# ---------------------------------------------------------------------------

def detect_active_model(llm_url: str) -> str:
    env_model = os.environ.get("LLM_MODEL", "").strip()
    if env_model:
        return env_model

    req = urllib.request.Request(f"{llm_url}/v1/models", method="GET")
    waits = [5, 10, 20, 30]
    while True:
        try:
            with urllib.request.urlopen(req, timeout=10) as resp:
                data = json.load(resp)
            break
        except urllib.error.HTTPError as exc:
            if exc.code not in (502, 503, 504):
                print(f"FIGYELEM: a modellista nem olvasható (HTTP {exc.code}), ezt kérem: {DEFAULT_MODEL}", file=sys.stderr, flush=True)
                return DEFAULT_MODEL
            if not waits:
                raise RunAborted(f"A szerver nem áll készen (HTTP {exc.code}), talán még tölti a modellt. Próbáld néhány perc múlva.")
            print(f"A szerver még nem áll készen (HTTP {exc.code}), {waits[0]} mp múlva újra próbálom.", file=sys.stderr, flush=True)
            time.sleep(waits.pop(0))
        except OSError as exc:
            reason = getattr(exc, "reason", exc)
            raise RunAborted(f"Nem érem el a Vision API szervert ({llm_url}): {reason}. Ellenőrizd, hogy fut-e a szerver vagy az SSH-alagút.")
        except (ValueError, TypeError):
            print(f"FIGYELEM: a modellista hibás, ezt kérem: {DEFAULT_MODEL}", file=sys.stderr, flush=True)
            return DEFAULT_MODEL

    items = data.get("data") if isinstance(data, dict) else None
    if not items or not isinstance(items[0], dict):
        return DEFAULT_MODEL

    ids = [str(it.get("id") or "") for it in items if isinstance(it, dict)]
    for it in items:
        if not isinstance(it, dict):
            continue
        mid = str(it.get("id") or "")
        mods = (it.get("architecture") or {}).get("input_modalities")
        if mid not in TEXT_ONLY_MODELS and (not isinstance(mods, list) or "image" in mods):
            return mid

    raise RunAborted(
        f"A szerveren jelenleg nincs képolvasó (Vision) modell aktív: {', '.join(ids)}\n"
        "Tölts be egy képolvasásra képes (vision / mmproj) modellt a szerveren, vagy add meg a modell nevét az LLM_MODEL környezeti változóban."
    )


class KeepAliveClient:
    def __init__(self, base_url: str, timeout: int = 900):
        parsed = urllib.parse.urlparse(base_url)
        self.scheme = parsed.scheme or "http"
        self.host = parsed.hostname or "127.0.0.1"
        self.port = parsed.port or (443 if self.scheme == "https" else 80)
        self.base_path = parsed.path.rstrip("/")
        self.timeout = timeout
        self._conn: http.client.HTTPConnection | None = None

    def _connect(self) -> http.client.HTTPConnection:
        if self._conn is None:
            cls = http.client.HTTPSConnection if self.scheme == "https" else http.client.HTTPConnection
            self._conn = cls(self.host, self.port, timeout=self.timeout)
        return self._conn

    def reset(self) -> None:
        if self._conn is not None:
            try:
                self._conn.close()
            except Exception:
                pass
            self._conn = None

    def post_json(self, path: str, payload: dict, extra_headers: dict[str, str] | None = None) -> tuple[int, str]:
        body = json.dumps(payload).encode("utf-8")
        headers = {
            "Content-Type": "application/json",
            "Connection": "keep-alive",
            "Content-Length": str(len(body)),
            **(extra_headers or {}),
        }
        conn = self._connect()
        try:
            conn.request("POST", f"{self.base_path}{path}", body=body, headers=headers)
            resp = conn.getresponse()
            data = resp.read().decode("utf-8", errors="replace")
            return resp.status, data
        except Exception:
            self.reset()
            raise


# ---------------------------------------------------------------------------
# Kepelokeszites (EXIF + max-side + optionalis despeckle)
# ---------------------------------------------------------------------------

def despeckle_image_pil(im: Any) -> Any:
    from PIL import Image, ImageFilter
    fg = im.convert("L").filter(ImageFilter.GaussianBlur(radius=1.2))
    w, h = fg.size
    sw, sh = max(1, w // 8), max(1, h // 8)
    bg = (
        fg.resize((sw, sh), Image.Resampling.BILINEAR)
        .filter(ImageFilter.MaxFilter(3))
        .filter(ImageFilter.GaussianBlur(radius=4))
        .resize((w, h), Image.Resampling.BILINEAR)
    )
    fb, bb = fg.tobytes(), bg.tobytes()
    out = bytearray(len(fb))
    inv_span = 255.0 / 60.0
    for i in range(len(fb)):
        bv = bb[i] if bb[i] > 40 else 40
        v = fb[i] * 240.0 / bv
        out[i] = 0 if v <= 130 else (255 if v >= 190 else int((v - 130) * inv_span))
    return Image.frombytes("L", (w, h), bytes(out))


def prepare_standalone_image(src_img: str, work_dir: str, page_no: int, max_side: int, quality: int, despeckle: bool) -> tuple[str, str]:
    """EXIF-forgatas + max-side atmeretezes + optionalis JPEG/despeckle (ha van Pillow)."""
    try:
        from PIL import Image, ImageOps
    except ImportError:
        return src_img, mime_for(src_img)

    im = Image.open(src_img)
    changed = False
    exif_im = ImageOps.exif_transpose(im)
    if exif_im is not im:
        im = exif_im
        changed = True
    if max_side > 0 and max(im.size) > max_side:
        im.thumbnail((max_side, max_side), Image.Resampling.LANCZOS)
        changed = True
    if despeckle:
        im = despeckle_image_pil(im)
        changed = True
    if not changed and os.path.getsize(src_img) < 512 * 1024:
        return src_img, mime_for(src_img)

    # Atlatszo PNG -> feher hatter, majd JPEG (kicsi & gyors SSH-alaguton)
    if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
        rgba = im.convert("RGBA")
        bg = Image.new("RGB", rgba.size, (255, 255, 255))
        bg.paste(rgba, mask=rgba.split()[3])
        im = bg
    elif im.mode not in ("RGB", "L"):
        im = im.convert("RGB")

    out_path = os.path.join(work_dir, f"img_{page_no:04d}.jpg")
    im.save(out_path, format="JPEG", quality=quality, optimize=True)
    return out_path, "image/jpeg"


def page_long_side_pt(pdf_path: str, page: int) -> float:
    res = subprocess.run(
        ["pdfinfo", "-f", str(page), "-l", str(page), pdf_path], capture_output=True, text=True, timeout=30,
    )
    m = re.search(r"^Page\s+\d+\s+size:\s+([\d.]+) x ([\d.]+)", res.stdout, re.M)
    return max(float(m.group(1)), float(m.group(2))) if m else 0.0


def rasterize_page(
    pdf_path: str,
    page: int,
    work_dir: str,
    fmt: str,
    dpi: int,
    quality: int,
    max_side: int,
    has_jpegopt: bool,
    despeckle: bool,
) -> tuple[str, str]:
    prefix = os.path.join(work_dir, f"dia-{page:04d}")
    cmd = ["pdftoppm", "-r", str(dpi), "-f", str(page), "-l", str(page), "-singlefile"]
    # A -scale-to nagyitana is es felulirna a dpi-t, ezert csak kicsinyiteshez kell
    if max_side > 0 and page_long_side_pt(pdf_path, page) / 72.0 * dpi > max_side:
        cmd += ["-scale-to", str(max_side)]
    if fmt == "jpeg":
        cmd.append("-jpeg")
        if has_jpegopt:
            cmd += ["-jpegopt", f"quality={quality}"]
        ext, mime = ".jpg", "image/jpeg"
    else:
        cmd.append("-png")
        ext, mime = ".png", "image/png"
    cmd += [pdf_path, prefix]
    res = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
    if res.returncode != 0:
        raise RuntimeError(f"pdftoppm hiba ({page}. oldal): {res.stderr.strip()}")
    out_path = prefix + ext
    if despeckle:
        try:
            from PIL import Image
            cleaned = despeckle_image_pil(Image.open(out_path))
            if mime == "image/jpeg":
                cleaned.save(out_path, format="JPEG", quality=quality)
            else:
                cleaned.save(out_path, format="PNG")
        except ImportError:
            print("FIGYELEM: --despeckle igényelné a Pillow csomagot (python3-pil); kihagyva.", file=sys.stderr)
    return out_path, mime


def convert_office_to_pdf(src_path: str, work_dir: str) -> str:
    lo_bin = shutil.which("libreoffice") or shutil.which("soffice")
    if not lo_bin:
        raise RuntimeError(
            "Hiányzik a LibreOffice (.ppt/.pptx/.odp konvertálásához). "
            "Telepítsd: sudo apt install libreoffice-impress"
        )
    profile_dir = os.path.join(work_dir, "lo_profile")
    pdf_dir = os.path.join(work_dir, "pdf_out")
    os.makedirs(profile_dir, exist_ok=True)
    os.makedirs(pdf_dir, exist_ok=True)
    cmd = [
        lo_bin, "--headless", "--nologo", "--nofirststartwizard",
        f"-env:UserInstallation={pathlib.Path(profile_dir).as_uri()}",
        "--convert-to", "pdf", "--outdir", pdf_dir, os.path.abspath(src_path),
    ]
    res = subprocess.run(cmd, capture_output=True, text=True, timeout=300)
    if res.returncode != 0:
        raise RuntimeError((res.stderr or res.stdout).strip() or f"LibreOffice exit {res.returncode}")
    pdfs = sorted(f for f in os.listdir(pdf_dir) if f.lower().endswith(".pdf"))
    if not pdfs:
        raise RuntimeError("A LibreOffice lefutott, de nem keletkezett PDF.")
    return os.path.join(pdf_dir, pdfs[0])


def pdf_page_count(pdf_path: str) -> int:
    res = subprocess.run(["pdfinfo", pdf_path], capture_output=True, text=True, timeout=30)
    if res.returncode != 0:
        raise RuntimeError(f"pdfinfo hiba: {(res.stderr or res.stdout).strip()}")
    m = re.search(r"^Pages:\s+(\d+)", res.stdout, re.M)
    if not m:
        raise RuntimeError("A pdfinfo nem adta vissza az oldalszámot.")
    return int(m.group(1))


def build_prompt(text_hint: str, legend: bool = True) -> str:
    p = BASE_PROMPT + (LEGEND_PROMPT if legend else NO_LEGEND_PROMPT)
    if text_hint:
        p += (
            "\n\nSegédlet — a dia fájlból kinyert nyers szövege és képletei (csak pontosító "
            "ellenőrzésként használd; a kép elrendezését, hasábjait, ábráit és kézírását is tartsd meg! "
            "A segédlet hiányos lehet: a képen látható minden további képletet és szöveget is írj le.):\n"
            "---\n" + clip_hint(text_hint) + "\n---"
        )
    return p


def call_slide_with_retry(
    client: KeepAliveClient,
    img_path: str,
    mime: str,
    model_id: str,
    prompt: str,
    max_tokens: int,
    think: bool,
    effort: str,
    retries: int,
    extra_headers: dict[str, str] | None = None,
) -> tuple[str, int]:
    with open(img_path, "rb") as fh:
        raw_bytes = fh.read()
    b64 = base64.b64encode(raw_bytes).decode("ascii")
    payload = {
        "model": model_id,
        # A qwen4 az enable_thinking, a Glimmer a reasoning_effort kapcsolot ismeri (low..xhigh)
        "chat_template_kwargs": {
            "enable_thinking": bool(think),
            "reasoning_effort": effort,
        },
        "messages": [
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": prompt},
                    {"type": "image_url", "image_url": {"url": f"data:{mime};base64,{b64}"}},
                ],
            }
        ],
        "temperature": 0.0,
        "max_tokens": max_tokens,
        "stream": False,
    }
    last_err = ""
    refused = False
    for attempt in range(retries + 1):
        started = time.monotonic()
        try:
            status, body = client.post_json("/v1/chat/completions", payload, extra_headers)
            if status == 200:
                choice = json.loads(body)["choices"][0]
                text = strip_notice_banner(choice["message"].get("content") or "")
                if choice.get("finish_reason") == "length":
                    raise RuntimeError(
                        f"A válasz csonka, elérte a {max_tokens} tokenes korlátot. "
                        f"Próbáld nagyobbal: --max-tokens {max_tokens * 2} --timeout {max(client.timeout, max_tokens * 2 // 10)}"
                    )
                if not text:
                    raise RuntimeError("A modell üres választ adott.")
                return text, len(raw_bytes)
            if status == 409:
                raise RunAborted(
                    "HTTP 409: valószínűleg modellt váltottak vagy újraindították a szervert futás közben."
                )
            if status in RETRYABLE_HTTP:
                last_err = f"HTTP {status}: {body[:200]}"
            else:
                raise RuntimeError(f"HTTP {status}: {body[:300]}")
        except (OSError, http.client.HTTPException, ValueError, KeyError) as exc:
            last_err = str(exc) or type(exc).__name__
            refused = isinstance(exc, ConnectionRefusedError)
        spent = time.monotonic() - started
        if spent > NO_RETRY_AFTER_SEC:
            # ServerTrouble: a 3 egymás utáni szerverhiba megállítja a futást
            # (éjszakai leálláskor a socket a --timeout-ig lóghat).
            raise ServerTrouble(
                f"A kérés {spent:.0f} mp után megszakadt ({last_err}). "
                "Próbáld kisebb gondolkodási szinttel: --effort low"
            )
        if attempt < retries:
            wait = min(30, 3 * (2 ** attempt))
            print(f"   újrapróbálás ({attempt + 1}/{retries}) {wait} mp múlva: {last_err}", file=sys.stderr, flush=True)
            time.sleep(wait)
    if refused:
        raise RunAborted("Nem érem el a Vision API szervert. Ellenőrizd, hogy fut-e a szerver vagy az SSH-alagút.")
    raise ServerTrouble(last_err or "Ismeretlen hiba")


# ---------------------------------------------------------------------------
# Haladas: terminal, jelentesfajl, fejlecek
# ---------------------------------------------------------------------------

class Progress:
    """plan[i]: az i. fajlbol ebben a futasban elkuldendo diak szama, None = meg nem tudni."""

    def __init__(self, sources: list[str], plan: list[int | None], report_path: str | None = None, headers_on: bool = True):
        self.sources = sources
        self.plan = plan
        self.report_path = report_path
        self.headers_on = headers_on
        self.run_id = uuid.uuid4().hex[:12]
        self.idx = 0
        self.sent = 0        # megkezdett keresek
        self.file_sent = 0
        self.good = 0        # sikeres diak ebben a futasban (gyorsuttal egyutt)
        self.bad = 0
        self.server_fails = 0
        self.started = self.last_line = time.monotonic()
        self.state = "fut"
        self.lines = ["még nem került sorra"] * len(sources)

    def total(self) -> int | None:
        known = [n for n in self.plan if n is not None]
        return sum(known) if len(known) == len(self.plan) else None

    def start_file(self, idx: int) -> None:
        self.idx, self.file_sent = idx, 0
        self.lines[idx] = "folyamatban"
        self.write_report()

    def end_file(self, text: str) -> None:
        self.plan[self.idx] = self.file_sent  # megszakadt fajl maradeka ne torzitson
        self.lines[self.idx] = text
        self.write_report()

    def begin_slide(self, page: int, pages: int) -> dict[str, str]:
        self.sent += 1
        self.file_sent += 1
        if not self.headers_on:
            return {}
        out = {
            "X-Batch-Id": self.run_id,
            "X-Batch-File": f"{self.idx + 1}/{len(self.sources)}",
            "X-Batch-Slide": f"{page}/{pages}",
        }
        total = self.total()
        if total is not None:
            out["X-Batch-Total"] = f"{self.sent}/{max(total, self.sent)}"
        return out

    def eta(self) -> str:
        """Csak 3 dia utan, es csak ha minden hatralevo fajl diaszama ismert."""
        total = self.total()
        if total is None or self.sent < 3 or total <= self.sent:
            return ""
        left = (time.monotonic() - self.started) / self.sent * (total - self.sent)
        end = datetime.datetime.now() + datetime.timedelta(seconds=left)
        return f"Kb. {human_time(left)} van hátra, várható vége: {end:%m-%d %H:%M}."

    def summary(self) -> str:
        total = self.total()
        count = f"{self.sent}/{total}" if total is not None else f"{self.sent}"
        return f"Haladás: {count} dia, {self.bad} hibás. {self.eta()}".strip()

    def after_slide(self) -> None:
        self.write_report()
        if time.monotonic() - self.last_line >= STATUS_EVERY_SEC:
            self.last_line = time.monotonic()
            print(self.summary(), flush=True)

    def report_text(self) -> str:
        out = [
            "diak-to-md v5.4 jelentés",
            f"Állapot: {self.state}",
            f"Frissítve: {datetime.datetime.now():%Y-%m-%d %H:%M:%S}",
            self.summary() if self.state == "fut" else f"Ebben a futásban: {self.good} dia sikerült, {self.bad} hibás.",
            "",
        ]
        out += [f"{i}. {src}: {ln}" for i, (src, ln) in enumerate(zip(self.sources, self.lines), 1)]
        return "\n".join(out) + "\n"

    def write_report(self) -> None:
        if not self.report_path:
            return
        tmp = self.report_path + ".tmp"
        try:
            os.makedirs(os.path.dirname(os.path.abspath(tmp)), exist_ok=True)
            with open(tmp, "w", encoding="utf-8") as fh:
                fh.write(self.report_text())
            os.replace(tmp, self.report_path)
        except OSError as exc:  # a jelentes hibaja ne allitsa le a feldolgozast
            print(f"FIGYELEM: a jelentésfájl nem írható ({exc}).", file=sys.stderr)
            self.report_path = None


def planned_requests(job: tuple[str, str, int | None, int | None], ns: argparse.Namespace) -> int | None:
    """Hany dia megy majd a szerverhez. None: elore nem tudni (.ppt, .odp, hibas fajl)."""
    src, out_md, first, last = job
    ext = os.path.splitext(src)[1].lower()
    try:
        fast: set[int] = set()
        if os.path.isdir(src):
            pages = len(list_image_files(src))
        elif ext in IMAGE_EXTS:
            pages = 1
        elif ext in PDF_EXTS:
            pages = pdf_page_count(src)
        elif ext == ".pptx":
            info = inspect_pptx_slides(src)
            pages = len(info)
            if ns.fast_text_only:
                fast = {n for n, d in info.items() if d["pure_text"]}
        else:
            return None
        done, _ = load_existing_state(out_md, ns.overwrite, ns.force_merge, short_source_hash(src))
        return sum(n not in done and n not in fast for n in range(first or 1, min(last or pages, pages) + 1))
    except Exception:
        return None


# ---------------------------------------------------------------------------
# Egy fajl / mappa feldolgozasa
# ---------------------------------------------------------------------------

def process_one(
    src: str,
    out_md: str,
    first_page: int | None,
    last_page: int | None,
    ns: argparse.Namespace,
    model_id: str | None,
    client: KeepAliveClient,
    has_jpegopt: bool,
    prog: Progress,
) -> tuple[int, list[int], str | None]:
    client.reset()  # az elozo fajl ota a szerver lezarhatta a kapcsolatot
    is_dir = os.path.isdir(src)
    ext = os.path.splitext(src.rstrip("/\\"))[1].lower()
    is_img = (not is_dir) and ext in IMAGE_EXTS
    is_office = (not is_dir) and ext in LIBREOFFICE_EXTS
    src_meta = short_source_hash(src)

    ok_slides, err_slides = load_existing_state(out_md, ns.overwrite, ns.force_merge, src_meta)
    if ns.overwrite and os.path.isfile(out_md):
        print("Újrakezdés (--overwrite): a meglévő kimenetet felülírom.", flush=True)

    pptx_info: dict[int, dict[str, Any]] = {}
    if ext == ".pptx":
        try:
            pptx_info = inspect_pptx_slides(src)
        except Exception as exc:
            print(f"FIGYELEM: PPTX XML-hint kihagyva ({exc})", file=sys.stderr)

    failed: list[int] = []
    converted = 0

    if pptx_info:
        nslides = len(pptx_info)
        fp0 = first_page or 1
        lp0 = min(last_page or nslides, nslides)
        if fp0 <= lp0 and all(n in ok_slides for n in range(fp0, lp0 + 1)):
            print(f"Minden kért dia már megvan: {out_md}", flush=True)
            return 0, [], model_id

    with tempfile.TemporaryDirectory() as td:
        image_by_num: dict[int, str] | None = None
        pdf_path: str | None = None
        page_texts: list[str] = []

        if is_dir or is_img:
            if is_dir:
                imgs = list_image_files(src)
                if not imgs:
                    raise RuntimeError(f"A mappában nincs kép (.png/.jpg/.jpeg/.webp): {src}")
                image_by_num = {i: p for i, p in enumerate(imgs, 1)}
                page_count = len(imgs)
            else:
                image_by_num = {1: os.path.abspath(src)}
                page_count = 1
            try:
                import PIL  # noqa: F401
            except ImportError:
                print("FIGYELEM: nincs Pillow (python3-pil), a képeket méretezés és forgatás nélkül küldöm.", file=sys.stderr)
        elif pptx_info and not any(
            not (ns.fast_text_only and pptx_info.get(n, {}).get("pure_text"))
            for n in range(first_page or 1, min(last_page or len(pptx_info), len(pptx_info)) + 1)
            if n not in ok_slides
        ):
            # Hátralévő diák XML gyorsúton mennek, LibreOffice nem kell.
            page_count = len(pptx_info)
        else:
            if first_page is not None and last_page is not None:
                if all(n in ok_slides for n in range(first_page, last_page + 1)):
                    print(f"Minden kért dia már megvan ({format_ranges(list(range(first_page, last_page + 1)))}): {out_md}", flush=True)
                    return 0, [], model_id
            if not shutil.which("pdftoppm"):
                raise RuntimeError("Hiányzik a pdftoppm. Telepítsd: sudo apt install poppler-utils")
            pdf_path = convert_office_to_pdf(src, td) if is_office else src
            page_count = pdf_page_count(pdf_path)
            if pptx_info and len(pptx_info) != page_count:
                pptx_info = inspect_pptx_slides(src, include_hidden=True)
                if len(pptx_info) != page_count:
                    print("FIGYELEM: a PPTX és a PDF diaszáma eltér, a PPTX-segédlet kimarad.", file=sys.stderr)
                    pptx_info = {}

        fp = first_page or 1
        lp = min(last_page or page_count, page_count)
        if fp > lp:
            raise ValueError(f"Hibás oldaltartomány: {fp}..{lp} (összesen {page_count} oldal)")
        todo = [n for n in range(fp, lp + 1) if n not in ok_slides]
        in_range_done = [n for n in sorted(ok_slides) if fp <= n <= lp]
        if in_range_done:
            print(f"Folytatás: {format_ranges(in_range_done)}. dia már megvan, kihagyom.", flush=True)
        if not todo:
            print(f"Minden kért dia már megvan: {out_md}", flush=True)
            return 0, [], model_id

        # Ellenorizd, kell-e egyaltalan Vision API
        api_count = sum(not (ns.fast_text_only and pptx_info.get(n, {}).get("pure_text")) for n in todo)
        prog.plan[prog.idx] = api_count
        if pdf_path and not pptx_info and not ns.no_hint:
            page_texts = drop_repeated_lines(pdf_page_texts(pdf_path))
        if api_count and model_id is None:
            model_id = detect_active_model(ns.url)
            print(f"Modell: {model_id}", flush=True)
        print(f"Hátravan: {format_ranges(todo)}. dia. Kimenet: {out_md}", flush=True)

        with ThreadPoolExecutor(max_workers=1) as pool:
            pending: dict[int, Any] = {}

            def schedule(pno: int) -> None:
                if ns.fast_text_only and pptx_info.get(pno, {}).get("pure_text"):
                    return
                if image_by_num is not None:
                    pending[pno] = pool.submit(
                        prepare_standalone_image,
                        image_by_num[pno], td, pno, ns.max_side, ns.quality, ns.despeckle,
                    )
                else:
                    assert pdf_path is not None
                    pending[pno] = pool.submit(
                        rasterize_page,
                        pdf_path, pno, td, ns.format, ns.dpi, ns.quality, ns.max_side, has_jpegopt, ns.despeckle,
                    )

            schedule(todo[0])
            for i, pno in enumerate(todo):
                if i + 1 < len(todo):
                    schedule(todo[i + 1])

                t0 = time.monotonic()
                sinfo = pptx_info.get(pno, {})
                if ns.fast_text_only and sinfo.get("pure_text"):
                    ok_slides[pno] = fast_lines_to_md(sinfo["lines"])
                    err_slides.pop(pno, None)
                    write_slides_atomic(out_md, ok_slides, err_slides, src_meta)
                    converted += 1
                    prog.good += 1
                    if ns.verbose:
                        print(f"[{pno}/{lp}] kész (XML gyorsút, 0 GPU)", flush=True)
                    continue

                is_temp_img = False
                img_path = ""
                try:
                    img_path, mime = pending.pop(pno).result()
                    is_temp_img = os.path.dirname(os.path.abspath(img_path)) == os.path.abspath(td)
                    hint = ""
                    if not ns.no_hint:
                        hint = sinfo.get("text", "") if sinfo else (pdf_hint(page_texts[pno - 1]) if pno <= len(page_texts) else "")
                        if sinfo.get("notes"):
                            hint = (hint + "\n\nElőadói jegyzet:\n" + sinfo["notes"]).strip()
                    prompt = build_prompt(hint, not ns.no_legend)
                    assert model_id is not None
                    md, nbytes = call_slide_with_retry(
                        client, img_path, mime, model_id, prompt,
                        ns.max_tokens, ns.think, ns.effort, ns.retries,
                        prog.begin_slide(pno, page_count),
                    )
                    prog.server_fails = 0
                    if sinfo.get("has_video"):
                        md += "\n\n" + VIDEO_NOTE
                    ok_slides[pno] = md
                    err_slides.pop(pno, None)
                    write_slides_atomic(out_md, ok_slides, err_slides, src_meta)
                    converted += 1
                    prog.good += 1
                    if ns.verbose:
                        print(f"[{pno}/{lp}] kész ({time.monotonic() - t0:.1f} mp, {nbytes/1024:.0f} KiB)", flush=True)
                except RunAborted:
                    raise
                except Exception as exc:
                    failed.append(pno)
                    prog.bad += 1
                    prog.server_fails = prog.server_fails + 1 if isinstance(exc, ServerTrouble) else 0
                    err_slides[pno] = f"Sikertelen feldolgozás: {exc}"
                    write_slides_atomic(out_md, ok_slides, err_slides, src_meta)
                    print(f"[{pno}/{lp}] HIBA: {exc}", file=sys.stderr, flush=True)
                    if prog.server_fails >= MAX_SERVER_FAILS:
                        raise RunAborted(f"{MAX_SERVER_FAILS} egymás utáni diánál nem válaszolt a szerver ({exc}).")
                finally:
                    if is_temp_img:
                        try:
                            os.unlink(img_path)
                        except OSError:
                            pass
                prog.after_slide()

    print(f"Kész: {out_md} ({converted} dia, hibás: {format_ranges(failed) or 'nincs'})", flush=True)
    return converted, failed, model_id


def list_decks(dirpath: str, recursive: bool, notes: list[str]) -> list[str]:
    """A mappa eloadasai termeszetes sorrendben. Ures lista: csak kepek vagy semmi."""
    found: list[str] = []
    images = 0
    for base, dirs, files in os.walk(dirpath):
        dirs[:] = [d for d in dirs if recursive and not d.startswith(".")]
        for name in files:
            if name.startswith((".", "~$")):
                continue
            ext = os.path.splitext(name)[1].lower()
            if ext in DECK_EXTS:
                found.append(os.path.join(base, name))
            elif ext in IMAGE_EXTS:
                images += 1
    if found and images:
        notes.append(f"A mappában előadások is vannak, ezért {images} képet kihagyok: {dirpath}")
    return sorted(found, key=lambda f: natural_key(os.path.relpath(f, dirpath)))


def output_source_name(out_md: str) -> str | None:
    """Melyik forrasbol keszult a meglevo kimenet."""
    try:
        with open(out_md, encoding="utf-8", errors="replace") as fh:
            m = SOURCE_MARKER_RE.search(fh.read(4096))
    except OSError:
        return None
    return m.group(1).strip() if m else None


def parse_args(argv: list[str]) -> tuple[argparse.Namespace, list[tuple[str, str, int | None, int | None]]]:
    p = argparse.ArgumentParser(
        prog="diak_to_md.py",
        description="PDF/PPT/PPTX/ODP/kép -> Markdown (+LaTeX) (v5.4).",
    )
    p.add_argument("args", nargs="+", help="<fajl|mappa> [kimenet.md] [tol] [ig]  VAGY  --batch <f1> <f2>...")
    p.add_argument("--overwrite", action="store_true", help="Újrakezdés (meglévő .md figyelmen kívül hagyása)")
    p.add_argument("--force-merge", action="store_true", help="Folytatás eltérő forrásnál vagy forrásjelölés nélküli (v1-v4) kimenetnél is")
    p.add_argument("--url", default=os.environ.get("LLM_URL", "http://127.0.0.1:8080").rstrip("/"))
    p.add_argument("--dpi", type=int, default=int(os.environ.get("PDF_DPI", "150")))
    p.add_argument("--max-side", type=int, default=1800, help="Max képoldal pixelben (0 = nincs korlát)")
    p.add_argument("--format", choices=["jpeg", "png"], default=os.environ.get("IMAGE_FORMAT", "jpeg").lower().replace("jpg", "jpeg"))
    p.add_argument("--quality", type=int, default=int(os.environ.get("JPEG_QUALITY", "85")))
    p.add_argument("--max-tokens", type=int, default=8192, help="Válaszkorlát, a gondolkodás is beleszámít (alap: 8192)")
    p.add_argument("--timeout", type=int, default=int(os.environ.get("LLM_TIMEOUT", "900")), help="Kérésenkénti időkorlát mp-ben (alap: 900)")
    p.add_argument("--retries", type=int, default=2, help="Hány újrapróbálás hiba esetén (alap: 2 -> max 3 kísérlet)")
    p.add_argument("--no-hint", action="store_true", help="PPTX XML / pdftotext szöveghint kikapcsolása")
    p.add_argument("--fast-text-only", action="store_true", help="Tiszta szöveges PPTX-diák konvertálása GPU nélkül")
    p.add_argument("--effort", choices=["low", "medium", "high", "xhigh"], default="medium",
                   help="A Glimmer gondolkodási szintje (alap: medium; low: gyorsabb; xhigh: diánként 10 percnél is több lehet)")
    p.add_argument("--think", action="store_true", help="Gondolkodás bekapcsolása qwen4-nél (a Glimmerhez: --effort)")
    p.add_argument("--accessible", action="store_true", help="Már nem kell: a számozott címsor és a részletes ábraleírás alapból megy")
    p.add_argument("--no-legend", action="store_true", help="Ne írjon jelmagyarázatot a képletek után")
    p.add_argument("--recursive", action="store_true", help="Mappánál az almappák előadásait is feldolgozza")
    p.add_argument("--verbose", action="store_true", help="Diánként is ír egy sort")
    p.add_argument("--no-batch-headers", action="store_true", help="Ne küldjön haladási számlálókat a szervernek")
    p.add_argument("--despeckle", action="store_true", help="Szkennelt PDF és kép tisztítása: egyenletes háttér, élesebb szöveg (Pillow kell hozzá)")
    p.add_argument("--batch", action="store_true", help="Több fájl egymás után; a kimenet a forrás mellé kerül (demo.pptx -> demo.md)")
    p.add_argument("--outdir", help="Több fájl egymás után, közös kimeneti mappába")
    ns = p.parse_args(argv)
    if not 36 <= ns.dpi <= 600:
        p.error("A --dpi 36 és 600 közötti legyen.")
    if not 1 <= ns.quality <= 100:
        p.error("A --quality 1 és 100 közötti legyen.")
    if ns.max_tokens < 1 or ns.timeout < 1 or ns.retries < 0 or ns.max_side < 0:
        p.error("A --max-tokens és a --timeout pozitív, a --retries és a --max-side nem negatív legyen.")

    pos = ns.args
    jobs: list[tuple[str, str, int | None, int | None]] = []
    ns.notes = []
    ns.report_dir = None
    decks = {src: list_decks(src, ns.recursive, ns.notes) for src in pos if os.path.isdir(src)}
    folder_mode = bool(decks.get(pos[0])) or (pos[0] in decks and not list_image_files(pos[0]))
    if folder_mode and not (ns.batch or ns.outdir) and len(pos) > 1:
        p.error("Előadásokat tartalmazó mappánál nem adható meg kimeneti fájl vagy oldalszám. Kimeneti mappa: --outdir.")
    if ns.batch or ns.outdir or folder_mode:
        found: dict[str, tuple[str, str]] = {}  # abszolut ut -> (forras, kimenet kiterjesztes nelkul)
        for src in pos:
            if src in decks and not decks[src] and not list_image_files(src):
                p.error(f"Nincs feldolgozható előadás a mappában: {src}. Almappákhoz: --recursive.")
            for path in decks.get(src) or [src]:
                is_deck_in_dir = bool(decks.get(src))
                stem = path.rstrip("/\\") if os.path.isdir(path) else os.path.splitext(path)[0]
                if ns.outdir:
                    stem = os.path.join(ns.outdir, os.path.relpath(stem, src) if is_deck_in_dir else os.path.basename(stem))
                found.setdefault(os.path.abspath(path), (path, stem))
        groups: dict[str, list[tuple[str, str]]] = {}
        for path, stem in found.values():
            groups.setdefault(os.path.abspath(stem), []).append((path, stem))
        seen: dict[str, str] = {}
        for path, stem in found.values():
            out_md = stem + ".md"
            if len(groups[os.path.abspath(stem)]) > 1 and output_source_name(out_md) != os.path.basename(path):
                out_md = stem + os.path.splitext(path)[1] + ".md"
                ns.notes.append(f"Több azonos nevű forrás van, ezért {path} kimenete: {out_md}")
            key = os.path.abspath(out_md)
            if key in seen:
                p.error(f"Két forrásnak ugyanaz lenne a kimenete ({out_md}): {seen[key]} és {path}")
            seen[key] = path
            jobs.append((path, out_md, None, None))
        ns.report_dir = ns.outdir or (pos[0] if folder_mode else os.path.dirname(jobs[0][1]) or ".")
    else:
        src = pos[0]
        if len(pos) >= 2 and not pos[1].isdigit():
            out_md = pos[1]
            num_start = 2
        else:
            out_md = (src.rstrip("/\\") if os.path.isdir(src) else os.path.splitext(src)[0]) + ".md"
            num_start = 1
        if num_start == 2:
            out_ext = os.path.splitext(out_md.rstrip("/\\"))[1].lower()
            if os.path.isdir(out_md) or out_ext in SUPPORTED_FILE_EXTS:
                p.error(
                    f"A kimeneti fájl forrástípusú vagy mappa ({out_md}) — "
                    "több fájl feldolgozásához használd a --batch vagy --outdir kapcsolót."
                )
        extra = pos[num_start:]
        if len(extra) > 2:
            p.error(
                f"Túl sok pozicionális argumentum ({' '.join(extra)}) — "
                "több fájl feldolgozásához használd a --batch vagy --outdir kapcsolót."
            )
        try:
            fp = int(extra[0]) if len(extra) >= 1 else None
            lp = int(extra[1]) if len(extra) >= 2 else None
        except ValueError:
            p.error(f"Az oldaltartomány száma legyen egész szám (kapott: {' '.join(extra)}).")
        if fp is not None and fp < 1:
            p.error("A kezdő oldal legalább 1 legyen.")
        if lp is not None and (fp is None or lp < fp):
            p.error("Hibás oldaltartomány.")
        jobs.append((src, out_md, fp, lp))
    return ns, jobs


def main(argv: list[str] | None = None) -> int:
    ns, jobs = parse_args(sys.argv[1:] if argv is None else argv)
    for src, _, _, _ in jobs:
        if not os.path.exists(src):
            print(f"Nem található: {src}", file=sys.stderr)
            return 1
        ext = os.path.splitext(src.rstrip("/\\"))[1].lower()
        if not (os.path.isdir(src) or ext in SUPPORTED_FILE_EXTS):
            print(f"Nem támogatott fájltípus: {src}", file=sys.stderr)
            return 2

    for note in ns.notes:
        print(note, flush=True)
    many = len(jobs) > 1
    has_jpegopt = check_pdftoppm_jpegopt() if shutil.which("pdftoppm") else False
    client = KeepAliveClient(ns.url, timeout=ns.timeout)
    prog = Progress(
        [src for src, _, _, _ in jobs],
        [planned_requests(job, ns) for job in jobs],
        os.path.join(ns.report_dir, REPORT_NAME) if many and ns.report_dir else None,
        not ns.no_batch_headers,
    )
    if many:
        total = prog.total()
        print(f"{len(jobs)} fájl, " + (f"{total} feldolgozandó dia." if total is not None else "a diák száma menet közben derül ki."), flush=True)
        print(f"A haladás bármikor elolvasható itt: {prog.report_path}", flush=True)
    model_id: str | None = None
    problems: list[str] = []
    files_ok = 0
    code = 0
    for idx, (src, out_md, fp, lp) in enumerate(jobs, 1):
        prog.start_file(idx - 1)
        if many:
            print(f"Fájl {idx}/{len(jobs)}: {src}. {prog.eta()}".strip(), flush=True)
        try:
            converted, failed, model_id = process_one(src, out_md, fp, lp, ns, model_id, client, has_jpegopt, prog)
            if failed:
                problems.append(f"{src}: hibás dia: {format_ranges(failed)}. Ugyanezzel a paranccsal újrapróbálható.")
                prog.end_file(f"{converted} dia kész, {len(failed)} hibás: {format_ranges(failed)}")
            else:
                files_ok += 1
                prog.end_file(f"kész, {converted} új dia" if converted else "már korábban kész volt")
        except (RunAborted, KeyboardInterrupt) as exc:
            stopped = isinstance(exc, KeyboardInterrupt)
            why = "megszakítottad (Ctrl+C)" if stopped else str(exc)
            prog.end_file("félbemaradt, a kész diák megmaradtak")
            prog.state = f"leállt: {why}"
            print(
                f"LEÁLLTAM: {why}\nA kész diák megmaradtak: {out_md}. "
                "Ugyanezzel a paranccsal onnan folytatja.",
                file=sys.stderr,
            )
            code = 130 if stopped else 1
            break
        except (RuntimeError, ValueError, OSError, subprocess.SubprocessError) as exc:
            problems.append(f"{src}: {exc}")
            prog.end_file(f"HIBA: {exc}")

    if not code:
        prog.state = "kész, hibákkal" if problems else "kész"
        code = 1 if problems else 0
    prog.write_report()
    if many:
        print(
            f"Összesen: {files_ok}/{len(jobs)} fájl hibátlan. Ebben a futásban {prog.good} dia sikerült, "
            f"{prog.bad} hibás. Jelentés: {prog.report_path or 'nem készült'}",
            flush=True,
        )
    for line in problems:
        print(f"HIBA: {line}", file=sys.stderr)
    return code


if __name__ == "__main__":
    raise SystemExit(main())
