#!/usr/bin/env python3
"""Keep cv.yaml in step with the PowerPoint CV (Main_CV_updated.pptx).

    python tools/sync_pptx.py              # sync once
    python tools/sync_pptx.py --watch      # sync every time the PowerPoint is saved
    python tools/sync_pptx.py --dry-run    # show what would change, write nothing
    python tools/sync_pptx.py --rebaseline # accept the current PowerPoint as the
                                           # starting point, without touching cv.yaml

How it works
  The script reads the slides, splits them into CV sections and compares them
  with what it saw the last time it ran (tools/pptx-sync-state.json). Only what
  you changed in the PowerPoint since then is applied to cv.yaml:
    * a new item in the slides       -> added to cv.yaml
    * an item deleted from the slides -> removed from cv.yaml
    * an edited item                  -> only the edited fields are rewritten
  Everything you didn't touch in the PowerPoint keeps its cv.yaml wording, and
  sections that exist only in cv.yaml (AI portfolio, journey descriptions, ...)
  are never touched. Comments and layout in cv.yaml are preserved.

  The first run only records a baseline and lists the differences it sees.

Privacy
  Contact details and referees are never read into cv.yaml. As a second line of
  defence, a write is refused if it would add a phone number, a personal e-mail
  address or any text from the CONTACT / REFERENCES boxes.

Needs Python 3.8+ and PyYAML (pip install pyyaml). No other packages.
"""
import argparse
import datetime as dt
import difflib
import io
import json
import os
import re
import sys
import textwrap
import time
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

import yaml

HERE = Path(__file__).resolve().parent
SITE = HERE.parent
DEFAULT_PPTX = SITE.parent / "source" / "Main_CV_updated.pptx"
DEFAULT_YAML = SITE / "cv.yaml"
STATE = HERE / "pptx-sync-state.json"
BACKUPS = HERE / "backups"
WORK_EMAIL = "mohsen.askar@fhi.no"

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"

MONTH = (r"(?:January|February|March|April|May|Mai|June|July|August|September|October|"
         r"November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sept|Sep|Oct|Nov|Dec)\.?")
YEAR = r"(?<![\d/])(?:19|20)\d{2}(?![\d/])"
URL = r"https?://[^\s,»”\"]+"

# ─────────────────────────────────────────────────────────────── reading the deck

def _int(v, d=0):
    try:
        return int(v)
    except (TypeError, ValueError):
        return d


def read_boxes(data):
    """Return {slide_no: [box]} where box = dict(x, y, w, h, paras, heading)."""
    z = zipfile.ZipFile(io.BytesIO(data))
    names = [n for n in z.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
    out = {}
    for n in sorted(names, key=lambda n: int(re.findall(r"\d+", n)[0])):
        root = ET.fromstring(z.read(n))
        boxes = []

        def walk(el, tf, in_group):
            for ch in el:
                if ch.tag == P + "grpSp":
                    x = ch.find(P + "grpSpPr").find(A + "xfrm")
                    if x is None:
                        walk(ch, tf, True)
                        continue
                    o, e, co, ce = (x.find(A + k) for k in ("off", "ext", "chOff", "chExt"))
                    ox, oy = _int(o.get("x")), _int(o.get("y"))
                    cx, cy = _int(co.get("x")), _int(co.get("y"))
                    sx = _int(e.get("cx"), 1) / max(1, _int(ce.get("cx"), 1))
                    sy = _int(e.get("cy"), 1) / max(1, _int(ce.get("cy"), 1))

                    def ntf(px, py, pw, ph, tf=tf, ox=ox, oy=oy, cx=cx, cy=cy, sx=sx, sy=sy):
                        return tf(ox + (px - cx) * sx, oy + (py - cy) * sy, pw * sx, ph * sy)
                    walk(ch, ntf, True)
                elif ch.tag == P + "sp":
                    x = ch.find(P + "spPr").find(A + "xfrm")
                    if x is None:
                        continue
                    o, e = x.find(A + "off"), x.find(A + "ext")
                    X, Y, W, H = tf(_int(o.get("x")), _int(o.get("y")), _int(e.get("cx")), _int(e.get("cy")))
                    paras = []
                    for p in ch.iter(A + "p"):
                        t = "".join(r.text or "" for r in p.iter(A + "t"))
                        t = re.sub(r"\s+", " ", t.replace("\u00a0", " ")).strip()
                        if t:
                            paras.append(t)
                    if paras:
                        boxes.append(dict(x=X, y=Y, w=W, h=H, paras=paras, in_group=in_group))

        walk(root.find(P + "cSld").find(P + "spTree"), lambda x, y, w, h: (x, y, w, h), False)
        out[int(re.findall(r"\d+", n)[0])] = boxes
    return out


HEADINGS = {
    "about me": "about", "key competencies": "competencies", "relevant courses": "courses",
    "publications": "research:Publications", "reports": "research:Reports",
    "abstracts": "research:Abstracts", "datasets": "research:Datasets", "theses": "research:Theses",
    "conferences": "conferences", "supervising": "supervision",
    "teaching/mentoring": "teaching_courses", "research groups": "research_groups",
    "developer": "developer", "apps for fhi internal use": "work_apps",
    "dofi applications": "innovation:dofi", "grants": "grants",
    "innovation projects": "innovation:project",
    "references": "private", "contact": "private",
}


def sections(boxes_by_slide):
    """Pair each text box with the nearest heading above it that it overlaps horizontally."""
    found = {}
    for boxes in boxes_by_slide.values():
        heads = [b for b in boxes if b["in_group"] and len(b["paras"]) == 1
                 and b["paras"][0].lower().strip(" :") in HEADINGS]
        for b in boxes:
            if b in heads:
                continue
            best = None
            for h in heads:
                dy = b["y"] - h["y"]
                overlap = min(b["x"] + b["w"], h["x"] + h["w"]) - max(b["x"], h["x"])
                if dy > 0 and overlap > 0 and (best is None or dy < best[0]):
                    best = (dy, h)
            if best:
                key = HEADINGS[best[1]["paras"][0].lower().strip(" :")]
                found.setdefault(key, []).append((best[0], b["paras"]))
    out = {}
    for key, boxes in found.items():
        if key in SINGLE_BOX:                # only the text box right under the heading
            boxes = [min(boxes, key=lambda t: t[0])]
        out[key] = [p for _, paras in boxes for p in paras]
    return out


# Headings on the crowded first slide: only the nearest box below belongs to them
SINGLE_BOX = {"about", "competencies"}


# ─────────────────────────────────────────────────────────────── small text helpers

def clean(s):
    return re.sub(r"\s+", " ", s or "").strip(" ,.;:-–")


def quoted(s):
    """Text inside «…», “…” or "…", and what comes after it."""
    m = re.search(r"«\s*(.+?)\s*»|“\s*(.+?)\s*”|\"\s*(.+?)\s*\"", s)
    if not m:
        return None, s
    return next(g for g in m.groups() if g), s[m.end():]


def years(s):
    return [int(y) for y in re.findall(YEAR, re.sub(URL, " ", s))]


def drop_dates(s):
    s = re.sub(URL, " ", s)
    s = re.sub(MONTH + r"\s+" + YEAR, " ", s)
    s = re.sub(r"\(\s*(?:late|early|mid)?\s*" + YEAR + r"\s*\)", " ", s)
    s = re.sub(YEAR, " ", s)
    s = re.sub(r"\(\s*\)", " ", s)
    s = re.sub(r"\(\s*([^()]*?)\s*\)", r"(\1)", s)
    return clean(re.sub(r"\s+([,.])", r"\1", s))


def find_url(s):
    m = re.search(URL, s)
    return m.group(0).rstrip(".)") if m else None


def is_note(s):
    return bool(re.search(r"\battach(ed|ment)\b|made accessible temporarily", s, re.I))


# ─────────────────────────────────────────────────────────────── section parsers
# Each returns a list of dicts holding cv.yaml fields only (no private data).

def parse_research(sec):
    out = []
    for sub in ("Publications", "Reports", "Abstracts", "Datasets", "Theses"):
        cur = None
        for p in sec.get("research:" + sub, []):
            if is_note(p):
                continue
            title, rest = quoted(p)
            if title:
                cur = {"_sub": sub, "_title": title, "_rest": rest}
                out.append(cur)
            elif cur is not None and (years(p) or find_url(p)) and not (years(cur["_rest"]) and find_url(cur["_rest"])):
                cur["_rest"] += " " + p          # e.g. the second line of a dataset
    items = []
    for r in out:
        title = re.sub(r"^Chapter\s+\d+\.?\s*", "", clean(r["_title"]))
        rest = r["_rest"]
        low = (rest + " " + r["_title"]).lower()
        kind = {"Reports": "report", "Abstracts": "abstract", "Datasets": "dataset", "Theses": "thesis"}.get(r["_sub"])
        if not kind:
            kind = ("protocol" if "protocol" in low else "chapter" if "chapter" in low
                    else "manuscript" if "manuscript" in low else "article")
        doi = re.search(r"doi\.org/([^\s,»]+)", rest)
        doi = doi.group(1).rstrip(".)") if doi else None
        url = None if doi else find_url(rest)
        dated = re.search(MONTH + r"\s+(" + YEAR + ")", rest)
        ys = [int(dated.group(1))] if dated else (years(rest) or years(title))
        m = re.search(r"published in\s+(.*)", rest, re.I)
        venue = m.group(1) if m else rest
        venue = re.sub(r"^(?:article|book chapter)\s*,?\s*", "", drop_dates(venue), flags=re.I)
        venue = re.sub(r"^published on (?:the )?", "", venue, flags=re.I)
        item = {"year": ys[-1] if ys else None, "type": kind, "title": title,
                "venue": clean(venue) or None, "doi": doi, "url": url}
        items.append({k: v for k, v in item.items() if v is not None})
    return items


def parse_conferences(sec):
    items, cur = [], None
    for p in sec.get("conferences", []):
        title, rest = quoted(p)
        if title or p.lower().strip(" .") == "participation":
            if cur is None:
                continue
            if title:
                cur["title"] = clean(title)
            cur["_detail"] += " " + (rest if title else p)
        else:
            cur = {"event": p, "_detail": ""}
            items.append(cur)
    out = []
    for c in items:
        allt = c["event"] + " " + c["_detail"]
        low = allt.lower()
        ys = years(allt)
        kind = ("poster" if "poster" in low else "participation" if "participation" in low
                else "talk" if re.search(r"presentation|talk|oral", low) else None)
        event = re.sub(r"\(\s*participation\s*\)", " ", c["event"], flags=re.I)
        event = re.sub(r"^annual conference\s+", "", event, flags=re.I)
        event = re.sub(r"\bNov\.?\s+(?=" + YEAR + ")", "", event)
        item = {"year": ys[0] if ys else None, "event": drop_dates(event),
                "kind": kind, "title": c.get("title")}
        out.append({k: v for k, v in item.items() if v is not None})
    return out


def parse_courses(sec):
    out = []
    for p in sec.get("courses", []):
        if is_note(p) or not years(p):
            continue
        title, _, rest = p.partition(", ")
        y = years(rest)
        detail = drop_dates(rest)
        out.append({"title": clean(title), "detail": clean(detail + (", %d" % y[-1] if y else ""))})
    return out


def parse_grants(sec):
    out = []
    for p in sec.get("grants", []):
        amount = re.search(r"\d+(?:[.,]\d+)?\s*[KkMm]?\s*NOK", p)
        ys = years(p)
        title = p.replace(amount.group(0), " ") if amount else p
        title = re.sub(r"«|»|“|”", "", drop_dates(title))
        item = {"year": ys[0] if ys else None, "title": clean(title), "amount": amount.group(0) if amount else None}
        out.append({k: v for k, v in item.items() if v is not None})
    return out


def parse_innovation(sec):
    out = []
    for p in sec.get("innovation:dofi", []):
        title, rest = quoted(p)
        if not title:
            continue
        ys = years(rest)
        role = re.search(r"(main|contributing|co-?)\s*inventor", rest, re.I)
        org = re.findall(r"\(([^()]*)\)\s*\.?\s*$", rest)
        detail = " · ".join(x for x in [role.group(0).capitalize() if role else None, org[0] if org else None] if x)
        item = {"year": ys[0] if ys else None, "title": "Invention disclosure (DOFI): " + clean(title),
                "detail": detail or None}
        out.append({k: v for k, v in item.items() if v is not None})
    for p in sec.get("innovation:project", []):
        ys = years(p)
        item = {"year": ys[0] if ys else None, "title": "Innovation project: " + drop_dates(p)}
        out.append({k: v for k, v in item.items() if v is not None})
    return out


def parse_groups(sec):
    out = []
    for p in sec.get("research_groups", []):
        if p.endswith(":"):
            continue
        period = None
        m = re.search(r"\(([^()]*\d[^()]*)\)\s*$", p)
        if m:
            period, p = m.group(1), p[:m.start()]
        name, _, org = p.partition(", ")
        org = re.sub(r"\s*\([A-Z]{2,6}\)\s*$", "", org.strip())
        item = {"name": clean(name), "org": clean(org) or None, "period": clean(period) if period else None}
        out.append({k: v for k, v in item.items() if v is not None})
    return out


def parse_supervision(sec):
    out, cur = [], None
    for p in sec.get("supervision", []):
        m = re.match(r"(master|bachelor|phd)\b.*?(\d{4}/\d{4}|" + YEAR + r")\s*,?\s*(.*)$", p, re.I)
        if m and cur is not None:
            kind = p.split()[0].capitalize() + " thesis"
            cur["detail"] = f"{kind} {m.group(2)} · {clean(m.group(3)).lower()}"
        else:
            cur = {"title": clean(p)}
            out.append(cur)
    return out


def parse_teaching(sec):
    out = []
    for p in sec.get("teaching_courses", []):
        if p.startswith("(") and out:
            out[-1]["detail"] = clean((out[-1].get("detail", "") + " " + p).replace("(", "").replace(")", ""))
            continue
        m = re.match(r"(.*?)\s*\(([^()]*)\)\s*\.?$", p)
        title, detail = (m.group(1), m.group(2)) if m else (p, None)
        item = {"title": clean(title), "detail": clean(detail) if detail else None}
        out.append({k: v for k, v in item.items() if v is not None})
    return out


def parse_developer(sec):
    packages, apps, platforms = [], [], []
    target = packages
    for p in sec.get("developer", []):
        low = p.lower()
        if low.startswith("python packages"):
            target = packages; continue
        if low.startswith("tools webapps") or low.startswith("tool webapps"):
            target = apps; continue
        if low.startswith("educational webapps"):
            target = platforms; continue
        url = find_url(p)
        if not url or low.startswith("documentation website"):
            continue
        name, _ = quoted(p)
        desc = None
        if not name:
            m = re.match(r"(?:Developer of\s+)?(.+?)(?:\s*\(([^()]*)\))?\s*(?:website|webapp|app)?\s*:?\s*https?://", p, re.I)
            name, desc = (m.group(1), m.group(2)) if m else (p.split("http")[0], None)
        name = re.sub(r"\s+package$", "", clean(name), flags=re.I)
        item = {"name": name, "url": url}
        if desc and target is not platforms:
            item["description"] = clean(desc)
        target.append(item)
    return packages, apps, platforms


def parse_work_apps(sec):
    out = []
    for p in sec.get("work_apps", []):
        url = find_url(p)
        if not url or is_note(p) or "included apps" in p.lower() or ":" not in p.split("http")[0]:
            continue
        name, _, rest = p.partition(":")
        desc = clean(re.sub(URL, " ", rest))
        out.append({"name": clean(name), "description": desc + "." if desc else None, "url": url})
    return [{k: v for k, v in i.items() if v is not None} for i in out]


def parse_timeline(boxes):
    """Slide 1: '2007-2010' boxes with the role to their right (and the school below it)."""
    yr = re.compile(r"^(\d{4})(?:\s*[-–]\s*(\d{4}))?$")
    ybox = [b for b in boxes if len(b["paras"]) == 1 and yr.match(b["paras"][0])]
    others = [b for b in boxes if b not in ybox and not b["in_group"]]
    out = []
    for yb in ybox:
        right = [b for b in others if abs(b["y"] - yb["y"]) < 100000 and 0 < b["x"] - yb["x"] < 1300000]
        if not right:
            continue
        tb = min(right, key=lambda b: b["x"] - yb["x"])
        s, e = yr.match(yb["paras"][0]).groups()
        kind = "education" if yb["x"] < 2000000 else "work"
        title, _, org = tb["paras"][0].partition(", ")
        if kind == "education":
            below = [b for b in others if abs(b["x"] - tb["x"]) < 60000 and 50000 < b["y"] - tb["y"] < 220000]
            org = below[0]["paras"][0] if below else org
        item = {"type": kind, "start": int(s), "end": int(e) if e else None,
                "title": clean(title), "org": clean(org) or None}
        out.append({k: v for k, v in item.items() if v is not None})
    return sorted(out, key=lambda i: (i["start"], i["type"]))


def parse_deck(data):
    boxes = read_boxes(data)
    sec = sections(boxes)
    packages, apps, platforms = parse_developer(sec)
    about = " ".join(sec.get("about", []))
    parsed = {
        "about": [{"value": about}] if about else [],
        "competencies": [{"value": clean(p) + ""} for p in sec.get("competencies", [])],
        "journey": parse_timeline(boxes.get(1, [])),
        "research": parse_research(sec),
        "conferences": parse_conferences(sec),
        "research_groups": parse_groups(sec),
        "grants": parse_grants(sec),
        "innovation": parse_innovation(sec),
        "courses": parse_courses(sec),
        "teaching_courses": parse_teaching(sec),
        "supervision": parse_supervision(sec),
        "packages": packages,
        "apps": apps,
        "platforms": platforms,
        "work_apps": parse_work_apps(sec),
    }
    # Everything that must never reach the site
    private = list(sec.get("private", []))
    for boxes_ in boxes.values():
        for b in boxes_:
            for p in b["paras"]:
                if re.search(r"\+\d{2}\s?\d{2,3}\s?\d{2,3}|@", p) and WORK_EMAIL not in p.lower():
                    private.append(p)
                private += [e for e in re.findall(r"[\w.+-]+@[\w-]+\.[\w.]+", p) if e.lower() != WORK_EMAIL]
    return parsed, sorted(set(private))


# ─────────────────────────────────────────────────────────────── sections ↔ cv.yaml
#  path in cv.yaml, list kind, how new items are ordered, field order
SECTIONS = {
    "about":            (["profile", "about"], "scalar", None, []),
    "competencies":     (["profile", "competencies"], "strlist", "deck", []),
    "journey":          (["journey"], "list", "start_asc", ["type", "start", "end", "title", "org"]),
    "research":         (["research"], "list", "year_desc", ["year", "type", "title", "venue", "doi", "url"]),
    "conferences":      (["conferences"], "list", "year_desc", ["year", "event", "kind", "title"]),
    "research_groups":  (["research_groups"], "list", "deck", ["name", "org", "period"]),
    "grants":           (["grants"], "list", "year_desc", ["year", "title", "amount"]),
    "innovation":       (["innovation"], "list", "year_desc", ["year", "title", "detail"]),
    "courses":          (["courses"], "list", "deck", ["title", "detail"]),
    "teaching_courses": (["teaching", "courses"], "list", "deck", ["title", "detail"]),
    "supervision":      (["teaching", "supervision"], "list", "deck", ["title", "detail"]),
    "packages":         (["developing", "packages"], "list", "deck", ["name", "description", "url"]),
    "apps":             (["developing", "apps"], "list", "deck", ["name", "description", "url"]),
    "platforms":        (["teaching", "platforms"], "list", "deck", ["name", "url"]),
    "work_apps":        (["developing", "work_apps"], "list", "deck", ["name", "description", "url"]),
}

SYN = [
    (r"norwegian institute (?:for|of) public health", "niph"), (r"\bfhi\b", "niph"),
    (r"(?:uit )?the arctic university of norway(?: \(?uit\)?)?", "uit"), (r"\bcentre\b", "center"),
    (r"\banalyse\b", "analyze"), (r"modelling", "modeling"), (r"’", "'"),
]
STOP = {"the", "and", "for", "of", "in", "a", "an", "to", "on", "with", "using", "from", "by",
        "at", "as", "is", "its", "into", "using"}


def norm(s):
    s = unicodedata.normalize("NFKC", str(s or "")).lower()
    s = re.sub(URL, " ", s)
    for a, b in SYN:
        s = re.sub(a, b, s)
    s = re.sub(r"^\s*(?:chapter \d+\.?|invention disclosure \(dofi\):|innovation project:|developer of)\s*", "", s)
    s = re.sub(r"[^\w\s]", " ", s)
    return " ".join(s.split())


def sim(a, b):
    a, b = norm(a), norm(b)
    if not a or not b:
        return 0.0
    r = difflib.SequenceMatcher(None, a, b).ratio()
    A_ = {w for w in a.split() if w not in STOP and len(w) > 1}
    B_ = {w for w in b.split() if w not in STOP and len(w) > 1}
    c = len(A_ & B_) / min(len(A_), len(B_)) if A_ and B_ and min(len(A_), len(B_)) >= 2 else 0
    return max(r, 0.9 * c)


def nurl(u):
    return re.sub(r"^https?://(www\.)?", "", str(u or "").lower()).rstrip("/.")


def _year(i):
    v = i.get("year") if isinstance(i, dict) else None
    m = re.search(r"\d{4}", str(v)) if v is not None else None
    return int(m.group(0)) if m else None


def score(section, a, b):
    """How likely deck item a and cv.yaml (or older deck) item b are the same thing, 0..1."""
    if not isinstance(b, dict):
        b = {"value": b}
    if section in ("packages", "apps", "platforms", "work_apps"):
        if a.get("url") and nurl(a.get("url")) == nurl(b.get("url")):
            return 1.0
        return 0.8 * sim(a.get("name"), b.get("name"))
    if section == "research":
        if a.get("doi") and str(a.get("doi")).lower() == str(b.get("doi", "")).lower():
            return 1.0
        if a.get("url") and nurl(a.get("url")) == nurl(b.get("url")):
            return 1.0
        return sim(a.get("title"), b.get("title"))
    if section == "conferences":
        same_year = _year(a) == _year(b)
        if a.get("title") and b.get("title"):
            s = sim(a["title"], b["title"])
        elif not a.get("title") and not b.get("title"):
            s = sim(a.get("event"), b.get("event")) if same_year else 0.0
        else:
            s = 0.0
        return min(1.0, s + (0.1 if same_year and s else 0))
    if section in ("grants", "innovation"):
        s = sim(a.get("title"), b.get("title"))
        return 0.5 + 0.5 * s if _year(a) == _year(b) and s > 0.3 else 0.7 * s
    if section == "journey":
        txt = lambda i: "%s %s" % (i.get("title", ""), i.get("org", ""))
        s = sim(txt(a), txt(b))
        same = a.get("type") == b.get("type") and int(float(a.get("start", 0))) == int(float(b.get("start", -1)))
        return 0.55 + 0.45 * s if same and s > 0.2 else 0.75 * s
    if section == "teaching_courses":
        ca = re.match(r"[A-Z]{2,4}-\d{3,4}", a.get("title", ""))
        cb = re.match(r"[A-Z]{2,4}-\d{3,4}", b.get("title", ""))
        if ca and cb and ca.group(0) == cb.group(0):
            return 0.95
    key = lambda i: i.get("title") or i.get("name") or i.get("value") or ""
    return sim(key(a), key(b))


def same_entry(a, b):
    """Two versions of one deck item: everything but the numbers is (nearly) the same."""
    flat = lambda i: re.sub(r"\d+", " ", " ".join(str(v) for k, v in sorted(i.items()) if not k.startswith("_")))
    return difflib.SequenceMatcher(None, flat(a), flat(b)).ratio()


def pair(section, xs, ys, threshold=0.6, deck=False):
    """Greedy one-to-one matching; returns {index in xs: index in ys}.
    deck=True compares two versions of the PowerPoint, where an item whose only
    change is a number (a year, an amount) is still the same item."""
    cands = []
    for i, x in enumerate(xs):
        for j, y in enumerate(ys):
            if x == y:
                cands.append((2.0, i, j))
            else:
                s = score(section, x, y)
                if deck:
                    s = max(s, same_entry(x, y) if same_entry(x, y) >= 0.9 else 0)
                if s >= threshold:
                    cands.append((s, i, j))
    cands.sort(key=lambda c: (-c[0], c[1], c[2]))
    got, used = {}, set()
    for s, i, j in cands:
        if i not in got and j not in used:
            got[i] = j
            used.add(j)
    return got


# ─────────────────────────────────────────────────────────────── editing cv.yaml as text

def ind(line):
    return len(line) - len(line.lstrip(" "))


def blank_or_comment(line):
    s = line.strip()
    return not s or s.startswith("#")


def yscalar(v):
    if isinstance(v, bool):
        return "true" if v else "false"
    if isinstance(v, (int, float)):
        return str(v)
    out = yaml.safe_dump(str(v), allow_unicode=True, width=10 ** 9, default_flow_style=True)
    out = out.strip()
    if out.endswith("\n..."):
        out = out[:-4].strip()
    elif out.endswith("..."):
        out = out[:-3].strip()
    return out


class Doc:
    def __init__(self, text):
        self.lines = text.split("\n")

    def text(self):
        return "\n".join(self.lines)

    def block_end(self, i, indent):
        j = i + 1
        while j < len(self.lines):
            l = self.lines[j]
            if not blank_or_comment(l) and ind(l) <= indent:
                break
            j += 1
        while j - 1 > i and blank_or_comment(self.lines[j - 1]) and (not self.lines[j - 1].strip() or ind(self.lines[j - 1]) <= indent):
            j -= 1
        return j

    def find(self, path):
        lo, hi, keyline, kind = 0, len(self.lines), None, None
        for key in path:
            child, hit = None, None
            for j in range(lo, hi):
                l = self.lines[j]
                if blank_or_comment(l):
                    continue
                if child is None:
                    child = ind(l)
                if ind(l) == child and re.match(re.escape(key) + r":(\s|$)", l.strip()):
                    hit = j
                    break
            if hit is None:
                return None
            keyline, kind = hit, child
            lo, hi = hit + 1, self.block_end(hit, child)
        return keyline, kind, hi

    def items(self, path):
        """[(start, end, value)] for the list at path."""
        f = self.find(path)
        if not f:
            return None, []
        keyline, kind, hi = f
        starts, item_ind = [], None
        for j in range(keyline + 1, hi):
            l = self.lines[j]
            if blank_or_comment(l):
                continue
            if l.strip().startswith("-") and (item_ind is None or ind(l) == item_ind):
                item_ind = ind(l)
                starts.append(j)
        spans = []
        for k, s in enumerate(starts):
            e = starts[k + 1] if k + 1 < len(starts) else hi
            while e - 1 > s and blank_or_comment(self.lines[e - 1]) and (not self.lines[e - 1].strip() or ind(self.lines[e - 1]) <= item_ind):
                e -= 1
            val = yaml.safe_load(textwrap.dedent("\n".join(self.lines[s:e])))[0]
            spans.append((s, e, val))
        return (keyline, kind, hi, item_ind if item_ind is not None else kind + 2), spans

    # field-level edits inside one list item ------------------------------------
    def _field(self, s, e, item_ind, key):
        fi = item_ind + 2
        for j in range(s, e):
            l = self.lines[j]
            body = l[item_ind + 2:] if j == s else l
            if (j == s and re.match(re.escape(key) + r":(\s|$)", body)) or \
               (j > s and ind(l) == fi and re.match(re.escape(key) + r":(\s|$)", l.strip())):
                k = j + 1
                while k < e and (not self.lines[k].strip() or ind(self.lines[k]) > fi):
                    k += 1
                return j, k
        return None

    def set_field(self, s, e, item_ind, key, value):
        """Returns the change in line count."""
        f = self._field(s, e, item_ind, key)
        fi = item_ind + 2
        if value is None:
            if not f:
                return 0
            j, k = f
            if j == s:                       # field sits on the "- " line: promote the next one
                nxt = self._next_field(k, e, fi)
                if nxt is None:
                    return 0
                self.lines[s] = " " * item_ind + "- " + self.lines[nxt].strip()
                del self.lines[nxt]
                del self.lines[s + 1:k]
                return -(k - s)
            del self.lines[j:k]
            return -(k - j)
        new = "%s: %s" % (key, yscalar(value))
        if f:
            j, k = f
            self.lines[j:k] = [(" " * item_ind + "- " if j == s else " " * fi) + new]
            return 1 - (k - j)
        last = e
        while last - 1 > s and blank_or_comment(self.lines[last - 1]):
            last -= 1
        self.lines.insert(last, " " * fi + new)
        return 1

    def _next_field(self, k, e, fi):
        for j in range(k, e):
            if not blank_or_comment(self.lines[j]) and ind(self.lines[j]) == fi:
                return j
        return None


def render_item(item, item_ind, fields):
    if not isinstance(item, dict):
        return [" " * item_ind + "- " + yscalar(item)]
    keys = [k for k in fields if item.get(k) is not None] + [k for k in item if k not in fields and not k.startswith("_")]
    lines = []
    for n, k in enumerate(keys):
        lines.append((" " * item_ind + "- " if n == 0 else " " * (item_ind + 2)) + "%s: %s" % (k, yscalar(item[k])))
    return lines


def yaml_value(section, deck_item):
    return deck_item["value"] if SECTIONS[section][1] in ("strlist", "scalar") else deck_item


# ─────────────────────────────────────────────────────────────── the sync

def plan_section(section, old, new, yitems):
    """Return a list of actions: ('add', deck_index) / ('remove', y_index) / ('update', y_index, {field: value})."""
    acts, notes = [], []
    on = pair(section, new, old, deck=True)            # new deck index -> old deck index
    olds_paired = set(on.values())
    ydicts = [y if isinstance(y, dict) else {"value": y} for y in yitems]
    oy = pair(section, old, ydicts)                    # old deck index -> cv.yaml index
    ny = pair(section, new, ydicts)                    # new deck index -> cv.yaml index
    for i, item in enumerate(new):
        if i in on:
            o = old[on[i]]
            if o == item:
                continue
            j = oy.get(on[i], ny.get(i))
            if j is None:
                notes.append("edited in the PowerPoint but not found in cv.yaml: %s" % label(item))
                continue
            if SECTIONS[section][1] in ("strlist", "scalar"):
                acts.append(("update", j, {"value": item["value"]}))
            else:
                ch = {k: item.get(k) for k in set(o) | set(item) if not k.startswith("_") and o.get(k) != item.get(k)}
                acts.append(("update", j, ch))
        else:
            if i in ny and ny[i] not in oy.values():
                continue                           # already in cv.yaml (added by hand)
            acts.append(("add", i))
    for k, o in enumerate(old):
        if k not in olds_paired:
            j = oy.get(k)
            if j is not None:
                acts.append(("remove", j))
            else:
                notes.append("deleted from the PowerPoint, nothing to remove in cv.yaml: %s" % label(o))
    return acts, notes


def label(i):
    if not isinstance(i, dict):
        return str(i)[:90]
    t = i.get("title") or i.get("name") or i.get("event") or i.get("value") or ""
    y = i.get("year") or i.get("start")
    return ("%s (%s)" % (t, y) if y else t)[:110]


def apply(doc, section, acts, new):
    path, kind, order, fields = SECTIONS[section]
    log = []
    if kind == "scalar":
        for a in acts:
            f = doc.find(path)
            if not f:
                continue
            keyline, kind_ind, _ = f
            end = doc.block_end(keyline, kind_ind)
            body = textwrap.wrap(a[2]["value"], 80)
            doc.lines[keyline:end] = [" " * kind_ind + path[-1] + ": >-"] + [" " * (kind_ind + 2) + l for l in body]
            log.append("~ %s rewritten" % ".".join(path))
        return log
    # removals and updates first, from the bottom up so line numbers stay valid
    meta, spans = doc.items(path)
    if meta is None:
        log.append("! %s not found in cv.yaml" % ".".join(path))
        return log
    item_ind = meta[3]
    for a in sorted([a for a in acts if a[0] != "add"], key=lambda a: -spans[a[1]][0]):
        s, e, val = spans[a[1]]
        if a[0] == "remove":
            del doc.lines[s:e]
            log.append("- removed %s" % label(val))
        elif kind == "strlist":
            doc.lines[s:e] = render_item(a[2]["value"], item_ind, fields)
            log.append("~ %s -> %s" % (label(val), a[2]["value"][:90]))
        else:
            for k, v in sorted(a[2].items()):
                e += doc.set_field(s, e, item_ind, k, v)
            log.append("~ %s: %s" % (label(val), ", ".join("%s=%s" % (k, v) for k, v in sorted(a[2].items()))))
    # additions
    for a in [a for a in acts if a[0] == "add"]:
        item = yaml_value(section, new[a[1]])
        meta, spans = doc.items(path)
        pos = where(section, order, item, spans, new, a[1], meta)
        doc.lines[pos:pos] = render_item(item, meta[3], fields)
        log.append("+ added %s" % label(item))
    return log


def where(section, order, item, spans, new, idx, meta):
    end_of_list = spans[-1][1] if spans else meta[0] + 1
    vals = [v for _, _, v in spans]
    if order == "year_desc" and isinstance(item, dict):
        y = _year(item)
        if y is not None:
            for s, _, v in spans:
                vy = _year(v)
                if vy is not None and vy < y:
                    return s
        return end_of_list
    if order == "start_asc":
        last = None
        for s, e, v in spans:
            if float(v.get("start", 0)) <= float(item.get("start", 0)):
                last = e
        return last if last is not None else (spans[0][0] if spans else end_of_list)
    # "deck": after the cv.yaml item that matches the previous deck item
    ydicts = [v if isinstance(v, dict) else {"value": v} for v in vals]
    m = pair(section, new, ydicts)
    for k in range(idx - 1, -1, -1):
        if k in m:
            return spans[m[k]][1]
    for k in range(idx + 1, len(new)):
        if k in m:
            return spans[m[k]][0]
    return end_of_list


def baseline_report(parsed, data):
    print("First run: recorded the PowerPoint as the baseline. cv.yaml was not changed.")
    print("From now on, what you change in the PowerPoint is copied into cv.yaml.\n")
    print("Differences seen now (left as they are):")
    for section, (path, kind, _, _) in SECTIONS.items():
        if kind == "scalar":
            continue
        ys = get_path(data, path) or []
        yd = [y if isinstance(y, dict) else {"value": y} for y in ys]
        m = pair(section, parsed[section], yd)
        only_deck = [label(parsed[section][i]) for i in range(len(parsed[section])) if i not in m]
        only_yaml = [label(yd[j]) for j in range(len(yd)) if j not in m.values()]
        if only_deck or only_yaml:
            print("  %s" % ".".join(path))
            for t in only_deck:
                print("    in the PowerPoint only: %s" % t)
            for t in only_yaml:
                print("    on the site only:       %s" % t)


def get_path(data, path):
    for k in path:
        if not isinstance(data, dict):
            return None
        data = data.get(k)
    return data


def privacy_check(old_text, new_text, private):
    bad = []
    for p in private:
        for piece in [p] + re.split(r",\s*|\s{2,}", p):
            piece = piece.strip()
            if len(piece) >= 6 and piece in new_text and piece not in old_text:
                bad.append(piece)
    for m in re.findall(r"\+\d{2}[\s\d]{6,}", new_text):
        if m not in old_text:
            bad.append(m.strip())
    for m in re.findall(r"[\w.+-]+@[\w-]+\.[\w.]+", new_text):
        if m.lower() != WORK_EMAIL and m not in old_text:
            bad.append(m)
    return sorted(set(bad))


def read_bytes(path, tries=5):
    for n in range(tries):
        try:
            with open(path, "rb") as f:
                data = f.read()
            zipfile.ZipFile(io.BytesIO(data)).testzip()
            return data
        except (PermissionError, zipfile.BadZipFile, OSError):
            if n == tries - 1:
                raise
            time.sleep(1.5)


def run_once(pptx, ypath, dry=False, rebaseline=False):
    parsed, private = parse_deck(read_bytes(pptx))
    old_text = ypath.read_text(encoding="utf-8")
    data = yaml.safe_load(old_text)
    state = json.loads(STATE.read_text(encoding="utf-8")) if STATE.exists() else None

    if state is None or rebaseline:
        if state is None:
            baseline_report(parsed, data)
        else:
            print("Baseline reset to the current PowerPoint. cv.yaml was not changed.")
        if not dry:
            save_state(parsed)
        return 0

    doc, log, notes = Doc(old_text), [], []
    for section, (path, kind, _, _) in SECTIONS.items():
        old = state["sections"].get(section, [])
        new = parsed[section]
        if old == new:
            continue
        ys = get_path(yaml.safe_load(doc.text()), path)
        if kind == "scalar":
            if old != new and new:
                acts = [("update", 0, {"value": new[0]["value"]})]
                n = []
            else:
                acts, n = [], []
        else:
            acts, n = plan_section(section, old, new, ys or [])
        notes += ["%s: %s" % (".".join(path), x) for x in n]
        if acts:
            log += ["%s: %s" % (".".join(path), x) for x in apply(doc, section, acts, new)]

    stamp = dt.datetime.now().strftime("%H:%M:%S")
    if not log:
        print("[%s] cv.yaml is up to date." % stamp)
        for x in notes:
            print("   note: " + x)
        if not dry:
            save_state(parsed)
        return 0

    new_text = doc.text()
    try:
        yaml.safe_load(new_text)
    except yaml.YAMLError as e:
        print("[%s] Not written: the result would not be valid YAML (%s)." % (stamp, e))
        return 2
    leaks = privacy_check(old_text, new_text, private)
    if leaks:
        print("[%s] Not written: the change would put private details on the site:" % stamp)
        for x in leaks:
            print("   " + x)
        return 3

    print("[%s] %s cv.yaml:" % (stamp, "Would change" if dry else "Updated"))
    for x in log:
        print("   " + x)
    for x in notes:
        print("   note: " + x)
    if dry:
        diff = difflib.unified_diff(old_text.splitlines(), new_text.splitlines(), "cv.yaml", "cv.yaml (synced)", lineterm="", n=1)
        print("\n".join(diff))
        return 0
    BACKUPS.mkdir(exist_ok=True)
    (BACKUPS / ("cv-%s.yaml" % dt.datetime.now().strftime("%Y%m%d-%H%M%S"))).write_text(old_text, encoding="utf-8")
    for old_b in sorted(BACKUPS.glob("cv-*.yaml"))[:-20]:
        old_b.unlink()
    ypath.write_text(new_text, encoding="utf-8", newline="\n")
    save_state(parsed)
    return 0


def save_state(parsed):
    STATE.write_text(json.dumps({"updated": dt.datetime.now().isoformat(timespec="seconds"),
                                 "sections": parsed}, ensure_ascii=False, indent=1), encoding="utf-8")


def watch(pptx, ypath):
    print("Watching %s\nSave the PowerPoint to update cv.yaml. Press Ctrl+C to stop.\n" % pptx)
    last = None
    while True:
        try:
            st = os.stat(pptx)
            sig = (st.st_mtime_ns, st.st_size)
        except FileNotFoundError:
            sig = None
        if sig and sig != last:
            time.sleep(1.5)                   # let PowerPoint finish writing
            try:
                st2 = os.stat(pptx)
                if (st2.st_mtime_ns, st2.st_size) == sig:
                    run_once(pptx, ypath)
                    last = sig
            except (PermissionError, zipfile.BadZipFile, OSError) as e:
                print("Couldn't read the PowerPoint yet (%s); trying again." % e.__class__.__name__)
        time.sleep(2)


def main():
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except Exception:
            pass
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--pptx", type=Path, default=DEFAULT_PPTX, help="the PowerPoint CV (default: %(default)s)")
    ap.add_argument("--yaml", type=Path, default=DEFAULT_YAML, help="cv.yaml to update (default: %(default)s)")
    ap.add_argument("--watch", action="store_true", help="keep running and sync on every save")
    ap.add_argument("--dry-run", action="store_true", help="show the changes without writing them")
    ap.add_argument("--rebaseline", action="store_true", help="treat the current PowerPoint as already synced")
    ap.add_argument("--show", action="store_true", help="print what was read from the PowerPoint and exit")
    a = ap.parse_args()
    if not a.pptx.exists():
        sys.exit("PowerPoint not found: %s (use --pptx)" % a.pptx)
    if a.show:
        parsed, _ = parse_deck(read_bytes(a.pptx))
        print(yaml.safe_dump(parsed, allow_unicode=True, sort_keys=False, width=120))
        return
    if a.watch:
        try:
            watch(a.pptx, a.yaml)
        except KeyboardInterrupt:
            print("\nStopped.")
        return
    sys.exit(run_once(a.pptx, a.yaml, dry=a.dry_run, rebaseline=a.rebaseline))


if __name__ == "__main__":
    main()
