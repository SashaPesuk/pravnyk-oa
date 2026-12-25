#!/usr/bin/env python3
"""Витягує правові посилання з тексту й шукає формальні помилки. Зміст норм не перевіряє."""
import argparse
import datetime as dt
import json
import re
import subprocess
import sys
import zipfile
import xml.etree.ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
SUP = str.maketrans("⁰¹²³⁴⁵⁶⁷⁸⁹", "0123456789")
MONTHS = {m: i + 1 for i, m in enumerate(
    "січня лютого березня квітня травня червня липня серпня вересня жовтня листопада грудня".split())}

# Довші назви стоять раніше, щоб «цивільного процесуального» не стало ЦК.
CODES = [
    ("КПК", r"КПКУ?|кримінальн\w+\s+процесуальн\w+\s+кодекс\w*"),
    ("ЦПК", r"ЦПКУ?|цивільн\w+\s+процесуальн\w+\s+кодекс\w*"),
    ("ГПК", r"ГПКУ?|господарськ\w+\s+процесуальн\w+\s+кодекс\w*"),
    ("КВК", r"КВК|кримінально-виконавч\w+\s+кодекс\w*"),
    ("КАС", r"КАСУ?|кодекс\w*\s+адміністративного\s+судочинства"),
    ("КУпАП", r"КУпАП|кодекс\w*\s+(?:України\s+)?про\s+адміністративні\s+правопорушення"),
    ("КЗпП", r"КЗпП|кодекс\w*\s+законів\s+про\s+працю"),
    ("КК", r"ККУ?|кримінальн\w+\s+кодекс\w*"),
    ("ЦК", r"ЦКУ?|цивільн\w+\s+кодекс\w*"),
    ("ГК", r"ГКУ?|господарськ\w+\s+кодекс\w*"),
    ("СК", r"СКУ?|сімейн\w+\s+кодекс\w*"),
    ("ЗК", r"ЗКУ?|земельн\w+\s+кодекс\w*"),
    ("ПК", r"ПКУ?|податков\w+\s+кодекс\w*"),
    ("Конституція", r"конституці[яїією]+"),
    ("Конвенція", r"конвенці[яїією]+|ЄКПЛ"),
]
CODE_RE = re.compile("|".join(
    rf"(?P<c{i}>(?<!\w)(?:{p})(?!\w))" for i, (_, p) in enumerate(CODES)), re.I)
LAW_RE = re.compile(r"Закон\w*\s+(?:України\s+)?[«\"“]([^»\"”]{3,250})[»\"”]", re.I)
NUM = r"\d{1,4}(?:-\d{1,2}(?!\d))?"
ART_RE = re.compile(
    rf"(?<!\w)(?:ст\.\s*ст\.|стст\.|ст\.|статт\w+|статей)\s*({NUM}(?:\s*(?:,|;|та|і|й|–|—|-)\s*{NUM}(?!\s*[./]\d))*)", re.I)
PART_RE = re.compile(
    r"((?:(?:п\.|пункт\w*|ч\.|частин\w+|абз\.)\s*\d+(?:\s*(?:,|та|і)\s*\d+)*\s*,?\s*)+)$", re.I)
CASE_RE = re.compile(r"(?<![\w/])(\d{3,4}/\d{1,6}/(\d{2})(?:-[а-яіїє]{1,2})?)(?![\w/])", re.I)
DATE_RE = re.compile(
    r"(?<!\d)(\d{1,2})\.(\d{1,2})\.(\d{4})(?!\d)|(?<!\d)(\d{1,2})\s+(" + "|".join(MONTHS) + r")\s+(\d{4})", re.I)
DECISION_RE = re.compile(r"постанов|ухвал|рішенн|вирок|вироку", re.I)


def docx_text(path):
    out = []
    with zipfile.ZipFile(path) as z:
        names = [n for n in ("word/document.xml", "word/footnotes.xml", "word/endnotes.xml") if n in z.namelist()]
        for name in names:
            for p in ET.fromstring(z.read(name)).iter(W + "p"):
                buf = ""
                for r in p.iter(W + "r"):
                    t = "".join((x.text or "") if x.tag == W + "t" else " " if x.tag in (W + "tab", W + "br") else ""
                                for x in r)
                    va = r.find(f"{W}rPr/{W}vertAlign")
                    if va is not None and va.get(W + "val") == "superscript" and t.strip().isdigit() \
                            and buf[-1:].isdigit():
                        t = "-" + t.strip()  # ст. 130 з індексом 1 -> 130-1
                    buf += t
                out.append(buf)
    return "\n".join(out)


def pptx_text(path):
    A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    out = []
    with zipfile.ZipFile(path) as z:
        num = lambda n: int(re.search(r"(\d+)\.xml$", n)[1])
        for kind in ("slides/slide", "notesSlides/notesSlide"):
            for n in sorted((n for n in z.namelist() if re.fullmatch(rf"ppt/{kind}\d+\.xml", n)), key=num):
                for p in ET.fromstring(z.read(n)).iter(A + "p"):
                    out.append("".join(t.text or "" for t in p.iter(A + "t")))
    return "\n".join(out)


def read(path):
    low = path.lower()
    if low.endswith(".pptx"):
        return pptx_text(path)
    if low.endswith(".docx"):
        return docx_text(path)
    if low.endswith(".pdf"):
        r = subprocess.run(["pdftotext", "-layout", path, "-"], capture_output=True, text=True)
        if r.returncode:
            sys.exit("Не вдалося прочитати PDF: " + r.stderr.strip())
        return r.stdout
    with open(path, encoding="utf-8-sig") as f:
        return f.read()


def normalize(t):
    t = re.sub(r"(\d)([⁰¹²³⁴⁵⁶⁷⁸⁹]+)", lambda m: m[1] + "-" + m[2].translate(SUP), t)
    return t.replace("\u00a0", " ").replace("\u00ad", "")


def parse_date(m):
    d, mo, y = (m[1], m[2], m[3]) if m[1] else (m[4], MONTHS[m[5].lower()], m[6])
    try:
        return dt.date(int(y), int(mo), int(d))
    except ValueError:
        return None


def analyse(text, today):
    text = normalize(text)
    arts, cases, laws, warn, orphan = {}, {}, {}, [], []

    def ctx(a, b):
        return re.sub(r"\s+", " ", text[max(0, a - 50):b + 60]).strip()

    found = list(ART_RE.finditer(text))
    for i, m in enumerate(found):
        end = min(len(text), m.end() + 160, found[i + 1].start() if i + 1 < len(found) else len(text))
        # Кілька статей можуть ділити одну назву кодексу: «ч. 1 ст. 15, ч. 1 ст. 16 ЦК».
        chain = i
        src = None
        while True:
            seg_end = min(len(text), found[chain].end() + 160,
                          found[chain + 1].start() if chain + 1 < len(found) else len(text))
            seg = text[found[chain].end():seg_end]
            c, l = CODE_RE.search(seg), LAW_RE.search(seg)
            stop = re.search(r"[.!?]\s+[А-ЯІЇЄҐ]|\n", seg)
            lim = stop.start() if stop else len(seg)
            opts = [(x.start(), x) for x in (c, l) if x and x.start() < lim]
            if opts:
                x = min(opts, key=lambda o: o[0])[1]
                src = CODES[int(x.lastgroup[1:])][0] if x is c else "Закон «" + re.sub(r"\s+", " ", x[1]) + "»"
                break
            if stop or chain + 1 >= len(found) or found[chain + 1].start() - found[chain].end() > 40:
                break
            chain += 1
        part = PART_RE.search(text[max(0, m.start() - 60):m.start()])
        label = (re.sub(r"\s+", " ", part[1]).strip(" ,") + " " if part else "") + "ст. " + re.sub(r"\s+", " ", m[1])
        if src:
            e = arts.setdefault(src, {}).setdefault(label, {"count": 0, "context": ctx(m.start(), end)})
            e["count"] += 1
        else:
            orphan.append(ctx(m.start(), m.end()))

    for m in LAW_RE.finditer(text):
        k = re.sub(r"\s+", " ", m[1])
        laws[k] = laws.get(k, 0) + 1

    if any(c.lastgroup == "c%d" % [n for n, _ in CODES].index("ГК") for c in CODE_RE.finditer(text)):
        warn.append("Є посилання на Господарський кодекс: він не діє з 28.08.2025. Перевірте дату події.")
    if orphan:
        warn.append(f"Статей без назви акта: {len(orphan)}. Див. список orphan.")

    dates = []
    for m in DATE_RE.finditer(text):
        d = parse_date(m)
        if d is None:
            warn.append(f"Неіснуюча дата: {m[0]}")
        else:
            dates.append((m.start(), m.end(), d))
            near = text[max(0, m.start() - 80):m.start()]
            if d > today and DECISION_RE.search(near):
                warn.append(f"Рішення з майбутньою датою: {m[0]}")

    for m in CASE_RE.finditer(text):
        year = 2000 + int(m[2])
        near = [(min(abs(m.start() - e), abs(s - m.end())), d) for s, e, d in dates
                if -120 < s - m.start() < 100
                and not CASE_RE.search(text, *((e, m.start()) if s < m.start() else (m.end(), s)))]
        d = min(near, key=lambda x: x[0])[1] if near else None
        rec = cases.setdefault(m[1], {"count": 0, "dates": [], "context": ctx(m.start(), m.end())})
        rec["count"] += 1
        if d and d.isoformat() not in rec["dates"]:
            rec["dates"].append(d.isoformat())
        if d and d.year < year:
            warn.append(f"Справа {m[1]} відкрита у {year}, а дата поруч {d:%d.%m.%Y}")
        if year > today.year:
            warn.append(f"Справа {m[1]}: рік {year} ще не настав")
    for k, r in cases.items():
        if not r["dates"]:
            warn.append(f"Справа {k}: поруч немає дати рішення")

    return {"articles": arts, "laws": laws, "cases": cases, "orphan": orphan,
            "warnings": list(dict.fromkeys(warn))}


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("file")
    ap.add_argument("--today", default=dt.date.today().isoformat())
    ap.add_argument("--json", action="store_true")
    a = ap.parse_args()
    text = read(a.file)
    if not text.strip():
        sys.exit("Текст порожній. Можливо, це скан: потрібне розпізнавання.")
    r = analyse(text, dt.date.fromisoformat(a.today))
    if a.json:
        print(json.dumps(r, ensure_ascii=False, indent=2))
        return
    print("СТАТТІ")
    for src, items in r["articles"].items():
        print(f"  {src}")
        for k, v in items.items():
            print(f"    {k} (x{v['count']}): …{v['context']}…")
    print("ЗАКОНИ")
    for k, n in r["laws"].items():
        print(f"  «{k}» (x{n})")
    print("СУДОВІ СПРАВИ")
    for k, v in r["cases"].items():
        print(f"  {k} (x{v['count']}), дати поруч: {', '.join(v['dates']) or 'немає'}")
    if r["orphan"]:
        print("СТАТТІ БЕЗ НАЗВИ АКТА")
        for o in r["orphan"]:
            print(f"  …{o}…")
    print("ПОПЕРЕДЖЕННЯ")
    for w in r["warnings"] or ["формальних помилок не знайдено"]:
        print("  - " + w)


if __name__ == "__main__":
    main()
