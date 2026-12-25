#!/usr/bin/env python3
"""Звіряє конспект із джерелом і показує, що могло загубитися.

python3 -I povnota.py --source лекція.pptx [ще файли] --notes конспект.docx

Шукає в джерелі норми, судові справи, дати, числа, визначення, заголовки, переліки й речення без сліду в конспекті.
Це підказка для перевірки: перефразоване речення теж може потрапити у список.
"""
import argparse
import importlib.util
import os
import re

HERE = os.path.dirname(os.path.abspath(__file__))
spec = importlib.util.spec_from_file_location(
    "posylannia", os.path.join(HERE, "..", "..", "perevirka-posylan", "scripts", "posylannia.py"))
P = importlib.util.module_from_spec(spec)
spec.loader.exec_module(P)

STOP = set("""який яка яке які якого якої яких якими цього цієї цих цими також може можуть бути було були його
якщо тобто інших інші інший через після перед щодо проти серед лише тільки більше менше кожен кожна коли
наприклад відповідно україни стаття статті частина частини пункт закон закону повинен повинна мають""".split())
DEF_RE = re.compile(r"^\W*([А-ЯІЇЄҐ][^.:;!?\n]{2,90}?)\s+(?:[–—-]\s*(?:це\s)?|це\s)", re.M)
NUM_RE = re.compile(r"(?<![\w./-])\d+(?:[  ]\d{3})*(?:[.,]\d+)?\s?(?:%|грн|дн\w*|доб\w*|годин\w*|місяц\w*|рок\w*|рік|років|"
                    r"НМДГ|неоподатк\w+|прожитк\w+|осіб|особ\w*|тис\w*|млн|км|метр\w*)", re.I)


def stems(s):
    """Грубі основи слів: перші 5-6 літер, щоб відмінок не заважав."""
    return {w[:6] if len(w) > 7 else w[:5] for w in re.findall(r"[а-яіїєґa-z'’]{4,}", s.lower()) if w not in STOP}


def numbers(s):
    out = set()
    for m in NUM_RE.findall(s):
        m = re.sub(r"(?<=\d)[  ](?=\d)", "", m)
        g = re.match(r"([\d.,]+)\s?(.*)", m)
        out.add((g[1].replace(",", "."), g[2].lower()[:3]))
    return out


def norms(r):
    """Окремі пари «акт, стаття»: «ст. 175, 177 ЦПК» дає дві."""
    out = {}
    for act, items in r["articles"].items():
        for label, v in items.items():
            tail = label.split("ст.", 1)[1]
            for n in re.findall(r"\d+(?:-\d+)?", tail):
                out[(act, n)] = v["context"]
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--source", nargs="+", required=True)
    ap.add_argument("--notes", nargs="+", required=True)
    ap.add_argument("--share", type=float, default=0.5, help="яка частка слів речення має бути в конспекті")
    a = ap.parse_args()
    src = P.normalize("\n".join(P.read(f) for f in a.source))
    notes = P.normalize("\n".join(P.read(f) for f in a.notes))
    if len(src.split()) < 20:
        raise SystemExit("У джерелі майже немає тексту. Мабуть, це скан або картинки: прочитай їх очима й перевір вручну.")
    today = P.dt.date.today()
    rs, rn = P.analyse(src, today), P.analyse(notes, today)
    nst = stems(notes)
    total = 0

    def show(title, items):
        nonlocal total
        items = list(dict.fromkeys(items))
        total += len(items)
        print(f"\n{title}: {len(items) or 'усе на місці'}")
        for i in items:
            print("  -", re.sub(r"\s+", " ", i)[:260])

    print(f"Джерело: {len(src.split())} слів. Конспект: {len(notes.split())} слів.")
    a_, b_ = norms(rs), norms(rn)
    show("Норми, яких немає", [f"ст. {n} {act}: …{c}…" for (act, n), c in a_.items() if (act, n) not in b_])
    show("Закони, яких немає", [f"«{k}»" for k in rs["laws"] if not any(stems(k) <= stems(x) for x in rn["laws"])
                                and not stems(k) <= nst])
    show("Судові справи, яких немає", [k for k in rs["cases"] if k not in rn["cases"]])
    ds = {P.parse_date(m): m[0] for m in P.DATE_RE.finditer(src)}
    dn = {P.parse_date(m) for m in P.DATE_RE.finditer(notes)}
    show("Дати, яких немає", [t for d, t in ds.items() if d and d not in dn])
    nn = numbers(notes)
    show("Числа й строки, яких немає", [f"{x} {u}…" for x, u in sorted(numbers(src)) if (x, u) not in nn])
    show("Терміни з визначенням, яких немає", [m[1] for m in DEF_RE.finditer(src) if stems(m[1]) and not stems(m[1]) <= nst])

    lost = []
    for s in re.split(r"(?<=[.!?;])\s+|\n+", src):
        st = stems(s)
        if len(st) < 3:
            continue
        if len(st & nst) / len(st) < a.share:
            lost.append(s.strip())
    show("Речення й пункти без сліду в конспекті", lost)
    print(f"\nУсього для перевірки: {total}. Кожен пункт додай у конспект або свідомо познач як неважливий.")


if __name__ == "__main__":
    main()
