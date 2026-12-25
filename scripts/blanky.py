#!/usr/bin/env python3
"""Заповнює справжні бланки практики Острозької академії (бакалаврат), зберігаючи їхній вигляд.

python3 -I blanky.py config.json ПАПКА        -> tytul-zvitu.docx, shchodennyk.docx, kharakterystyka.docx

config.json (чого немає, лишається лінією з бланка):
{
 "student": "Прізвище Ім'я По батькові", "student_sign": "Ім'я ПРІЗВИЩЕ", "group": "",
 "practice": "виробничої практики", "course": "4", "department": "Кафедра ...", "from": "01.03.2027", "to": "26.03.2027", "base": "назва бази",
 "supervisor_rank": "науковий ступінь, звання", "supervisor": "Ім'я ПРІЗВИЩЕ",
 "base_supervisor": "Ім'я ПРІЗВИЩЕ", "year": "2027",
 "diary": [["01.03.2027", "Що зроблено"], ["02.03-03.03.2027", "..."]],
 "characteristic": ["абзац проєкту характеристики"]
}
Дві бази практики: запусти двічі для щоденника й характеристики; на титулі вкажи обидві бази.
"""
import copy
import io
import json
import os
import re
import sys
import zipfile

import docx
from docx.oxml.ns import qn
from docx.shared import Pt

HERE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "assets", "ostrozka")


def form(name):
    """Бланк зберігається як розпакований .docx (звичайний XML); тут він збирається в пам'яті."""
    root, buf = os.path.join(HERE, name), io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.write(os.path.join(root, "[Content_Types].xml"), "[Content_Types].xml")
        for folder, _, files in os.walk(root):
            for f in sorted(files):
                path = os.path.join(folder, f)
                rel = os.path.relpath(path, root).replace(os.sep, "/")
                if rel != "[Content_Types].xml":
                    z.write(path, rel)
    buf.seek(0)
    return docx.Document(buf)


def put(p, pattern, value):
    """Замінює збіг у абзаці. Оформлення бере з першого зачепленого фрагмента."""
    if not value:
        return
    m = re.search(pattern, "".join(r.text for r in p.runs))
    if not m:
        raise SystemExit(f"Бланк змінився, не знайдено місце: {pattern} у «{p.text[:60]}»")
    pos, done = 0, False
    for r in p.runs:
        t, a, b = r.text, pos, pos + len(r.text)
        pos = b
        if b <= m.start() or a >= m.end():
            continue
        head, tail = t[:max(0, m.start() - a)], t[m.end() - a:] if b > m.end() else ""
        r.text = head + ("" if done else value) + tail
        done = True


def at(d, start, offset=0):
    for i, p in enumerate(d.paragraphs):
        if p.text.strip().startswith(start):
            return d.paragraphs[i + offset]
    raise SystemExit("Бланк змінився, немає рядка: " + start)


def cell(c, text):
    p = c.paragraphs[0]
    for extra in c.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    if p.runs:
        p.runs[0].text = text
        for r in p.runs[1:]:
            r.text = ""
    else:
        p.add_run(text)


def title(c):
    d = form("tytul-zvitu")
    put(at(d, "Кафедра"), r".+", c.get("department"))
    put(at(d, "ПРО ПРОХОДЖЕННЯ"), r"ВИРОБНИЧОЇ ПРАКТИКИ", c.get("practice", "").upper())
    year = at(d, "4 року")
    put(year, r"_+", c.get("group"))
    put(year, r"^4", c.get("course"))
    put(at(d, "(прізвище", -1), r"_+", c.get("student"))
    if c.get("from") and c.get("to"):
        put(at(d, "Термін"), r"з_+ по_+ 20__р\.", f"з {c['from']} по {c['to']}")
    put(at(d, "База"), r"_+", c.get("base"))
    put(at(d, "(науковий", -1), r"_+", c.get("supervisor_rank"))
    put(at(d, "(Власне", -1), r"_+", c.get("supervisor"))
    if c.get("year"):
        put(at(d, "Острог"), r"20_р", f"{c['year']} р")
    return d


def diary(c):
    d = form("shchodennyk")
    put(at(d, "проходження виробничої"), r"виробничої практики", c.get("practice"))
    put(at(d, "(ПРІЗВИЩЕ", -1), r"_+", c.get("student"))
    put(at(d, "База"), r"_+", c.get("base"))
    put(at(d, "Керівник від"), r"\(власне.*\)", c.get("base_supervisor"))
    put(at(d, "Практикант"), r"\(власне.*\)", c.get("student_sign"))
    t, rows = d.tables[0], c.get("diary") or []
    if rows:
        blank = copy.deepcopy(t.rows[2]._tr)
        for r in list(t.rows)[2:]:
            t._tbl.remove(r._tr)
        for i, (day, work) in enumerate(rows, 1):
            t._tbl.append(copy.deepcopy(blank))
            cs = t.rows[-1].cells
            cell(cs[0], str(i))
            cell(cs[1], day)
            cell(cs[2], work)
        # стовпець дати в бланку вузький: 10 знаків дати не вміщаються в рядок
        need = 1300
        cols = t._tbl.tblGrid.gridCol_lst
        extra = need - int(cols[1].get(qn("w:w")))
        if extra > 0:
            for i, delta in ((1, extra), (2, -extra)):
                cols[i].set(qn("w:w"), str(int(cols[i].get(qn("w:w"))) + delta))
                for r in t.rows:
                    w = r.cells[i]._tc.get_or_add_tcPr().get_or_add_tcW()
                    w.set(qn("w:w"), cols[i].get(qn("w:w")))
                    w.set(qn("w:type"), "dxa")
    return d


def characteristic(c):
    d = form("kharakterystyka")
    name = at(d, "власне", -1)
    put(name, r"_+", c.get("student"))
    if c.get("student"):
        for r in name.runs:
            r.font.size = Pt(14)
    text = c.get("characteristic")
    hint = [p for p in d.paragraphs if p.text.startswith(("Обов’язково", "У характеристиці", "Завершують", "Характеристика має"))]
    # Пояснення з бланка не можуть лишитися в готовому документі.
    text = text or ["_" * 62] * 14
    first = hint[0]
    for t in text:
        n = copy.deepcopy(first._p)
        first._p.addprevious(n)
        p = type(first)(n, first._parent)
        put(p, r"(?s).+", t)
        for r in p.runs:
            r.italic = False
    for p in hint:
        p._p.getparent().remove(p._p)
    return d


def main():
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    with open(sys.argv[1], encoding="utf-8") as f:
        c = json.load(f)
    os.makedirs(sys.argv[2], exist_ok=True)
    for name, make in (("tytul-zvitu", title), ("shchodennyk", diary), ("kharakterystyka", characteristic)):
        path = os.path.join(sys.argv[2], name + ".docx")
        make(c).save(path)
        print("Створено", path)


if __name__ == "__main__":
    main()
