#!/usr/bin/env python3
"""Створює оформлений Word-файл: курсова, конкурсна робота, тези, звіт і щоденник практики, характеристика.

python3 -I karkas.py config.json out.docx

config.json (усі поля, крім kind, необов'язкові; відсутні дані стають лінією для заповнення):
{
 "kind": "kursova | konkurs | tezy | zvit | shchodennyk | kharakterystyka",
 "title": "Тема", "university": "", "faculty": "", "department": "", "discipline": "",
 "student": "Ім'я ПРІЗВИЩЕ", "course": "4", "group": "", "supervisor": "посада, Ім'я ПРІЗВИЩЕ",
 "city": "", "year": "2026", "cipher": "Шифр",
 "base": "база практики", "base_supervisor": "", "practice_type": "виробнича", "from": "", "to": "",
 "chapters": [{"title": "Назва розділу", "sections": ["Підрозділ"]}],
 "content": {"ВСТУП": ["абзац", "абзац"], "1.1": ["абзац"], "РОЗДІЛ 1": [], "ВИСНОВКИ 1": [], "ВИСНОВКИ": []},
 "sources": ["запис списку джерел"], "appendices": ["Назва додатка"],
 "schedule": [["Робота", "Строк"]], "diary": [["01.02.2027", "Що зроблено"]],
 "text": ["абзаци характеристики або тез"],
 "kind_title": "КВАЛІФІКАЦІЙНА РОБОТА", "roman": true, "chapter_conclusions": true,
 "sources_title": "", "ai_tools": ["Виробник, назва, версія, дата, для чого"],
 "page_number": "top-right | top-center | bottom-right | bottom-center",
 "font_size": 14, "line_spacing": 1.5
}
"""
import datetime as dt
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH as AL, WD_TAB_ALIGNMENT as TAB, WD_TAB_LEADER as LEAD
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

LINE = "_" * 28
NAMES = {"kursova": "КУРСОВА РОБОТА", "konkurs": "НАУКОВА РОБОТА", "zvit": "ЗВІТ",
         "shchodennyk": "ЩОДЕННИК ПРАКТИКИ"}


class Doc:
    def __init__(self, c, pages=None):
        self.c, self.d, self.toc, self.pages = c, Document(), [], pages
        s = self.d.sections[0]
        s.page_width, s.page_height = Mm(210), Mm(297)
        s.left_margin, s.right_margin, s.top_margin, s.bottom_margin = Mm(30), Mm(10), Mm(20), Mm(20)
        st = self.d.styles
        for name in ("Normal", "Heading 1", "Heading 2"):
            x = st[name]
            x.font.name, x.font.size = "Times New Roman", Pt(c.get("font_size", 14))
            x.font.color.rgb = RGBColor(0, 0, 0)
            rf = x.element.get_or_add_rPr().get_or_add_rFonts()
            for a in list(rf.attrib):
                if "Theme" in a or "theme" in a:
                    del rf.attrib[a]
            for a in ("ascii", "hAnsi", "cs", "eastAsia"):
                rf.set(qn("w:" + a), "Times New Roman")
            x.paragraph_format.space_before = x.paragraph_format.space_after = Pt(0)
            x.paragraph_format.line_spacing = c.get("line_spacing", 1.5)
        st["Heading 1"].font.bold = st["Heading 2"].font.bold = True
        st["Heading 1"].paragraph_format.alignment = AL.CENTER
        st["Heading 1"].paragraph_format.space_after = Pt(14)
        st["Heading 2"].paragraph_format.first_line_indent = Mm(12.5)
        st["Heading 2"].paragraph_format.space_before = Pt(12)
        st["Heading 2"].paragraph_format.space_after = Pt(6)
        lang = OxmlElement("w:lang")
        lang.set(qn("w:val"), "uk-UA")
        st["Normal"].element.get_or_add_rPr().append(lang)
        self.d.core_properties.author = "" if c["kind"] == "konkurs" else c.get("student", "")
        self.d.core_properties.comments = ""
        self.d.core_properties.title = c.get("title", "")

    def g(self, k, blank=LINE):
        return str(self.c.get(k) or blank)

    def p(self, text="", al=AL.JUSTIFY, bold=False, indent=True, after=0, left=0, single=False, keep=False):
        p = self.d.add_paragraph()
        p.add_run(text).bold = bold
        f = p.paragraph_format
        f.alignment, f.space_after = al, Pt(after)
        f.first_line_indent = Mm(12.5) if indent else Mm(0)
        f.left_indent = Mm(left)
        f.keep_with_next = keep
        if single:
            f.line_spacing = 1.0
        return p

    def center(self, t, bold=False, after=0):
        return self.p(t, AL.CENTER, bold, False, after, single=True)

    def h1(self, t, new_page=True):
        h = self.d.add_heading(t, 1)
        h.paragraph_format.page_break_before = new_page
        self.toc.append((0, t))

    def h2(self, t):
        self.d.add_heading(t, 2)
        self.toc.append((1, t))

    def body(self, key):
        for t in self.c.get("content", {}).get(key) or [""]:
            self.p(t)

    def field(self, p, code, result=""):
        for kind in ("begin", None, "separate", "text", "end"):
            r = p.add_run()
            if kind is None:
                e = OxmlElement("w:instrText")
                e.set(qn("xml:space"), "preserve")
                e.text = code
            elif kind == "text":
                r.text = result
                continue
            else:
                e = OxmlElement("w:fldChar")
                e.set(qn("w:fldCharType"), kind)
            r._r.append(e)

    def numbers(self):
        s = self.d.sections[0]
        s.different_first_page_header_footer = True
        v, h = self.c.get("page_number", "top-right").split("-")
        p = (s.header if v == "top" else s.footer).paragraphs[0]
        p.alignment = AL.RIGHT if h == "right" else AL.CENTER
        p.paragraph_format.line_spacing = 1.0
        self.field(p, "PAGE", "2")

    def toc_place(self):
        self.d.add_paragraph()  # зміст на новій сторінці
        p = self.d.paragraphs[-1]
        p.add_run("ЗМІСТ").bold = True
        p.alignment = AL.CENTER
        p.paragraph_format.page_break_before = True
        p.paragraph_format.space_after = Pt(14)
        self.toc_p = self.d.add_paragraph()

    def toc_fill(self):
        """Поле змісту з уже вписаними заголовками; номери сторінок з'являються після оновлення поля."""
        first = self.toc_p
        items = self.toc or [(0, "")]
        ps = [first]
        for _ in items[1:]:
            new = OxmlElement("w:p")
            ps[-1]._p.addnext(new)
            ps.append(type(first)(new, first._parent))
        for i, (p, (lvl, t)) in enumerate(zip(ps, items)):
            if i == 0:
                for kind in ("begin", None, "separate"):
                    r = p.add_run()
                    if kind:
                        e = OxmlElement("w:fldChar")
                        e.set(qn("w:fldCharType"), kind)
                        if kind == "begin" and not self.pages:
                            e.set(qn("w:dirty"), "true")
                    else:
                        e = OxmlElement("w:instrText")
                        e.set(qn("xml:space"), "preserve")
                        e.text = 'TOC \\o "1-2" \\h \\z \\u'
                    r._r.append(e)
            p.add_run(t + (f"\t{self.pages[i]}" if self.pages else ""))
            p.paragraph_format.left_indent = Mm(8 * lvl)
            p.paragraph_format.right_indent = Mm(10)
            p.paragraph_format.tab_stops.add_tab_stop(Mm(170), TAB.RIGHT, LEAD.DOTS)
        e = OxmlElement("w:fldChar")
        e.set(qn("w:fldCharType"), "end")
        ps[-1].add_run()._r.append(e)

    def table(self, head, rows, widths):
        t = self.d.add_table(rows=1, cols=len(head))
        t.style, t.alignment, t.autofit = "Table Grid", WD_TABLE_ALIGNMENT.CENTER, False
        for col, w in zip(t.columns, widths):
            col.width = Mm(w)
        for r in [None] + rows:
            cells = t.rows[0].cells if r is None else t.add_row().cells
            for cell, val, w in zip(cells, head if r is None else r, widths):
                cell.width = Mm(w)
                q = cell.paragraphs[0]
                q.paragraph_format.line_spacing = 1.0
                run = q.add_run(str(val))
                run.font.size, run.bold = Pt(12), r is None
                q.alignment = AL.CENTER if r is None else AL.LEFT
        rp = t.rows[0]._tr.get_or_add_trPr()
        e = OxmlElement("w:tblHeader")
        e.set(qn("w:val"), "true")
        rp.append(e)
        for row in t.rows:
            e = OxmlElement("w:cantSplit")
            row._tr.get_or_add_trPr().append(e)
        self.p("", indent=False, single=True)

    def sign(self, role, name=None):
        p = self.p(f"{role}\t____________\t{name or LINE[:22]}", AL.LEFT, indent=False, after=8, single=True)
        for pos in (75, 112):
            p.paragraph_format.tab_stops.add_tab_stop(Mm(pos))

    def title_page(self):
        c, k = self.c, self.c["kind"]
        anon = k == "konkurs"
        if anon:
            self.center(f"Шифр «{self.g('cipher', '____________')}»", True, 170)
        else:
            self.center("МІНІСТЕРСТВО ОСВІТИ І НАУКИ УКРАЇНИ", after=4)
            self.center(self.g("university"), True, 4)
            self.center(self.g("faculty"), after=4)
            self.center(self.g("department"), after=95)
        self.center(c.get("kind_title") or NAMES[k], True, 6)
        if k == "kursova":
            if c.get("discipline") or not c.get("kind_title"):
                self.center("з дисципліни «" + self.g("discipline") + "»", after=6)
        if k in ("zvit", "shchodennyk"):
            self.center(("про проходження " if k == "zvit" else "") +
                        {"виробнича": "виробничої", "навчальна": "навчальної", "ознайомча": "ознайомчої",
                         "переддипломна": "переддипломної"}.get(c.get("practice_type", ""), LINE) + " практики", after=6)
        else:
            self.center("на тему:" if not anon else "", after=4)
            self.center("«" + self.g("title") + "»", True)
        if not anon:
            self.p("", indent=False, after=60)
            rows = [f"Здобувач {self.g('course', '___')} курсу, групи {self.g('group', '________')}", self.g("student")]
            if k in ("zvit", "shchodennyk"):
                rows += ["База практики: " + self.g("base"),
                         f"Строк: з {self.g('from', '__________')} до {self.g('to', '__________')}",
                         "Керівник від закладу: " + self.g("supervisor"),
                         "Керівник від бази: " + self.g("base_supervisor")]
            else:
                rows += ["Науковий керівник: " + self.g("supervisor")]
            for r in rows:
                self.p(r, AL.LEFT, indent=False, after=4, left=75, single=True)
        # місто й рік стоять у нижньому колонтитулі лише першої сторінки
        s = self.d.sections[0]
        s.different_first_page_header_footer = True
        for x in (s.header, s.footer, s.first_page_header, s.first_page_footer):
            x.is_linked_to_previous = False  # інакше LibreOffice не показує колонтитул титулу
        p = s.first_page_footer.paragraphs[0]
        p.alignment = AL.CENTER
        p.paragraph_format.line_spacing = 1.0
        p.add_run((c.get("city", "") + " " + self.g("year", "")).strip())

    def chapters(self):
        for i, ch in enumerate(self.c.get("chapters") or [{"title": "", "sections": ["", ""]}], 1):
            n = ["I", "II", "III", "IV", "V", "VI", "VII", "VIII"][i - 1] if self.c.get("roman") else i
            self.h1(f"РОЗДІЛ {n}. {ch.get('title', '').upper()}".rstrip())
            if self.c.get("content", {}).get(f"РОЗДІЛ {i}"):
                self.body(f"РОЗДІЛ {i}")
            for j, s in enumerate(ch.get("sections", []), 1):
                self.h2(f"{i}.{j}. {s}".rstrip())
                self.body(f"{i}.{j}")
            if self.c.get("chapter_conclusions"):
                self.h2(f"Висновки до розділу {n}")
                self.body(f"ВИСНОВКИ {i}")

    def tail(self):
        self.h1(self.c.get("sources_title", "СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ"))
        for i, s in enumerate(self.c.get("sources") or [""], 1):
            self.p(f"{i}. {s}")
        if self.c.get("ai_tools"):
            self.h2("Інструменти штучного інтелекту")
            for s in self.c["ai_tools"]:
                self.p(s)
        for i, a in enumerate(self.c.get("appendices", [])):
            self.h1(f"Додаток {'АБВГДЕЖИКЛМНПРСТУФХЦШЩЮЯ'[i]}. {a}")
            self.body(f"Додаток {i + 1}")

    def build(self):
        k = self.c["kind"]
        if k in NAMES:
            self.title_page()
            self.numbers()
        if k in ("kursova", "konkurs"):
            if k == "konkurs":
                self.h1("АНОТАЦІЯ")
                self.body("АНОТАЦІЯ")
                self.toc.pop()
            self.toc_place()
            self.h1("ВСТУП")
            intro = self.c.get("content", {}).get("ВСТУП")
            if intro:
                self.body("ВСТУП")
            else:
                for t in ("Актуальність теми.", "Мета роботи.", "Завдання.", "Об'єкт дослідження.",
                          "Предмет дослідження.", "Методи дослідження.", "Структура роботи."):
                    self.p(t, bold=True)
            self.chapters()
            self.h1("ВИСНОВКИ")
            self.body("ВИСНОВКИ")
            self.tail()
            self.toc_fill()
        elif k == "zvit":
            self.toc_place()
            for t in ("ВСТУП", "1. ХАРАКТЕРИСТИКА БАЗИ ПРАКТИКИ", "2. ЗМІСТ ВИКОНАНОЇ РОБОТИ",
                      "3. ВИКОНАННЯ ІНДИВІДУАЛЬНОГО ЗАВДАННЯ", "4. ПРОБЛЕМНІ ПИТАННЯ ТА ПРОПОЗИЦІЇ", "ВИСНОВКИ"):
                self.h1(t)
                self.body(t if not t[0].isdigit() else t[0])
            self.p("", indent=False)
            self.sign("Здобувач", self.c.get("student"))
            self.tail()
            self.toc_fill()
        elif k == "shchodennyk":
            self.h1("НАПРАВЛЕННЯ НА ПРАКТИКУ")
            for a, b in (("Здобувач", "student"), ("База практики", "base"), ("Керівник від закладу", "supervisor"),
                         ("Керівник від бази", "base_supervisor")):
                self.p(f"{a}: {self.g(b)}", AL.LEFT, indent=False)
            self.p(f"Строк практики: з {self.g('from', '__________')} до {self.g('to', '__________')}", AL.LEFT,
                   indent=False, after=18)
            for t in ("Прибув на практику", "Вибув з практики"):
                self.p(t + " «___» ______________ 20___ р.", AL.LEFT, indent=False, after=4)
                self.sign("(посада)")
                self.p("М. П. (за наявності)", AL.LEFT, indent=False, after=14, single=True)
            self.h1("КАЛЕНДАРНИЙ ГРАФІК")
            sch = self.c.get("schedule") or [["", ""] for _ in range(8)]
            self.table(["№", "Назва роботи", "Строк", "Виконано"], [[i, *r, ""] for i, r in enumerate(sch, 1)],
                       [12, 95, 38, 25])
            self.sign("Керівник від закладу")
            self.sign("Керівник від бази")
            self.h1("РОБОЧІ ЗАПИСИ")
            self.table(["Дата", "Зміст виконаної роботи", "Підпис керівника"],
                       [[*r, ""] for r in self.c.get("diary") or [["", ""] for _ in range(15)]], [28, 110, 32])
            for t, who in (("ВІДГУК КЕРІВНИКА ВІД БАЗИ ПРАКТИКИ", "Керівник від бази"),
                           ("ВИСНОВОК КЕРІВНИКА ВІД ЗАКЛАДУ", "Керівник від закладу")):
                self.h1(t)
                for _ in range(12):
                    self.p("_" * 66, AL.LEFT, indent=False)
                if "ЗАКЛАДУ" in t:
                    self.p("Оцінка: за національною шкалою ____________, балів ______, ECTS ______", AL.LEFT, indent=False)
                self.sign(who)
                self.p("«___» ______________ 20___ р.", AL.LEFT, indent=False)
        elif k == "kharakterystyka":
            self.center("ХАРАКТЕРИСТИКА", True, 6)
            self.center("на здобувача " + self.g("student"), after=4)
            self.center(self.g("university"), after=14)
            for t in self.c.get("text") or [
                    f"Проходив(-ла) практику: {self.g('base')} з {self.g('from', '__________')} до "
                    f"{self.g('to', '__________')}."] + ["_" * 60] * 10:
                self.p(t)
            self.p("Рекомендована оцінка: ____________", AL.LEFT, indent=False, after=18, keep=True)
            self.sign("Керівник від бази", self.c.get("base_supervisor"))
            self.p("«___» ______________ 20___ р.          М. П. (за наявності)", AL.LEFT, indent=False)
        elif k == "tezy":
            for t in (self.g("student"), f"здобувач {self.g('course', '___')} курсу, {self.g('university')}",
                      "Науковий керівник: " + self.g("supervisor")):
                self.p(t, AL.RIGHT, indent=False, single=True)
            self.p("", indent=False)
            self.center(self.g("title").upper(), True, 12)
            for t in self.c.get("text") or [""]:
                self.p(t)
            self.p("Список використаних джерел", AL.CENTER, True, False, keep=True)
            for i, s in enumerate(self.c.get("sources") or [""], 1):
                self.p(f"{i}. {s}")
        return self.d


def find_pages(path, toc):
    """Номери сторінок заголовків за PDF із LibreOffice. None, якщо порахувати не вдалося."""
    if not (shutil.which("soffice") and shutil.which("pdftotext")):
        return None
    with tempfile.TemporaryDirectory() as d:
        subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", d, path], capture_output=True)
        pdf = os.path.join(d, os.path.splitext(os.path.basename(path))[0] + ".pdf")
        if not os.path.exists(pdf):
            return None
        raw = subprocess.run(["pdftotext", pdf, "-"], capture_output=True, text=True).stdout
    flat = lambda s: re.sub(r"\s+", "", s)
    pages = [flat(x) for x in raw.split("\f")]
    start = next((i for i, x in enumerate(pages) if re.match(r"\d*ВСТУП", x)), None)
    if start is None:
        return None
    out, cur, pos = [], start, 0
    for _, title in toc:
        key = flat(title)
        while cur < len(pages) and pages[cur].find(key, pos) < 0:
            cur, pos = cur + 1, 0
        if cur == len(pages):
            return None
        pos = pages[cur].find(key, pos) + len(key)
        out.append(cur + 1)
    return out


def check(c):
    """Попередження про дати щоденника: вихідні, повтори, поза межами практики."""
    def day(s):
        try:
            return dt.datetime.strptime(s, "%d.%m.%Y").date()
        except (ValueError, TypeError):
            return None
    a, b, seen = day(c.get("from")), day(c.get("to")), set()
    for r in c.get("diary", []):
        d = day(r[0])
        if not d:
            print("Не дата у форматі ДД.ММ.РРРР:", r[0])
            continue
        if d.weekday() > 4:
            print("Запис припадає на вихідний:", r[0])
        if d in seen:
            print("Дата повторюється:", r[0])
        if (a and d < a) or (b and d > b):
            print("Дата поза строком практики:", r[0])
        seen.add(d)


def main():
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    with open(sys.argv[1], encoding="utf-8") as f:
        c = json.load(f)
    if c.get("kind") not in (*NAMES, "tezy", "kharakterystyka"):
        sys.exit("Невідомий kind: " + str(c.get("kind")))
    check(c)
    doc = Doc(c)
    doc.build().save(sys.argv[2])
    if doc.toc and c["kind"] in ("kursova", "konkurs", "zvit"):
        pages = find_pages(sys.argv[2], doc.toc)
        if pages:
            Doc(c, pages).build().save(sys.argv[2])
        else:
            print("Номери сторінок у змісті не пораховано: оновіть поле у Word (F9)")
    print("Створено", sys.argv[2])


if __name__ == "__main__":
    main()
