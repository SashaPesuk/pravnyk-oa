#!/usr/bin/env python3
"""Картки з інтервальним повторенням (коробки Лейтнера). База: один JSON-файл."""
import argparse
import csv
import datetime as dt
import json
import os
import re
import sys

STEPS = [1, 3, 7, 14, 30, 60]  # днів до наступного повторення для коробок 0..5


def load(path):
    if not os.path.exists(path):
        return {"version": 1, "next_id": 1, "cards": []}
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def save(path, db):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(db, f, ensure_ascii=False, indent=1)
    os.replace(tmp, path)


# Вага дисциплін у ЄФВВ (завдань зі 140) і слова, за якими впізнаємо тему
YEFVV = [("Конституційне право", 17, "конституц"), ("Адміністративне право та судочинство", 17, "адміністр"),
         ("Цивільне право", 18, "цивільне право"), ("Цивільний процес", 17, "цивільн.* проц"),
         ("Кримінальне право", 18, "кримінальне право"), ("Кримінальний процес", 17, "кримінальн.* проц"),
         ("Міжнародне публічне право", 18, "публічне"), ("Міжнародний захист прав людини", 18, "захист прав")]


def discipline(topic):
    return next((n for n, _, p in YEFVV if re.search(p, topic.lower())), None)


def key(s):
    return re.sub(r"\W+", " ", s.lower()).strip()


def norm_parts(s):
    """'ч. 1 ст. 84 ЦПК України' -> ({'84'}, 'цпк')"""
    s = s.lower().replace("україни", "")
    m = re.search(r"(?:ст\.?|статт\w+|статей)\s*((?:\d+(?:-\d+)?(?:\s*(?:,|та|і)\s*)?)+)", s)
    nums = set(re.findall(r"\d+(?:-\d+)?", m[1])) if m else set()
    act = re.sub(r"\W+", " ", s[m.end():] if m else s).strip()
    return nums, act


def find(db, cid):
    for c in db["cards"]:
        if c["id"] == cid:
            return c
    sys.exit(f"Картки {cid} немає")


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("db")
    sub = ap.add_subparsers(dest="cmd", required=True)
    day = argparse.ArgumentParser(add_help=False)
    day.add_argument("--today", type=dt.date.fromisoformat, default=dt.date.today())
    p = sub.add_parser("add", parents=[day]); p.add_argument("src")
    p = sub.add_parser("due", parents=[day]); p.add_argument("--limit", type=int, default=20); p.add_argument("--topic")
    p = sub.add_parser("grade", parents=[day]); p.add_argument("id", type=int)
    p.add_argument("mark", choices=["good", "hard", "again"]); p.add_argument("--exam", type=dt.date.fromisoformat)
    sub.add_parser("stats", parents=[day])
    p = sub.add_parser("norm"); p.add_argument("norm")
    p = sub.add_parser("ok"); p.add_argument("id", type=int); p.add_argument("--answer")
    p = sub.add_parser("export"); p.add_argument("out")
    p = sub.add_parser("result", parents=[day]); p.add_argument("topic")
    p.add_argument("right", type=int); p.add_argument("total", type=int)
    p = sub.add_parser("mix", parents=[day]); p.add_argument("--n", type=int, default=8)
    a = ap.parse_args()
    db = load(a.db)
    cards = db["cards"]

    if a.cmd == "add":
        with open(a.src, encoding="utf-8") as f:
            new = json.load(f)
        seen, added, skipped = {key(c["q"]) for c in cards}, 0, 0
        for n in new:
            if not n.get("q", "").strip() or not n.get("a", "").strip():
                sys.exit("Картка без запитання або відповіді, нічого не додано")
        for n in new:
            if key(n["q"]) in seen:
                skipped += 1
                continue
            seen.add(key(n["q"]))
            cards.append({"id": db["next_id"], "topic": n.get("topic", "Без теми"), "q": n["q"], "a": n["a"],
                          "norm": n.get("norm", ""), "box": 0, "due": a.today.isoformat(), "check": False,
                          "log": []})
            db["next_id"] += 1
            added += 1
        save(a.db, db)
        print(f"Додано {added}, дублікатів пропущено {skipped}, усього {len(cards)}")

    elif a.cmd == "due":
        t = a.today.isoformat()
        q = [c for c in cards if c["due"] <= t and not c["check"]
             and (not a.topic or a.topic.lower() in c["topic"].lower())]
        # Спершу ті, де остання відповідь була помилкою, далі найдавніші.
        q.sort(key=lambda c: (not (c["log"] and c["log"][-1][1] == "again"), c["due"], c["box"], c["id"]))
        stale = sum(c["check"] for c in cards)
        print(json.dumps({"due_total": len(q), "waiting_norm_check": stale,
                          "cards": [{k: c[k] for k in ("id", "topic", "q", "a", "norm", "box")} for c in q[:a.limit]]},
                         ensure_ascii=False, indent=1))

    elif a.cmd == "grade":
        c = find(db, a.id)
        if a.mark == "good":
            step = STEPS[c["box"]]
            c["box"] = min(c["box"] + 1, len(STEPS) - 1)
        elif a.mark == "hard":
            step = max(1, STEPS[c["box"]] // 2)
        else:
            step, c["box"] = 1, 0
        due = a.today + dt.timedelta(days=step)
        if a.exam and a.today < a.exam <= due:  # перед іспитом картку треба побачити ще раз
            due = max(a.today + dt.timedelta(days=1), a.exam - dt.timedelta(days=1))
        c["due"] = due.isoformat()
        c["log"].append([a.today.isoformat(), a.mark])
        save(a.db, db)
        print(f"Картка {c['id']}: наступного разу {c['due']}")

    elif a.cmd == "stats":
        t, topics = a.today.isoformat(), {}
        for c in cards:
            s = topics.setdefault(c["topic"], {"cards": 0, "due": 0, "answers": 0, "wrong": 0, "strong": 0})
            s["cards"] += 1
            s["due"] += c["due"] <= t and not c["check"]
            s["strong"] += c["box"] >= 3
            s["answers"] += len(c["log"])
            s["wrong"] += sum(m == "again" for _, m in c["log"])
        rows = sorted(topics.items(), key=lambda x: -(x[1]["wrong"] / x[1]["answers"] if x[1]["answers"] else 0))
        print("Тема | карток | на сьогодні | відповідей | помилок | засвоєно")
        for k, s in rows:
            pct = f"{100 * s['wrong'] / s['answers']:.0f}%" if s["answers"] else "немає даних"
            print(f"{k} | {s['cards']} | {s['due']} | {s['answers']} | {pct} | {s['strong']}")

    elif a.cmd == "norm":
        nums, act = norm_parts(a.norm)
        hit = []
        for c in cards:
            for piece in c["norm"].split(";"):
                n2, act2 = norm_parts(piece)
                if act and act == act2 and (not nums or nums & n2):
                    c["check"] = True
                    hit.append(c["id"])
                    break
        save(a.db, db)
        print(f"На перевірку: {len(hit)} карток {hit}")

    elif a.cmd == "ok":
        c = find(db, a.id)
        c["check"] = False
        if a.answer:
            c.update(a=a.answer, box=0)
        save(a.db, db)
        print(f"Картка {c['id']} знову в роботі")

    elif a.cmd == "result":
        d = discipline(a.topic)
        if not d:
            sys.exit("Не впізнаю дисципліну. Назви: " + "; ".join(n for n, _, _ in YEFVV))
        if not 0 <= a.right <= a.total or a.total == 0:
            sys.exit("Правильних має бути від 0 до загальної кількості")
        db.setdefault("tests", []).append([a.today.isoformat(), d, a.right, a.total])
        save(a.db, db)
        print(f"{d}: {a.right} з {a.total} записано")

    elif a.cmd == "mix":
        # Частка помилок за останні 30 завдань дисципліни; без даних вважаємо 50%.
        score, info = {}, {}
        for n, w, _ in YEFVV:
            left, wrong, seen = 30, 0, 0
            for _, d, r, tot in reversed(db.get("tests", [])):
                if d == n and left > 0:
                    left, wrong, seen = left - tot, wrong + tot - r, seen + tot
            err = (wrong + 1) / (seen + 2)  # згладжування: одна вдала відповідь ще не означає знання
            last = max((t[0] for t in db.get("tests", []) if t[1] == n), default=None)
            idle = min((a.today - dt.date.fromisoformat(last)).days, 14) if last else 14
            score[n] = w * (0.15 + err) * (1 + idle / 7)  # давно не чіпали: пріоритет росте
            info[n] = f"помилок {100 * wrong / seen:.0f}% з {seen}" if seen else "ще не перевіряли"
        total, plan = sum(score.values()), {}
        raw = {n: a.n * s / total for n, s in score.items()}
        plan = {n: int(x) for n, x in raw.items()}
        for n in sorted(raw, key=lambda n: plan[n] - raw[n])[:a.n - sum(plan.values())]:
            plan[n] += 1
        print(f"Порція на {a.today}: {a.n} завдань")
        for n, k in sorted(plan.items(), key=lambda x: -x[1]):
            if k:
                print(f"{k} | {n} | {info[n]}")

    elif a.cmd == "export":
        with open(a.out, "w", encoding="utf-8", newline="") as f:
            w = csv.writer(f)
            for c in cards:
                w.writerow([c["q"], c["a"] + (f" ({c['norm']})" if c["norm"] else ""), c["topic"]])
        print(f"Експортовано {len(cards)}: запитання, відповідь, тема")


if __name__ == "__main__":
    main()
