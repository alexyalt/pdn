# -*- coding: utf-8 -*-
"""Обслуживание ЖУРНАЛ.md: добавление записи и перегенерация истории коммитов.

Использование:
    python tools/journal.py --entry "Заголовок" --bullet "п.1" --bullet "п.2"
    python tools/journal.py            # только обновить таблицу истории
"""
import argparse
import os
import re
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
JOURNAL = os.path.join(ROOT, "ЖУРНАЛ.md")
SLUG = "alexyalt/pdn"
HIST_START = "<!-- HISTORY:START -->"
HIST_END = "<!-- HISTORY:END -->"
ENT_START = "<!-- ENTRIES:START -->"
ENT_END = "<!-- ENTRIES:END -->"


def git(*args):
    return subprocess.run(["git", "-C", ROOT] + list(args),
                          capture_output=True, text=True, check=True).stdout.strip()


def history():
    out = git("log", "--pretty=format:%h\t%ad\t%s", "--date=format:%d.%m.%Y", "-40")
    rows = ["| Коммит | Дата | Что сделано |", "|---|---|---|"]
    for line in out.splitlines():
        sha, date, subj = line.split("\t", 2)
        rows.append(f"| [`{sha}`](https://github.com/{SLUG}/commit/{sha}) | {date} | {subj} |")
    return "\n".join(rows)


def replace_block(text, start, end, body):
    pattern = re.compile(re.escape(start) + r".*?" + re.escape(end), re.S)
    return pattern.sub(start + "\n" + body + "\n" + end, text)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--entry", help="заголовок записи (совпадает с сообщением коммита)")
    ap.add_argument("--bullet", action="append", default=[], help="пункт записи")
    args = ap.parse_args()

    text = open(JOURNAL, encoding="utf-8").read()

    if args.entry:
        block = [f"### {args.entry}"]
        block += [f"- {b}" for b in args.bullet]
        entry = "\n".join(block)
        old = replace_block(text, ENT_START, ENT_END, "").split(ENT_START)[1].split(ENT_END)[0]
        text = replace_block(text, ENT_START, ENT_END, entry + "\n\n" + old.strip())

    text = replace_block(text, HIST_START, HIST_END, history())
    open(JOURNAL, "w", encoding="utf-8").write(text)
    print("журнал обновлён")


if __name__ == "__main__":
    main()
