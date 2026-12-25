"""မူရင်းအတိုင်း mode: AI မသုံးပါ။ စာကို မပြင်ဘဲ slide ခွဲရုံသာ။"""
import math
import re

PER_LINE, MAX_LINES = 70, 9   # one slide holds about this much at 18pt

def parse(raw):
    title, sections = "", []
    for line in raw.splitlines():
        if line.startswith("## "):
            sections.append([line[3:], []])
        elif line.startswith("# ") and not title and not sections:
            title = line[2:]
        elif line.strip():
            if not sections:
                sections.append(["", []])
            sections[-1][1].append(line)
    return title, sections

def cost(s):
    return max(1, math.ceil(len(s) / PER_LINE))

def pieces(line):
    """Cut an over-long paragraph after '။', '၊' or a space. No character is lost."""
    limit, out = PER_LINE * MAX_LINES, []
    while len(line) > limit:
        cut = 0
        for mark in ("။", "၊", " "):
            cut = line.rfind(mark, 0, limit) + 1
            if cut > limit // 3:
                break
        if cut <= limit // 3:
            cut = limit
            while cut > 1 and re.match("[\u102b-\u103e\u1056-\u1059]", line[cut]):
                cut -= 1
        out.append(line[:cut])
        line = line[cut:]
    return out + [line]

def pages(lines):
    page, used = [], 0
    for line in lines:
        for part in pieces(line):
            if page and used + cost(part) > MAX_LINES:
                yield page
                page, used = [], 0
            page.append(part)
            used += cost(part)
    yield page
