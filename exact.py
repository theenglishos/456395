"""မူရင်းအတိုင်း mode: AI မသုံးပါ။ စာကို မပြင်ဘဲ slide ခွဲရုံသာ။"""
import math
import re

AREA = 5.0        # inches of slide height for the cards
GAP = 0.18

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
    # a single short line before the first "## " is the cover title
    if not title and sections and not sections[0][0]:
        first = sections[0][1]
        if len(first) == 1 and len(first[0]) <= 90:
            title = first[0]
            sections.pop(0)
    return title, sections

def height(line, size):
    return math.ceil(len(line) / int(1450 / size)) * size * 0.024 + 0.34

def pieces(line, size=20):
    """Cut an over-long paragraph after '။', '၊' or a space. No character is lost."""
    limit, out = int(1450 / size) * 9, []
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
    """Return (font size, [(line, card height)]) for each slide of a section."""
    for size in (28, 24):
        blocks = [(l, height(l, size)) for l in lines]
        if sum(h + GAP for _, h in blocks) <= AREA:
            yield size, blocks
            return
    page, used = [], 0
    for line in lines:
        for part in pieces(line):
            h = height(part, 22)
            if page and used + h > AREA:
                yield 22, page
                page, used = [], 0
            page.append((part, h))
            used += h + GAP
    yield 22, page
