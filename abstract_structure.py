#!/usr/bin/env python3
"""
abstract_structure.py — print the HTML *skeleton* of a downloaded abstract page,
with all content redacted, so the parser can be designed without sharing text.

Shows: tag nesting, id= and class= attributes, and for each text node only its
length ("[312 chars]"). Text is printed ONLY when it is a generic label from a
fixed whitelist (e.g. "Background", "Methods", "Results", "Conclusions").
Inline formatting tags (b/i/sup/span-without-attrs...) and site chrome
(scripts, styles, forms, hidden inputs) are collapsed.

Usage:
  python3 abstract_structure.py 00250/abstract.html > structure.txt
Review structure.txt yourself before sharing it.
"""
import re, sys
from html.parser import HTMLParser

LABELS = re.compile(
    r"^\s*(abstract|title|authors?|affiliations?|background|introduction|aims?|"
    r"objectives?|purpose|methods?|materials and methods|results?|findings|"
    r"conclusions?|discussion|keywords?|key words|figures?|tables?|images?|"
    r"attachments?|references?|funding|disclosures?|conflicts? of interest|"
    r"theme|topic|category|type|presentation type|abstract type|"
    r"submitted|status|number|presenter|presenting author|co-?authors?|"
    r"word count|trial registration|ethics|declarations?)\s*[:.]?\s*$", re.I)
SKIP = {"script", "style", "noscript", "head", "svg"}
VOID = {"br", "img", "input", "hr", "meta", "link", "col", "source", "wbr"}
INLINE_NOATTR = {"b", "i", "u", "em", "strong", "sup", "sub", "span", "font", "small"}

class P(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.depth = 0; self.skip = 0; self.stack = []; self.out = []
    def _attrs(self, a):
        a = dict(a); s = ""
        for k in ("id", "class", "name", "type"):
            if a.get(k): s += f' {k}="{a[k][:60]}"'
        if "src" in a: s += ' src=[…]'
        if "href" in a: s += ' href=[…]'
        return s
    def handle_starttag(self, tag, attrs):
        if tag in SKIP: self.skip += 1; return
        if self.skip: return
        at = self._attrs(attrs)
        if tag in INLINE_NOATTR and not at:
            self.stack.append((tag, False)); return
        if tag == "input" and 'type="hidden"' in at: return
        self.out.append("  " * self.depth + f"<{tag}{at}>")
        if tag not in VOID:
            self.stack.append((tag, True)); self.depth += 1
    def handle_endtag(self, tag):
        if tag in SKIP: self.skip = max(0, self.skip - 1); return
        if self.skip or tag in VOID: return
        while self.stack:
            t, shown = self.stack.pop()
            if shown: self.depth = max(0, self.depth - 1)
            if t == tag: break
    def handle_data(self, d):
        if self.skip: return
        d = re.sub(r"\s+", " ", d).strip()
        if not d: return
        shown = d if LABELS.match(d) else f"[{len(d)} chars]"
        self.out.append("  " * self.depth + shown)

p = P(); p.feed(open(sys.argv[1], encoding="utf-8", errors="replace").read())
# collapse runs of identical lines
prev, n = None, 0
for line in p.out + [None]:
    if line == prev: n += 1; continue
    if prev is not None: print(prev + (f"   (×{n+1})" if n else ""))
    prev, n = line, 0
