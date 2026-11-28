#!/usr/bin/env python3
"""
Word list numbering for report templates.

The problem it finds: sub-items ("10.1", "10.2" ...) numbered by a list of their OWN, not by the list of
the section heading above them. Their "10" is that other list's top counter - a start value, often pushed
along by empty hidden numbered paragraphs - so it never follows the heading. Once a conditional numbered
section before the heading is hidden or shown, the heading becomes 9 or 11 and its sub-items still say
10.x: the report jumps (10.4 -> 12).

The fix (relink_sublist): give the heading's list the sub-list's level formatting and move the sub-items
into the heading's list, so "%1" in "%1.%2." IS the heading's number; the empty paragraphs that only
pushed the old counter lose their numbering.

Usage (inspection):
    python3 numlib.py <document.docx>        # detached sub-lists + the numbers Word will show
"""
import copy
import os
import re
import sys

sys.path.insert(0, os.path.dirname(__file__))
from docxlib import Docx, NS, q, P, T  # noqa: E402

from lxml import etree  # noqa: E402

NUMBERING = "word/numbering.xml"
DOCUMENT = "word/document.xml"


def _val(el, tag):
    x = el.find(tag, NS) if el is not None else None
    return x.get(q("w:val")) if x is not None else None


def numbering_root(doc):
    if NUMBERING not in doc.files:
        return None
    if not hasattr(doc, "_numroot"):
        doc._numroot = etree.fromstring(doc.files[NUMBERING])
    return doc._numroot


def save_numbering(doc):
    doc.files[NUMBERING] = etree.tostring(doc._numroot, xml_declaration=True, encoding="UTF-8", standalone=True)


class Numbering:
    def __init__(self, root):
        self.root = root
        self.abstract = {a.get(q("w:abstractNumId")): a for a in root.findall("w:abstractNum", NS)}
        self.num_abs, self.overrides = {}, {}
        for n in root.findall("w:num", NS):
            nid = n.get(q("w:numId"))
            self.num_abs[nid] = _val(n, "w:abstractNumId")
            ov = {}
            for o in n.findall("w:lvlOverride", NS):
                s = _val(o, "w:startOverride")
                if s is not None:
                    ov[int(o.get(q("w:ilvl")))] = int(s)
            self.overrides[nid] = ov

    def lvl(self, abs_id, ilvl):
        a = self.abstract.get(abs_id)
        if a is None:
            return None
        for l in a.findall("w:lvl", NS):
            if l.get(q("w:ilvl")) == str(ilvl):
                return l
        return None

    def start(self, abs_id, ilvl):
        return int(_val(self.lvl(abs_id, ilvl), "w:start") or 1)

    def text(self, abs_id, ilvl):
        return _val(self.lvl(abs_id, ilvl), "w:lvlText") or ""


def para_numbering(p):
    """(numId, ilvl) of a paragraph's direct numbering, None when it has none (or numId 0)."""
    np_ = p.find("w:pPr/w:numPr", NS)
    if np_ is None:
        return None
    nid = _val(np_, "w:numId")
    if not nid or nid == "0":
        return None
    return nid, int(_val(np_, "w:ilvl") or 0)


def has_text(p):
    return bool("".join(t.text or "" for t in p.iter(T)).strip())


def body_paragraphs(root):
    return list(root.iter(P))


def simulate(paras, num):
    """The label Word shows for each numbered paragraph (decimal lists; hidden paragraphs count, as in
    Word). Returns {index: label}."""
    counters, seen, out = {}, set(), {}
    for i, p in enumerate(paras):
        pn = para_numbering(p)
        if not pn:
            continue
        nid, lv = pn
        a = num.num_abs.get(nid)
        if a is None:
            continue
        c = counters.setdefault(a, {})
        if nid not in seen:
            seen.add(nid)
            for l_, s in num.overrides.get(nid, {}).items():
                c[l_] = s - 1
        c[lv] = c.get(lv, num.start(a, lv) - 1) + 1
        for deeper in [k for k in c if k > lv]:
            del c[deeper]
        txt = num.text(a, lv)
        out[i] = re.sub(r"%(\d)", lambda m: str(c.get(int(m.group(1)) - 1, num.start(a, int(m.group(1)) - 1))), txt)
    return out


def detached_sublists(doc):
    """Sub-items whose top number comes from their own list instead of the heading above them.
    Returns [{sub_num, level, main_num, paras: [idx], heading: idx, advancers: [idx], blockers: [idx],
    shows, heading_label}]."""
    root = numbering_root(doc)
    if root is None or DOCUMENT not in doc.trees:
        return []
    num = Numbering(root)
    paras = body_paragraphs(doc.trees[DOCUMENT])
    labels = simulate(paras, num)
    groups = {}
    for i, p in enumerate(paras):
        pn = para_numbering(p)
        if not pn or pn[1] == 0:
            continue
        nid, lv = pn
        a = num.num_abs.get(nid)
        if a is None or "%1" not in num.text(a, lv):
            continue
        parent = None
        for j in range(i - 1, -1, -1):
            pj = para_numbering(paras[j])
            if pj and pj[1] < lv and has_text(paras[j]):
                parent = (j, pj)
                break
        if parent is None:
            continue
        j, (pnid, plv) = parent
        if plv != lv - 1 or num.num_abs.get(pnid) == a:
            continue
        g = groups.setdefault((nid, lv, pnid), {"sub_num": nid, "level": lv, "main_num": pnid, "paras": [],
                                                "headings": []})
        g["paras"].append(i)
        if j not in g["headings"]:
            g["headings"].append(j)
    out = []
    for g in groups.values():
        a = num.num_abs[g["sub_num"]]
        same_abs = {n for n, ab in num.num_abs.items() if ab == a}
        g["advancers"], g["blockers"] = [], []
        for i, p in enumerate(paras):
            pn = para_numbering(p)
            if pn and pn[0] in same_abs and pn[1] < g["level"]:
                (g["blockers"] if has_text(p) else g["advancers"]).append(i)
        g["shows"] = sorted({labels.get(i, "") for i in g["paras"]})
        g["heading_label"] = labels.get(g["headings"][0], "")
        g["texts"] = ["".join(t.text or "" for t in paras[i].iter(T)).strip()[:40] for i in g["paras"]]
        out.append(g)
    return out


def relink_sublist(doc, sub_num, main_num, level):
    """Move the sub-items (sub_num, level) into main_num's list at the same level, keeping their look.
    Raises ValueError when it is not safe; returns a Hebrew description of what changed."""
    root = numbering_root(doc)
    if root is None:
        raise ValueError("no numbering.xml")
    num = Numbering(root)
    a_sub, a_main = num.num_abs.get(sub_num), num.num_abs.get(main_num)
    if a_sub is None or a_main is None:
        raise ValueError(f"unknown numId {sub_num if a_sub is None else main_num}")
    if a_sub == a_main:
        raise ValueError("already the same list")
    paras = body_paragraphs(doc.trees[DOCUMENT])
    main_nums = {n for n, ab in num.num_abs.items() if ab == a_main}
    sub_nums = {n for n, ab in num.num_abs.items() if ab == a_sub}
    used_main = [i for i, p in enumerate(paras)
                 if (lambda pn: pn and pn[0] in main_nums and pn[1] == level)(para_numbering(p))]
    if used_main:
        raise ValueError(f"the heading list already numbers paragraphs at level {level} - relink by hand")
    blockers = [i for i, p in enumerate(paras)
                if (lambda pn: pn and pn[0] in sub_nums and pn[1] < level)(para_numbering(p)) and has_text(p)]
    if blockers:
        raise ValueError("the sub-list also numbers visible headings of its own - relink by hand")
    src = num.lvl(a_sub, level)
    dst = num.lvl(a_main, level)
    if src is None:
        raise ValueError(f"the sub-list has no level {level}")
    new = copy.deepcopy(src)
    if dst is not None:
        for k, v in dst.attrib.items():          # keep w:ilvl / w:tplc of the target slot
            new.set(k, v)
        dst.getparent().replace(dst, new)
    else:
        absel = num.abstract[a_main]
        lvls = absel.findall("w:lvl", NS)
        (lvls[-1].addnext(new) if lvls else absel.append(new))
    moved = cleared = 0
    for p in paras:
        pn = para_numbering(p)
        if not pn or pn[0] not in sub_nums:
            continue
        np_ = p.find("w:pPr/w:numPr", NS)
        if pn[1] == level:
            np_.find("w:numId", NS).set(q("w:val"), main_num)
            moved += 1
        elif pn[1] < level:                       # empty paragraph that only pushed the old counter
            np_.getparent().remove(np_)
            cleared += 1
    save_numbering(doc)
    doc.dirty_numbering = True
    return (f"{moved} תתי-סעיפים עברו לרשימה של כותרת הסעיף (numId {sub_num} -> {main_num}, רמה {level + 1}); "
            f"{cleared} פסקאות ריקות שקידמו את המונה הישן הוסרו מהרשימה")


def main():
    doc = Docx(sys.argv[1])
    root = numbering_root(doc)
    if root is None:
        print("no numbering")
        return
    for g in detached_sublists(doc):
        print(f"detached: numId {g['sub_num']} level {g['level'] + 1} under numId {g['main_num']} "
              f"(heading {g['heading_label']}) shows {g['shows']} - {len(g['paras'])} items, "
              f"{len(g['advancers'])} empty counter paragraphs, {len(g['blockers'])} own headings")


if __name__ == "__main__":
    main()
