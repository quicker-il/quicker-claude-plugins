#!/usr/bin/env python3
"""
Which tags of the office's Word templates have no field in this form - and what field each one needs,
inferred from how the template uses it. Also: what a planned change does to those templates.

Usage:
    python3 template_fields.py form.json tpl1.docx [tpl2.docx ...] --md work/template_fields.md \
            [--ops-out work/ops_draft.json] [--impact work/ops.json]

form.json  - get_form_template reply (the form the templates are used with)
--ops-out  - a DRAFT ops.json (add_field / add_group) for the missing fields: names, types, options,
             suffix, placement and `why` filled in from the templates. Review it before check_ops.py:
             labels (taken from the text before the tag), AI Fill prompts (left out - write them),
             and every "maybe exists" (map the template to the existing field instead of adding one).
--impact   - an ops.json you are about to plan: lists the template lines each op touches -
             a field that gets a new display condition or is hidden while a template prints it, a
             choice field that gets options a template branches on (each new answer needs wording in
             the template - "לא נבדק" must not print as "no"), a renamed label the template echoes.

How a missing field's type is inferred (all uses in all templates together):
    | maxSize / grid / frame ...        -> image (grid -> limit 30)
    | html                              -> richtext
    | date                              -> date
    | list / includes                   -> checkboxList
    | currency, followed by מ"ר         -> currency + suffix מ"ר;  followed by ₪ / other -> currency
    compared with 'text' literals      -> select with those options (only the ones the template names -
                                          complete the list)
    compared with true/false, or used only as a condition and never printed -> checkbox
    a block whose content uses bare names that resolve nowhere -> a group with those fields
    otherwise                          -> text (textarea when it is printed alone in its paragraph)
A field the template only tests with .length (no maxSize anywhere) and whose name says Image/Plan/Map/
Photo is an image as well. Names the server would refuse (capital first letter...) are reported with a
valid name - the template's tag must then change too.
"""
import json
import re
import sys
import os

sys.path.insert(0, os.path.dirname(__file__))
from formlib import load_form, camel_words, similarity  # noqa: E402
from form_index import build  # noqa: E402
from docxlib import Docx, collect, para_text  # noqa: E402

SYSTEM_TOP = {"p", "c", "today", "todayISO", "customers", "ownerName", "ownerManagerName", "project",
              "appraisalHeaderImage", "appraisalFooterImage", "appraisalSignatureImage", "govMapImage",
              "HEADER_IMAGE_WIDTH", "FOOTER_IMAGE_WIDTH", "image", "true", "false", "null", "undefined", "this"}
LOOP_META = {"_idx", "_isFirst", "_isLast"}
IMAGE_FILTERS = {"maxSize", "frame", "rounded", "align", "gap", "grid"}
NAME_RE = re.compile(r"^[a-z][a-zA-Z0-9]*$")
REF_RE = re.compile(r"(?<![\w.$'\"])([A-Za-z_$][\w$]*(?:\s*\.\s*[A-Za-z_$][\w$]*|\[\d+\])*)")
CMP_RE = re.compile(r"([A-Za-z_$][\w$.\[\]]*)\s*(===|!==|==|!=)\s*('([^']*)'|true|false|-?\d+(?:\.\d+)?)"
                    r"|('([^']*)'|true|false)\s*(===|!==|==|!=)\s*([A-Za-z_$][\w$.\[\]]*)")
IMAGE_NAME = re.compile(r"Image|Images|Plan|Map|Photo|Taba|Comp$|Share$|Appendices|Tashrit", re.I)


def norm_quotes(s):
    return s.replace("‘", "'").replace("’", "'").replace("“", '"').replace("”", '"')


def split_filters(expr):
    """'a | f1:x | f2' -> ('a', ['f1', 'f2']) - single pipes only (|| is 'or')."""
    parts = re.split(r"(?<!\|)\|(?!\|)", expr)
    return parts[0].strip(), [p.strip().split(":")[0].strip() for p in parts[1:] if p.strip()]


def strip_strings(s):
    return re.sub(r"'[^']*'|\"[^\"]*\"", "''", s)


class Frame:
    def __init__(self, expr, kind, path=None, parent_loop=None, own=None):
        self.expr, self.kind, self.path, self.parent_loop, self.own = expr, kind, path, parent_loop, own
        self.attributed = set()       # bare names that resolved to this frame while it was pending


class Scanner:
    def __init__(self, idx):
        self.idx = idx
        self.nodes = idx["nodes"]
        self.top = set(idx["topLevelNames"])
        self.uses = {}                # key -> list of use dicts; key = (frame or None, name)
        self.frames = []              # every pending frame (resolved at the end)
        self.prints = []              # (template, pid, text, path, enclosing conditions) for --impact
        self.compares = []            # (template, pid, path, literal)
        self.prev_top = None          # last existing top-level field seen (placement)
        self.prev_child = {}          # loop path -> last existing child seen

    # ---------- scope ----------
    def loop_chain(self, stack):
        return [f for f in reversed(stack) if f.kind in ("loop", "pending")]

    def resolve_bare(self, name, stack):
        """-> ('existing', path) | ('pending', frame) | ('missing', loop_frame or None)"""
        for f in self.loop_chain(stack):
            if f.kind == "loop" and f.path:
                p = f"{f.path}.{name}"
                if p in self.nodes:
                    return "existing", p
            elif f.kind == "pending":
                if name == f.own:
                    continue
                return "pending", f
        loops = [f for f in self.loop_chain(stack) if f.kind == "loop"]
        return "missing", (loops[0] if loops else None)

    # ---------- uses ----------
    def add_use(self, scope, name, use):
        self.uses.setdefault((scope, name), []).append(use)

    def scan(self, path):
        doc = Docx(path)
        paras, _ = collect(doc)
        tname = os.path.basename(path)
        stack = []
        for pi in paras:
            text = norm_quotes(para_text(pi.el))
            for m in re.finditer(r"\{([^{}]*)\}", text):
                inner = m.group(1).strip()
                if not inner:
                    continue
                before = text[:m.start()]
                after = text[m.end():]
                ctx = {"template": tname, "pid": pi.id, "text": re.sub(r"\s+", " ", text)[:160],
                       "label": self.label_before(before), "after": after.lstrip()[:12],
                       "alone": not re.sub(r"\{[^{}]*\}", "", text).strip(),
                       "conds": [f.expr for f in stack if f.kind != "loop"]}
                if inner[0] in "#^":
                    expr = inner[1:].strip()
                    if inner[0] == "^":
                        expr = "!(" + expr + ")"
                    stack.append(self.open_block(expr, stack, ctx))
                elif inner[0] == "/":
                    if stack:
                        self.close_block(stack.pop(), stack)
                else:
                    self.value(inner, stack, ctx)
        for f in stack:
            self.close_block(f, stack)

    @staticmethod
    def label_before(before):
        """The label of a "label: value" slot - only when the text right before the tag ends with a colon
        or a tab (otherwise the tag sits inside a sentence and the label is the model's call)."""
        tail = re.sub(r"(\{[^{}]*\})+$", "", before.rstrip(" "))
        if not re.search(r"[:\t]\s*$", tail):
            return ""
        seg = [x.strip(" :-–\t") for x in re.split(r"\t|\{[^{}]*\}", tail)]
        seg = [x for x in seg if x]
        if not seg:
            return ""
        lab = re.split(r"[.;]\s", seg[-1])[-1].strip(" :-–")
        if not re.search(r"[א-ת]{2}", lab):
            return ""
        return lab if len(lab) <= 60 else ""

    def refs(self, expr):
        head, filters = split_filters(expr)
        body = re.sub(r"\|\s*\w+(?::[^|)]*)?", " ", expr)         # filters inside ternary branches
        out = []
        for m in REF_RE.finditer(strip_strings(body)):
            r = re.sub(r"\s+", "", m.group(1))
            out.append(r)
        return head, filters, out

    def classify_ref(self, r, stack):
        """-> (scope, name, sub) with scope = None (top level), a Frame, or an existing group path."""
        has_len = r.endswith(".length")
        r = r[:-7] if has_len else r
        parts = re.split(r"\.|\[\d+\]", r)
        parts = [p for p in parts if p]
        if not parts:
            return None
        if parts[0] in ("p", "project"):
            if len(parts) >= 3 and parts[1] == "ad":
                name = parts[2]
                if name in self.top:
                    sub = parts[3] if len(parts) > 3 else None
                    if sub and self.nodes.get(name, {}).get("kind") == "group" and f"{name}.{sub}" not in self.nodes:
                        return ("group:" + name, sub, has_len)
                    return ("existing", name, has_len)
                return (None, name, has_len)
            return None
        if parts[0] in SYSTEM_TOP or parts[0] in LOOP_META or parts[0].startswith("_"):
            return None
        name = parts[0]
        kind, where = self.resolve_bare(name, stack)
        if kind == "existing":
            return ("existing", where, has_len)
        if kind == "pending":
            where.attributed.add(name)
            return (where, name, has_len)
        if where is None:
            return None                                      # a bare name outside any loop: lint's job
        return ("group:" + where.path if where.path else where, name, has_len)

    def note_use(self, cls, ctx, role, filters=(), literal=None):
        scope, name, has_len = cls
        if scope == "existing":
            if "." not in name:
                self.prev_top = name
            else:
                self.prev_child[name.rsplit(".", 1)[0]] = name.rsplit(".", 1)[1]
            return
        use = dict(ctx, role=role, filters=list(filters), literal=literal, length=has_len,
                   after_top=self.prev_top,
                   after_child=self.prev_child.get(scope[6:]) if isinstance(scope, str) else None)
        self.add_use(scope, name, use)

    def value(self, inner, stack, ctx):
        head, filters, refs = self.refs(inner)
        simple = re.fullmatch(r"[\w$.\[\]]+", head) is not None
        for r in refs:
            cls = self.classify_ref(r, stack)
            if cls is None:
                continue
            self.note_use(cls, ctx, "print", filters if simple else [f for f in filters if f in IMAGE_FILTERS])
            if cls[0] == "existing":
                self.prints.append((ctx, cls[1]))
        self.comparisons(inner, stack, ctx)

    def comparisons(self, expr, stack, ctx):
        for m in CMP_RE.finditer(norm_quotes(expr)):
            ref = m.group(1) or m.group(8)
            lit = m.group(3) or m.group(5)
            cls = self.classify_ref(ref, stack) if ref else None
            if cls is None:
                continue
            val = lit[1:-1] if lit and lit.startswith("'") else lit
            self.note_use(cls, ctx, "compare", literal=val)
            if cls[0] == "existing":
                self.compares.append((ctx, cls[1], val))

    def open_block(self, expr, stack, ctx):
        e = expr.strip()
        pure = re.fullmatch(r"[\w$.\[\]]+", e) is not None and not e.endswith(".length")
        if pure and "[" not in e:
            parts = e.split(".")
            if parts[0] == "p" and len(parts) == 3 and parts[1] == "ad":
                name = parts[2]
                n = self.nodes.get(name)
                if n and n["kind"] == "group":
                    self.prev_top = name
                    return Frame(expr, "loop", name)
                if n:
                    self.prev_top = name
                    return Frame(expr, "cond")
                f = Frame(expr, "pending", None, None, own=name)
                f.ctx, f.top_level = ctx, True
                f.after_top = self.prev_top
                self.frames.append(f)
                return f
            if len(parts) == 1 and parts[0] not in SYSTEM_TOP and not parts[0].startswith("_"):
                name = parts[0]
                kind, where = self.resolve_bare(name, stack)
                if kind == "existing":
                    if self.nodes[where]["kind"] == "group":
                        return Frame(expr, "loop", where)
                    return Frame(expr, "cond")
                loops = [f for f in self.loop_chain(stack) if f.kind == "loop"]
                f = Frame(expr, "pending", None, loops[0] if loops else None, own=name)
                f.ctx, f.top_level = ctx, False
                f.after_child = self.prev_child.get(loops[0].path) if loops else None
                self.frames.append(f)
                return f
        # a condition: record what it reads
        _, _, refs = self.refs(e)
        for r in refs:
            cls = self.classify_ref(r, stack)
            if cls is not None:
                self.note_use(cls, ctx, "cond")
        self.comparisons(e, stack, ctx)
        return Frame(expr, "cond")

    def close_block(self, f, stack):
        if f.kind != "pending":
            return
        f.is_group = bool(f.attributed - {f.own})
        if not f.is_group:
            # a missing field used as an optional block ({#x}...{/x}): one "cond" use, in the scope it lives in
            ctx = f.ctx
            if f.top_level:
                use = dict(ctx, role="cond", filters=[], literal=None, length=False, after_top=f.after_top, after_child=None)
                self.add_use(None, f.own, use)
            elif f.parent_loop is not None:
                use = dict(ctx, role="cond", filters=[], literal=None, length=False, after_top=None,
                           after_child=getattr(f, "after_child", None))
                self.add_use("group:" + f.parent_loop.path if f.parent_loop.path else f.parent_loop, f.own, use)

    # ---------- results ----------
    def resolve(self):
        """-> list of missing items: {scope_path, name, kind('field'|'group'), uses, children}"""
        groups, items = {}, []
        for f in self.frames:
            if getattr(f, "is_group", False):
                parent = None if f.top_level else (f.parent_loop.path if f.parent_loop else None)
                path = f.own if parent is None else f"{parent}.{f.own}"
                f.path = path
                groups[id(f)] = {"scope": parent, "name": f.own, "kind": "group", "path": path, "uses": [f.ctx],
                                 "fields": {}, "after_top": getattr(f, "after_top", None),
                                 "after_child": getattr(f, "after_child", None)}
        for (scope, name), uses in self.uses.items():
            if isinstance(scope, Frame):
                if id(scope) in groups:
                    groups[id(scope)]["fields"].setdefault(name, []).extend(uses)
                    continue
                if scope.parent_loop is not None and scope.parent_loop.path:
                    scope = "group:" + scope.parent_loop.path
                else:
                    continue
            if scope is None:
                items.append({"scope": None, "name": name, "kind": "field", "uses": uses})
            elif isinstance(scope, str) and scope.startswith("group:"):
                items.append({"scope": scope[6:], "name": name, "kind": "field", "uses": uses})
        merged = {}
        for it in items:
            k = (it["scope"], it["name"])
            if k in merged:
                merged[k]["uses"] += it["uses"]
            else:
                merged[k] = it
        group_names = {(g["scope"], g["name"]) for g in groups.values()}
        out = [v for k, v in merged.items() if k not in group_names]
        for g in groups.values():
            g["fields"] = [{"scope": g["path"], "name": n, "kind": "field", "uses": u} for n, u in g["fields"].items()
                           if n != g["name"]]
            out.append(g)
        return out


def infer(uses, name):
    filters = {f for u in uses for f in u.get("filters", [])}
    literals = [u["literal"] for u in uses if u.get("role") == "compare" and u.get("literal") is not None]
    roles = {u["role"] for u in uses}
    afters = [u.get("after", "") for u in uses if u["role"] == "print"]
    field = {}
    note = []
    if filters & IMAGE_FILTERS or (IMAGE_NAME.search(name) and any(u.get("length") for u in uses)):
        field["type"] = "image"
        if "grid" in filters:
            field["limit"] = 30
    elif "html" in filters:
        field["type"] = "richtext"
    elif "date" in filters:
        field["type"] = "date"
    elif filters & {"list", "includes"}:
        field["type"] = "checkboxList"
        note.append("השלם את רשימת האפשרויות")
    elif "currency" in filters:
        field["type"] = "currency"
        if any(a.startswith(('מ"ר', "מ״ר", "מטר")) for a in afters):
            field["suffix"] = 'מ"ר'
    elif any(l in ("true", "false") for l in literals):
        field["type"] = "checkbox"
    elif [l for l in literals if l not in ("true", "false") and not re.fullmatch(r"-?\d+(\.\d+)?", l)]:
        opts = []
        for l in literals:
            if l not in opts and l not in ("true", "false"):
                opts.append(l)
        field["type"] = "select" if len(opts) > 2 else "radio"
        field["values"] = opts
        note.append("האפשרויות הן רק מה שהתבנית בודקת - השלם")
    elif "print" not in roles:
        field["type"] = "checkbox"
        note.append("משמש רק כתנאי בתבנית")
    else:
        alone = all(u.get("alone") for u in uses if u["role"] == "print")
        field["type"] = "textarea" if alone else "text"
        if any(a.startswith(('מ"ר', "מ״ר")) for a in afters):
            note.append('אחרי התג כתוב מ"ר - שקול currency עם suffix מ"ר ו-| currency בתבנית')
        elif any(a.startswith("₪") for a in afters):
            note.append("אחרי התג כתוב ₪ - שקול currency ו-| currency בתבנית")
    if any(u.get("length") for u in uses) and field.get("type") == "image":
        note.append("התבנית בודקת .length על שדה תמונה - תמונה אחת היא אובייקט ולכן התנאי נכשל; "
                    "בתבנית: !(x | isEmpty)")
    return field, note


def valid_name(name):
    if NAME_RE.match(name):
        return name
    fixed = re.sub(r"[^A-Za-z0-9]", "", name)
    return (fixed[:1].lower() + fixed[1:]) if fixed else "field"


def best_label(uses, name):
    labs = [u["label"] for u in uses if u.get("label") and u.get("role") == "print"]
    if labs:
        return max(set(labs), key=labs.count)
    return ""


def similar(idx, label, name, ftype, scope):
    out = []
    probe = label or camel_words(name)
    for path, e in idx["nodes"].items():
        if e["kind"] != "field":
            continue
        if scope and not path.startswith(scope + "."):
            continue
        if not scope and e.get("parent"):
            continue
        s = max(similarity(probe, e.get("label") or ""), similarity(camel_words(name), camel_words(e["key"])))
        if s >= 0.6:
            out.append((s, path, e.get("label") or "", e.get("type")))
    out.sort(reverse=True)
    return out[:3]


def main():
    args = sys.argv[1:]
    if len(args) < 2:
        sys.exit(__doc__)
    opt = {}
    for k in ("--md", "--ops-out", "--impact"):
        if k in args:
            i = args.index(k)
            opt[k] = args[i + 1]
            del args[i:i + 2]
    form = load_form(args[0])
    idx = build(form)
    sc = Scanner(idx)
    for t in args[1:]:
        sc.prev_top, sc.prev_child = None, {}
        sc.scan(t)
    missing = sc.resolve()
    used_top = set()
    for t in args[1:]:
        d = Docx(t)
        for pi in collect(d)[0]:
            used_top |= set(re.findall(r"p\.ad\.([A-Za-z_$][\w$]*)", para_text(pi.el)))
    miss_top = {it["name"] for it in missing if not it["scope"]}
    share = len(miss_top) / max(1, len(used_top))
    foreign = len(miss_top) >= 8 and share >= 0.15

    ops, rows = [], []
    for it in sorted(missing, key=lambda x: (x["scope"] or "", x["name"])):
        if it["kind"] == "group":
            gfields = []
            for f in it["fields"]:
                fd, notes = infer(f["uses"], f["name"])
                lab = best_label(f["uses"], f["name"])
                gfields.append(dict({"name": valid_name(f["name"]), "label": lab or camel_words(f["name"])}, **fd))
                rows.append((it["path"] + "." + f["name"], fd, lab, f["uses"], notes, []))
            definition = {"groupName": valid_name(it["name"]), "title": best_label(it["uses"], it["name"]) or camel_words(it["name"]),
                          "fields": gfields}
            op = {"op": "add_group", "definition": definition}
            if it["scope"]:
                op["group"] = it["scope"]
                if it.get("after_child"):
                    op["after"] = it["after_child"]
            else:
                op["section"] = idx["nodes"][it["after_top"]]["section"] if it.get("after_top") in idx["nodes"] else None
                if it.get("after_top"):
                    op["after"] = it["after_top"]
            u = it["uses"][0]
            op["why"] = f"קבוצה שהתבנית {u['template']} עוברת עליה בלולאה: {u['text'][:90]}"
            ops.append(op)
            rows.append((it["path"], {"type": "group"}, definition["title"], it["uses"], [], []))
            continue
        fd, notes = infer(it["uses"], it["name"])
        lab = best_label(it["uses"], it["name"])
        sims = similar(idx, lab, it["name"], fd.get("type"), it["scope"])
        name = valid_name(it["name"])
        if name != it["name"]:
            notes.append(f"השם {it['name']} לא חוקי בשרת - {name}, ושנה את התג בתבנית")
        rows.append(((it["scope"] + "." if it["scope"] else "") + it["name"], fd, lab, it["uses"], notes, sims))
        field = dict({"name": name, "label": lab or camel_words(it["name"])}, **fd)
        op = {"op": "add_field", "field": field}
        u0 = it["uses"][0]
        if it["scope"]:
            op["group"] = it["scope"]
            if u0.get("after_child"):
                op["after"] = u0["after_child"]
        else:
            at = u0.get("after_top")
            op["section"] = idx["nodes"][at]["section"] if at in idx["nodes"] else next(iter(idx["sections"]), None)
            if at:
                op["after"] = at
        op["why"] = f"בתבנית {u0['template']}: {u0['text'][:100]}"
        if sims:
            op["maybe_exists"] = [p for _, p, _, _ in sims]
        ops.append(op)

    L = [f"# שדות שהתבניות משתמשות בהם ואין להם שדה בטופס - {form.get('title')}", ""]
    if foreign:
        L += [f"> **עצור - כנראה תבנית של טופס אחר.** {len(miss_top)} מתוך {len(used_top)} השדות שהתבנית משתמשת בהם "
              f"({share:.0%}) לא קיימים בטופס הזה. תבנית שנבנתה בסקיל נבנית מהטופס של הארגון שיצר אותה, ולכן פער "
              "כזה אומר בדרך כלל שהיא של ארגון אחר או של טופס אחר. לפני כל תוכנית: ודא מול whoami ומול המשתמש "
              "שזה הארגון והטופס של התבנית. אל תוסיף לטופס שדות מתבנית של ארגון אחר.", ""]
    L += [
         f"תבניות: {', '.join(os.path.basename(t) for t in args[1:])}", "",
         f"**{len(rows)} חסרים.** סוג השדה הוסק מהשימוש בתבנית. 'אולי קיים' = שדה דומה בטופס: עדיף לשנות את התג "
         "בתבנית לשדה הקיים מאשר להוסיף כפילות.", "",
         "| שדה (תג) | סוג משוער | תווית מהתבנית | איפה בתבנית | אולי קיים | הערות |", "|---|---|---|---|---|---|"]
    for path, fd, lab, uses, notes, sims in rows:
        t = fd.get("type", "")
        if fd.get("suffix"):
            t += f" ({fd['suffix']})"
        if fd.get("values"):
            t += ": " + " / ".join(fd["values"][:6])
        where = ", ".join(sorted({f"{u['template'].split('.')[0][-12:]} {u['pid']}" for u in uses})[:3])
        sim = "; ".join(f"`{p}` {l} ({s:.2f})" for s, p, l, _ in sims)
        L.append(f"| `{path}` | {t} | {lab} | {where} | {sim} | {'; '.join(notes)} |")
    if "--impact" in opt:
        L += ["", impact_md(opt["--impact"], sc, idx)]
    md = "\n".join(L) + "\n"
    if "--md" in opt:
        open(opt["--md"], "w", encoding="utf-8").write(md)
    if "--ops-out" in opt:
        json.dump({"templateId": form.get("id"), "note": "שדות שהתבניות משתמשות בהם ואינם בטופס",
                   "ops": [o for o in ops if o.get("section") or o.get("group")]},
                  open(opt["--ops-out"], "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    if foreign:
        print(f"STOP: {len(miss_top)} of {len(used_top)} p.ad fields the template uses ({share:.0%}) are not in this form - "
              "probably another organization's / form's template. Confirm the organization and form with the user "
              "before planning anything.")
    print(f"{len(rows)} missing ({sum(1 for r in rows if r[5])} with a similar existing field)"
          + (f" -> {opt['--md']}" if "--md" in opt else ""))
    if "--md" not in opt:
        print(md)


def impact_md(ops_path, sc, idx):
    spec = json.load(open(ops_path, encoding="utf-8"))
    ops = spec["ops"] if isinstance(spec, dict) else spec
    L = ["## השפעת התוכנית על התבניות", "", "| פעולה | שדה | שורה בתבנית | מה לעשות בתבנית |", "|---|---|---|---|"]
    n = 0
    for op in ops:
        kind, path = op.get("op"), op.get("path")
        if kind in ("update_field", "hide_field") and path:
            cond = (op.get("set") or {}).get("if") if kind == "update_field" else None
            if kind == "update_field" and not cond:
                continue
            for ctx, p in sc.prints:
                if p == path or p.startswith(path + "."):
                    what = ("עטוף בתנאי של הטופס (שדה מוסתר שומר את הערך הישן)" if cond else
                            "השדה יוסתר - הסר מהתבנית או עטוף בתנאי")
                    L.append(f"| {kind} | `{path}` | {ctx['template']} {ctx['pid']}: {ctx['text'][:70]} | {what} |")
                    n += 1
        if kind == "add_options" and path:
            seen = set()
            for ctx, p, lit in sc.compares:
                if p == path and (ctx["template"], ctx["pid"]) not in seen:
                    seen.add((ctx["template"], ctx["pid"]))
                    L.append(f"| add_options | `{path}` | {ctx['template']} {ctx['pid']}: {ctx['text'][:70]} | "
                             f"לכל תשובה חדשה ({', '.join(op.get('values', []))}) נוסח משלה - לא ליפול לענף של "
                             f"תשובה אחרת (\"לא נבדק\" אינו \"לא\") |")
                    n += 1
    if not n:
        L.append("| - | - | - | התבניות לא מושפעות |")
    return "\n".join(L)


if __name__ == "__main__":
    main()
