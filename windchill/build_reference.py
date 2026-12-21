#!/usr/bin/env python3
"""Condense the raw Windchill OData $metadata XML into compact markdown.

Why: the raw XML is accurate but huge (ChangeMgmt.xml is ~14 MB, nearly all of it
auto-generated NavigationPropertyBinding paths that are derivable from the
navigation properties). That is far too large for an AI to read, so this script
writes one small markdown file per domain plus an INDEX.md under reference/.

Usage (from anywhere):
    python3 windchill/build_reference.py

Inputs : windchill/*.xml and windchill/odata.json  (the source of truth)
Outputs: windchill/reference/INDEX.md and windchill/reference/<Domain>.md

Re-run it whenever the XML files are refreshed from the server. Output is
deterministic, so a git diff of reference/ shows exactly what changed in the API.
"""
import json
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

EDM = "{http://docs.oasis-open.org/odata/ns/edm}"
HERE = Path(__file__).resolve().parent
OUT = HERE / "reference"


def q(tag):
    return EDM + tag


def short_type(t, ns):
    """Shorten a type name: Edm.String -> String, Collection(X) -> X[],
    and drop the leading 'PTC.' (and this schema's own namespace)."""
    if t is None:
        return "?"
    if t.startswith("Collection(") and t.endswith(")"):
        return short_type(t[len("Collection("):-1], ns) + "[]"
    if t.startswith("Edm."):
        return t[4:]
    if ns and t.startswith(ns + "."):
        return t[len(ns) + 1:]
    if t.startswith("PTC."):
        return t[4:]
    return t


def annotations(el):
    """Direct child annotations as {term: value}. Value is the <String> text,
    True for a bare flag, or None when the value is a structured Record/Collection."""
    out = {}
    for a in el.findall(q("Annotation")):
        term = a.get("Term")
        s = a.find(q("String"))
        if s is not None and s.text is not None:
            out[term] = re.sub(r"\s+", " ", s.text).strip()
        elif a.find(q("Record")) is None and a.find(q("Collection")) is None:
            out[term] = True
        else:
            out[term] = None
    return out


def desc(an):
    d = an.get("Core.Description")
    return d if isinstance(d, str) else ""


def prop_line(p, ns):
    an = annotations(p)
    flags = []
    if an.get("PTC.ReadOnly"):
        flags.append("ro")
    if "PTC.NonSortable" in an:
        flags.append("nosort")
    if "Org.OData.Core.V1.Immutable" in an:
        flags.append("immutable")
    if "PTC.UpdateableViaAction" in an:
        flags.append("viaAction")
    if p.get("Nullable") == "false":
        flags.append("req")
    if isinstance(an.get("PTC.Unit"), str):
        flags.append("unit=" + an["PTC.Unit"])
    if isinstance(an.get("PTC.Table"), str):
        col = an.get("PTC.Column")
        flags.append("db=%s.%s" % (an["PTC.Table"], col if isinstance(col, str) else "?"))
    s = "`%s`:%s" % (p.get("Name"), short_type(p.get("Type"), ns))
    if flags:
        s += " (" + ",".join(flags) + ")"
    d = desc(an)
    if d:
        s += " - " + d
    return s


def op_signature(op, ns):
    """Return (bound_to or None, markdown line) for an Action or Function."""
    params = op.findall(q("Parameter"))
    bound = op.get("IsBound") == "true"
    bound_to = None
    shown = params
    if bound and params:
        bound_to = short_type(params[0].get("Type"), ns)
        shown = params[1:]
    plist = ", ".join(
        "%s:%s%s" % (p.get("Name"), short_type(p.get("Type"), ns),
                     "" if p.get("Nullable") == "false" else "?")
        for p in shown
    )
    rt = op.find(q("ReturnType"))
    ret = " -> " + short_type(rt.get("Type"), ns) if rt is not None else ""
    d = desc(annotations(op))
    line = "`%s(%s)`%s" % (op.get("Name"), plist, ret)
    if d:
        line += " - " + d
    return bound_to, line


def render_domain(meta, path):
    root = ET.parse(path).getroot()
    lines = []
    w = lines.append
    w("# %s" % meta["id"])
    w("")
    w("- **Name:** %s" % meta.get("name", ""))
    w("- **Description:** %s" % meta.get("description", ""))
    w("- **Service root:** `%s`" % meta["path"])
    w("- **Metadata:** `%s/$metadata`  (raw copy: `windchill/%s.xml`)" % (meta["path"], meta["id"]))
    w("- Generated from the raw XML by `windchill/build_reference.py`. Do not edit by hand.")
    w("- Type names drop the `PTC.` prefix and this domain's own namespace. Property flags: "
      "`ro` read-only, `nosort` not sortable, `immutable`, `req` non-nullable, `viaAction` "
      "updated only through an action, `unit=` unit of measure, `db=Table.column` Windchill "
      "persistence mapping.")
    w("")

    for schema in root.iter(q("Schema")):
        ns = schema.get("Namespace")
        w("## Schema `%s`" % ns)
        sd = desc(annotations(schema))
        if sd:
            w(sd)
        w("")

        # ---- entity sets ----
        sets = []
        for cont in schema.findall(q("EntityContainer")):
            for es in cont.findall(q("EntitySet")):
                an = annotations(es)
                ops = an.get("PTC.Operations")
                sets.append((es.get("Name"), short_type(es.get("EntityType"), ns),
                             ops if isinstance(ops, str) else ""))
            # Singletons / imports are rare; list names only if present.
            for sg in cont.findall(q("Singleton")):
                sets.append((sg.get("Name") + " (singleton)", short_type(sg.get("Type"), ns), ""))
        if sets:
            w("### Entity sets (queryable collections)")
            w("")
            w("| EntitySet | EntityType | Operations |")
            w("|---|---|---|")
            for n, t, o in sets:
                w("| %s | %s | %s |" % (n, t, o))
            w("")
            w("_Navigation property bindings omitted: they are derived from the navigation "
              "properties below. See the raw XML if you need the expanded paths._")
            w("")

        # ---- group bound operations under the type they bind to ----
        bound_ops = {}
        unbound = []
        for kind in ("Action", "Function"):
            for op in schema.findall(q(kind)):
                bt, line = op_signature(op, ns)
                entry = "%s %s" % ("action" if kind == "Action" else "function", line)
                if bt:
                    bound_ops.setdefault(bt.replace("[]", ""), []).append(entry)
                else:
                    unbound.append(entry)

        # ---- enums ----
        enums = schema.findall(q("EnumType"))
        if enums:
            w("### Enums")
            w("")
            for e in enums:
                members = ", ".join(m.get("Name") for m in e.findall(q("Member")))
                w("- **%s**: %s" % (e.get("Name"), members))
            w("")

        # ---- entity + complex types ----
        for kind, title in (("EntityType", "Entity types"), ("ComplexType", "Complex types")):
            items = schema.findall(q(kind))
            if not items:
                continue
            w("### %s" % title)
            w("")
            for et in items:
                an = annotations(et)
                head = "#### %s" % et.get("Name")
                if et.get("BaseType"):
                    head += " : %s" % short_type(et.get("BaseType"), ns)
                w(head)
                d = desc(an)
                meta_bits = []
                if isinstance(an.get("PTC.Operations"), str):
                    meta_bits.append("ops=" + an["PTC.Operations"])
                if isinstance(an.get("PTC.Capabilities"), str):
                    meta_bits.append("capabilities=" + an["PTC.Capabilities"])
                if et.get("HasStream") == "true":
                    meta_bits.append("has-content-stream")
                key = et.find(q("Key"))
                if key is not None:
                    meta_bits.append("key=" + ",".join(
                        r.get("Name") for r in key.findall(q("PropertyRef"))))
                if d or meta_bits:
                    w("_%s_%s" % (d, (" [" + "; ".join(meta_bits) + "]") if meta_bits else ""))
                props = et.findall(q("Property"))
                if props:
                    w("- props: " + "; ".join(prop_line(p, ns) for p in props))
                navs = et.findall(q("NavigationProperty"))
                if navs:
                    nav_s = []
                    for n in navs:
                        s = "`%s`->%s" % (n.get("Name"), short_type(n.get("Type"), ns))
                        if n.get("ContainsTarget") == "true":
                            s += " (contained)"
                        nav_s.append(s)
                    w("- nav: " + "; ".join(nav_s))
                for o in bound_ops.pop(et.get("Name"), []):
                    w("- " + o)
                w("")

        # ---- bound ops whose binding type is not declared in this schema ----
        leftovers = {k: v for k, v in bound_ops.items()}
        if leftovers:
            w("### Operations bound to types from other schemas")
            w("")
            for bt in sorted(leftovers):
                for o in leftovers[bt]:
                    w("- on `%s`: %s" % (bt, o))
            w("")
        if unbound:
            w("### Unbound operations")
            w("")
            for o in unbound:
                w("- " + o)
            w("")

    return "\n".join(lines) + "\n", root


def counts(root):
    c = {}
    for tag in ("EntityType", "ComplexType", "EnumType", "Action", "Function", "EntitySet"):
        c[tag] = sum(1 for _ in root.iter(q(tag)))
    return c


def main():
    domains = json.loads((HERE / "odata.json").read_text(encoding="utf-8"))
    OUT.mkdir(exist_ok=True)
    rows = []
    for meta in sorted(domains, key=lambda d: d["id"].lower()):
        xml = HERE / ("%s.xml" % meta["id"])
        if not xml.exists():
            print("skip (no xml): %s" % meta["id"], file=sys.stderr)
            continue
        text, root = render_domain(meta, xml)
        (OUT / ("%s.md" % meta["id"])).write_text(text, encoding="utf-8")
        c = counts(root)
        ver = re.search(r"/odata/(v\d+)/", meta["path"])
        rows.append((meta, ver.group(1) if ver else "", c, xml.stat().st_size, len(text)))
        print("%-18s xml %10s B -> md %8s B" % (meta["id"], format(xml.stat().st_size, ","),
                                               format(len(text), ",")))

    idx = []
    w = idx.append
    w("# Windchill REST (OData) reference index")
    w("")
    w("Generated by `windchill/build_reference.py`. Start here, then open the one domain file you need.")
    w("")
    w("| Domain | Ver | Entity sets | Entity types | Complex | Actions | Functions | Description |")
    w("|---|---|---|---|---|---|---|---|")
    for meta, ver, c, _, _ in rows:
        w("| [%s](%s.md) | %s | %d | %d | %d | %d | %d | %s |" % (
            meta["id"], meta["id"], ver, c["EntitySet"], c["EntityType"], c["ComplexType"],
            c["Action"], c["Function"], meta.get("description", "")))
    w("")
    w("For the older `/servlet/rest` Swagger API see [REST.md](REST.md); for how our VBA uses Windchill see `../usage-in-ww-tools.md`.")
    w("")
    w("Tip: `PDM` is the conglomerate domain (Parts, Documents, CAD docs, BOM, etc., including "
      "this site's custom `LOCAL.*` types and attributes). The other domains are the focused "
      "per-area services; `PTC` holds the shared base types (`WindchillEntity`, etc.).")
    (OUT / "INDEX.md").write_text("\n".join(idx) + "\n", encoding="utf-8")
    print("wrote", OUT / "INDEX.md")


if __name__ == "__main__":
    main()
