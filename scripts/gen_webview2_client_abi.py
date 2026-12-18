#!/usr/bin/env python3
"""Generate the checked-in WebView2 client raw-vtable contract.

Inputs:
  1. Microsoft's WebView2.idl (the raw COM ABI oracle).
  2. `c3 --dump-com-sigs` output for the VB6-safe companion typelib, used only
     to select the interface IIDs reachable from TestBrowser and to verify that
     every companion method slot exists in the raw vtable.

The generated .inc is compiled into C3; no SDK path is needed at build/runtime.
"""
import collections
import re
import sys

idl_path, tsv_path, out_path = sys.argv[1], sys.argv[2], sys.argv[3]

text = open(idl_path, encoding="utf-8").read()
text = re.sub(r"/\*.*?\*/", "", text, flags=re.S)
text = re.sub(r"//[^\n]*", "", text)


def split_top(s, sep):
    out = []
    start = 0
    br = par = 0
    for i, c in enumerate(s):
        if c == "[":
            br += 1
        elif c == "]":
            br -= 1
        elif c == "(":
            par += 1
        elif c == ")":
            par -= 1
        elif c == sep and br == 0 and par == 0:
            out.append(s[start:i])
            start = i + 1
    out.append(s[start:])
    return out


def norm_ws(s):
    return re.sub(r"\s+", " ", s).strip()


def parse_param(p):
    p = norm_ws(p)
    m = re.match(r"\[([^\]]*)\]\s*(.*)$", p)
    attrs, rest = ("", p)
    if m:
        attrs, rest = m.group(1), m.group(2)
    dirs = []
    if re.search(r"\bin\b", attrs):
        dirs.append("in")
    if re.search(r"\bout\b", attrs):
        dirs.append("out")
    if re.search(r"\bretval\b", attrs):
        dirs.append("retval")
    if not dirs:
        dirs = ["in"]
    rest = norm_ws(rest)
    m = re.match(r"(.*?)([A-Za-z_]\w*)$", rest)
    typ = norm_ws(m.group(1)) if m else rest
    typ = re.sub(r"\bconst\b", "", typ)
    typ = norm_ws(typ)
    typ = re.sub(r"\s*(\*+)\s*", r"\1", typ)
    return {"dirs": dirs, "type": typ}


def parse_methods(body):
    methods = []
    for part in split_top(body, ";"):
        t = part.strip()
        if not t:
            continue
        kind = 0  # 0 method, 1 get, 2 put, 3 putref
        if t.startswith("["):
            i = t.find("]")
            a = t[:i + 1]
            if "propget" in a:
                kind = 1
            elif "propputref" in a:
                kind = 3
            elif "propput" in a:
                kind = 2
            t = t[i + 1:].strip()
        m = re.match(r"HRESULT\s+([A-Za-z_]\w*)\s*\((.*)\)\s*$", t, flags=re.S)
        if not m:
            if any(k in t for k in ("interface", "coclass", "enum", "struct", "typedef")):
                continue
            raise SystemExit("unparsed method: " + repr(t[:120]))
        name, ps = m.group(1), m.group(2).strip()
        params = [] if not ps or ps == "void" else [parse_param(x) for x in split_top(ps, ",")]
        methods.append({"name": name, "kind": kind, "params": params})
    return methods


raw = {}
for m in re.finditer(r"\binterface\s+([A-Za-z_]\w*)\s*(?::\s*([A-Za-z_]\w*))?\s*\{", text):
    name, base = m.group(1), m.group(2)
    j = m.start() - 1
    while j >= 0 and text[j].isspace():
        j -= 1
    if j < 0 or text[j] != "]":
        continue
    k = text.rfind("[", 0, j)
    attr = text[k + 1:j]
    u = re.search(r'uuid\(\s*"?([0-9a-fA-F-]+)"?\s*\)', attr)
    if not u:
        continue
    p, depth = m.end(), 1
    i = p
    while i < len(text) and depth:
        if text[i] == "{":
            depth += 1
        elif text[i] == "}":
            depth -= 1
        i += 1
    raw[name] = {
        "name": name,
        "base": base,
        "iid": u.group(1).upper(),
        "local": parse_methods(text[p:i - 1]),
    }

by_iid = {v["iid"]: k for k, v in raw.items()}

# ABI-mirror helper interfaces from the companion VBWebView2Impl.tlb.  Their
# VB declarations expose raw vtable calls with Long/Currency-coded pointers;
# these entries describe the real Win32/COM ABI so codegen never falls back to
# IDispatch name lookup for IVbCollection / IVBDispatch / IVBStream.
raw["IVBDispatch"] = {
    "name": "IVBDispatch",
    "base": None,
    "iid": "00020400-0000-0000-C000-000000000046",
    "local": [
        {"name": "GetTypeInfoCount", "kind": 0,
         "params": [{"dirs": ["in"], "type": "UINT32*"}]},
        {"name": "GetTypeInfo", "kind": 0,
         "params": [{"dirs": ["in"], "type": "UINT32"},
                    {"dirs": ["in"], "type": "LONG"},
                    {"dirs": ["in"], "type": "void*"}]},
        {"name": "GetIDsOfNames", "kind": 0,
         "params": [{"dirs": ["in"], "type": "void*"},
                    {"dirs": ["in"], "type": "void*"},
                    {"dirs": ["in"], "type": "UINT32"},
                    {"dirs": ["in"], "type": "LONG"},
                    {"dirs": ["in"], "type": "void*"}]},
        {"name": "Invoke", "kind": 0,
         "params": [{"dirs": ["in"], "type": "LONG"},
                    {"dirs": ["in"], "type": "void*"},
                    {"dirs": ["in"], "type": "LONG"},
                    {"dirs": ["in"], "type": "UINT32"},
                    {"dirs": ["in"], "type": "void*"},
                    {"dirs": ["in"], "type": "void*"},
                    {"dirs": ["in"], "type": "void*"},
                    {"dirs": ["in"], "type": "void*"}]},
    ],
}
raw["IVBStream"] = {
    "name": "IVBStream",
    "base": None,
    "iid": "0000000C-0000-0000-C000-000000000046",
    "local": [
        {"name": "Read", "kind": 0,
         "params": [{"dirs": ["in"], "type": "void*"},
                    {"dirs": ["in"], "type": "UINT32"},
                    {"dirs": ["out"], "type": "UINT32*"}]},
        {"name": "Write", "kind": 0,
         "params": [{"dirs": ["in"], "type": "void*"},
                    {"dirs": ["in"], "type": "UINT32"},
                    {"dirs": ["out"], "type": "UINT32*"}]},
        {"name": "Seek", "kind": 0,
         "params": [{"dirs": ["in"], "type": "CURRENCY"},
                    {"dirs": ["in"], "type": "LONG"},
                    {"dirs": ["out"], "type": "CURRENCY*"}]},
    ],
}
raw["IVbCollection"] = {
    "name": "IVbCollection",
    "base": None,
    "iid": "A4C46780-499F-101B-BB78-00AA00383CBB",
    "local": [
        {"name": "GetTypeInfoCount", "kind": 0,
         "params": [{"dirs": ["in"], "type": "UINT32*"}]},
        {"name": "GetTypeInfo", "kind": 0,
         "params": [{"dirs": ["in"], "type": "UINT32"},
                    {"dirs": ["in"], "type": "LONG"},
                    {"dirs": ["in"], "type": "void*"}]},
        {"name": "GetIDsOfNames", "kind": 0,
         "params": [{"dirs": ["in"], "type": "void*"},
                    {"dirs": ["in"], "type": "void*"},
                    {"dirs": ["in"], "type": "UINT32"},
                    {"dirs": ["in"], "type": "LONG"},
                    {"dirs": ["in"], "type": "void*"}]},
        {"name": "Invoke", "kind": 0,
         "params": [{"dirs": ["in"], "type": "LONG"},
                    {"dirs": ["in"], "type": "void*"},
                    {"dirs": ["in"], "type": "LONG"},
                    {"dirs": ["in"], "type": "UINT32"},
                    {"dirs": ["in"], "type": "void*"},
                    {"dirs": ["in"], "type": "void*"},
                    {"dirs": ["in"], "type": "void*"},
                    {"dirs": ["in"], "type": "void*"}]},
        {"name": "Item", "kind": 0,
         "params": [{"dirs": ["in"], "type": "VARIANT*"},
                    {"dirs": ["out", "optional"], "type": "VARIANT*"}]},
        {"name": "Add", "kind": 0,
         "params": [{"dirs": ["in"], "type": "VARIANT*"},
                    {"dirs": ["in", "optional"], "type": "VARIANT*"},
                    {"dirs": ["in", "optional"], "type": "VARIANT*"},
                    {"dirs": ["in", "optional"], "type": "VARIANT*"}]},
        {"name": "count", "kind": 0,
         "params": [{"dirs": ["out"], "type": "LONG*"}]},
        {"name": "Remove", "kind": 0,
         "params": [{"dirs": ["in"], "type": "VARIANT*"}]},
        {"name": "NewEnum", "kind": 0,
         "params": [{"dirs": ["out"], "type": "void**"}]},
    ],
}
for helper_name in ("IVBDispatch", "IVBStream", "IVbCollection"):
    by_iid[raw[helper_name]["iid"]] = helper_name


def flatten(name, seen=None):
    seen = seen or set()
    if not name or name not in raw or name in seen:
        return []
    seen.add(name)
    r = raw[name]
    return flatten(r["base"], seen) + r["local"]


tlb = collections.OrderedDict()
cur = None
for line in open(tsv_path, encoding="utf-8"):
    p = line.rstrip("\n").split("\t")
    if not p:
        continue
    if p[0] == "IS":
        n = p[1]
        if n.startswith("IVBCoreWebView2") or n in ("IVBDispatch", "IVBStream", "IVbCollection"):
            cur = {"name": n, "iid": p[2].strip("{}").upper(), "methods": []}
            tlb[cur["iid"]] = cur
        else:
            cur = None
    elif p[0] == "MS" and cur is not None:
        cur["methods"].append({"name": p[2], "kind": p[3], "vtbl": int(p[6])})


# Verify every companion slot exists in the flattened raw vtable and select
# the union of raw interfaces needed to resolve them.
raw_needed = []
for helper_name in ("IVBDispatch", "IVBStream", "IVbCollection"):
    if helper_name not in raw_needed:
        raw_needed.append(helper_name)
for iid, ti in tlb.items():
    if iid not in by_iid:
        raise SystemExit("companion IID not in raw IDL: %s %s" % (ti["name"], iid))
    rn = by_iid[iid]
    flat = flatten(rn)
    slots = {3 + i: m for i, m in enumerate(flat)}
    for tm in ti["methods"]:
        if tm["vtbl"] not in slots:
            raise SystemExit("missing raw slot %d for %s.%s" % (tm["vtbl"], ti["name"], tm["name"]))
    chain = []
    n = rn
    while n in raw:
        chain.append(n)
        n = raw[n]["base"]
    for x in chain:
        if x not in raw_needed:
            raw_needed.append(x)

# Keep generated output deterministic: bases first then children, lexical within.
ordered = []
def visit(n):
    if n not in raw_needed or n in ordered:
        return
    if raw[n]["base"]:
        visit(raw[n]["base"])
    ordered.append(n)
for n in sorted(raw_needed, key=str.lower):
    visit(n)

# Assign stable group ids for each unique parameter tuple.
param_tuples = []
param_ids = {}
param_offsets = []
param_flat_count = 0
method_arrays = {}
for n in ordered:
    r = raw[n]
    items = []
    for idx, m in enumerate(r["local"]):
        slot = 3 + (len(flatten(r["base"])) if r["base"] else 0) + idx
        key = tuple((",".join(p["dirs"]), p["type"]) for p in m["params"])
        if key not in param_ids:
            param_ids[key] = len(param_tuples)
            param_tuples.append(key)
            param_offsets.append(param_flat_count)
            param_flat_count += len(key)
        items.append((slot, m["name"], m["kind"], param_ids[key], len(m["params"])))
    method_arrays[n] = items


def cstr(s):
    return '"' + s.replace("\\", "\\\\").replace('"', '\\"') + '"'


out = []
out.append("// Generated by scripts/gen_webview2_client_abi.py. Do not edit.")
out.append("// Source: Microsoft WebView2.idl 1.0.4438-prerelease + VBWebView2Impl.tlb.")
out.append("static const WebView2RawParam kWebView2RawParams[] = {")
for key in param_tuples:
    for dirs, typ in key:
        bits = 0
        if "in" in dirs:
            bits |= 1
        if "out" in dirs:
            bits |= 2
        if "retval" in dirs:
            bits |= 4
        if "optional" in dirs:
            bits |= 8
        out.append("    {%d, %s}," % (bits, cstr(typ)))
out.append("};")
out.append("")
for n in ordered:
    arr = "kWebView2Methods_" + n
    out.append("static const WebView2RawMethod %s[] = {" % arr)
    for slot, name, kind, pid, np in method_arrays[n]:
        out.append("    {%d, %d, %s, %d, kWebView2RawParams + %d}," % (slot, kind, cstr(name), np, param_offsets[pid]))
    if not method_arrays[n]:
        out.append("    {0, 0, \"\", 0, kWebView2RawParams},")
    out.append("};")
out.append("static const WebView2RawIface kWebView2RawIfaces[] = {")
for idx, n in enumerate(ordered):
    r = raw[n]
    base_idx = ordered.index(r["base"]) if r["base"] in ordered else -1
    out.append("    {%s, %s, %d, %d, %d, kWebView2Methods_%s}," % (
        cstr(r["iid"]), cstr(n), base_idx, len(flatten(r["base"])), len(r["local"]), n))
out.append("};")
open(out_path, "w", encoding="utf-8", newline="\n").write("\n".join(out) + "\n")
print("raw ifaces:", len(ordered), "methods:", sum(len(v) for v in method_arrays.values()), "bytes:", len("\n".join(out)))