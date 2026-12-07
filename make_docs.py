# dAHKxodus's documentation: MkDocs with the Material theme (mkdocs.yml, the pages in docs/).
#   python make_docs.py api      writes docs/automation/api.md, the API reference, from a running dAHKxodus: the
#                                commands it lists for Doc.ahk (Doc.Commands()), with their descriptions, by group.
#                                Start dAHKxodus first; needs AutoHotkey v2 (AutoHotkey64.exe on the PATH, where its
#                                installer puts it, or in DAHKXODUS_AUTOHOTKEY)
#   python make_docs.py build    builds the site into site/ (open site/index.html)
#   python make_docs.py serve    serves it at http://127.0.0.1:8000, rebuilt as the pages change
# api.md is committed, so build and serve (and the GitHub workflow) don't need dAHKxodus. Run api after a change to
# the commands. Needs mkdocs-material (pip install -r docs/requirements.txt) for build and serve.
import json
import os
import shutil
import subprocess
import sys

ROOT = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(ROOT, "docs", "automation", "api.md")

# The groups in the order of the page, with their headings (a group not listed here comes after them, by its name).
GROUPS = [
    ("file", "Files and documents"), ("edit", "Editing"), ("font", "Font"), ("paragraph", "Paragraphs, styles and lists"),
    ("insert", "Insert and references"), ("table", "Tables"), ("picture", "Pictures"), ("shape", "Text boxes"),
    ("layout", "Layout and pages"), ("review", "Review"), ("view", "View"), ("query", "Queries"),
    ("hooks", "Event hooks"), ("program", "The program"),
]

TYPES = {"string": "text", "number": "number", "boolean": "true/false", "object": "object",
         "object or string": "object or text", "array": "array"}

# Read from stdin by AutoHotkey ("*"): Doc.ahk's own call for the command list, written to stdout as JSON.
DUMP = r'''#Requires AutoHotkey v2.0
#NoTrayIcon
#Include "%s"
if !Doc.IsRunning {
    FileAppend("NOT RUNNING", "*", "UTF-8")
    ExitApp(2)
}
FileAppend(DocJson.Dump(Doc._Request("commands", Map())), "*", "UTF-8")
'''


def autohotkey():
    for candidate in [os.environ.get("DAHKXODUS_AUTOHOTKEY", ""), shutil.which("AutoHotkey64.exe") or "",
                      os.path.join(os.environ.get("ProgramFiles", r"C:\Program Files"), "AutoHotkey", "v2", "AutoHotkey64.exe"),
                      os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "AutoHotkey", "v2", "AutoHotkey64.exe")]:
        if candidate and os.path.isfile(candidate):
            return candidate
    sys.exit("AutoHotkey v2 (AutoHotkey64.exe) was not found: set DAHKXODUS_AUTOHOTKEY to it.")


def commands():
    script = DUMP % os.path.join(ROOT, "Doc.ahk")
    run = subprocess.run([autohotkey(), "/ErrorStdOut", "*"], input=script.encode("utf-8"), capture_output=True)
    text = run.stdout.decode("utf-8-sig", errors="replace").strip()
    if text == "NOT RUNNING":
        sys.exit("dAHKxodus is not running: start it, then run this again.")
    if run.returncode != 0 or not text.startswith("["):
        sys.exit("dAHKxodus did not give its commands:\n" + text + run.stderr.decode("utf-8", errors="replace"))
    return json.loads(text)


def cap(name):
    return name[:1].upper() + name[1:]


def kind(t):
    if "|" in t:    # an enumeration: "left|center|right"
        return "one of " + ", ".join(f'`"{v}"`' for v in t.split("|"))
    return TYPES.get(t, t)


def escape(text):
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def entry(c):
    name, order, args = cap(c["name"]), c.get("order", []), c.get("args", {})
    lines = [f"### {name}", ""]
    if c["group"] == "query":
        lines += ["```autohotkey", f"value := Doc.{name}", "```", ""]
    else:
        call = ", ".join(a for a in order)
        lines += ["```autohotkey", f"Doc.{name}({call})", "```", ""]
    facts = [f"*{a.rstrip('?')}*: {kind(args.get(a, ''))}" + (" (optional)" if a.endswith("?") else "") for a in order]
    returns = c.get("returns") or ""
    if returns and c["group"] != "query":
        facts.append(f"returns: {escape(returns)}")
    elif returns:
        facts.append(escape(returns))
    if facts:
        lines += [" · ".join(facts), ""]
    lines += [escape(c.get("description", "")), ""]
    return lines


def write_api():
    found = commands()
    titles = dict(GROUPS)
    order = [g for g, _ in GROUPS] + sorted({c["group"] for c in found} - set(titles))
    out = [
        "# API reference",
        "",
        "Everything a script can call on dAHKxodus, as `Doc.<Name>` after `#Include \"Doc.ahk\"` (see "
        "[Scripts, events and macros](index.md)). Commands are called `Doc.Name(arguments)`, the arguments in the "
        "order shown, or as one object by name: `Doc.Find({text: \"Sir\", matchCase: true})`. Queries read as "
        "properties: `Doc.Text`, `Doc.WordCount`.",
        "",
        "Arguments marked *(optional)* can be left out. Types: *text*; *number*; *true/false* (1 or 0); *object* (an "
        "AutoHotkey object or Map). A command that fails throws a `DocError` whose `Code` says why (see "
        "[Errors](index.md#errors)).",
        "",
        "!!! note \"Made from the program\"",
        "    This page is generated by `make_docs.py` from the commands a running dAHKxodus lists, so it matches the "
        "program. `Doc.Help()` lists the same commands, from whichever dAHKxodus is running.",
        "",
    ]
    for g in order:
        group = sorted((c for c in found if c["group"] == g), key=lambda c: c["name"].lower())
        if not group:
            continue
        out += [f"## {titles.get(g, cap(g))}", ""]
        for c in group:
            out += entry(c)
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, "w", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(out).rstrip() + "\n")
    print(f"{OUT}: {len(found)} commands")


def mkdocs(*args):
    sys.exit(subprocess.call([sys.executable, "-m", "mkdocs", *args], cwd=ROOT))


if __name__ == "__main__":
    what = sys.argv[1] if len(sys.argv) > 1 else ""
    if what == "api":
        write_api()
    elif what == "build":
        mkdocs("build", "--strict")
    elif what == "serve":
        mkdocs("serve")
    else:
        sys.exit("python make_docs.py api | build | serve")
