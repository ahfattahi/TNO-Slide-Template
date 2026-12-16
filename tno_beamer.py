"""Parse the supported TNO Beamer source without executing TeX."""

import calendar
from datetime import date
from pathlib import Path
import re

from pylatexenc.latexwalker import (
    LatexCharsNode, LatexCommentNode, LatexEnvironmentNode, LatexGroupNode,
    LatexMacroNode, LatexSpecialsNode, LatexWalker, get_default_latex_context_db,
)
from pylatexenc.macrospec import EnvironmentSpec, MacroSpec


class ExportError(ValueError):
    pass


METADATA = "title subtitle author institute date event reportnumber classification titleimage".split()
COLORS = dict(TNOblue="123EB7", TNOdarkBlue="002484", TNOlightBlue="3369FF",
              TNOink="00030A", TNOgrey="F0F3FA", TNOorange="F57118",
              TNOwhite="FFFFFF", white="FFFFFF", black="000000")
CONTEXT = get_default_latex_context_db()
CONTEXT.add_context_category(
    "tno",
    prepend=True,
    macros=[
        *(MacroSpec(name, "[{" if name in {"title", "subtitle", "author", "institute", "date"}
                    else "{") for name in METADATA),
        *(MacroSpec(name, "{") for name in (
            "input", "include", "tnodividerframe", "placeholder", "tnoth", "source",
            "frametitle", "framesubtitle", "rowcolor",
        )),
        MacroSpec("section", "*[{"), MacroSpec("tnoclosingframe", "[{"),
        MacroSpec("includegraphics", "*[{"), MacroSpec("item", "["),
        MacroSpec("renewcommand", "*{[[{"),
    ],
    environments=[EnvironmentSpec(name, args) for name, args in {
        "document": "", "frame": "[", "columns": "[", "column": "[{",
        "itemize": "", "enumerate": "", "block": "{", "exampleblock": "{",
        "alertblock": "{", "keymessage": "[", "tnodefinition": "[", "tnocard": "[{",
        "tabularx": "{{", "tabular": "{", "center": "",
    }.items()],
)


def is_macro(node, *names):
    return isinstance(node, LatexMacroNode) and node.macroname in names


def is_env(node, *names):
    return isinstance(node, LatexEnvironmentNode) and node.environmentname in names


def ignored(node):
    return isinstance(node, LatexCommentNode) or (
        isinstance(node, LatexCharsNode) and not node.chars.strip()
    )


def arguments(node):
    return node.nodeargd.argnlist


def raw(group):
    return group.latex_verbatim()[1:-1].strip()


def color(name):
    if name not in COLORS:
        raise ExportError(f"Unsupported color {name!r}; use a named TNO color")
    return COLORS[name]


def unsupported(node):
    snippet = node.latex_verbatim().splitlines()[0][:80]
    return ExportError(f"Unsupported LaTeX in PowerPoint export: {snippet}")


def read_source(path, root, parents=()):
    path = path.resolve()
    if path in parents:
        raise ExportError(f"Circular LaTeX input: {path}")
    try:
        nodes, _, _ = LatexWalker(path.read_text(encoding="utf-8-sig"), latex_context=CONTEXT,
                                  tolerant_parsing=False).get_latex_nodes()
    except (OSError, ValueError) as exc:
        raise ExportError(f"{path}: {exc}") from exc
    expand_inputs(nodes, root, (*parents, path))
    return nodes


def expand_inputs(nodes, root, parents):
    expanded = []
    for node in nodes:
        if is_macro(node, "input", "include"):
            target = Path(raw(arguments(node)[0]))
            if not target.suffix:
                target = target.with_suffix(".tex")
            path = root / target
            if not path.is_file():
                path = parents[-1].parent / target
            expanded.extend(read_source(path, root, parents))
        else:
            if isinstance(node, (LatexEnvironmentNode, LatexGroupNode)):
                expand_inputs(node.nodelist, root, parents)
            expanded.append(node)
    nodes[:] = expanded


def load_deck(path):
    nodes = read_source(path, path.parent)
    documents = [node for node in nodes if is_env(node, "document")]
    if len(documents) != 1:
        raise ExportError(f"{path}: expected one document environment")
    document = documents[0]
    metadata = {node.macroname: arguments(node)
                for node in nodes[:nodes.index(document)] if is_macro(node, *METADATA)}
    return metadata, document.nodelist


def run(text, **style):
    return {"text": text, **style}


def inline(nodes, **style):
    result = []
    for node in nodes:
        if isinstance(node, LatexCharsNode):
            result.append(run(re.sub(r"\s+", " ", node.chars), **style))
        elif isinstance(node, LatexCommentNode):
            continue
        elif isinstance(node, LatexSpecialsNode) and node.specials_chars in {"~", "--", "---", "``", "''", "!", "?"}:
            value = {"~": "\u00a0", "--": "\u2013", "---": "\u2014",
                     "``": "\u201c", "''": "\u201d"}.get(node.specials_chars, node.specials_chars)
            result.append(run(value, **style))
        elif isinstance(node, LatexGroupNode):
            result.extend(inline(node.nodelist, **style))
        elif is_macro(node, "textbf", "textit", "emph", "textcolor", "placeholder", "tnoth", "underline"):
            prop = {
                "textbf": {"bold": True}, "textit": {"italic": True}, "emph": {"italic": True},
                "placeholder": {"bold": True, "color": COLORS["TNOorange"]},
                "tnoth": {"bold": True, "color": COLORS["TNOwhite"]}, "underline": {"underline": True},
            }
            args = arguments(node)
            fmt = style | ({"color": color(raw(args[0]))} if node.macroname == "textcolor"
                           else prop[node.macroname])
            if node.macroname == "placeholder":
                result.append(run("[TODO: ", **fmt))
            result.extend(inline(args[-1].nodelist, **fmt))
            if node.macroname == "placeholder":
                result.append(run("]", **fmt))
        elif is_macro(node, "today"):
            now = date.today()
            result.append(run(f"{calendar.month_name[now.month]} {now.day}, {now.year}", **style))
        elif is_macro(node, "\\", "newline", "linebreak"):
            result.append(run("\v", **style))
        elif is_macro(node, "textbar", "textendash", "textemdash", "LaTeX", "TeX", "%", "&", "_", "#",
                      "$", "{", "}", " ", "ldots", "dots"):
            value = {"textbar": "|", "textendash": "\u2013", "textemdash": "\u2014", "ldots": "\u2026",
                     "dots": "\u2026"}.get(node.macroname, node.macroname)
            result.append(run(value, **style))
        else:
            raise unsupported(node)
    return result


def trim(runs):
    runs = [r.copy() for r in runs if r["text"]]
    while runs and not runs[0]["text"].lstrip(" "):
        runs.pop(0)
    while runs and not runs[-1]["text"].rstrip(" "):
        runs.pop()
    if runs:
        runs[0]["text"] = runs[0]["text"].lstrip(" ")
        runs[-1]["text"] = runs[-1]["text"].rstrip(" ")
    return runs


def group_runs(group):
    return trim(inline(group.nodelist)) if group is not None else []


def dimension(value, width, height=90):
    match = re.fullmatch(r"([+-]?(?:\d+(?:\.\d*)?|\.\d+)?)\s*(mm|cm|in|pt|\\textwidth|\\linewidth|\\textheight)",
                         value.strip())
    if not match or (not match[1] and not match[2].startswith("\\")):
        raise ExportError(f"Unsupported TeX dimension: {value!r}")
    scale = {"mm": 1, "cm": 10, "in": 25.4, "pt": 25.4 / 72.27,
             r"\textwidth": width, r"\linewidth": width, r"\textheight": height}[match[2]]
    return float(match[1] or "1") * scale


def table_rows(nodes):
    rows = []
    cells, cell = [], []
    fill = None

    def finish_row():
        nonlocal cells, cell, fill
        cells.append(trim(inline(cell)))
        if any(cells):
            rows.append((fill, cells))
        cells, cell, fill = [], [], None

    for node in nodes:
        if is_macro(node, "tnohead", "rowcolor"):
            if cells or any(not ignored(n) for n in cell):
                raise unsupported(node)
            fill = COLORS["TNOblue"] if node.macroname == "tnohead" else color(raw(arguments(node)[0]))
        elif is_macro(node, "bottomrule", "toprule", "midrule", "hline"):
            continue
        elif isinstance(node, LatexSpecialsNode) and node.specials_chars == "&":
            cells.append(trim(inline(cell)))
            cell = []
        elif is_macro(node, "\\", "tabularnewline"):
            finish_row()
        else:
            cell.append(node)
    finish_row()
    if not rows or any(len(cells) != len(rows[0][1]) for _, cells in rows):
        raise ExportError("A table must have rows with the same number of cells")
    return rows
