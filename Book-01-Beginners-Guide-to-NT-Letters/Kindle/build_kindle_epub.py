#!/usr/bin/env python3
"""Build the Book 1 Kindle edition (EPUB 3) from the Proofread Word file.

The Word file stays the single source of the text. Run this again after any
text change so the Kindle edition matches it:

    python3 build_kindle_epub.py "../Letters of Truth — Book 1 (Proofread).docx" \
        "Letters of Truth — Book 1 (Kindle).epub"

Needs Python 3.8+ and nothing else.
"""
import re
import sys
import uuid
import zipfile
from datetime import datetime, timezone
from html import escape
from xml.etree import ElementTree as ET

TITLE = "Letters of Truth: A Beginner’s Guide to the New Testament Letters"
AUTHOR = "Joaquin Cameselle"
PUBLISHER = "Virtual Tree Academy"
LANG = "en-US"
BOOK_ID = "urn:uuid:" + str(uuid.uuid5(uuid.NAMESPACE_URL, "letters-of-truth/book-01/kindle"))
WEBSITE = "faithbridge.app"

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

CSS = """\
/* Relative units only, no colors and no embedded fonts, so the reader's own
   font, size and theme (including dark mode) always apply. */
body { font-family: serif; margin: 0; padding: 0; }
p { margin: 0 0 0.8em 0; text-indent: 0; }
h1, h2, h3 { font-family: sans-serif; font-weight: bold; text-align: left;
  line-height: 1.2; break-after: avoid; page-break-after: avoid; }
h1 { font-size: 1.6em; margin: 1em 0 0.6em 0; }
h2 { font-size: 1.4em; margin: 1em 0 0.5em 0; }
h3 { font-size: 1.15em; margin: 1.4em 0 0.4em 0; }
ul { margin: 0 0 0.8em 0; padding: 0 0 0 6%; }
li { margin: 0 0 0.5em 0; }
blockquote { margin: 0 5% 0.9em 5%; }
blockquote p { margin: 0; }
.titlepage { text-align: center; }
.titlepage h1 { font-size: 2em; text-align: center; margin: 3em 0 0.5em 0; }
.titlepage p { text-align: center; }
.titlepage .author { margin-top: 3em; }
.part h1, .part p { text-align: center; }
.part h1 { margin-top: 3em; }
.dateline { text-align: left; }

/* Contents */
.contents ul { list-style-type: none; padding: 0; margin: 0; }
.contents ul ul { margin-left: 6%; }
.contents li { margin: 0.45em 0; text-align: left; }

/* Timeline: the name stands out by size and position, not by color */
.timeline { margin: 0 0 1.2em 0; break-inside: avoid; page-break-inside: avoid; }
.timeline h2 { font-size: 1.3em; margin: 0 0 0.2em 0; }
.timeline p { margin: 0 0 0.15em 0; margin-left: 6%; text-align: left; }

/* Which Letter for Your Struggle? */
.struggle { margin: 0 0 1em 0; break-inside: avoid; page-break-inside: avoid; }
.struggle p { margin: 0; text-align: left; }
.struggle .read { margin-left: 6%; }
"""


# ---------- read the Word file ----------

def on(rpr, name):
    el = rpr.find(W + name) if rpr is not None else None
    return el is not None and el.get(W + "val", "1") not in ("0", "false", "none")


def inline(p):
    """Return a paragraph's runs as XHTML, keeping bold and italic."""
    runs = []
    for r in p.iter(W + "r"):
        text = "".join(t.text or "" for t in r.findall(W + "t"))
        if not text:
            continue
        rpr = r.find(W + "rPr")
        fmt = (on(rpr, "b"), on(rpr, "i"))
        if runs and runs[-1][0] == fmt:
            runs[-1][1] += text
        else:
            runs.append([fmt, text])
    out = ""
    for (bold, italic), text in runs:
        s = escape(text, quote=False)
        if italic:
            s = f"<em>{s}</em>"
        if bold:
            s = f"<strong>{s}</strong>"
        out += s
    return out


def read_docx(path):
    """Yield (kind, xhtml, plain text) for each block that has text."""
    with zipfile.ZipFile(path) as z:
        body = ET.fromstring(z.read("word/document.xml")).find(W + "body")
    for el in body:
        if el.tag == W + "tbl":
            rows = [["".join(t.text or "" for t in c.iter(W + "t")).strip()
                     for c in row.findall(W + "tc")] for row in el.findall(W + "tr")]
            yield "table", rows, ""
        elif el.tag == W + "p":
            text = "".join(t.text or "" for t in el.iter(W + "t")).strip()
            if not text:
                continue
            ppr = el.find(W + "pPr")
            style = ppr.find(W + "pStyle") if ppr is not None else None
            kind = style.get(W + "val") if style is not None else "p"
            if kind == "p" and ppr is not None:
                ind = ppr.find(W + "ind")
                if ppr.find(W + "numPr") is not None:
                    kind = "li"
                elif ind is not None and int(ind.get(W + "right", "0")) > 0:
                    kind = "quote"
            yield kind, inline(el), text


# ---------- turn it into sections ----------

def slug(text):
    return re.sub(r"[^a-z0-9]+", "-", text.lower()).strip("-")


class Section:
    def __init__(self, title, level, css=""):
        self.title, self.level, self.css = title, level, css
        self.file = slug(title.split("—")[0]) + ".xhtml"
        self.html = []


def link_letters(cell, letters):
    names = []
    for name in (n.strip() for n in cell.split(",")):
        pair = re.fullmatch(r"(\d)–(\d) (.+)", name)      # "1–2 Thessalonians"
        names += [f"{pair[1]} {pair[3]}", f"{pair[2]} {pair[3]}"] if pair else [name]
    return ", ".join(f'<a href="{letters[n]}">{escape(n)}</a>' for n in names)


def build_sections(blocks):
    letters = {text: slug(text) + ".xhtml"
               for kind, _, text in blocks if kind == "Heading2" and text != "Copyright"}
    sections, cur = [], None
    in_list = in_entry = False

    def close():
        nonlocal in_list, in_entry
        if in_list:
            cur.html.append("</ul>")
        if in_entry:
            cur.html.append("</div>")
        in_list = in_entry = False

    for kind, html, text in blocks:
        if kind in ("Title", "TOC1", "TOC2"):
            continue                       # repeated title; contents is generated below
        if kind in ("Heading1", "Heading2"):
            if cur:
                close()
            level = int(kind[-1])
            css = ("titlepage" if not sections else
                   "part" if text.startswith("Part ") else "")
            cur = Section(text, level, css)
            sections.append(cur)
            cur.html.append(f"<h{level}>{html}</h{level}>")
            continue
        if in_list and kind != "li":
            close()
        if in_entry and not kind.startswith("Timeline"):
            close()

        if kind == "Heading3":
            cur.html.append(f"<h3>{html}</h3>")
        elif kind == "TimelineLetter":
            close()
            cur.html.append(f'<div class="timeline">\n<h2>{html}</h2>')
            in_entry = True
        elif kind == "li":
            if not in_list:
                cur.html.append("<ul>")
                in_list = True
            cur.html.append(f"<li>{html}</li>")
        elif kind == "quote":
            cur.html.append(f"<blockquote><p>{html}</p></blockquote>")
        elif kind == "table":
            head, *rows = html
            cur.html.append(f"<p>{escape(head[0])}</p>")
            for problem, names in rows:
                cur.html.append(
                    f'<div class="struggle">\n<p><strong>{escape(problem, quote=False)}</strong></p>\n'
                    f'<p class="read">{escape(head[1])}: {link_letters(names, letters)}</p>\n</div>')
        else:
            html = html.replace(WEBSITE, f'<a href="https://{WEBSITE}">{WEBSITE}</a>')
            css = ""
            if cur.css == "titlepage" and text == AUTHOR:
                css = ' class="author"'
            elif text.startswith("Written ") and cur.level == 2:
                css = ' class="dateline"'
            cur.html.append(f"<p{css}>{html}</p>")
    close()
    return sections


def toc_tree(sections):
    """Everything after the contents page: [section, [letters under it]]."""
    start = next(i for i, s in enumerate(sections) if s.title == "Table of Contents") + 1
    tree = []
    for s in sections[start:]:
        if s.level == 1:
            tree.append([s, []])
        else:
            tree[-1][1].append(s)
    return tree


# ---------- write the EPUB ----------

def page(title, body, css=""):
    cls = f' class="{css}"' if css else ""
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops" lang="{LANG}" xml:lang="{LANG}">
<head>
<title>{escape(title)}</title>
<link rel="stylesheet" type="text/css" href="style.css"/>
</head>
<body{cls}>
{body}
</body>
</html>
"""


def nested_list(tree, tag):
    out = [f"<{tag}>"]
    for s, children in tree:
        item = f'<li><a href="{s.file}">{escape(s.title)}</a>'
        if children:
            item += f"\n<{tag}>\n" + "\n".join(
                f'<li><a href="{c.file}">{escape(c.title)}</a></li>' for c in children) + f"\n</{tag}>\n"
        out.append(item + "</li>")
    return "\n".join(out + [f"</{tag}>"])


def ncx(tree):
    n = 0

    def point(s, children=()):
        nonlocal n
        n += 1
        head = (f'<navPoint id="n{n}" playOrder="{n}"><navLabel><text>{escape(s.title)}</text>'
                f'</navLabel><content src="{s.file}"/>')
        return head + "".join("\n" + point(c) for c in children) + "</navPoint>"

    points = "\n".join(point(s, c) for s, c in tree)
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<ncx xmlns="http://www.daisy.org/z3986/2005/ncx/" version="2005-1" xml:lang="{LANG}">
<head>
<meta name="dtb:uid" content="{BOOK_ID}"/>
<meta name="dtb:depth" content="2"/>
<meta name="dtb:totalPageCount" content="0"/>
<meta name="dtb:maxPageNumber" content="0"/>
</head>
<docTitle><text>{escape(TITLE)}</text></docTitle>
<navMap>
{points}
</navMap>
</ncx>
"""


def main(src, dst):
    sections = build_sections(list(read_docx(src)))
    tree = toc_tree(sections)
    toc = next(s for s in sections if s.title == "Table of Contents")
    toc.css = "contents"
    toc.html.append(nested_list(tree, "ul"))
    first = tree[0][0]

    nav = page("Navigation", f"""<nav epub:type="toc" id="toc">
<h1>Table of Contents</h1>
{nested_list(tree, "ol")}
</nav>
<nav epub:type="landmarks" hidden="hidden">
<ol>
<li><a epub:type="titlepage" href="{sections[0].file}">Title Page</a></li>
<li><a epub:type="toc" href="{toc.file}">Table of Contents</a></li>
<li><a epub:type="bodymatter" href="{first.file}">Start of Book</a></li>
</ol>
</nav>""")

    manifest = "\n".join(f'<item id="s{i}" href="{s.file}" media-type="application/xhtml+xml"/>'
                         for i, s in enumerate(sections))
    spine = "\n".join(f'<itemref idref="s{i}"/>' for i in range(len(sections)))
    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    opf = f"""<?xml version="1.0" encoding="UTF-8"?>
<package xmlns="http://www.idpf.org/2007/opf" version="3.0" unique-identifier="book-id" xml:lang="{LANG}">
<metadata xmlns:dc="http://purl.org/dc/elements/1.1/">
<dc:identifier id="book-id">{BOOK_ID}</dc:identifier>
<dc:title>{escape(TITLE)}</dc:title>
<dc:creator>{AUTHOR}</dc:creator>
<dc:publisher>{PUBLISHER}</dc:publisher>
<dc:language>{LANG}</dc:language>
<meta property="dcterms:modified">{now}</meta>
</metadata>
<manifest>
<item id="nav" href="nav.xhtml" media-type="application/xhtml+xml" properties="nav"/>
<item id="ncx" href="toc.ncx" media-type="application/x-dtbncx+xml"/>
<item id="css" href="style.css" media-type="text/css"/>
{manifest}
</manifest>
<spine toc="ncx">
{spine}
</spine>
<guide>
<reference type="toc" title="Table of Contents" href="{toc.file}"/>
<reference type="text" title="Start of Book" href="{first.file}"/>
</guide>
</package>
"""
    container = """<?xml version="1.0" encoding="UTF-8"?>
<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">
<rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles>
</container>
"""
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("mimetype", "application/epub+zip", zipfile.ZIP_STORED)   # must be first
        z.writestr("META-INF/container.xml", container)
        z.writestr("OEBPS/content.opf", opf)
        z.writestr("OEBPS/nav.xhtml", nav)
        z.writestr("OEBPS/toc.ncx", ncx(tree))
        z.writestr("OEBPS/style.css", CSS)
        for s in sections:
            z.writestr(f"OEBPS/{s.file}", page(s.title, "\n".join(s.html), s.css))
    print(f"{dst}: {len(sections)} sections, "
          f"{sum(1 + len(c) for _, c in tree)} contents entries")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(*sys.argv[1:])
