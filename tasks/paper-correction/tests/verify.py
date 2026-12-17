"""The verifier of Word4Word Bench.

Checks the output of one task against the facts that the task expects, and writes the reward.
Usage: python3 -I verify.py TESTS APP LOGS, where TESTS holds expected.json and the starting
files in start/, APP is the agent's working folder with the outputs, and LOGS gets reward.json
(1 when every check passes, else 0) and checks.json (every check with its measured values). It
reads nothing that the agent can change other than the outputs that the task names.

Each task of `word4word-bench build` is a question about a real document, whose answer goes
into a JSON file, or a change of a real document of one of the kinds below. The checks read no
layout: Word printed the answers and the right end states when the task was built, and the
checks compare the output with those stored answers. For a changed document, foffice, the
program of the environment variable FOFFICE or /opt/foffice/bin/foffice, only checks the
package against the schemas.

The checks hold for an output of any tool: they read what the document holds and shows, not how
a tool writes its XML. A tool may write a page break in another place of the XML, or write the
whole package again, as long as the text and the asked facts are right.
"""

import hashlib
import json
import os
import re
import subprocess
import sys
import zipfile
import xml.etree.ElementTree as ET

FOFFICE = os.environ.get("FOFFICE", "/opt/foffice/bin/foffice")
# The kind of a task of `word4word-bench build` that changes a real document and keeps its pages.
KEPT_PAGES = "kept-pages"
# The kind of a task of `word4word-bench build` that makes Word print a table, or a heading with the
# paragraph after it, on one page with the options that keep paragraphs together.
KEPT_TOGETHER = "kept-together"
# The kind of a task of `word4word-bench build` that makes Word print a real document on one page fewer
# by the space before or after the paragraphs of one of its styles.
FEWER_PAGES = "fewer-pages"
# The kind of a task of `word4word-bench build` that adds a comment to a paragraph of a real document.
COMMENTED = "commented"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
RELS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
# The namespace of the attributes that name a relationship of their part, such as r:id and r:embed.
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
CONTENT_TYPES = "{http://schemas.openxmlformats.org/package/2006/content-types}"
# The parts that a save writes anew whatever it changes: the package's properties, such as the
# time of the save and the name of the program.
SAVED_PROPERTIES = frozenset({"docProps/core.xml", "docProps/app.xml"})
# The elements that show nothing and that a save may add or drop: the marks of the spelling
# check and of the page breaks of the last layout.
UNSEEN = frozenset({"{http://schemas.openxmlformats.org/wordprocessingml/2006/main}proofErr",
                    "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
                    "lastRenderedPageBreak"})
OFF = ("0", "false", "off")


class Failed(Exception):
    """A check that cannot go on, such as an output that does not open."""


class Checks:
    """The checks of one output, each with its name, whether it passed and what it measured."""

    def __init__(self):
        self.items = []

    def add(self, name, passed, detail=""):
        self.items.append({"name": name, "passed": bool(passed), "detail": str(detail)})
        return passed

    def passed(self):
        return bool(self.items) and all(item["passed"] for item in self.items)

# The most bytes of an output file that the checks read.
MAX_OUTPUT = 256 * 1024 * 1024


def output_file(app, name):
    """Whether the output `name` of the agent's folder `app` is a regular file of at most
    MAX_OUTPUT bytes in that folder: no link, and no folder on its way that leads out of it."""
    path = os.path.join(app, name)
    root = os.path.realpath(app)
    inside = os.path.commonpath([os.path.realpath(path), root]) == root
    return (inside and not os.path.islink(path) and os.path.isfile(path)
            and os.path.getsize(path) <= MAX_OUTPUT)


def foffice(*args):
    """The JSON reply of foffice with `args`, or Failed with its error output."""
    done = subprocess.run(
        [FOFFICE, *args, "--format", "json"], capture_output=True, text=True, timeout=240
    )
    if done.returncode != 0:
        raise Failed(f"foffice {args[0]} failed: {done.stderr.strip()[-600:]}")
    return json.loads(done.stdout)


def part(docx, name):
    with zipfile.ZipFile(docx) as package:
        return package.read(name)


def text_of(element):
    return "".join(node.text or "" for node in element.iter(W + "t"))

# The elements whose runs are not the text of the paragraph that holds them: the content of a
# drawing, a picture of VML or an alternate content, such as the text of a text box.
NOT_TEXT = {W + "drawing", W + "pict", W + "object",
            "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"}

# The references to a footnote or an endnote, whose text after them in their run is their own
# mark when their on/off attribute w:customMarkFollows is on.
NOTE_REFERENCES = {W + "footnoteReference", W + "endnoteReference"}


def custom_mark(reference):
    """Whether the footnote or endnote reference `reference` has a mark of its own."""
    value = reference.get(W + "customMarkFollows")
    return value is not None and value not in OFF


def paragraph_text(paragraph):
    """The text of the paragraph `paragraph`: its text, tabs as \\t and line breaks as \\n, and
    no page or column break, which is flow and not text, and no mark of a footnote or an endnote
    reference of its own, which is the reference's mark and not text."""
    skipped = set()
    for element in paragraph.iter():
        if element.tag in NOT_TEXT:
            skipped.update(run for run in element.iter(W + "r"))
    parts = []
    for run in paragraph.iter(W + "r"):
        if run in skipped:
            continue
        marked = False
        for node in run:
            if node.tag in NOTE_REFERENCES:
                marked = custom_mark(node)
            elif node.tag == W + "t" and marked:
                continue
            elif node.tag == W + "t":
                parts.append(node.text or "")
            elif node.tag == W + "tab":
                parts.append("\t")
            elif node.tag == W + "cr" or (
                node.tag == W + "br" and node.get(W + "type", "textWrapping") == "textWrapping"
            ):
                parts.append("\n")
    return "".join(parts)


def texts(docx):
    """The texts of the paragraphs of the body of `docx` that have text, in order, from its XML:
    the body's own paragraphs, not those of a table's cells."""
    body = ET.fromstring(part(docx, "word/document.xml")).find(W + "body")
    found = (paragraph_text(child) for child in body if child.tag == W + "p")
    return [text for text in found if text != ""]


def common(checks, expected, app):
    """The checks of every task that changes a document; gives the output DOCX file. The task's
    own checks compare the output with the right end states that Word printed when the task was
    built, so they read no layout."""
    docx = os.path.join(app, expected["docx"])
    if not checks.add(
        "the DOCX file exists as a file of the working folder, of at most 256 MB",
        output_file(app, expected["docx"]), expected["docx"],
    ):
        raise Failed("no DOCX file")
    report = foffice("check", docx)
    checks.add(
        "the package check finds no error", report["error_count"] == 0,
        "; ".join(f["message"] for f in report["findings"] if f.get("severity") == "error")[:600],
    )
    return docx


def sections(body):
    """The sections of the body `body` in order, each as its section properties (None when the
    body has none) and the body's children that it holds: a paragraph whose properties hold
    section properties ends its section, and the body's own section properties end the last."""
    found = []
    children = []
    for child in body:
        if child.tag == W + "sectPr":
            found.append((child, children))
            children = []
            continue
        children.append(child)
        properties = child.find(f"{W}pPr/{W}sectPr") if child.tag == W + "p" else None
        if properties is not None:
            found.append((properties, children))
            children = []
    if children:
        found.append((None, children))
    return found


def twips(element, name):
    """The number of the attribute `name` of `element`, or None."""
    try:
        return int(element.get(W + name)) if element is not None else None
    except (TypeError, ValueError):
        return None


def page_setup(properties):
    """The page of the section properties `properties`: its size as [width, height] and its
    margins as [top, right, bottom, left], in twips, and whether its orientation is landscape;
    None without properties."""
    if properties is None:
        return None
    size = properties.find(W + "pgSz")
    margins = properties.find(W + "pgMar")
    return {
        "size": [twips(size, "w"), twips(size, "h")],
        "landscape": size is not None and size.get(W + "orient") == "landscape",
        "margins": [twips(margins, side) for side in ("top", "right", "bottom", "left")],
    }


def comments_part(docx):
    """The comments part of `docx` that the main document's relationships name, or None."""
    relationships = ET.fromstring(part(docx, "word/_rels/document.xml.rels"))
    for relationship in relationships.iter(RELS + "Relationship"):
        if relationship.get("Type", "").endswith("/comments"):
            name = os.path.normpath(os.path.join("word", relationship.get("Target", "")))
            return ET.fromstring(part(docx, name.replace(os.sep, "/").lstrip("/")))
    return None


def all_paragraphs(docx):
    """The style ID and the text of all paragraphs of the body of `docx`, in order, from its XML:
    the body's own paragraphs, those of a content control such as a contents list, and those of
    the cells of its tables, also of a table in a cell, and not those of a drawing or a text box.
    The style ID is None for a paragraph without one."""
    found = []

    def walk(element):
        for child in element:
            if child.tag == W + "p":
                style = child.find(f"{W}pPr/{W}pStyle")
                found.append((None if style is None else style.get(W + "val"), paragraph_text(child)))
            elif child.tag in (W + "tbl", W + "tr", W + "tc", W + "sdt", W + "sdtContent"):
                walk(child)

    walk(ET.fromstring(part(docx, "word/document.xml")).find(W + "body"))
    return found

# The style IDs of the lines of a contents list.
CONTENTS_STYLE = re.compile(r"TOC[1-9]")

# A line of a contents list: the text of its entry, a tab and the page number.
CONTENTS_LINE = re.compile(r"(.*)\t(\d+)", re.S)


def contents_numbers(paragraphs):
    """The page number of each line of the contents list of `paragraphs`, each (style ID, text):
    of each paragraph of a style TOC1 to TOC9 whose text ends with a tab and a number."""
    lines = (
        CONTENTS_LINE.fullmatch(text)
        for style, text in paragraphs
        if style and CONTENTS_STYLE.fullmatch(style)
    )
    return [int(line.group(2)) for line in lines if line]


def without_contents_numbers(paragraphs):
    """The texts of `paragraphs`, each (style ID, text), with # in place of the page number of
    each line of a contents list."""
    return [
        CONTENTS_LINE.sub(r"\1\t#", text) if style and CONTENTS_STYLE.fullmatch(style) else text
        for style, text in paragraphs
    ]


def with_change(root, old, new):
    """`root` with the text `old`, which one paragraph holds once, changed to `new`: when `new`
    starts with `old`, the rest of `new` goes into the text element that holds the end of `old`,
    and otherwise `old` must lie in one text element, which gets `new` in its place. None when no
    paragraph holds `old` once in that way."""
    owner = {}
    for paragraph in root.iter(W + "p"):
        for text in paragraph.iter(W + "t"):
            owner[text] = paragraph
    paragraphs = {}
    for text, paragraph in owner.items():
        paragraphs.setdefault(id(paragraph), []).append(text)
    found = []
    for texts in paragraphs.values():
        joined = "".join(text.text or "" for text in texts)
        if joined.count(old) > 1:
            return None
        if old in joined:
            found.append((texts, joined.index(old)))
    if len(found) != 1:
        return None
    texts, at = found[0]
    end = at + len(old)
    offset = 0
    for text in texts:
        value = text.text or ""
        if new.startswith(old) and offset < end <= offset + len(value):
            text.text = value[: end - offset] + new[len(old):] + value[end - offset:]
            return root
        if not new.startswith(old) and offset <= at and end <= offset + len(value):
            text.text = value[: at - offset] + new + value[end - offset:]
            return root
        offset += len(value)
    return None


def main_value(docx, change, contents):
    """The main part of `docx` as a value to compare (`xml_value`), with the text `change[0]`
    changed to `change[1]` when it is given (`with_change`), and with each number of the
    paragraphs of the styles TOC1 to TOC9 as # when `contents`. None when the change has no
    place."""
    old, new = change
    with zipfile.ZipFile(docx) as package:
        name = "word/document.xml"
        root = normalized(ET.fromstring(package.read(name)), targets_of(package, name))
        if old:
            root = with_change(root, old, new)
            if root is None:
                return None
        if contents:
            for paragraph in root.iter(W + "p"):
                style = paragraph.find(f"{W}pPr/{W}pStyle")
                if style is not None and CONTENTS_STYLE.fullmatch(style.get(W + "val", "")):
                    for text in paragraph.iter(W + "t"):
                        text.text = re.sub(r"\d+", "#", text.text or "")
        return xml_value(package, name, root)


def kept_pages(checks, expected, tests, docx):
    """The checks of a change of a real document whose pages stay as Word prints them, which is
    the task's `correction` [old, new] of a text, or the page numbers `contents` of the lines of
    its contents list, from Word's pages: the text of every paragraph is the start's but for the
    change, every section keeps its page, every part but the main part is the start's, and the
    main part is the start's with the change. That is the one right end state, and Word printed
    it with the start's pages when the task was built, so the checks read no pages."""
    start = os.path.join(tests, "start", expected["start"])
    old, new = expected.get("correction", ["", ""])
    contents = expected.get("contents")
    at_start, now = all_paragraphs(start), all_paragraphs(docx)
    if contents is None:
        at_start, now = [text for _, text in at_start], [text for _, text in now]
    else:
        numbers = contents_numbers(now)
        wrong = [
            (line, number, word)
            for line, (number, word) in enumerate(zip(numbers, contents), 1)
            if number != word
        ]
        checks.add(
            "each page number of the contents list is the page on which Word prints its heading",
            len(numbers) == len(contents) and not wrong,
            f"{len(numbers)} numbers for {len(contents)} lines; (line, number, Word's page): "
            f"{wrong[:5]}",
        )
        at_start, now = without_contents_numbers(at_start), without_contents_numbers(now)
    wanted = [text.replace(old, new) for text in at_start] if old else at_start
    kept_parts(checks, start, docx, changed={"word/document.xml"})
    wanted_main = main_value(start, (old, new), contents is not None)
    checks.add(
        "the main part is the start's"
        + (" with the change" if old else "")
        + (", but for the numbers of the contents list" if contents is not None else ""),
        wanted_main is not None
        and wanted_main == main_value(docx, ("", ""), contents is not None),
        "the change has no place in the start's main part" if wanted_main is None else "",
    )
    changed = [(a, b) for a, b in zip(wanted, now) if a != b]
    checks.add(
        "the text of every paragraph, also in the tables, is the start's"
        + (" with the correction" if old else "")
        + (", but for the page numbers of the contents list" if contents is not None else ""),
        wanted == now,
        f"{len(wanted)} paragraphs at the start, {len(now)} now; first change: "
        f"{changed[0] if changed else None}",
    )
    same_sections(checks, start, docx)


def same_sections(checks, start, docx):
    """Checks that every section of `docx` keeps the page size, orientation and margins of the
    start file `start`'s section."""
    setups = [
        [page_setup(properties) for properties, _ in sections(
            ET.fromstring(part(path, "word/document.xml")).find(W + "body")
        )]
        for path in (start, docx)
    ]
    checks.add(
        "every section keeps the start's page size, orientation and margins",
        setups[0] == setups[1],
        f"{len(setups[0])} sections at the start, {len(setups[1])} now",
    )


def same_texts(checks, start, docx):
    """Checks that the text of every paragraph of `docx`, also in the tables, is the start
    file `start`'s."""
    at_start = [text for _, text in all_paragraphs(start)]
    now = [text for _, text in all_paragraphs(docx)]
    changed = [(a, b) for a, b in zip(at_start, now) if a != b]
    checks.add(
        "the text of every paragraph, also in the tables, is the start's",
        at_start == now,
        f"{len(at_start)} paragraphs at the start, {len(now)} now; first change: "
        f"{changed[0] if changed else None}",
    )

# The paragraph options that keep a paragraph with the next, keep its lines together or start it
# on a new page, and the row option that keeps a row of a table on one page.
KEEP_OPTIONS = frozenset({W + "keepNext", W + "keepLines", W + "pageBreakBefore", W + "cantSplit"})

# The options that a task of a heading lets the agent turn on in the heading's paragraph.
HEADING_OPTIONS = frozenset({W + "keepNext", W + "keepLines", W + "pageBreakBefore"})

# The option that a task of a table lets the agent turn on in the paragraphs of its rows.
TABLE_OPTIONS = frozenset({W + "keepNext"})

# The elements whose text is text of the document, kept as it is; other elements' text is white
# space between elements.
TEXT_ELEMENTS = frozenset({W + "t", W + "delText", W + "instrText", W + "delInstrText"})

def shape(element, dropped=frozenset()):
    """The element `element` as a value to compare: its tag, its attributes but the revision IDs
    (w:rsid...), its text, and its children but those of `dropped` and each w:pPr or w:trPr that
    has nothing left."""
    children = []
    for child in element:
        if child.tag in dropped:
            continue
        value = shape(child, dropped)
        if child.tag in (W + "pPr", W + "trPr") and not value[1] and not value[3]:
            continue
        children.append(value)
    attributes = tuple(sorted(
        (name, value) for name, value in element.attrib.items()
        if not name.startswith(W + "rsid")
    ))
    text = element.text if element.tag in TEXT_ELEMENTS else (element.text or "").strip()
    return element.tag, attributes, text or "", tuple(children)


def part_shape(docx, name, dropped=frozenset()):
    """The `shape` of the part `name` of `docx` as `xml_value` reads it, or None when the package
    has no such part."""
    with zipfile.ZipFile(docx) as package:
        if name not in package.namelist():
            return None
        return xml_value(package, name, dropped=dropped)


def relationship_target(source, relationship):
    """The part that the relationship `relationship` of the part `source` names, by its name in
    the package, or its target when it is external."""
    target = relationship.get("Target", "")
    if relationship.get("TargetMode") == "External":
        return target
    if target.startswith("/"):
        return target.lstrip("/")
    return os.path.normpath(os.path.join(os.path.dirname(source), target)).replace(os.sep, "/")


def source_of(rels):
    """The part whose relationships the part `rels` holds, such as word/document.xml for
    word/_rels/document.xml.rels; "" for the package's own."""
    folder = os.path.dirname(os.path.dirname(rels))
    base = os.path.basename(rels)[: -len(".rels")]
    return f"{folder}/{base}" if folder else base


def targets_of(package, name):
    """The relationships of the part `name` of the open package `package`: each ID with its type
    and target."""
    folder, base = os.path.split(name)
    rels = f"{folder}/_rels/{base}.rels" if folder else f"_rels/{base}.rels"
    if rels not in package.namelist():
        return {}
    root = ET.fromstring(package.read(rels))
    return {
        relationship.get("Id"):
            f"{relationship.get('Type')} {relationship_target(name, relationship)}"
        for relationship in root.iter(RELS + "Relationship")
    }

# The attribute that keeps the white space at the ends of a text element.
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def plain_run(element):
    """The text of the run `element` when it holds only its properties and text, else None. A
    text element with white space at an end and without xml:space="preserve", whose white space
    Word drops, makes the run not plain, so that it compares as it is written."""
    if element.tag != W + "r":
        return None
    texts = []
    for child in element:
        if child.tag == W + "t":
            text = child.text or ""
            if text != text.strip() and child.get(XML_SPACE) != "preserve":
                return None
            texts.append(text)
        elif child.tag != W + "rPr":
            return None
    return "".join(texts)


def merged_runs(root):
    """`root` with the runs of text written as one run each, an empty one dropped, and a run of
    text joined to the run of text before it when both have the same properties: a run split in
    two with the same formatting shows the same text in the same way."""
    for parent in list(root.iter()):
        before = None
        for child in list(parent):
            text = plain_run(child)
            if text is None:
                before = None
                continue
            properties = child.find(W + "rPr")
            value = None if properties is None else shape(properties)
            if not text:
                parent.remove(child)
                continue
            if before is not None and before[1] == value:
                before[2].text += text
                parent.remove(child)
                continue
            for old in child.findall(W + "t"):
                child.remove(old)
            joined = ET.SubElement(child, W + "t")
            joined.text = text
            before = (child, value, joined)
    return root


def normalized(root, targets):
    """`root` as the checks compare it: each attribute that names a relationship by its ID
    names the relationship's type and target, so that IDs given anew compare the same; the
    elements of UNSEEN are dropped; and runs of text are merged (`merged_runs`)."""
    for parent in list(root.iter()):
        for child in list(parent):
            if child.tag in UNSEEN:
                parent.remove(child)
        for name, value in list(parent.attrib.items()):
            if name.startswith(R) and value in targets:
                parent.set(name, targets[value])
    return merged_runs(root)


def xml_value(package, name, root=None, dropped=frozenset()):
    """The XML part `name` of the open package `package`, or its tree `root`, as a value to
    compare: its `shape` once `normalized`."""
    if root is None:
        root = ET.fromstring(package.read(name))
    return shape(normalized(root, targets_of(package, name)), dropped)


def package_value(package, name, new=frozenset()):
    """The part `name` of the open package `package` as a value to compare, with no mention of the
    new parts `new`: the content types as sets, a relationships part as its relationships by
    type and target whatever their IDs, another XML part as `xml_value` gives it, and any other
    part, such as a picture, by its SHA-256."""
    data = package.read(name)
    if name == "[Content_Types].xml":
        root = ET.fromstring(data)
        return (
            sorted((item.get("Extension", "").lower(), item.get("ContentType"))
                   for item in root.iter(CONTENT_TYPES + "Default")),
            sorted((item.get("PartName", "").lstrip("/"), item.get("ContentType"))
                   for item in root.iter(CONTENT_TYPES + "Override")
                   if item.get("PartName", "").lstrip("/") not in new),
        )
    if name.endswith(".rels"):
        source = source_of(name)
        return sorted(
            (item.get("Type"), relationship_target(source, item), item.get("TargetMode"))
            for item in ET.fromstring(data).iter(RELS + "Relationship")
            if relationship_target(source, item) not in new
        )
    if name.endswith(".xml"):
        return xml_value(package, name, ET.fromstring(data))
    return hashlib.sha256(data).hexdigest()


def kept_parts(checks, start, docx, changed=frozenset(), added=None):
    """Checks that the package `docx` has the parts of the start file `start`, and new parts only
    where the regular expression `added` matches their names, and that each part but those of
    `changed`, the new ones and SAVED_PROPERTIES is the start's (`package_value`)."""
    with zipfile.ZipFile(start) as before, zipfile.ZipFile(docx) as after:
        old = {name for name in before.namelist() if not name.endswith("/")}
        now = {name for name in after.namelist() if not name.endswith("/")}
        new = {name for name in now - old if added is not None and added.fullmatch(name)}
        checks.add(
            "the package has the start's parts" + (" and the new parts of the task" if added
                                                    else ""),
            old <= now and now - old == new,
            f"parts gone: {sorted(old - now)[:5]}; other new parts: {sorted(now - old - new)[:5]}",
        )
        differ = [
            name for name in sorted(old & now)
            if name not in changed and name not in SAVED_PROPERTIES
            and package_value(before, name, new) != package_value(after, name, new)
        ]
    checks.add(
        "every other part of the package is the start's", not differ,
        f"parts that differ: {differ[:6]}",
    )


def kept_together(checks, expected, tests, docx):
    """The checks of a task that makes Word print an item of a real document on one page with the
    options that keep paragraphs together and nothing else: the text of every paragraph is the
    start's, every section keeps its page, every part but the main part is the start's, and the
    main part differs from the start's only in options that are turned on in the item. A heading
    (`together` heading) may get the options of HEADING_OPTIONS in its paragraph, and the options
    that it has must be one of the sets `accepted`. A table (`together` table) may get "Keep with
    next" in the paragraphs of its cells, in all of a row's paragraphs or in none, and the
    numbers of the rows that have it must be one of the lists `accepted`. Word printed every such
    choice when the task was built, and the accepted ones print the item on one page and every
    page before the item's as the start does, so the checks read no pages."""
    start = os.path.join(tests, "start", expected["start"])
    same_texts(checks, start, docx)
    same_sections(checks, start, docx)
    kept_parts(checks, start, docx, changed={"word/document.xml"})
    heading = expected["together"] == "heading"
    options = HEADING_OPTIONS if heading else TABLE_OPTIONS
    checks.add(
        "the main part differs from the start's only in "
        + ("the options of paragraphs that keep them together" if heading
           else "the option \"Keep with next\" of paragraphs"),
        part_shape(start, "word/document.xml", options)
        == part_shape(docx, "word/document.xml", options),
    )
    before, after = keep_options(start, expected["item"]), keep_options(docx, expected["item"])
    wrong = [
        number for number, (old, now) in enumerate(zip(before, after), 1)
        if old[0] != now[0] or not (now[1] >= old[1] if old[2] else now[1] == old[1])
    ]
    checks.add(
        "the options are only turned on, and only in the paragraphs of the " + expected["together"],
        len(before) == len(after) and not wrong,
        f"{len(before)} paragraphs and rows at the start, {len(after)} now; "
        f"the first that differ, counting paragraphs and rows in order: {wrong[:5]}",
    )
    if heading:
        chosen = heading_options(docx, expected["item"])
    else:
        chosen, mixed = kept_rows(docx, expected["item"])
        checks.add(
            "each row of the table has \"Keep with next\" in all the paragraphs of its cells or "
            "in none",
            not mixed, f"rows with it in some of their paragraphs: {mixed[:10]}",
        )
    checks.add(
        f"Word prints {expected['what']} on one page with these options, and every page before "
        "it as it prints it at the start",
        chosen in expected["accepted"],
        f"{chosen}; the choices with which Word does: {expected['accepted']}",
    )


def heading_options(docx, item):
    """The names of the options of HEADING_OPTIONS that the heading's paragraph `item` of
    `docx` turns on, sorted: {"element": "w:p", "index": its number among the body's own
    paragraphs, from 1}."""
    body = ET.fromstring(part(docx, "word/document.xml")).find(W + "body")
    paragraphs = body.findall(W + "p")
    if not 0 < item["index"] <= len(paragraphs):
        return None
    return sorted(
        option[len(W):] for option in turned_on(paragraphs[item["index"] - 1]) & HEADING_OPTIONS
    )


def kept_rows(docx, item):
    """The numbers of the rows, from 1, of the table `item` of `docx` whose cells' paragraphs all
    turn on "Keep with next", and the numbers of the rows in which only some of them do:
    {"element": "w:tbl", "index": its number among the body's own tables, from 1}."""
    body = ET.fromstring(part(docx, "word/document.xml")).find(W + "body")
    tables = body.findall(W + "tbl")
    if not 0 < item["index"] <= len(tables):
        return None, []
    kept, mixed = [], []
    for number, row in enumerate(tables[item["index"] - 1].findall(W + "tr"), 1):
        flags = [W + "keepNext" in turned_on(paragraph)
                 for paragraph in row.findall(f"{W}tc/{W}p")]
        if flags and all(flags):
            kept.append(number)
        elif any(flags):
            mixed.append(number)
    return kept, mixed


def turned_on(element):
    """The options of KEEP_OPTIONS that the paragraph or row `element` turns on in its own
    properties."""
    properties = element.find(W + ("pPr" if element.tag == W + "p" else "trPr"))
    if properties is None:
        return frozenset()
    return frozenset(
        child.tag for child in properties
        if child.tag in KEEP_OPTIONS and child.get(W + "val", "true") not in ("0", "false", "off")
    )


def keep_options(docx, item):
    """Each paragraph and row of the body of `docx` in order, with its tag, the options that it
    turns on (`turned_on`) and whether it is in the body's table or paragraph `item`, which the
    task lets change: {"element": "w:tbl" or "w:p", "index": its number among the body's own
    tables or paragraphs, from 1}."""
    body = ET.fromstring(part(docx, "word/document.xml")).find(W + "body")
    tops = body.findall(W + item["element"].split(":")[1])
    kinds = (W + "p", W + "tr")
    inside = set()
    if 0 < item["index"] <= len(tops):
        inside = {id(element) for element in tops[item["index"] - 1].iter() if element.tag in kinds}
    return [
        (element.tag, turned_on(element), id(element) in inside)
        for element in body.iter() if element.tag in kinds
    ]


def without_space(docx, style, attribute):
    """The styles part of `docx` as a value to compare without the attribute `attribute` of the
    w:spacing of the paragraph style whose ID is `style`, and that attribute's value, or None
    when the style or the attribute is missing."""
    root = ET.fromstring(part(docx, "word/styles.xml"))
    value = None
    for found in root.findall(W + "style"):
        if found.get(W + "type") != "paragraph" or found.get(W + "styleId") != style:
            continue
        spacing = found.find(f"{W}pPr/{W}spacing")
        if spacing is not None and W + attribute in spacing.attrib:
            value = spacing.attrib.pop(W + attribute)
    return shape(root), value


def fewer_pages(checks, expected, tests, docx):
    """The checks of a task that makes Word print a real document on one page fewer by lowering
    the space `attribute`, before or after, of the paragraphs of the style `style` to a whole
    number of points, and nothing else: the text of every paragraph is the start's, every part
    but the styles is the start's, the styles differ from the start's only in that space, which
    is a whole number of points below the start's, and its value is one of `accepted`, in
    twentieths of a point. Word printed the document with each whole number of points below the
    start's when the task was built, and the accepted ones print it on one page fewer, so the
    checks read no pages."""
    start = os.path.join(tests, "start", expected["start"])
    same_texts(checks, start, docx)
    kept_parts(checks, start, docx, changed={"word/styles.xml"})
    style, attribute, name = expected["style"], expected["attribute"], expected["name"]
    old, old_value = without_space(start, style, attribute)
    new, value = without_space(docx, style, attribute)
    checks.add(
        f"the styles differ from the start's only in the space {attribute} the paragraphs of the "
        f"style \"{name}\"",
        old == new,
    )
    whole = value is not None and re.fullmatch(r"[0-9]+", value) and int(value) % 20 == 0
    checks.add(
        f"the space {attribute} the paragraphs of the style \"{name}\" is a whole number of "
        f"points below the start's {int(old_value) // 20}",
        whole and int(value) < int(old_value),
        f"{value} twentieths of a point",
    )
    checks.add(
        "Word prints the document on one page fewer with this space",
        whole and int(value) in expected["accepted"],
        f"{value} twentieths of a point; the values with which Word does: {expected['accepted']}",
    )

# The parts of the comments and of their people, and their relationships, which a comment adds.
COMMENT_PARTS = re.compile(r"word/(_rels/)?(comments[A-Za-z]*|people)\.xml(\.rels)?")


def without_comment_marks(root, ids):
    """`root` without the range starts, the range ends and the runs of the references of the
    comments `ids`."""
    marks = (W + "commentRangeStart", W + "commentRangeEnd")
    for parent in list(root.iter()):
        for child in list(parent):
            if child.tag in marks and child.get(W + "id") in ids:
                parent.remove(child)
            elif child.tag == W + "r" and any(
                reference.get(W + "id") in ids for reference in child.iter(W + "commentReference")
            ):
                parent.remove(child)
    return root


def holders(body, tag, ids):
    """The text of each paragraph of `body` that holds a mark `tag` of one of the comments `ids`,
    the innermost paragraph when paragraphs nest."""
    owner = {}
    for paragraph in body.iter(W + "p"):
        for mark in paragraph.iter(W + tag):
            owner[mark] = paragraph
    return [paragraph_text(paragraph) for mark, paragraph in owner.items()
            if mark.get(W + "id") in ids]


def commented(checks, expected, tests, docx):
    """The checks of a task that adds one comment by `author` with the text `comment` to the
    paragraph of a real document whose text is `paragraph`: the text of every paragraph is the
    start's, every section keeps its page, the package has the start's parts with the start's
    content but for the main part and the parts of the comments, the comments part holds the
    start's comments and one more, of that author and text, the main part is the start's but for
    the marks of the new comment, and the comment's reference, and its range when it has one,
    are in that paragraph."""
    start = os.path.join(tests, "start", expected["start"])
    same_texts(checks, start, docx)
    same_sections(checks, start, docx)
    with zipfile.ZipFile(start) as package:
        old_parts = {name for name in package.namelist() if COMMENT_PARTS.fullmatch(name)}
    kept_parts(checks, start, docx, changed={"word/document.xml"} | old_parts,
               added=COMMENT_PARTS)
    at_start = comments_part(start)
    old = [] if at_start is None else list(at_start.iter(W + "comment"))
    old_ids = {comment.get(W + "id") for comment in old}
    comments = comments_part(docx)
    if not checks.add("the file has a comments part", comments is not None):
        return
    found = list(comments.iter(W + "comment"))
    checks.add(
        f"the file has {len(old) + 1} comments", len(found) == len(old) + 1,
        f"{len(found)} comments",
    )
    checks.add(
        "the start's comments are kept",
        [shape(comment) for comment in old]
        == [shape(comment) for comment in found if comment.get(W + "id") in old_ids],
    )
    new_ids = {comment.get(W + "id") for comment in found} - old_ids
    wanted = [
        comment.get(W + "id") for comment in found
        if comment.get(W + "id") in new_ids
        and comment.get(W + "author") == expected["author"]
        and text_of(comment).strip() == expected["comment"]
    ]
    checks.add(
        f"a new comment by {expected['author']} says \"{expected['comment']}\"",
        bool(wanted),
        [(comment.get(W + "author"), text_of(comment).strip()[:60]) for comment in found][:4],
    )
    with zipfile.ZipFile(docx) as package:
        root = ET.fromstring(package.read("word/document.xml"))
        body = root.find(W + "body")
        target = expected["paragraph"]
        references = holders(body, "commentReference", wanted)
        starts = holders(body, "commentRangeStart", wanted)
        ends = holders(body, "commentRangeEnd", wanted)
        checks.add(
            f"the comment's reference, and its range when it has one, are in the paragraph that "
            f"starts \"{target[:40]}\"",
            references == [target] and (starts, ends) in (([], []), ([target], [target])),
            f"reference in {[text[:30] for text in references]}, range from "
            f"{[text[:30] for text in starts]} to {[text[:30] for text in ends]}",
        )
        now = xml_value(package, "word/document.xml", without_comment_marks(root, new_ids))
    checks.add(
        "the main part is the start's but for the marks of the new comment",
        part_shape(start, "word/document.xml") == now,
    )


def answer_object(pairs):
    """A JSON object of an answer file from its key and value `pairs`; a key that the object
    holds twice is an error, so that an answer file has one answer."""
    keys = [key for key, _ in pairs]
    if len(set(keys)) != len(keys):
        raise ValueError(f"a key appears twice: {keys}")
    return dict(pairs)


def whole_numbers(value):
    """Whether the answer `value` is a whole number of JSON or a list of them: no string, no
    fraction and no true or false."""
    if isinstance(value, list):
        return all(type(item) is int for item in value)
    return type(value) is int


def question(checks, expected, app):
    """The checks of a question on a real document (`word4word-bench build`): the answer file is a
    JSON object with the one key of the question, whose value is the whole number or the list of
    whole numbers that Word's pages give."""
    path = os.path.join(app, expected["answer_file"])
    if not checks.add(
        "the answer file exists as a file of the working folder, of at most 256 MB",
        output_file(app, expected["answer_file"]), expected["answer_file"],
    ):
        return
    try:
        with open(path, encoding="utf-8") as file:
            given = json.load(file, object_pairs_hook=answer_object)
    except (OSError, ValueError) as error:
        checks.add("the answer file is JSON with each key once", False, error)
        return
    key = expected["key"]
    keys = list(given) if isinstance(given, dict) else None
    checks.add(
        f"the answer file is a JSON object with the one key \"{key}\"", keys == [key],
        keys if keys is not None else type(given).__name__,
    )
    value = given.get(key) if isinstance(given, dict) else None
    checks.add(
        f"the answer of \"{key}\" is the one that Word's pages give",
        whole_numbers(value) and value == expected["answer"],
        f"{value!r}; Word's pages: {expected['answer']!r}",
    )


def edited(checks, expected, tests, app):
    """The checks of a task that changes a document: those of every such task, then its kind's."""
    docx = common(checks, expected, app)
    kind = expected.get("kind")
    if kind == KEPT_PAGES:
        kept_pages(checks, expected, tests, docx)
    elif kind == KEPT_TOGETHER:
        kept_together(checks, expected, tests, docx)
    elif kind == FEWER_PAGES:
        fewer_pages(checks, expected, tests, docx)
    elif kind == COMMENTED:
        commented(checks, expected, tests, docx)
    else:
        checks.add("the task's kind is known", False, kind)


def main():
    tests, app, logs = sys.argv[1:4]
    with open(os.path.join(tests, "expected.json"), encoding="utf-8") as file:
        expected = json.load(file)
    checks = Checks()
    try:
        if expected.get("kind") == "question":
            question(checks, expected, app)
        else:
            edited(checks, expected, tests, app)
    except (Failed, KeyError, ValueError, ET.ParseError, zipfile.BadZipFile, OSError,
            subprocess.SubprocessError) as error:
        checks.add("the outputs can be checked", False, f"{type(error).__name__}: {error}")
    passed = sum(item["passed"] for item in checks.items)
    os.makedirs(logs, exist_ok=True)
    with open(os.path.join(logs, "checks.json"), "w", encoding="utf-8") as file:
        json.dump(checks.items, file, indent=1)
    with open(os.path.join(logs, "reward.json"), "w", encoding="utf-8") as file:
        json.dump(
            {"reward": 1 if checks.passed() else 0, "checks_passed": passed,
             "checks_total": len(checks.items)},
            file,
        )


if __name__ == "__main__":
    main()
