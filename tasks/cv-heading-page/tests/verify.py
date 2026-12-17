"""The verifier of Word4Word Bench.

Checks the output files of one task against the facts that the task expects, and writes the
reward. Usage: python3 -I verify.py TESTS APP LOGS, where TESTS holds expected.json and the
starting files in start/, APP is the agent's working folder with the outputs, and LOGS gets
reward.json (1 when every check passes, else 0) and checks.json (every check with its measured
values). It reads nothing that the agent can change other than the outputs that the task names.
The layout facts come from foffice, the program of the environment variable FOFFICE or
/opt/foffice/bin/foffice, with the open fonts only.

With the environment variable PDF_PAGES set to a folder, the layout facts come from the pages of
another program's PDF of each DOCX file instead, such as Word's, which the folder holds by the
file's SHA-256: PDF_PAGES/<sha256>/pages.json, with the number of pages and the text of each
page in the order in which the PDF draws it, and PDF_PAGES/<sha256>/page-<n>.png, the page
images at 96 dpi. The blocks of a file, with their kind, text and style, still come from foffice,
and their pages from the text of the PDF's pages. When the folder lacks the pages of a file that
the checks read, the verifier copies the file to PDF_PAGES/wanted/<sha256>.docx, writes no
reward and ends with the exit code 3, so that its caller can make the pages and run it again.
When the other program refused the file, such as Word that does not open it, the folder holds
PDF_PAGES/<sha256>/refused.json with its reason, and the output fails.

The tasks on real documents of `word4word-bench build`, the questions and the kinds of REAL_EDITS,
read no layout, neither foffice's nor a PDF's: Word printed their answers and their right end
states when the tasks were built, and the checks compare the output with those stored answers.
For them foffice only checks the package against the schemas.

The checks hold for an output of any tool: they read what the document holds and shows, not how
a tool writes its XML. A tool may write a page break in another place of the XML, or write
the whole package again, as long as the text, the layout and the asked facts are right.
"""

import hashlib
import io
import json
import os
import re
import subprocess
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET

from PIL import Image, ImageChops

FOFFICE = os.environ.get("FOFFICE", "/opt/foffice/bin/foffice")
PDF_PAGES = os.environ.get("PDF_PAGES")
# The exit code when PDF_PAGES lacks the pages of a file that the checks read.
WANTED = 3
# The check that fails when the program of PDF_PAGES refused the output file.
REFUSED_CHECK = "the program of the PDF's pages opens the file"
# The markers that `read` writes into a block's text for a note's reference and for a picture,
# an object or a drawing, whose text, if any, is not the block's text on the page.
MARKERS = ("{FOOTNOTE}", "{ENDNOTE}", "{PICTURE}", "{OBJECT}", "{DRAWING}")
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
# The kinds of the tasks of `word4word-bench build` that change a real document: they read no layout
# and compare the output with the right end states that Word printed when the task was built.
REAL_EDITS = (KEPT_PAGES, KEPT_TOGETHER, FEWER_PAGES, COMMENTED)
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
WPS = "{http://schemas.microsoft.com/office/word/2010/wordprocessingShape}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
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
# A box on a page may lie this many pixels at 96 dpi from where the task puts it: room for the
# smoothed edges of the drawing.
TOLERANCE_PX = 3
# How far each channel of a pixel may lie from a named color and still count as that color.
COLOR_TOLERANCE = 8

# The fewest pixels of a run of one fill that counts as a row of a table at 96 dpi; a row of
# one line of text is about 20.
MIN_ROW_PX = 6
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


# The start of the address of a block of a header or a footer in `foffice read`, such as h1/p1.
# The checks read the headers and the footers from the XML, and the search of the blocks in the
# text of a PDF's pages follows the body, so the blocks of a layout are those of the body.
FURNITURE = re.compile(r"[hf]\d+/")


def layout(path):
    """The pages and blocks of the body of the DOCX file `path`, as `read` gives them, or with
    PDF_PAGES the blocks of `read` with the pages of the PDF (`with_pdf_pages`)."""
    read = foffice("read", path, "--no-system-fonts")
    read["blocks"] = [block for block in read["blocks"] if not FURNITURE.match(block["address"])]
    return with_pdf_pages(read, path) if PDF_PAGES else read


def sha256_of(path):
    with open(path, "rb") as file:
        return hashlib.sha256(file.read()).hexdigest()


def pdf_folder(path):
    """The folder of PDF_PAGES that holds the pages of the DOCX file `path`, or None."""
    folder = os.path.join(PDF_PAGES, sha256_of(path))
    return folder if os.path.isfile(os.path.join(folder, "pages.json")) else None


def refusal(path):
    """Why the program of PDF_PAGES refused the DOCX file `path`, or None."""
    found = os.path.join(PDF_PAGES, sha256_of(path), "refused.json")
    if not os.path.isfile(found):
        return None
    with open(found, encoding="utf-8") as file:
        return str(json.load(file).get("reason", ""))


def pages_of(path):
    """The folder of the PDF's pages of `path` and its pages.json, or Failed."""
    folder = pdf_folder(path)
    if folder is None:
        raise Failed(f"PDF_PAGES has no pages of {os.path.basename(path)}")
    with open(os.path.join(folder, "pages.json"), encoding="utf-8") as file:
        return folder, json.load(file)


def prints_line_numbers(path):
    """Whether a section of the DOCX file `path` prints line numbers."""
    root = ET.fromstring(part(path, "word/document.xml"))
    return any(line_numbers_of(section) is not None for section in root.iter(W + "sectPr"))


def found_in(joined, text, cursor, numbered):
    """The first and last index of `text` in `joined` from `cursor`, with digits passed over
    between its characters when `numbered`, or (-1, -1) when it is not there or empty."""
    if not text:
        return -1, -1
    if not numbered:
        at = joined.find(text, cursor)
        return (at, at + len(text) - 1) if at >= 0 else (-1, -1)
    found = re.compile(r"\d*".join(map(re.escape, text))).search(joined, cursor)
    return (found.start(), found.end() - 1) if found else (-1, -1)


def found_across(joined, page_of, text, cursor, numbered):
    """As `found_in`, and else the first index of the longest start of `text` that the pages
    show in one piece from `cursor` and the last index of the rest of `text`, which starts on
    the next page and may itself run on: the text of the page furniture, such as a footer and
    the next page's header, stands between the parts of a block that runs on to the next page."""
    at, end = found_in(joined, text, cursor, numbered)
    if at >= 0:
        return at, end
    for length in range(len(text) - 1, 0, -1):
        at, end = found_in(joined, text[:length], cursor, numbered)
        if at < 0:
            continue
        rest, rest_end = found_across(joined, page_of, text[length:], end + 1, numbered)
        if rest >= 0 and page_of[rest] == page_of[end] + 1:
            return at, rest_end
        return -1, -1
    return -1, -1


def with_pdf_pages(read, path):
    """`read` with the pages of each block and the page count of the PDF's pages of `path`.

    The text of the pages and of each block loses its white space, and the block's text its
    MARKERS, and the blocks are found in
    the text one after another, each after the end of the one before; a block that runs on to
    the next page may have the text of the page furniture, such as a header, between its parts
    (`found_across`). A block's pages are those of its first and its last character. Text between blocks, such as the numbers of a list, is
    passed over. A table's pages are those of the paragraphs of its cells. No page of `read`
    stays: a block whose text the pages do not show, or that has no text, gets no pages, and
    the address of one with text goes into `missing`. A block that the pages show gets in
    `before` the text between it and the block before it, without white space. In a document
    that prints line numbers, the numbers stand between the lines of a block in the text of
    the pages, so the search of a block passes over digits between its characters."""
    _, pages = pages_of(path)
    numbered = prints_line_numbers(path)
    joined = []
    page_of = []
    for number, text in enumerate(pages["texts"], 1):
        letters = "".join(text.split())
        joined.append(letters)
        page_of.extend([number] * len(letters))
    joined = "".join(joined)
    cursor = 0
    missing = []
    for block in read["blocks"]:
        block["pages"] = None
        if block["kind"] == "table":
            continue
        text = block.get("text", "")
        for marker in MARKERS:
            text = text.replace(marker, "")
        text = "".join(text.split())
        at, end = found_across(joined, page_of, text, cursor, numbered)
        if at < 0:
            if text:
                missing.append(block["address"])
            continue
        block["pages"] = {"first": page_of[at], "last": page_of[end]}
        block["before"] = joined[cursor:at]
        cursor = end + 1
    for table in (block for block in read["blocks"] if block["kind"] == "table"):
        inside = [
            block["pages"] for block in read["blocks"]
            if block["kind"] != "table" and block["pages"]
            and block["address"].startswith(table["address"] + "/")
        ]
        table["pages"] = {
            "first": min(span["first"] for span in inside),
            "last": max(span["last"] for span in inside),
        } if inside else None
    read["page_count"] = pages["page_count"]
    read["missing"] = missing
    return read


def page_images(path, folder):
    """The page images of `path` at 96 dpi, by page number from 1, from foffice or with
    PDF_PAGES from the PDF's pages."""
    if PDF_PAGES:
        found, pages = pages_of(path)
        return {
            number: os.path.join(found, f"page-{number}.png")
            for number in range(1, pages["page_count"] + 1)
        }
    reply = foffice(
        "convert", path, "--to", "png", "--dpi", "96", "--outdir", folder, "--overwrite",
        "--no-system-fonts", "--markup", "no-markup",
    )
    return {item["page"]: item["path"] for item in reply["files"]}


def color_box(path, color):
    """The box (left, top, right, bottom; right and bottom past the last pixel) of the pixels of
    the color `color`, six hexadecimal digits, in the image `path`, or None."""
    return color_mask(Image.open(path).convert("RGB"), color).getbbox()


def near(value, wanted):
    return value is not None and abs(value - wanted) <= TOLERANCE_PX


def part(docx, name):
    with zipfile.ZipFile(docx) as package:
        return package.read(name)


def text_of(element):
    return "".join(node.text or "" for node in element.iter(W + "t"))


def on(element):
    """Whether the on/off property `element` is on."""
    return element is not None and element.get(W + "val", "true") not in OFF


def top_blocks(read):
    """The blocks of the body itself, not of a table's cells, each with its pages."""
    return [block for block in read["blocks"] if "/" not in block["address"]]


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


def with_added(expected, start_texts):
    """The texts that the body of the output has: those of the start, `start_texts`, with each
    `[old, new]` of the task's `replaced` in place of the paragraph whose text is `old`, and each
    `[after, text]` of its `added` after the paragraph whose text is `after`."""
    found = list(start_texts)
    for old, new in expected.get("replaced", []):
        found[found.index(old)] = new
    for after, text in expected.get("added", []):
        found.insert(found.index(after) + 1, text)
    return found


def without_page_numbers(expected, found):
    """The texts `found` with # in place of the number at the end of each paragraph that starts
    with one of the task's `page_numbers`, the lines of a contents list typed by hand, whose page
    numbers the agent may change."""
    starts = tuple(expected.get("page_numbers", []))
    if not starts:
        return found
    return [re.sub(r"\d+\s*$", "#", text) if text.startswith(starts) else text for text in found]


def pdf_pages(data):
    return len(re.findall(rb"/Type\s*/Page(?![A-Za-z])", data))


def common(checks, expected, tests, app):
    """The checks of every task; gives the output DOCX file and its layout. A task of a real
    document asks for no PDF file, and one of the kinds REAL_EDITS reads no layout, so its layout
    is None: Word printed its right end states when the task was built, and its own checks
    compare the output with them."""
    docx = os.path.join(app, expected["docx"])
    pdf = os.path.join(app, expected["pdf"]) if "pdf" in expected else None
    start = os.path.join(tests, "start", expected["start"])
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
    if expected.get("kind") in REAL_EDITS:
        return docx, None
    if PDF_PAGES:
        reason = refusal(docx)
        if reason is not None:
            checks.add(REFUSED_CHECK, False, reason[:600])
            raise Failed("the program of the PDF's pages refused the file")
    out = layout(docx)
    if PDF_PAGES:
        checks.add(
            "the pages of the PDF show the text of every block", not out["missing"],
            out["missing"][:5],
        )
    if pdf is not None and checks.add(
        "the PDF file exists as a file of the working folder, of at most 256 MB",
        output_file(app, expected["pdf"]), expected["pdf"],
    ):
        with open(pdf, "rb") as file:
            data = file.read()
        checks.add("the PDF file is a PDF", data.startswith(b"%PDF"))
        checks.add(
            "the PDF file has the pages of the DOCX file",
            pdf_pages(data) == out["page_count"],
            f"{pdf_pages(data)} pages, the DOCX file {out['page_count']}",
        )
    start_texts = without_page_numbers(expected, with_added(expected, texts(start)))
    out_texts = without_page_numbers(expected, texts(docx))
    changed = [(a, b) for a, b in zip(start_texts, out_texts) if a != b]
    checks.add(
        "the text of the body's paragraphs is the start's"
        + (", with the new ones" if expected.get("added") else "")
        + (", with the correction" if expected.get("replaced") else "")
        + (", but for the page numbers of the contents list" if expected.get("page_numbers") else ""),
        start_texts == out_texts,
        f"{len(start_texts)} paragraphs at the start, {len(out_texts)} now; first change: "
        f"{changed[0] if changed else None}",
    )
    return docx, out


# How far under the header row the borders between the table's columns are read, in pixels
# at 96 dots per inch: a few rows.
BELOW_HEADER_PX = 60


def full_width_table(checks, expected, docx, out, folder):
    body = ET.fromstring(part(docx, "word/document.xml")).find(W + "body")
    children = list(body)
    tables = [index for index, child in enumerate(children) if child.tag == W + "tbl"]
    if not checks.add("the body has one table", len(tables) == 1, f"{len(tables)} tables"):
        return
    index = tables[0]
    before = children[index - 1] if index > 0 else None
    checks.add(
        "the table follows the named paragraph",
        before is not None and before.tag == W + "p" and text_of(before) == expected["after"],
        text_of(before)[-60:] if before is not None else None,
    )
    table = children[index]
    rows = table.findall(W + "tr")
    cells = [[text_of(cell) for cell in row.findall(W + "tc")] for row in rows]
    checks.add(
        "the table holds the rows of the CSV file",
        cells == expected["rows"],
        f"{len(cells)} rows of {sorted({len(row) for row in cells})} cells",
    )
    if not rows:
        return
    header = rows[0]
    checks.add("the first row repeats on each page", on(header.find(f"{W}trPr/{W}tblHeader")))
    root, styles = all_styles(docx)
    first = table_sources(table, styles, True)
    fills = [
        cell_property(cell, first, "shd") for cell in header.findall(W + "tc")
    ]
    fills = [(fill.get(W + "fill") or "").upper() if fill is not None else None for fill in fills]
    checks.add("the first row's fill", all(fill == expected["fill"] for fill in fills), fills)
    looks = [
        (run_property(run, paragraph, first, (root, styles), "b"),
         run_property(run, paragraph, first, (root, styles), "color"))
        for paragraph in header.iter(W + "p") for run in paragraph.iter(W + "r") if text_of(run)
    ]
    bold = all(on(b) for b, _ in looks)
    white = all(color is not None and color.get(W + "val", "").upper() == "FFFFFF" for _, color in looks)
    checks.add("the first row's text is bold and white", bool(looks) and bold and white)
    numbers = []
    others = table_sources(table, styles, False)
    for row, wanted in zip(rows[1:], expected["rows"][1:]):
        for cell, value in zip(row.findall(W + "tc"), wanted):
            if re.fullmatch(r"-?[0-9]+(\.[0-9]+)?%?", value):
                for paragraph in cell.findall(W + "p"):
                    jc = paragraph_property(paragraph, others, (root, styles), "jc")
                    numbers.append(jc is not None and jc.get(W + "val") in ("right", "end"))
    checks.add("numbers align right", bool(numbers) and all(numbers), f"{sum(numbers)} of {len(numbers)}")
    checks.add("every cell has a single black border of 0.5 pt", borders(table), "")
    blocks = [block for block in top_blocks(out) if block["kind"] == "table"]
    pages = blocks[0].get("pages") if blocks else None
    if not checks.add("the table is laid out on pages", pages is not None, pages):
        return
    images = page_images(docx, folder)
    width = expected["page_px"][0]
    margin = expected["margin_px"]
    for page, image in sorted(images.items()):
        box = color_box(image, expected["fill"])
        if page == pages["first"] and box is not None:
            # The borders between the columns, read in the rows under the header row, whose
            # fill can hide them; the table's line of ink holds the header row.
            table_line = next(
                (line for line in ink_lines(image) if line[0] <= box[1] and line[1] >= box[3]),
                None,
            )
            below = (box[0], box[3], box[2], min(table_line[1], box[3] + BELOW_HEADER_PX)) if table_line else box
            inner = [x for x in column_lines(image, below, "FFFFFF") if box[0] + 3 < x < box[2] - 3]
            edges = [box[0], *inner, box[2]]
            widths = [right - left for left, right in zip(edges, edges[1:])]
            checks.add(
                f"page {page}: the table's columns have equal widths",
                len(widths) == len(expected["rows"][0]) and max(widths) - min(widths) <= TOLERANCE_PX,
                f"the widths in pixels {widths}",
            )
        if pages["first"] <= page <= pages["last"]:
            top_ok = page == pages["first"] or (box is not None and near(box[1], margin))
            checks.add(
                f"page {page}: the header row spans the text area at the top of the table",
                box is not None and near(box[0], margin) and near(box[2], width - margin) and top_ok,
                box,
            )
        else:
            checks.add(f"page {page}: no header row", box is None, box)


def all_styles(docx):
    """The root of the styles part of `docx` and its styles by their IDs; None and no styles
    when it has no styles part."""
    try:
        root = ET.fromstring(part(docx, "word/styles.xml"))
    except KeyError:
        return None, {}
    return root, {element.get(W + "styleId"): element for element in root.iter(W + "style")}


def style_chain(styles, style_id):
    """The style `style_id` of `styles` and the styles that it is based on, nearest first."""
    chain, seen = [], set()
    while style_id and style_id not in seen and style_id in styles:
        seen.add(style_id)
        chain.append(styles[style_id])
        based = styles[style_id].find(W + "basedOn")
        style_id = based.get(W + "val") if based is not None else None
    return chain


def first_row_on(look):
    """Whether the table look `look` (`w:tblLook`) turns on the formatting of the first row; a
    table without a look takes it."""
    if look is None:
        return True
    flag = look.get(W + "firstRow")
    if flag is not None:
        return flag not in OFF
    try:
        return bool(int(look.get(W + "val", "0"), 16) & 0x0020)
    except ValueError:
        return False


def table_sources(table, styles, first_row):
    """The parts of the table style of `table` that format a cell of its first row
    (`first_row`) or of another row, strongest first: the first row's conditional formatting
    when the table's look turns it on, then the whole table's, each of the style and then of
    the styles that it is based on."""
    style = table.find(f"{W}tblPr/{W}tblStyle")
    chain = style_chain(styles, style.get(W + "val") if style is not None else None)
    found = []
    if first_row and first_row_on(table.find(f"{W}tblPr/{W}tblLook")):
        found += [
            conditional for element in chain for conditional in element.findall(W + "tblStylePr")
            if conditional.get(W + "type") == "firstRow"
        ]
    return found + chain


def cell_property(cell, sources, name):
    """The cell property `name` of the table cell `cell`: its own, else that of the table
    style's `sources` (`table_sources`); None when none gives it."""
    for properties in [cell.find(W + "tcPr")] + [source.find(W + "tcPr") for source in sources]:
        found = properties.find(W + name) if properties is not None else None
        if found is not None:
            return found
    return None


def paragraph_style_id(paragraph, styles):
    """The ID of the style of `paragraph`, or of the default paragraph style without one."""
    style = paragraph.find(f"{W}pPr/{W}pStyle")
    if style is not None:
        return style.get(W + "val")
    return next(
        (key for key, element in styles.items()
         if element.get(W + "type") == "paragraph" and element.get(W + "default") in ("1", "true", "on")),
        None,
    )


def paragraph_property(paragraph, sources, styled, name):
    """The paragraph property `name` of `paragraph` in a table cell: its own, else its style's
    or that style's bases', else the table style's `sources`, else the document's default; None
    when none gives it. `styled` is the root of the styles part and the styles by their IDs."""
    root, styles = styled
    places = [paragraph.find(W + "pPr")]
    places += [style.find(W + "pPr") for style in style_chain(styles, paragraph_style_id(paragraph, styles))]
    places += [source.find(W + "pPr") for source in sources]
    places.append(root.find(f"{W}docDefaults/{W}pPrDefault/{W}pPr") if root is not None else None)
    for properties in places:
        found = properties.find(W + name) if properties is not None else None
        if found is not None:
            return found
    return None


def run_property(run, paragraph, sources, styled, name):
    """The run property `name` of the run `run` of `paragraph` in a table cell: its own, else
    its character style's, its paragraph style's, the table style's `sources`, or the
    document's default; None when none gives it. `styled` is the root of the styles part and
    the styles by their IDs."""
    root, styles = styled
    character = run.find(f"{W}rPr/{W}rStyle")
    places = [run.find(W + "rPr")]
    places += [
        style.find(W + "rPr")
        for style in style_chain(styles, character.get(W + "val") if character is not None else None)
    ]
    places += [style.find(W + "rPr") for style in style_chain(styles, paragraph_style_id(paragraph, styles))]
    places += [source.find(W + "rPr") for source in sources]
    places.append(root.find(f"{W}docDefaults/{W}rPrDefault/{W}rPr") if root is not None else None)
    for properties in places:
        found = properties.find(W + name) if properties is not None else None
        if found is not None:
            return found
    return None


def column_lines(path, box, color):
    """The middle of each line that crosses the box `box` of the color `color`, six hexadecimal
    digits, from its top to its bottom in the page image `path`, from left to right, such as the
    borders between the cells of a filled row: the pixel columns in which at least 3/4 of the
    rows between the box's top and bottom, 2 pixels in from each, are darker than the color by
    16 levels of gray or more, with adjacent columns as one line."""
    image = Image.open(path).convert("L")
    red, green, blue = (int(color[index:index + 2], 16) for index in (0, 2, 4))
    fill = (red * 299 + green * 587 + blue * 114) / 1000
    left, top, right, bottom = box
    rows = range(top + 2, bottom - 2)
    if not rows:
        return []
    dark = [
        x for x in range(left, right)
        if sum(image.getpixel((x, y)) <= fill - 16 for y in rows) >= 0.75 * len(rows)
    ]
    lines = []
    for x in dark:
        if lines and x == lines[-1][-1] + 1:
            lines[-1].append(x)
        else:
            lines.append([x])
    return [(line[0] + line[-1]) / 2 for line in lines]


def border_ok(element):
    if element is None:
        return False
    color = (element.get(W + "color") or "auto").upper()
    return (
        element.get(W + "val") == "single"
        and element.get(W + "sz") == "4"
        and color in ("000000", "AUTO")
    )


def visible(element):
    return element is not None and element.get(W + "val") not in ("nil", "none")


def edge_ok(*sides):
    """Whether an edge of a cell shows a single black border of 0.5 pt, given the border of each
    cell on it (one for an outer edge, two for an edge that two cells share): one of them is that
    border, and no other is a visible border of another kind."""
    shown = [side for side in sides if visible(side)]
    return bool(shown) and all(border_ok(side) for side in shown)


def grid(row):
    """The cells of the row `row`, each as (first grid column, column past its last, cell)."""
    cells = []
    column = 0
    for cell in row.findall(W + "tc"):
        span = cell.find(f"{W}tcPr/{W}gridSpan")
        width = int(span.get(W + "val", "1")) if span is not None else 1
        cells.append((column, column + width, cell))
        column += width
    return cells


def borders(table):
    """Whether every edge of every cell has a single black border of 0.5 pt, from the cell's own
    borders or the table's; an edge that two cells share takes either cell's border, as Word
    draws it."""
    table_borders = table.find(f"{W}tblPr/{W}tblBorders")

    def side(cell, names, table_names):
        own = cell.find(f"{W}tcPr/{W}tcBorders")
        for name in names if own is not None else ():
            found = own.find(W + name)
            if found is not None:
                return found
        for name in table_names if table_borders is not None else ():
            found = table_borders.find(W + name)
            if found is not None:
                return found
        return None

    rows = [grid(row) for row in table.findall(W + "tr")]
    if not rows:
        return False
    for index, cells in enumerate(rows):
        first, last = cells[0][2], cells[-1][2]
        if not edge_ok(side(first, ("left", "start"), ("left", "start"))):
            return False
        if not edge_ok(side(last, ("right", "end"), ("right", "end"))):
            return False
        for (_, _, one), (_, _, two) in zip(cells, cells[1:]):
            if not edge_ok(side(one, ("right", "end"), ("insideV",)),
                           side(two, ("left", "start"), ("insideV",))):
                return False
        if index == 0 and not all(edge_ok(side(cell, ("top",), ("top",))) for _, _, cell in cells):
            return False
        if index == len(rows) - 1:
            if not all(edge_ok(side(cell, ("bottom",), ("bottom",))) for _, _, cell in cells):
                return False
            continue
        for start, end, one in cells:
            for below_start, below_end, two in rows[index + 1]:
                if below_start < end and start < below_end and not edge_ok(
                    side(one, ("bottom",), ("insideH",)), side(two, ("top",), ("insideH",))
                ):
                    return False
    return True


def image_placement(checks, expected, tests, docx, out, folder):
    root = ET.fromstring(part(docx, "word/document.xml"))
    body = root.find(W + "body")
    drawings = list(body.iter(W + "drawing"))
    if not checks.add("the body has one drawing", len(drawings) == 1, f"{len(drawings)} drawings"):
        return
    drawing = drawings[0]
    paragraph = next(
        (p for p in body.iter(W + "p") if drawing in list(p.iter(W + "drawing"))), None
    )
    checks.add(
        "the drawing is in the first paragraph of page 2",
        paragraph is not None and text_of(paragraph) == expected["anchor"],
        text_of(paragraph)[:60] if paragraph is not None else None,
    )
    anchor = drawing.find(WP + "anchor")
    if not checks.add("the drawing is anchored, not in line", anchor is not None):
        return
    wrap = anchor.find(WP + "wrapSquare")
    checks.add(
        "text wraps around it on its left side",
        wrap is not None and wrap.get("wrapText", "bothSides") in ("left", "bothSides", "largest"),
        wrap.attrib if wrap is not None else None,
    )
    extent = anchor.find(WP + "extent")
    cx = int(extent.get("cx", "0")) if extent is not None else 0
    cy = int(extent.get("cy", "0")) if extent is not None else 0
    checks.add(
        "it is 4 cm wide and as high",
        abs(cx - expected["width_emu"]) <= expected["width_emu"] / 100 and abs(cy - cx) <= cx / 100,
        (cx, cy),
    )
    properties = anchor.find(WP + "docPr")
    checks.add(
        "its alternative text",
        properties is not None and properties.get("descr") == expected["alt"],
        properties.get("descr") if properties is not None else None,
    )
    blip = anchor.find(f".//{A}blip")
    target = None
    if blip is not None:
        relationships = ET.fromstring(part(docx, "word/_rels/document.xml.rels"))
        for relationship in relationships.iter(RELS + "Relationship"):
            if relationship.get("Id") == blip.get(R + "embed"):
                target = os.path.normpath(os.path.join("word", relationship.get("Target", "")))
    # The picture's pixels decide, so that the same picture saved again in another file of the
    # same pixels, such as a PNG file compressed otherwise, passes.
    wanted = picture_pixels(Image.open(os.path.join(tests, "start", expected["picture"])))
    found = None
    if target is not None:
        try:
            data = part(docx, target.replace(os.sep, "/").lstrip("/"))
            found = picture_pixels(Image.open(io.BytesIO(data)))
        except (KeyError, OSError, ValueError, Image.DecompressionBombError):
            found = None
    checks.add("its picture has the pixels of the picture file", found == wanted, target)
    images = page_images(docx, folder)
    checks.add(
        f"the document has a page {expected['page']}", expected["page"] in images,
        f"{len(images)} pages",
    )
    width = expected["page_px"][0]
    margin = expected["margin_px"]
    for page, image in sorted(images.items()):
        box = color_box(image, expected["frame"])
        if page == expected["page"]:
            checks.add(
                f"page {page}: the picture at the top right corner of the text area, 4 cm wide",
                box is not None
                and near(box[2], width - margin)
                and near(box[1], margin)
                and near(box[2] - box[0], expected["width_px"]),
                box,
            )
        else:
            checks.add(f"page {page}: no picture", box is None, box)


def picture_pixels(image):
    """The size and the RGBA pixels of the picture `image`."""
    image = image.convert("RGBA")
    return image.size, image.tobytes()


KEEPS = {W + name for name in ("pageBreakBefore", "keepNext", "keepLines", "cantSplit", "widowControl")}
# The parts whose flow `without_flow` takes out.
FLOW_PARTS = ("word/document.xml", "word/styles.xml")


def strip_flow(root):
    """Takes out of the XML tree `root` the page breaks, the empty paragraphs that held one, and
    the keep options."""
    parents = {child: parent for parent in root.iter() for child in parent}
    held_break = set()
    for element in list(root.iter()):
        page_break = element.tag == W + "br" and element.get(W + "type") == "page"
        if element.tag in KEEPS or page_break:
            if page_break:
                node = element
                while node in parents and node.tag != W + "p":
                    node = parents[node]
                held_break.add(node)
            parents[element].remove(element)
    for run in list(root.iter(W + "r")):
        if all(child.tag == W + "rPr" for child in run):
            parents[run].remove(run)
    for tag in ("pPr", "trPr"):
        for element in list(root.iter(W + tag)):
            if len(element) == 0 and not element.attrib:
                parents[element].remove(element)
    for paragraph in held_break:
        if paragraph.tag == W + "p" and all(child.tag == W + "pPr" for child in paragraph):
            parents[paragraph].remove(paragraph)


def root_namespaces(data):
    """The namespace declarations of the root element of the XML `data`, as (prefix, URI)."""
    found = []
    depth = 0
    for event, item in ET.iterparse(io.BytesIO(data), events=("start-ns", "start")):
        if event == "start":
            depth += 1
            if depth > 1:
                break
        elif depth == 0:
            found.append(item)
    return found


def without_flow(docx, path):
    """Writes to `path` a copy of the DOCX file `docx` whose parts of FLOW_PARTS have no page
    break and no keep option (`strip_flow`), with every namespace that their root elements
    declare, also those that only the markup compatibility attributes name."""
    with zipfile.ZipFile(docx) as source, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as copy:
        for item in source.infolist():
            data = source.read(item.filename)
            if item.filename in FLOW_PARTS:
                declared = root_namespaces(data)
                for prefix, uri in declared:
                    if prefix:
                        ET.register_namespace(prefix, uri)
                root = ET.fromstring(data)
                strip_flow(root)
                text = ET.tostring(root, encoding="unicode")
                # ElementTree declares only the namespaces that names use; the root gets back
                # the others, which mc:Ignorable may name.
                end = text.index(">")
                head, closing = (text[:end - 1], "/") if text[end - 1] == "/" else (text[:end], "")
                missing = "".join(
                    f' xmlns:{prefix}="{uri}"' for prefix, uri in declared
                    if prefix and f"xmlns:{prefix}=" not in head
                )
                data = (head + missing + closing + text[end:]).encode("utf-8")
            copy.writestr(item, data)


def ink_lines(path):
    """The lines of ink of the page image `path`: each run of rows that hold a dark pixel, as
    (top, bottom, left, right), bottom and right past the last pixel. A table's borders join its
    rows into one line."""
    image = Image.open(path).convert("L").point(lambda value: 255 if value < 128 else 0)
    rows = image.getprojection()[1]
    lines = []
    top = None
    for y, ink in enumerate(list(rows) + [0]):
        if ink and top is None:
            top = y
        elif not ink and top is not None:
            box = image.crop((0, top, image.size[0], y)).getbbox()
            lines.append((top, y, box[0], box[2]))
            top = None
    return lines


def same_lines(a, b, ends=True):
    """Whether the lines `a` and `b` of two pages lie in the same places: the same count, the
    tops and bottoms within 1 pixel and, with `ends`, the ends within TOLERANCE_PX, room for the
    smoothed edges of glyphs that another tool's file places a fraction of a pixel apart. The
    first line that differs, or None."""
    if len(a) != len(b):
        return f"{len(a)} lines at the start, {len(b)} now"
    for index, (one, two) in enumerate(zip(a, b)):
        if (abs(one[0] - two[0]) > 1 or abs(one[1] - two[1]) > 1 or ends and (
                abs(one[2] - two[2]) > TOLERANCE_PX or abs(one[3] - two[3]) > TOLERANCE_PX)):
            return f"line {index + 1}: {one} at the start, {two} now"
    return None


def flowless_copies(start, docx, folder):
    """Writes into `folder` the copies of `start` and `docx` without page breaks and keep
    options (`without_flow`), and gives their paths. Each copy has the same bytes each time."""
    copies = []
    for name, path in (("start", start), ("out", docx)):
        flowless = os.path.join(folder, f"{name}-flowless.docx")
        without_flow(path, flowless)
        copies.append(flowless)
    return copies


def same_pages(start, docx, folder):
    """Whether `start` and `docx`, once both lose their page breaks and keep options, have the
    same pages with their lines of ink in the same places (`same_lines`), and a detail."""
    pages = []
    for flowless in flowless_copies(start, docx, folder):
        images = flowless[:-len(".docx")]
        os.makedirs(images, exist_ok=True)
        pages.append(page_images(flowless, images))
    if sorted(pages[0]) != sorted(pages[1]):
        return False, f"{len(pages[0])} pages at the start, {len(pages[1])} now"
    for page in sorted(pages[0]):
        differs = same_lines(ink_lines(pages[0][page]), ink_lines(pages[1][page]))
        if differs is not None:
            return False, f"page {page}, {differs}"
    return True, f"{len(pages[0])} pages"


def page_flow(checks, expected, tests, docx, out, folder):
    kept_tables(checks, tests, expected, docx)
    blocks = [
        block for block in top_blocks(out)
        if block["kind"] == "table" or block["text"] != ""
    ]
    missing = [block["address"] for block in blocks if block.get("pages") is None]
    if not checks.add("every block is on a page", not missing, missing[:5]):
        return
    # The headings are the paragraphs of the start's heading styles, found by their text, so
    # that a heading whose style changed is still checked.
    start = os.path.join(tests, "start", expected["start"])
    chapters = styled_texts(start, {expected["chapter"]})
    headings = styled_texts(start, set(expected["headings"]))
    for index, block in enumerate(blocks):
        text = "".join(block.get("text", "").split())
        if text in chapters and index > 0:
            before = blocks[index - 1]
            checks.add(
                f"{block['text'][:40]!r} starts a new page",
                block["pages"]["first"] > before["pages"]["last"],
                (before["pages"], block["pages"]),
            )
        if text in headings and index + 1 < len(blocks):
            after = blocks[index + 1]
            checks.add(
                f"{block['text'][:40]!r} is on the page of the block after it",
                block["pages"]["last"] == after["pages"]["first"],
                (block["pages"], after["pages"]),
            )
    tables = [block for block in blocks if block["kind"] == "table"]
    if checks.add(f"there is a Table {expected['table']}", len(tables) >= expected["table"]):
        pages = tables[expected["table"] - 1]["pages"]
        checks.add(f"Table {expected['table']} is on one page", pages["first"] == pages["last"], pages)
    texts = [block.get("text", "") for block in blocks]
    signature = expected["signature"]
    if checks.add("the signature block is there", all(text in texts for text in signature)):
        first = blocks[texts.index(signature[0])]["pages"]["first"]
        last = blocks[texts.index(signature[-1])]["pages"]["last"]
        checks.add("the signature block is on one page", first == last, (first, last))
    covered = set()
    for block in blocks:
        covered.update(range(block["pages"]["first"], block["pages"]["last"] + 1))
    empty = [page for page in range(1, out["page_count"] + 1) if page not in covered]
    checks.add("every page has a block with text", not empty, empty)
    same, detail = same_pages(start, docx, folder)
    checks.add(
        "without page breaks and keep options, the lines of the pages are the start's", same, detail
    )


def styled_texts(docx, style_ids):
    """The texts, without spaces, of the body's paragraphs of `docx` whose own style is one of
    `style_ids`."""
    body = ET.fromstring(part(docx, "word/document.xml")).find(W + "body")
    found = set()
    for paragraph in body.iter(W + "p"):
        style = paragraph.find(f"{W}pPr/{W}pStyle")
        if style is not None and style.get(W + "val") in style_ids:
            found.add("".join(paragraph_text(paragraph).split()))
    return found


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


def landscape_table(checks, expected, tests, docx, out, folder):
    kept_tables(checks, tests, expected, docx)
    body = ET.fromstring(part(docx, "word/document.xml")).find(W + "body")
    number = expected["table"]
    tables = [child for child in body if child.tag == W + "tbl"]
    if not checks.add(f"the body has table {number}", len(tables) >= number, f"{len(tables)} tables"):
        return
    table = tables[number - 1]
    found = sections(body)
    holder = next(
        index for index, (_, children) in enumerate(found)
        if any(child is table for child in children)
    )
    margins = [expected["margin_twips"]] * 4
    setup = page_setup(found[holder][0])
    checks.add(
        "the table's section has a landscape page of 11 by 8.5 inches with margins of 1 inch",
        setup is not None and setup["landscape"] and setup["size"] == expected["landscape_twips"]
        and setup["margins"] == margins,
        setup,
    )
    before = [page_setup(properties) for properties, _ in found[:holder]]
    after = [page_setup(properties) for properties, _ in found[holder + 1:]]
    checks.add(
        "sections before and after the table's keep the start's portrait page and margins",
        bool(before) and bool(after) and all(
            other is not None and not other["landscape"]
            and other["size"] == expected["portrait_twips"] and other["margins"] == margins
            for other in before + after
        ),
        {"before": before, "after": after},
    )
    blocks = top_blocks(out)
    laid_tables = [block for block in blocks if block["kind"] == "table"]
    laid = laid_tables[number - 1] if len(laid_tables) >= number else None
    caption = next(
        (block for block in blocks
         if block["kind"] != "table" and block.get("text") == expected["caption"]),
        None,
    )
    spans = [item.get("pages") if item is not None else None for item in (caption, laid)]
    page = spans[1]["first"] if spans[1] else None
    if not checks.add(
        "the table and its caption are on one page",
        page is not None and spans[0] is not None
        and {spans[0]["first"], spans[0]["last"], spans[1]["last"]} == {page},
        spans,
    ):
        return
    beside = [
        block["address"] for block in blocks
        if block is not laid and block is not caption and block.get("pages")
        and (block["kind"] == "table" or block.get("text"))
        and block["pages"]["first"] <= page <= block["pages"]["last"]
    ]
    checks.add("no other block with text is on the table's page", not beside, beside[:5])
    images = page_images(docx, folder)
    for number_of_page, image in sorted(images.items()):
        with Image.open(image) as picture:
            size = list(picture.size)
        if number_of_page == page:
            wanted, name = expected["landscape_px"], "landscape"
        else:
            wanted, name = expected["portrait_px"], "portrait"
        checks.add(
            f"page {number_of_page}: {name}, {wanted[0]} by {wanted[1]} pixels", size == wanted, size
        )
    box = color_box(images[page], expected["fill"]) if page in images else None
    width = expected["landscape_px"][0]
    margin = expected["margin_px"]
    checks.add(
        "the table's header row lies between the margins of the landscape page",
        box is not None and box[0] >= margin - TOLERANCE_PX and box[2] <= width - margin + TOLERANCE_PX,
        box,
    )


def comments_part(docx):
    """The comments part of `docx` that the main document's relationships name, or None."""
    relationships = ET.fromstring(part(docx, "word/_rels/document.xml.rels"))
    for relationship in relationships.iter(RELS + "Relationship"):
        if relationship.get("Type", "").endswith("/comments"):
            name = os.path.normpath(os.path.join("word", relationship.get("Target", "")))
            return ET.fromstring(part(docx, name.replace(os.sep, "/").lstrip("/")))
    return None


def review_changes(checks, expected, docx):
    comments = comments_part(docx)
    if not checks.add("the file has a comments part", comments is not None):
        return
    found = {
        comment.get(W + "id"): (comment.get(W + "author"), text_of(comment).strip())
        for comment in comments.iter(W + "comment")
    }
    body = ET.fromstring(part(docx, "word/document.xml")).find(W + "body")
    # Each comment's paragraph: the one paragraph that holds its reference and its range start
    # and end, or None when its marks lie in more paragraphs or it has no reference.
    holders, referenced = {}, set()
    for paragraph in body.iter(W + "p"):
        for tag in ("commentRangeStart", "commentRangeEnd", "commentReference"):
            for mark in paragraph.iter(W + tag):
                holders.setdefault(mark.get(W + "id"), {})[id(paragraph)] = paragraph_text(paragraph)
                if tag == "commentReference":
                    referenced.add(mark.get(W + "id"))
    starts = {
        key: next(iter(texts.values())) if len(texts) == 1 and key in referenced else None
        for key, texts in holders.items()
    }
    wanted = expected["comments"]
    checks.add(
        f"the file has {len(wanted)} comments", len(found) == len(wanted), f"{len(found)} comments"
    )
    authors = sorted({str(author) for author, _ in found.values()})
    checks.add(
        f"every comment is by {expected['author']}",
        bool(found) and authors == [expected["author"]],
        authors,
    )
    placed = [(starts.get(key), text) for key, (_, text) in found.items()]
    for item in wanted:
        pair = (item["paragraph"], item["comment"])
        on_it = [text for paragraph, text in placed if paragraph == item["paragraph"]]
        hit = pair in placed
        if hit:
            placed.remove(pair)
        checks.add(
            f"a comment \"{item['comment']}\" on the paragraph that starts "
            f"\"{item['paragraph'][:40]}\"",
            hit,
            on_it,
        )


# The frame properties that put a paragraph in a frame in Word: a wrap that is not `auto`, a
# horizontal anchor that is not `text`, the vertical anchor `text`, an alignment that is not
# `left` across or `inline` down, or a size or place that is not 0. Without any of them the
# paragraph stays in the flow (docs/behavior/docx/2026-11-04-frames.md).
FRAME_NOT = {"wrap": "auto", "hAnchor": "text", "xAlign": "left", "yAlign": "inline"}
FRAME_SIZES = ("w", "h", "x", "y")


def frame_attributes(paragraph, styles):
    """The frame properties of `paragraph`, its own over its style's and that style's bases."""
    found = {}
    chain = []
    properties = paragraph.find(W + "pPr")
    own = properties.find(W + "framePr") if properties is not None else None
    if own is not None:
        chain.append(own)
    style = properties.find(W + "pStyle") if properties is not None else None
    name = style.get(W + "val") if style is not None else None
    seen = set()
    while name and name not in seen and name in styles:
        seen.add(name)
        element = styles[name]
        frame = element.find(f"{W}pPr/{W}framePr")
        if frame is not None:
            chain.append(frame)
        based = element.find(W + "basedOn")
        name = based.get(W + "val") if based is not None else None
    for frame in reversed(chain):
        for key, value in frame.attrib.items():
            found[key.replace(W, "")] = value
    return found if chain else None


def makes_frame(attributes):
    """Whether frame properties with the attributes `attributes` put their paragraph in a frame
    in Word."""
    if attributes is None:
        return False
    for name, flowing in FRAME_NOT.items():
        if name in attributes and attributes[name] != flowing:
            return True
    if attributes.get("vAnchor") == "text":
        return True
    for name in FRAME_SIZES:
        try:
            if name in attributes and int(attributes[name]) != 0:
                return True
        except ValueError:
            return True
    return False


def framed_paragraphs(docx, allowed=()):
    """The number of the body's paragraphs, in tables too, that stand in a frame in Word, but
    for those whose text, without white space, is that of one of the texts `allowed`."""
    body = ET.fromstring(part(docx, "word/document.xml")).find(W + "body")
    styles = paragraph_styles(docx)
    allowed = {"".join(text.split()) for text in allowed}
    return sum(
        makes_frame(frame_attributes(paragraph, styles))
        and "".join(paragraph_text(paragraph).split()) not in allowed
        for paragraph in body.iter(W + "p")
    )


def paragraph_styles(docx):
    """The paragraph styles of `docx` by their IDs; none when it has no styles part."""
    try:
        root = ET.fromstring(part(docx, "word/styles.xml"))
    except KeyError:
        return {}
    return {
        element.get(W + "styleId"): element for element in root.iter(W + "style")
        if element.get(W + "type") == "paragraph"
    }


def text_blocks(read):
    """The blocks of the body itself that are paragraphs with text, in order."""
    return [
        block for block in top_blocks(read)
        if block["kind"] != "table" and "".join(block.get("text", "").split())
    ]


def block_at(blocks, texts_of_block):
    """The index of the last run of `blocks` whose texts are `texts_of_block`, or None."""
    size = len(texts_of_block)
    wanted = ["".join(text.split()) for text in texts_of_block]
    for at in range(len(blocks) - size, -1, -1):
        if ["".join(block.get("text", "").split()) for block in blocks[at:at + size]] == wanted:
            return at
    return None


def converted_report(checks, expected, tests, docx, out):
    start = os.path.join(tests, "start", expected["start"])
    block = expected["block"]
    framed = framed_paragraphs(docx, block)
    checks.add(
        "no paragraph outside the signature block stands in a frame, as in the start",
        framed == 0,
        f"{framed} paragraphs in frames",
    )
    blocks = text_blocks(out)
    at = block_at(blocks, block)
    if not checks.add("the signature block's paragraphs follow each other", at is not None):
        return
    spans = [item.get("pages") for item in blocks[at:at + len(block)]]
    pages = {page for span in spans if span for page in (span["first"], span["last"])}
    checks.add(
        "the signature block lies on one page",
        all(spans) and len(pages) == 1,
        [None if span is None else [span["first"], span["last"]] for span in spans],
    )
    starting = text_blocks(layout(start))
    start_at = block_at(starting, block)
    if start_at is None:
        raise Failed("the start's signature block is not found")
    moved = [
        f"{was['address']}: {was.get('pages')} -> {now.get('pages')}"
        for was, now in zip(starting[:start_at], blocks[:at])
        if was.get("pages") != now.get("pages")
    ]
    checks.add(
        "each paragraph before the signature block stays on its page",
        start_at == at and not moved,
        f"{start_at} paragraphs before the block at the start, {at} now; moved: {moved[:5]}",
    )


def section_of(body, paragraph):
    """The section properties that govern `paragraph` of `body`: those of the first paragraph at
    or after it that ends a section, or the body's own."""
    seen = False
    for child in body:
        if child is paragraph:
            seen = True
        if seen and child.tag == W + "p":
            found = child.find(f"{W}pPr/{W}sectPr")
            if found is not None:
                return found
    return body.find(W + "sectPr")


def on_setting(settings, name):
    """Whether the settings element `settings` turns on the setting `name`."""
    element = settings.find(W + name)
    return element is not None and element.get(W + "val", "true") not in OFF


def printed_parts(docx, kind):
    """For each section of `docx`, the text of the header or footer (`kind`) that its pages
    print, by its type: the default one, the even pages' with `evenAndOddHeaders` and the first
    page's with `w:titlePg`; each the section's own or the section before's. A text is the
    `field_text` of the part, with each field as the first word of its code, such as {PAGE},
    so that the same header written by another program reads the same; an empty or missing part
    reads as no text."""
    body = ET.fromstring(part(docx, "word/document.xml")).find(W + "body")
    settings = ET.fromstring(part(docx, "word/settings.xml"))
    targets = relationship_targets(docx)
    kinds = ["default"] + (["even"] if on_setting(settings, "evenAndOddHeaders") else [])
    found, inherited = [], {}
    for properties, _ in sections(body):
        references = properties.findall(W + kind + "Reference") if properties is not None else []
        inherited.update({item.get(W + "type", "default"): item.get(R + "id") for item in references})
        first = on(properties.find(W + "titlePg") if properties is not None else None)
        shown = {}
        for name in kinds + (["first"] if first else []):
            target = targets.get(inherited.get(name))
            try:
                text = field_text(related_part(docx, target)) if target else ""
            except KeyError:
                text = ""
            shown[name] = re.sub(r"\{([A-Z]+)[^}]*\}", r"{\1}", text)
        found.append(shown)
    return found


def blank_page(checks, expected, tests, docx, out):
    root = ET.fromstring(part(docx, "word/document.xml"))
    body = root.find(W + "body")
    settings = ET.fromstring(part(docx, "word/settings.xml"))
    blocks = text_blocks(out)
    covered = {
        page for block in blocks if block.get("pages")
        for page in range(block["pages"]["first"], block["pages"]["last"] + 1)
    }
    empty = [page for page in range(1, out["page_count"] + 1) if page not in covered]
    checks.add("every page shows text of the body", not empty, f"pages without text: {empty}")
    sections = [element for element in body.iter(W + "sectPr")]
    even = any(
        reference.get(W + "type") == "even"
        for element in sections for reference in element.iter(W + "headerReference")
    )
    checks.add(
        "the pages keep different headers on even and odd pages",
        on_setting(settings, "evenAndOddHeaders") and even,
        f"evenAndOddHeaders {on_setting(settings, 'evenAndOddHeaders')}, a header of even pages {even}",
    )
    start = printed_parts(os.path.join(tests, "start", expected["start"]), "header")
    now = printed_parts(docx, "header")
    if not (start and now):
        raise Failed("a document without sections")
    main = [now[-1].get(kind) == start[-1].get(kind) for kind in ("default", "even")]
    checks.add(
        "the main part's odd and even pages print the start's headers",
        all(main) and now[-1].get("even") is not None,
        f"the odd pages' header the start's {main[0]}, the even pages' {main[1]}",
    )
    cover = [parts.get("first", parts.get("default")) for parts in (start[0], now[0])]
    checks.add(
        "the cover's page prints the start's header", cover[0] == cover[1],
        "the cover's first page prints another header",
    )
    paragraphs = [child for child in body if child.tag == W + "p"]
    heading = next((p for p in paragraphs if paragraph_text(p) == expected["main"]), None)
    if not checks.add("the main part's heading is a paragraph of the body", heading is not None):
        return
    at = paragraphs.index(heading)
    before = paragraphs[at - 1] if at > 0 else None
    own = before is not None and before.find(f"{W}pPr/{W}sectPr") is not None
    governing = section_of(body, heading)
    numbers = governing.find(W + "pgNumType") if governing is not None else None
    restart = numbers is not None and numbers.get(W + "start") == "1"
    checks.add(
        "the main part is a section of its own that numbers its pages from 1",
        own and restart,
        f"a section ends before the heading {own}, its section starts at 1 {restart}",
    )
    at_block = next((index for index, block in enumerate(blocks) if
                     "".join(block.get("text", "").split()) == "".join(expected["main"].split())), None)
    spans = (blocks[at_block - 1].get("pages"), blocks[at_block].get("pages")) if at_block else (None, None)
    checks.add(
        "the main part's heading starts a new page",
        all(spans) and spans[1]["first"] > spans[0]["last"],
        f"the paragraph before ends on {spans[0]}, the heading starts on {spans[1]}",
    )


def list_of(paragraph, styles):
    """The list and the level of `paragraph` as `(numId, ilvl)`: each from its own numbering
    properties, else from its style's and that style's bases; the level is 0 when none gives
    it, and the list None."""
    chain = []
    properties = paragraph.find(W + "pPr")
    own = properties.find(W + "numPr") if properties is not None else None
    if own is not None:
        chain.append(own)
    style = properties.find(W + "pStyle") if properties is not None else None
    name = style.get(W + "val") if style is not None else None
    seen = set()
    while name and name not in seen and name in styles:
        seen.add(name)
        numbering = styles[name].find(f"{W}pPr/{W}numPr")
        if numbering is not None:
            chain.append(numbering)
        based = styles[name].find(W + "basedOn")
        name = based.get(W + "val") if based is not None else None
    found = {"numId": None, "ilvl": "0"}
    for key in found:
        for numbering in chain:
            element = numbering.find(W + key)
            if element is not None:
                found[key] = element.get(W + "val")
                break
    return found["numId"], found["ilvl"]


def list_level(numbering, list_id, level):
    """The number format, the start and the text (`w:lvlText`, such as "%1.") of the level
    `level` of the list `list_id`, from the numbering part's root `numbering` (None when the
    package has none). A list that no definition gives counts in Word's built-in list: decimal
    from 1, with a period after each number."""
    built_in = ("decimal", 1, "%1.")
    if numbering is None:
        return built_in
    instance = next(
        (item for item in numbering.findall(W + "num") if item.get(W + "numId") == list_id), None
    )
    abstract_id = instance.find(W + "abstractNumId") if instance is not None else None
    if abstract_id is None:
        return built_in
    abstracts = numbering.findall(W + "abstractNum")
    abstract = next(
        (item for item in abstracts
         if item.get(W + "abstractNumId") == abstract_id.get(W + "val")), None
    )
    link = abstract.find(W + "numStyleLink") if abstract is not None else None
    if link is not None:
        abstract = next(
            (item for item in abstracts
             if (item.find(W + "styleLink") is not None
                 and item.find(W + "styleLink").get(W + "val") == link.get(W + "val"))), None
        )
    if abstract is None:
        return built_in
    found = next((item for item in abstract.findall(W + "lvl") if item.get(W + "ilvl") == level), None)
    if found is None:
        return built_in
    number_format = found.find(W + "numFmt")
    start = found.find(W + "start")
    start = int(start.get(W + "val")) if start is not None else 0
    for override in instance.findall(W + "lvlOverride"):
        start_override = override.find(W + "startOverride")
        if override.get(W + "ilvl") == level and start_override is not None:
            start = int(start_override.get(W + "val"))
    text = found.find(W + "lvlText")
    return (
        number_format.get(W + "val") if number_format is not None else "decimal",
        start,
        text.get(W + "val") if text is not None else None,
    )


def numbered_in_one_list(checks, paragraphs, members, styles, numbering, nouns, label, one_list=True):
    """Checks that the paragraphs `members` of `paragraphs` are at the first level of one list,
    which numbers them in decimal from 1 with the level text `label`, such as "%1.", and holds
    no other paragraph; `nouns` names one member and several in the checks. With `one_list` false, members in more than one list pass, for a
    caller that checks the numbers that the pages print instead."""
    one, several = nouns
    lists = [list_of(member, styles) for member in members]
    checks.add(
        f"each {one} is in a list, at its first level",
        all(list_id not in (None, "0") and level == "0" for list_id, level in lists),
        f"lists and levels of the {several}: {lists}",
    )
    list_ids = {list_id for list_id, _ in lists}
    if one_list:
        checks.add(f"the {several} are in one list", len(list_ids) == 1, f"lists {sorted(map(str, list_ids))}")
    list_id = lists[0][0]
    others = [
        paragraph_text(paragraph)[:40] for paragraph in paragraphs
        if all(paragraph is not member for member in members)
        and list_of(paragraph, styles)[0] == list_id
    ]
    number_format, start, text = list_level(numbering, list_id, "0")
    shown = label.replace("%1", "1")
    checks.add(
        f"the list numbers the {several} in decimal from 1, as \"{shown}\" and on, and no other "
        "paragraph is in it",
        number_format == "decimal" and start == 1 and text == label and not others,
        f"format {number_format}, start {start}, text {text}, other paragraphs {others[:3]}",
    )


def numbering_of(docx):
    """The root of the numbering part of `docx`, or None when the package has none."""
    try:
        return ET.fromstring(part(docx, "word/numbering.xml"))
    except KeyError:
        return None


def numbered_steps(checks, expected, docx, out):
    body = ET.fromstring(part(docx, "word/document.xml")).find(W + "body")
    styles = paragraph_styles(docx)
    numbering = numbering_of(docx)
    paragraphs = [child for child in body if child.tag == W + "p"]
    by_text = {paragraph_text(paragraph): paragraph for paragraph in paragraphs}
    steps = [by_text.get(text) for text in expected["steps"]]
    if not checks.add("each step is a paragraph of the body", all(step is not None for step in steps)):
        return
    # The numbers that the pages print decide: with PDF_PAGES the check below reads them, and
    # steps in two lists that the pages number 1 to the last pass. F-Office's blocks give no list
    # numbers, so without PDF_PAGES one list stands in for that check.
    numbered_in_one_list(
        checks, paragraphs, steps, styles, numbering, ("step", "steps"), "%1.", one_list=not PDF_PAGES
    )
    if PDF_PAGES:
        blocks = text_blocks(out)
        wanted = ["".join(text.split()) for text in expected["steps"]]
        shown = [
            next((block.get("before") for block in blocks
                  if "".join(block.get("text", "").split()) == text), None)
            for text in wanted
        ]
        checks.add(
            "the pages show the numbers 1. to the last before the steps",
            all(before is not None and re.search(rf"(?<!\d){number}\.$", before)
                for number, before in enumerate(shown, 1)),
            f"the text before each step: {shown}",
        )


def style_property(paragraph, styles, name):
    """The paragraph property `name` of `paragraph`: its own, else its style's or that style's
    bases'; None when none gives it."""
    properties = paragraph.find(W + "pPr")
    own = properties.find(W + name) if properties is not None else None
    if own is not None:
        return own
    style = properties.find(W + "pStyle") if properties is not None else None
    style_id = style.get(W + "val") if style is not None else None
    seen = set()
    while style_id and style_id not in seen and style_id in styles:
        seen.add(style_id)
        found = styles[style_id].find(f"{W}pPr/{W}{name}")
        if found is not None:
            return found
        based = styles[style_id].find(W + "basedOn")
        style_id = based.get(W + "val") if based is not None else None
    return None


def line_numbers_of(section):
    """The line numbers (`w:lnNumType`) of the section properties `section` when they number
    lines, with a `w:countBy` of 1 or more; else None."""
    element = section.find(W + "lnNumType") if section is not None else None
    try:
        return element if element is not None and int(element.get(W + "countBy", "0")) >= 1 else None
    except ValueError:
        return None


def line_references(checks, expected, tests, docx, folder):
    body = ET.fromstring(part(docx, "word/document.xml")).find(W + "body")
    styles = paragraph_styles(docx)
    paragraphs = [child for child in body if child.tag == W + "p"]
    at = next(
        (index for index, paragraph in enumerate(paragraphs)
         if paragraph_text(paragraph) == expected["statement"]), None
    )
    if not checks.add("the statement's heading is a paragraph of the body", at is not None):
        return
    before, statement = paragraphs[:at], paragraphs[at:]
    left_out = lambda paragraph: on(style_property(paragraph, styles, "suppressLineNumbers"))
    numbered = [
        paragraph_text(paragraph)[:40] for paragraph in before
        if line_numbers_of(section_of(body, paragraph)) is not None and not left_out(paragraph)
    ]
    checks.add("the summary prints no line numbers", not numbered, f"numbered: {numbered[:3]}")
    section = section_of(body, statement[0])
    numbers = line_numbers_of(section)
    restart = numbers.get(W + "restart", "newPage") if numbers is not None else None
    checks.add(
        "the statement's section numbers every line from 1",
        numbers is not None and numbers.get(W + "countBy") == "1" and numbers.get(W + "start") is None
        and all(section_of(body, paragraph) is section for paragraph in statement)
        and (restart in ("newPage", "newSection") or all(left_out(paragraph) for paragraph in before)),
        f"line numbers {dict(numbers.attrib) if numbers is not None else None}",
    )
    skipped = [paragraph_text(paragraph)[:40] for paragraph in statement if left_out(paragraph)]
    checks.add("every line of the statement is numbered", not skipped, f"left out: {skipped[:3]}")
    # From top to bottom only: LibreOffice's save gives the line numbers a distance of its own
    # from the text, which moves them sideways and leaves each line its number.
    same_ink(
        checks, expected, tests, docx, folder, first=expected["statement_page"], last=None,
        ends=False,
    )


# The page number field with the formats that only format its result, and a STYLEREF field of
# the style "Heading 1" with its switches, each as the text of `field_text` gives it; the field
# shows its paragraph's number with \n, \r or \w (`NUMBER_SWITCH`).
PAGE_FIELD = re.compile(r"\{PAGE(\\\*(ARABIC|MERGEFORMAT|CHARFORMAT))*\}")
CHAPTER_FIELD = re.compile(
    r'\{STYLEREF"?HEADING1"?((\\[NRWT])|(\\\*(MERGEFORMAT|CHARFORMAT)))*\}'
)
NUMBER_SWITCH = re.compile(r"\\[NRW]")


def field_text(element):
    """The text of `element` without white space, with each field as {CODE}, its code in
    capitals without white space, in place of its result."""
    out = []
    state = {"depth": 0, "code": None}

    def walk(node):
        tag = node.tag
        if tag == W + "fldSimple":
            if state["depth"] == 0:
                out.append("{" + "".join(node.get(W + "instr", "").split()).upper() + "}")
            return
        if tag == W + "fldChar":
            kind = node.get(W + "fldCharType")
            if kind == "begin":
                state["depth"] += 1
                if state["depth"] == 1:
                    state["code"] = []
            elif kind in ("separate", "end") and state["depth"] >= 1:
                if state["depth"] == 1 and state["code"] is not None:
                    out.append("{" + "".join("".join(state["code"]).split()).upper() + "}")
                    state["code"] = None
                if kind == "end":
                    state["depth"] -= 1
            return
        if tag == W + "instrText":
            if state["depth"] == 1 and state["code"] is not None:
                state["code"].append(node.text or "")
            return
        if tag == W + "t":
            if state["depth"] == 0:
                out.append(node.text or "")
            return
        for child in node:
            walk(child)

    walk(element)
    return "".join("".join(out).split())


def relationship_targets(docx):
    """The targets of the relationships of the main document part of `docx`, by their IDs."""
    relationships = ET.fromstring(part(docx, "word/_rels/document.xml.rels"))
    return {item.get("Id"): item.get("Target") for item in relationships.iter(RELS + "Relationship")}


def related_part(docx, target):
    """The root element of the part of the main document part's relationship target `target`."""
    return ET.fromstring(part(docx, "word/" + target.lstrip("/").removeprefix("word/")))


def footers_of(docx, body, settings):
    """For each section of `body`, the texts (`field_text`) of the footers that its pages print:
    the default footer, the first page's with `w:titlePg` and the even pages' with
    `evenAndOddHeaders`; each its own or the section before's. A missing footer is None."""
    targets = relationship_targets(docx)
    kinds = ["default"] + (["even"] if on_setting(settings, "evenAndOddHeaders") else [])
    found, inherited = [], {}
    for properties, _ in sections(body):
        own = {
            reference.get(W + "type", "default"): reference.get(R + "id")
            for reference in (properties.findall(W + "footerReference") if properties is not None else [])
        }
        inherited.update(own)
        wanted = kinds + (["first"] if on(properties.find(W + "titlePg") if properties is not None else None) else [])
        texts = []
        for kind in wanted:
            target = targets.get(inherited.get(kind))
            texts.append(field_text(related_part(docx, target)) if target else None)
        found.append(texts)
    return found


def prints_chapter_pages(text, properties, chapters, page_word):
    """Whether a footer of the text `text` (`field_text`) in a section of the properties
    `properties`, which holds pages of the chapters `chapters`, prints the page word, the
    chapter's number, a hyphen and the page number: by the section's chapter numbers, by a
    STYLEREF field of "Heading 1" that shows its number, or by the number as text in a section
    of one chapter."""
    if text is None:
        return False
    numbers = properties.find(W + "pgNumType") if properties is not None else None
    style = numbers.get(W + "chapStyle") if numbers is not None else None
    separator = numbers.get(W + "chapSep", "hyphen") if numbers is not None else "hyphen"
    text = CHAPTER_FIELD.sub(
        lambda field: "{CHAPTER}" if NUMBER_SWITCH.search(field.group(0)) else field.group(0),
        PAGE_FIELD.sub("{PAGE}", text),
    )
    if style is not None:
        return style == "1" and separator == "hyphen" and text == f"{page_word}{{PAGE}}"
    return text == f"{page_word}{{CHAPTER}}-{{PAGE}}" or (
        len(chapters) == 1 and text == f"{page_word}{chapters[0]}-{{PAGE}}"
    )


def page_references(checks, expected, docx, out):
    root = ET.fromstring(part(docx, "word/document.xml"))
    body = root.find(W + "body")
    styles = paragraph_styles(docx)
    paragraphs = [child for child in body if child.tag == W + "p"]
    by_text = {paragraph_text(paragraph): paragraph for paragraph in paragraphs}
    headings = [by_text.get(title) for title in expected["chapters"]]
    if not checks.add("each chapter heading is a paragraph of the body", all(heading is not None for heading in headings)):
        return
    numbered_in_one_list(
        checks, paragraphs, headings, styles, numbering_of(docx), ("chapter heading", "chapter headings"),
        "%1",
    )
    blocks = text_blocks(out)
    cited = "".join(expected["cited"].split())
    pages = next((block.get("pages") for block in blocks if "".join(block.get("text", "").split()) == cited), None)
    checks.add(
        "the cited paragraph starts on the page that it starts on at the start",
        pages is not None and pages["first"] == expected["cited_page"],
        f"its pages {pages}, at the start page {expected['cited_page']}",
    )
    word = expected["page_word"]
    if PDF_PAGES:
        firsts = [
            next((block["pages"]["first"] for block in blocks if block.get("pages")
                  and "".join(block.get("text", "").split()) == "".join(title.split())), None)
            for title in expected["chapters"]
        ]
        _, shown = pages_of(docx)
        wrong = []
        for number, text in enumerate(shown["texts"], 1):
            chapter = max((index for index, first in enumerate(firsts, 1) if first and first <= number), default=None)
            if f"{word}{chapter}-{number}" not in "".join(text.split()):
                wrong.append(f"page {number}, chapter {chapter}")
        checks.add(
            "each page shows the chapter number before the page number",
            not wrong,
            f"pages without: {wrong[:4]}",
        )
    settings = ET.fromstring(part(docx, "word/settings.xml"))
    held, chapter = [], None
    for properties, children in sections(body):
        starts = bool(children) and any(children[0] is heading for heading in headings)
        chapters = [] if starts or chapter is None else [chapter]
        for child in children:
            if any(child is heading for heading in headings):
                chapter = next(index for index, heading in enumerate(headings, 1) if child is heading)
                if chapter not in chapters:
                    chapters.append(chapter)
        held.append((properties, chapters))
    footers = footers_of(docx, body, settings)
    wrong = [
        (index, texts) for index, ((properties, chapters), texts) in enumerate(zip(held, footers), 1)
        if chapters and not all(prints_chapter_pages(text, properties, chapters, word) for text in texts)
    ]
    checks.add(
        "each page's footer prints the chapter number before the page number",
        not wrong,
        f"sections whose footers do not: {wrong[:3]}",
    )


def indent_of(paragraph, styles, names):
    """The indent of `paragraph` on one side, in twips: the first of the attributes `names` of
    the `w:ind` of the paragraph itself, else of its style or that style's bases, else of the
    default paragraph style; 0 when none gives one."""
    chain = []
    properties = paragraph.find(W + "pPr")
    if properties is not None:
        chain.append(properties.find(W + "ind"))
    style = properties.find(W + "pStyle") if properties is not None else None
    style_id = style.get(W + "val") if style is not None else next(
        (key for key, element in styles.items() if element.get(W + "default") in ("1", "true", "on")), None
    )
    seen = set()
    while style_id and style_id not in seen and style_id in styles:
        seen.add(style_id)
        chain.append(styles[style_id].find(f"{W}pPr/{W}ind"))
        based = styles[style_id].find(W + "basedOn")
        style_id = based.get(W + "val") if based is not None else None
    for element in chain:
        for name in names:
            value = twips(element, name)
            if value is not None:
                return value
    return 0


def text_edges(paragraph, body, styles):
    """How far the text of `paragraph` of `body` stands from the left and the right edge of the
    page, in twips: its section's margins, with the gutter on the left, and its indents."""
    properties = section_of(body, paragraph)
    margins = properties.find(W + "pgMar") if properties is not None else None
    left = (twips(margins, "left") or 0) + (twips(margins, "gutter") or 0)
    right = twips(margins, "right") or 0
    return [
        left + indent_of(paragraph, styles, ("left", "start")),
        right + indent_of(paragraph, styles, ("right", "end")),
    ]


def paragraph_pages(docx):
    """The text of each paragraph of the body of `docx`, without spaces, in the order of the
    body, with where its section's page puts it: the page's size, its top and bottom margins,
    and the distances of the paragraph's text from the left and the right edge of the page
    (`text_edges`, the margins with the gutter and the paragraph's indents), in twips."""
    body = ET.fromstring(part(docx, "word/document.xml")).find(W + "body")
    styles = paragraph_styles(docx)
    found = []
    for properties, children in sections(body):
        setup = page_setup(properties) or {"size": None, "margins": [None] * 4}
        for child in children:
            if child.tag == W + "p":
                found.append((
                    "".join(paragraph_text(child).split()),
                    (setup["size"], setup["margins"][0], setup["margins"][2],
                     list(text_edges(child, body, styles))),
                ))
    return found


def findings_page(checks, expected, tests, docx, out):
    root = ET.fromstring(part(docx, "word/document.xml"))
    body = root.find(W + "body")
    styles = paragraph_styles(docx)
    paragraphs = [child for child in body if child.tag == W + "p"]
    texts = ["".join(paragraph_text(paragraph).split()) for paragraph in paragraphs]
    notes, findings = ("".join(title.split()) for title in expected["parts"][1:3])
    if not checks.add(
        "the notes and the findings are paragraphs of the body under their headings",
        notes in texts and findings in texts and texts.index(notes) < texts.index(findings),
    ):
        return
    wanted = expected["notes_edges"]
    first, end = texts.index(notes), texts.index(findings)
    wrong = []
    for paragraph, text in zip(paragraphs[first:end], texts[first:end]):
        edges = text_edges(paragraph, body, styles)
        if text and any(abs(edge - want) > 2 for edge, want in zip(edges, wanted)):
            wrong.append((text[:24], edges))
    checks.add(
        "the text of each paragraph of the notes keeps its distance from the sides of the page",
        not wrong,
        f"paragraphs and their edges in twips, {wanted} wanted: {wrong[:3]}",
    )
    # Each paragraph of the start, in order, keeps where its page puts it (`paragraph_pages`); the
    # paragraphs of the output that the start lacks, such as the new one, are left out of the
    # walk.
    start = paragraph_pages(os.path.join(tests, "start", expected["start"]))
    kept, at = [], 0
    for text, page in paragraph_pages(docx):
        if at < len(start) and text == start[at][0]:
            kept.append(page)
            at += 1
    moved = [(text[:24], was, now) for (text, was), now in zip(start, kept) if was != now]
    checks.add(
        "each paragraph of the start keeps the page size, the top and bottom margins and the "
        "distance of its text from the sides of the page",
        at == len(start) and not moved,
        f"{at} of {len(start)} paragraphs of the start found; paragraphs, their pages at the start "
        f"and now: {moved[:2]}",
    )
    blocks = text_blocks(out)
    cited = "".join(expected["cited"].split())
    pages = next((block.get("pages") for block in blocks if "".join(block.get("text", "").split()) == cited), None)
    checks.add(
        "the cited paragraph starts on the page that it starts on at the start",
        pages is not None and pages["first"] == expected["cited_page"],
        f"its pages {pages}, at the start page {expected['cited_page']}",
    )


def laid_out(expected, tests, app, folder):
    """The DOCX files whose pages the checks of the task read: the output, for converted-report,
    org-chart, open-day, codebook, checklist, title-page and line-references also the start, and
    for page-flow also the start and the output without flow, written into `folder`. No file when
    the output is missing, and no copy without flow when it does not open, for the checks then
    fail without pages. A task on a real document, a question or one of REAL_EDITS, reads no
    pages: Word printed its answers when the task was built."""
    if expected.get("kind") == "question" or expected.get("kind") in REAL_EDITS:
        return []
    docx = os.path.join(app, expected["docx"])
    if not output_file(app, expected["docx"]):
        return []
    found = [docx]
    if expected["task"] in (
        "converted-report", "org-chart", "open-day", "codebook", "checklist", "title-page",
        "line-references",
    ):
        found.append(os.path.join(tests, "start", expected["start"]))
    if expected["task"] == "page-flow":
        start = os.path.join(tests, "start", expected["start"])
        try:
            found += flowless_copies(start, docx, folder)
        except (KeyError, ValueError, ET.ParseError, zipfile.BadZipFile, OSError):
            pass
    return found


def want_pages(expected, tests, app, folder):
    """With PDF_PAGES, copies each file of `laid_out` whose pages the folder lacks to
    PDF_PAGES/wanted/, and gives their number."""
    wanted = [
        path for path in laid_out(expected, tests, app, folder)
        if pdf_folder(path) is None and refusal(path) is None
    ]
    if wanted:
        os.makedirs(os.path.join(PDF_PAGES, "wanted"), exist_ok=True)
    for path in wanted:
        with open(path, "rb") as source:
            data = source.read()
        target = os.path.join(PDF_PAGES, "wanted", hashlib.sha256(data).hexdigest() + ".docx")
        with open(target, "wb") as copy:
            copy.write(data)
    return len(wanted)


# The upper limits of the Roman numerals and their letters, largest first.
ROMAN = ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"), (50, "l"),
         (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i"))


def roman(number):
    """The lowercase Roman numeral of `number`."""
    found = []
    for value, letters in ROMAN:
        while number >= value:
            found.append(letters)
            number -= value
    return "".join(found)


def lettered(number):
    """The letters of `number` from 1, as Word counts footnotes in letters: a to z, then aa to
    zz, and on."""
    return chr(ord("a") + (number - 1) % 26) * ((number - 1) // 26 + 1)


# The number formats of footnotes that the verifier knows (w:numFmt), each with its mark of a
# number.
NOTE_FORMATS = {
    "decimal": str,
    "lowerLetter": lettered,
    "upperLetter": lambda number: lettered(number).upper(),
    "lowerRoman": roman,
    "upperRoman": lambda number: roman(number).upper(),
}


def note_properties(element, base):
    """The footnote properties of `element` (w:footnotePr), each over those of `base`: the number
    format, the first number and the restart of the count."""
    found = dict(base)
    if element is not None:
        for name in ("numFmt", "numStart", "numRestart"):
            child = element.find(W + name)
            if child is not None:
                found[name] = child.get(W + "val")
    return found


def note_runs(paragraph):
    """The footnote references of the paragraph `paragraph`, outside the content of a drawing, each
    with its own mark, the text after it in its run, or None."""
    skipped = set()
    for element in paragraph.iter():
        if element.tag in NOT_TEXT:
            skipped.update(element.iter(W + "r"))
    found = []
    for run in paragraph.iter(W + "r"):
        if run in skipped:
            continue
        nodes = list(run)
        for index, node in enumerate(nodes):
            if node.tag == W + "footnoteReference":
                mark = None
                if custom_mark(node):
                    mark = "".join(after.text or "" for after in nodes[index + 1:] if after.tag == W + "t")
                found.append((node.get(W + "id"), mark))
    return found


def footnote_references(docx):
    """Each paragraph of the body outside the content of a drawing with the footnote references
    in it, as (paragraph, [(footnote ID, mark, own)]), in the order of the body. The mark is the
    one that the reference prints: its own (with `own` true), or the number that the count of its
    section gives it in the section's format; None for a count that starts again on each page or
    a format that the verifier does not know."""
    root = ET.fromstring(part(docx, "word/document.xml"))
    body = root.find(W + "body")
    settings = ET.fromstring(part(docx, "word/settings.xml"))
    base = note_properties(
        settings.find(W + "footnotePr"),
        {"numFmt": "decimal", "numStart": "1", "numRestart": "continuous"},
    )
    inside = set()
    for element in body.iter():
        if element.tag in NOT_TEXT:
            inside.update(element.iter(W + "p"))
    paragraphs = [paragraph for paragraph in body.iter(W + "p") if paragraph not in inside]
    ends = [paragraph.find(W + "pPr/" + W + "sectPr") for paragraph in paragraphs]
    sections = [
        note_properties(section.find(W + "footnotePr") if section is not None else None, base)
        for section in [end for end in ends if end is not None] + [body.find(W + "sectPr")]
    ]
    section = 0
    count = None
    found = []
    for paragraph, end in zip(paragraphs, ends):
        properties = sections[min(section, len(sections) - 1)]
        form = NOTE_FORMATS.get(properties["numFmt"])
        references = []
        for note, own in note_runs(paragraph):
            if own is not None:
                references.append((note, own, True))
                continue
            if count is None:
                count = int(properties["numStart"] or 1) - 1
            count += 1
            printed = form(count) if form and properties["numRestart"] != "eachPage" else None
            references.append((note, printed, False))
        found.append((paragraph, references))
        if end is not None:
            section += 1
            if section < len(sections) and sections[section]["numRestart"] == "eachSect":
                count = None
    return found


def footnote_marks(checks, expected, docx):
    footnotes = {
        note.get(W + "id"): " ".join(text_of(note).split())
        for note in ET.fromstring(part(docx, "word/footnotes.xml")).iter(W + "footnote")
    }
    by_text = {}
    count = 0
    for paragraph, references in footnote_references(docx):
        by_text.setdefault(paragraph_text(paragraph), references)
        count += len(references)
    printed_text = None
    if PDF_PAGES:
        _, pages = pages_of(docx)
        printed_text = " ".join(" ".join(page.split()) for page in pages["texts"])
    kept, wrong = [], []
    for text, note, mark in expected["notes"]:
        references = by_text.get(text, [])
        if len(references) != 1:
            kept.append((text[:24], len(references), None))
            continue
        ident, printed, own = references[0]
        found = footnotes.get(ident, "")
        if found != note and not (own and found == f"{printed} {note}"):
            kept.append((text[:24], 1, found[:40]))
            continue
        if printed_text is not None:
            if f"{mark} {note}" not in printed_text:
                wrong.append((note[:24], mark, "not printed before the footnote"))
            elif printed is not None and printed != mark:
                wrong.append((note[:24], mark, printed))
        elif printed != mark:
            wrong.append((note[:24], mark, printed))
    checks.add(
        "each footnote stays in its paragraph, with its text",
        not kept,
        f"paragraphs, their footnote references and the footnote's text: {kept[:3]}",
    )
    checks.add(
        f"the body has the start's {len(expected['notes'])} footnote references",
        count == len(expected["notes"]),
        f"{count} footnote references",
    )
    checks.add(
        "each footnote prints its mark of the start",
        not kept and not wrong,
        f"footnotes, the wanted mark and the mark printed: {wrong[:4]}",
    )


def field_events(element):
    """The parts of the fields and the text of `element`'s runs, in order: ("begin",),
    ("separate",) and ("end",) for the marks of a complex field, ("text", text) for its code and
    for text, with a tab as \\t, and ("simple", code, events) for a simple field. The content of
    a drawing or a text box is left out."""
    found = []
    for node in element:
        if node.tag == W + "fldSimple":
            found.append(("simple", node.get(W + "instr", ""), field_events(node)))
        elif node.tag == W + "fldChar":
            found.append((node.get(W + "fldCharType"),))
        elif node.tag in (W + "instrText", W + "t"):
            found.append(("text", node.text or ""))
        elif node.tag == W + "tab":
            found.append(("text", "\t"))
        elif node.tag not in NOT_TEXT:
            found += field_events(node)
    return found


def field_tree(events):
    """The content of the field parts `events` (`field_events`): texts, and fields as
    {"code": content, "result": content}, nested in the code or the result of the field that
    holds them."""
    content, stack = [], []
    current = content
    for event in events:
        kind = event[0]
        if kind == "begin":
            field = {"code": [], "result": []}
            current.append(field)
            stack.append((current, field))
            current = field["code"]
        elif kind == "separate" and stack:
            current = stack[-1][1]["result"]
        elif kind == "end" and stack:
            current = stack.pop()[0]
        elif kind == "simple":
            current.append({"code": [event[1]], "result": field_tree(event[2])})
        elif kind == "text":
            current.append(event[1])
    return content


IF_OPERATORS = {
    "=": lambda a, b: a == b, "<>": lambda a, b: a != b, "<": lambda a, b: a < b,
    "<=": lambda a, b: a <= b, ">": lambda a, b: a > b, ">=": lambda a, b: a >= b,
}


def if_words(code, label, pages):
    """The words of the code `code` of an IF field on a page whose number prints as `label`, of
    `pages` pages. Outside quotes
    a word ends at white space, and a nested field is a word of its own; a quoted text is a word,
    with the values of the fields nested in it."""
    words, word, started, quoted = [], [], False, False
    for item in code:
        if not isinstance(item, str):
            value = field_value(item, label, pages)
            if quoted:
                word.append(value)
            else:
                if started:
                    words.append("".join(word))
                words.append(value)
                word, started = [], False
            continue
        for character in item:
            if character == '"' or (character.isspace() and not quoted):
                if started:
                    words.append("".join(word))
                word, started = [], False
                if character == '"':
                    quoted = not quoted
                    started = quoted
            else:
                word.append(character)
                started = True
    if started:
        words.append("".join(word))
    return words


def if_value(code, label, pages):
    """The text that an IF field of the code `code` shows on a page whose number prints as
    `label`, of `pages` pages: its first text when its comparison holds, its second when not;
    numbers compare as numbers and other words as text. None when the code is not a comparison
    with a text."""
    words = if_words(code, label, pages)
    if len(words) < 5 or words[0].upper() != "IF" or words[2] not in IF_OPERATORS:
        return None
    left, right = words[1], words[3]
    try:
        left, right = float(left), float(right)
    except ValueError:
        pass
    if IF_OPERATORS[words[2]](left, right):
        return words[4]
    return words[5] if len(words) > 5 else ""


def field_value(field, label, pages):
    """What the field `field` shows on a page whose number prints as `label`, of `pages` pages:
    the page number, the number of pages, the text of an IF field's comparison, or else its
    stored result."""
    words = "".join(item for item in field["code"] if isinstance(item, str)).split()
    name = words[0].upper() if words else ""
    if name == "PAGE":
        return label
    if name in ("NUMPAGES", "SECTIONPAGES"):
        return str(pages)
    if name == "IF":
        chosen = if_value(field["code"], label, pages)
        if chosen is not None:
            return chosen
    return shown_text(field["result"], label, pages)


def shown_text(content, label, pages):
    """The text that the content `content` (`field_tree`) shows on a page whose number prints as
    `label`, of `pages` pages."""
    return "".join(item if isinstance(item, str) else field_value(item, label, pages) for item in content)


# The page number formats that the verifier knows (w:pgNumType w:fmt): those of footnotes, and
# the number between a hyphen and a space on each side.
PAGE_FORMATS = {**NOTE_FORMATS, "numberInDash": lambda number: f"- {number} -"}


def page_label(page, properties):
    """How the page `page` of a section of the properties `properties` prints its number, by the
    section's first number (w:start) and format (w:fmt), or Failed for a format that the
    verifier does not know."""
    numbers = properties.find(W + "pgNumType") if properties is not None else None
    fmt = numbers.get(W + "fmt", "decimal") if numbers is not None else "decimal"
    start = numbers.get(W + "start") if numbers is not None else None
    if fmt not in PAGE_FORMATS:
        raise Failed(f"the page number format {fmt} is not known to the verifier")
    return PAGE_FORMATS[fmt](page - 1 + int(start) if start else page)


def page_part_texts(docx, properties, settings, pages, kind):
    """The text of the header or the footer (`kind`) of each page of a document of one section
    of the properties `properties` and `pages` pages: the first page's with `w:titlePg`, the even
    pages' with `evenAndOddHeaders`, else the default one, with the values of its fields for the
    page. A missing header or footer prints nothing."""
    targets = relationship_targets(docx)
    own = {
        reference.get(W + "type", "default"): reference.get(R + "id")
        for reference in (properties.findall(W + kind + "Reference") if properties is not None else [])
    }
    first = on(properties.find(W + "titlePg") if properties is not None else None)
    even = on_setting(settings, "evenAndOddHeaders")
    found = []
    for page in range(1, pages + 1):
        kind = "first" if first and page == 1 else "even" if even and page % 2 == 0 else "default"
        target = targets.get(own.get(kind))
        root = related_part(docx, target) if target else None
        paragraphs = root.findall(W + "p") if root is not None else []
        label = page_label(page, properties)
        found.append(" ".join(shown_text(field_tree(field_events(item)), label, pages) for item in paragraphs))
    return found


def one_section_texts(docx, out, kind):
    """The text of the header or the footer (`kind`) of each page of `docx`, a document of one
    section whose pages `out` counts, or None for a document of more sections."""
    found = sections(ET.fromstring(part(docx, "word/document.xml")).find(W + "body"))
    if len(found) != 1:
        return None
    settings = ET.fromstring(part(docx, "word/settings.xml"))
    return page_part_texts(docx, found[0][0], settings, out["page_count"], kind)


def running_head(checks, expected, docx, out):
    """Each page's header prints the running head and the page number from the page `first`
    on, and nothing before it: in the header's XML, with the values of its fields for the page,
    and with PDF_PAGES also in the page's text."""
    head, first = "".join(expected["head"].split()), expected["first"]
    wrong = []
    texts = one_section_texts(docx, out, "header")
    if texts is None:
        wrong.append(("sections", "more than one"))
    for number, text in enumerate(texts or [], 1):
        printed = "".join(text.split())
        if printed != ("" if number < first else f"{head}{number}"):
            wrong.append((number, printed[:40]))
    if PDF_PAGES:
        _, pages = pages_of(docx)
        for number, text in enumerate(pages["texts"], 1):
            found = re.findall(re.escape(head) + r"(\d*)", "".join(text.split()))
            if found != ([] if number < first else [str(number)]):
                wrong.append((number, found))
    checks.add(
        "each page prints the running head of the start",
        not wrong,
        f"pages and the running heads that they print: {wrong[:4]}",
    )


def page_footer(checks, expected, docx, out):
    """Each page's footer prints the words, a space and the page number in dashes: in the
    footer's XML, with the values of its fields for the page and each run of spaces as one; and
    with PDF_PAGES also in the page's text, whose spaces the PDF's text does not keep, so
    without spaces there."""
    wrong = []
    texts = one_section_texts(docx, out, "footer")
    if texts is None:
        wrong.append(("sections", "more than one"))
    for number, text in enumerate(texts or [], 1):
        printed = " ".join(text.split())
        if printed != " ".join(expected["footer"].format(page=number).split()):
            wrong.append((number, printed[:40]))
    if PDF_PAGES:
        _, pages = pages_of(docx)
        for number, text in enumerate(pages["texts"], 1):
            wanted = "".join(expected["footer"].format(page=number).split())
            if wanted not in "".join(text.split()):
                wrong.append((number, "not on the page"))
    checks.add(
        "each page's footer prints the words and the page's number as it is printed at the start",
        not wrong,
        f"pages and their footers: {wrong[:4]}",
    )


def ink_rows(path):
    """The row of the first dark pixel of the page image `path` and the row past its last, or
    None for a page without ink."""
    box = Image.open(path).convert("L").point(lambda value: 255 if value < 128 else 0).getbbox()
    return (box[1], box[3]) if box else None


def title_page(checks, expected, tests, docx, out, folder):
    """The procedures start on page 2, page 1 has the lines of ink of the start's and one more
    for the new line, and the middle of its ink lies in the middle of the page, on Word's pages
    (with PDF_PAGES) or on F-Office's."""
    heading = "".join(expected["heading"].split())
    pages = next(
        (block.get("pages") for block in text_blocks(out) if "".join(block.get("text", "").split()) == heading),
        None,
    )
    checks.add(
        "the procedures start on page 2, after a title page of its own",
        pages is not None and pages["first"] == 2,
        f"the heading's pages {pages}",
    )
    images = page_images(docx, folder)
    starting = os.path.join(folder, "start-pages")
    os.makedirs(starting, exist_ok=True)
    start = page_images(os.path.join(tests, "start", expected["start"]), starting)
    wanted = len(ink_lines(start[1])) + 1 if 1 in start else None
    found = len(ink_lines(images[1])) if 1 in images else None
    checks.add(
        "page 1 has the start's lines of ink and one more, for the new line",
        wanted is not None and found == wanted,
        f"{found} lines of ink, {wanted} wanted",
    )
    rows = ink_rows(images[1]) if 1 in images else None
    middle = (rows[0] + rows[1]) / 2 if rows else None
    checks.add(
        "the text of the title page is centered between the top and the bottom of the page",
        middle is not None and abs(middle - expected["middle_px"]) <= expected["middle_tolerance_px"],
        f"the ink of page 1 from {rows} px, its middle at {middle} px, the page's at {expected['middle_px']} px",
    )


def edge_ink(path, band):
    """The dark pixels of the page image `path` in the band from `band[0]` to `band[1]` pixels
    from each edge of the page, over the middle half of each side: top, right, bottom, left."""
    image = Image.open(path).convert("L").point(lambda value: 255 if value < 128 else 0)
    width, height = image.size
    near, far = band
    boxes = (
        (width // 4, near, 3 * width // 4, far),
        (width - far, height // 4, width - near, 3 * height // 4),
        (width // 4, height - far, 3 * width // 4, height - near),
        (near, height // 4, far, 3 * height // 4),
    )
    return [sum(1 for value in image.crop(box).getdata() if value) for box in boxes]


def border_lines(path, band):
    """For each side of the page image `path` (top, right, bottom, left), how much of it a line
    in the band from `band[0]` to `band[1]` pixels from its edge covers, and how wide the strip
    of the band's dark pixels is: the share of the places along the side, between the band's
    inner ends, at which the band has a dark pixel, and the pixels from the strip's first row
    (column for the left and right sides) to its last."""
    image = Image.open(path).convert("L").point(lambda value: 255 if value < 128 else 0)
    width, height = image.size
    near, far = band
    boxes = (
        (far, near, width - far, far),
        (width - far, far, width - near, height - far),
        (far, height - far, width - far, height - near),
        (near, far, far, height - far),
    )
    found = []
    for side, box in enumerate(boxes):
        crop = image.crop(box)
        if side % 2:
            crop = crop.transpose(Image.Transpose.ROTATE_90)
        pixels = crop.load()
        along, across = crop.size
        covered = sum(1 for x in range(along) if any(pixels[x, y] for y in range(across)))
        strip = [y for y in range(across) if any(pixels[x, y] for x in range(along))]
        found.append((
            round(covered / along, 3) if along else 0.0,
            strip[-1] - strip[0] + 1 if strip else 0,
        ))
    return found


def first_page_border(checks, expected, docx, folder):
    """The border is printed around the first page only: on page 1 an unbroken line along each
    side in the band of `band_px`, and on the other pages no dark pixel in those bands."""
    images = page_images(docx, folder)
    found = {number: edge_ink(path, expected["band_px"]) for number, path in sorted(images.items())}
    lines = border_lines(images[1], expected["band_px"]) if 1 in images else []
    checks.add(
        "the page border is printed around the first page, as an unbroken line on each of its four sides",
        len(lines) == 4 and all(share >= 0.98 and 0 < strip <= 8 for share, strip in lines),
        f"the share of each side of page 1 that a line covers, and the strip of its dark pixels in pixels: {lines}",
    )
    checks.add(
        "the page border is printed on no other page",
        len(found) == expected["pages"] and not any(sum(ink) for number, ink in found.items() if number > 1),
        f"dark pixels near the top, right, bottom and left edges of each page: {found}",
    )


def color_mask(image, color):
    """The mask of the pixels of the RGB image `image` within COLOR_TOLERANCE of the color
    `color`, six hexadecimal digits: 255 at those pixels, 0 elsewhere."""
    target = [int(color[index:index + 2], 16) for index in (0, 2, 4)]
    masks = [
        band.point(lambda value, wanted=wanted: 255 if abs(value - wanted) <= COLOR_TOLERANCE else 0)
        for band, wanted in zip(image.split(), target)
    ]
    return ImageChops.multiply(ImageChops.multiply(masks[0], masks[1]), masks[2])


def row_fills(path, header_fill, band_fill, count):
    """The fills of the first `count` rows of the body of the table on the page image `path`, as
    "band", "none" or another word, or None when the page has no header row of the fill
    `header_fill`. The header row is the first line of pixels with a third of the page's width
    in its fill; the rows are read down the column of pixels two inside the header's fill at the
    left, and again two inside it at the right, as runs of one fill between the lines of the
    borders, a run as tall as several rows standing for that many rows of one fill. When the two
    readings differ, the rows are not shaded across, and the fills are both readings, as text."""
    image = Image.open(path).convert("RGB")
    width, height = image.size
    header = color_mask(image, header_fill)
    top = next(
        (y for y in range(height) if header.crop((0, y, width, y + 1)).histogram()[255] > width // 3),
        None,
    )
    if top is None:
        return None
    box = header.crop((0, top, width, top + 1)).getbbox()
    band = color_mask(image, band_fill)

    def read_down(x):
        kinds = []
        for y in range(top, height):
            if header.getpixel((x, y)):
                kinds.append("header")
            elif band.getpixel((x, y)):
                kinds.append("band")
            elif min(image.getpixel((x, y))) >= 255 - COLOR_TOLERANCE:
                kinds.append("none")
            else:
                kinds.append("line")
        runs = []
        for kind in kinds:
            if runs and runs[-1][0] == kind:
                runs[-1][1] += 1
            else:
                runs.append([kind, 1])
        runs = [run for run in runs if run[0] != "line" and run[1] >= MIN_ROW_PX]
        if not runs or runs[0][0] != "header":
            return None
        step = runs[0][1] + 1
        rows = []
        for kind, length in runs[1:]:
            rows.extend([kind] * max(1, round((length + 1) / step)))
        return rows[:count]

    left, right = read_down(box[0] + 2), read_down(box[2] - 3)
    return left if left == right else f"left {left}, right {right}"


def banded_rows(checks, expected, docx, folder):
    images = page_images(docx, folder)
    shaded = expected["shaded"]
    found = row_fills(images[1], expected["header_fill"], expected["band_fill"], len(shaded)) if 1 in images else None
    want = ["band" if row else "none" for row in shaded]
    checks.add(
        "the rows of the table are shaded as in the start, the shifts of every other day",
        found == want,
        f"the fills of the rows on page 1: {found}, wanted: {want}",
    )


def cell_text(cell):
    """The text of the table cell `cell`: the text of each of its paragraphs, one per line."""
    return "\n".join(paragraph_text(paragraph) for paragraph in cell.findall(W + "p"))


def kept_page_parts(checks, tests, expected, docx):
    """The check that each section of `docx` prints the headers and footers of the start's
    section (`printed_parts`), in a document with the start's sections."""
    start = os.path.join(tests, "start", expected["start"])
    found = [
        (printed_parts(path, "header"), printed_parts(path, "footer")) for path in (start, docx)
    ]
    checks.add(
        "the pages print the start's headers and footers",
        found[0] == found[1],
        f"the texts of the headers and footers by section: {found[1][0][:2]}, {found[1][1][:2]}",
    )


def one_table(checks, expected, tests, docx, out):
    """The checks of checklist, inventory, rota and open-day: the body has one table, whose cells hold the
    start's text with the one change, an empty last paragraph of a cell being no text, the pages
    print the start's headers and footers, and the document has the start's pages."""
    tables_hold(checks, [expected["rows"]], docx)
    kept_page_parts(checks, tests, expected, docx)
    checks.add(
        f"the document is on {expected['pages']} page",
        out["page_count"] == expected["pages"],
        f"{out['page_count']} pages",
    )


def table_texts(docx):
    """The texts of the cells of each table of the body of `docx`, row by row, an empty last
    paragraph of a cell being no text."""
    body = ET.fromstring(part(docx, "word/document.xml")).find(W + "body")
    return [
        [[cell_text(cell).rstrip("\n") for cell in row.findall(W + "tc")]
         for row in table.findall(W + "tr")]
        for table in body if table.tag == W + "tbl"
    ]


def kept_tables(checks, tests, expected, docx):
    """The checks that the body's tables hold the start's text (`tables_hold`)."""
    tables_hold(checks, table_texts(os.path.join(tests, "start", expected["start"])), docx,
                changed=False)


def tables_hold(checks, wanted, docx, changed=True):
    """The checks that the body has as many tables as `wanted`, a list of each table's rows of
    cell texts, and that their cells hold those texts (`table_texts`), the start's with one
    change when `changed`."""
    body = ET.fromstring(part(docx, "word/document.xml")).find(W + "body")
    tables = [child for child in body if child.tag == W + "tbl"]
    one = len(wanted) == 1
    if checks.add(
        "the body has one table" if one else f"the body has {len(wanted)} tables",
        len(tables) == len(wanted),
        f"{len(tables)} tables",
    ):
        found = table_texts(docx)
        differ = [
            (number, a, b)
            for number, (rows, wanted_rows) in enumerate(zip(found, wanted), 1)
            for a, b in zip(wanted_rows, rows) if a != b
        ]
        first = differ[0] if differ else None
        counts = [len(rows) for rows in found]
        wanted_counts = [len(rows) for rows in wanted]
        if one:
            detail = f"{counts[0]} rows, {wanted_counts[0]} wanted; first change: {first[1:] if first else None}"
        else:
            detail = f"rows {counts}, {wanted_counts} wanted; first change: {first}"
        change = ", with the one change" if changed else ""
        checks.add(
            f"the table holds the start's text{change}" if one
            else f"the tables hold the start's text{change}",
            found == wanted,
            detail,
        )


def codebook(checks, expected, tests, docx, out, folder):
    """The tables of the codebook hold the start's text with the new label, the codebook has the
    start's pages, and the lines of ink of every page lie where the start's do, on Word's pages (with
    PDF_PAGES) or on F-Office's."""
    tables_hold(checks, expected["tables"], docx)
    kept_page_parts(checks, tests, expected, docx)
    checks.add(
        f"the document has the start's {expected['pages']} pages",
        out["page_count"] == expected["pages"],
        f"{out['page_count']} pages",
    )
    same_ink(checks, expected, tests, docx, folder, last=None)


def contents_number(lines, heading):
    """The page number of the line of `lines` for `heading`: the line that starts with the
    heading and goes on with only tabs, spaces, dots and other leaders before a number at its
    end, with at least one of them when the heading ends in a digit. None without such a line."""
    for text in lines:
        if not text.startswith(heading):
            continue
        found = re.fullmatch(r"([\s.\u2026\u00b7_-]*)(\d+)\s*", text[len(heading):])
        if found and (found.group(1) or not heading[-1:].isdigit()):
            return int(found.group(2))
    return None


def note_texts(docx):
    """The texts of the footnotes and endnotes of `docx`, white space joined, in the order of
    their references in the main part, outside the content of a drawing."""
    found = []
    for name, tag in (("word/footnotes.xml", "footnote"), ("word/endnotes.xml", "endnote")):
        try:
            notes = {
                note.get(W + "id"): " ".join(text_of(note).split())
                for note in ET.fromstring(part(docx, name)).iter(W + tag)
            }
        except KeyError:
            notes = {}
        body = ET.fromstring(part(docx, "word/document.xml")).find(W + "body")
        found += [
            notes.get(reference.get(W + "id"))
            for reference in body.iter(W + f"{tag}Reference")
        ]
    return found


def paper_contents(checks, expected, tests, docx, out):
    """The headings of the sections each start a page, the line of the contents list for each
    heading (`contents_number`) gives the heading's first page, on Word's pages (with PDF_PAGES)
    or on F-Office's, and the footnotes and endnotes keep the start's text."""
    blocks = text_blocks(out)
    squashed = ["".join(block.get("text", "").split()) for block in blocks]
    lines = texts(docx)
    late, wrong = [], []
    for heading in expected["sections"]:
        wanted = "".join(heading.split())
        at = squashed.index(wanted) if wanted in squashed else None
        pages = blocks[at].get("pages") if at is not None else None
        first = pages["first"] if pages else None
        before = next((block["pages"] for block in reversed(blocks[:at]) if block.get("pages")), None) if at else None
        if first is None or (before is not None and before["last"] >= first):
            late.append((heading, first, before["last"] if before else None))
        printed = contents_number(lines, heading)
        if first is None or printed != first:
            wrong.append((heading, first, printed))
    checks.add(
        "each section starts a new page",
        not late,
        f"headings, their first page and the last page of the text before them: {late[:4]}",
    )
    checks.add(
        "each page number of the contents list is the page on which its section starts",
        not wrong,
        f"headings, their first page and the number of the contents list: {wrong[:4]}",
    )
    start = note_texts(os.path.join(tests, "start", expected["start"]))
    now = note_texts(docx)
    differ = [(index, was, found) for index, (was, found) in enumerate(zip(start, now)) if was != found]
    checks.add(
        "the footnotes and endnotes keep the start's text",
        len(start) == len(now) and not differ,
        f"{len(start)} notes at the start, {len(now)} now; differ: {differ[:2]}",
    )


def chart_labels(docx):
    """The labels of the text boxes of the body of `docx`, in the order of the file: the texts of
    each text box's paragraphs joined by line breaks, from the text boxes of DrawingML
    (wps:txbx) and not from the copies of their VML fallback."""
    body = ET.fromstring(part(docx, "word/document.xml")).find(W + "body")
    return [
        "\n".join(paragraph_text(paragraph) for paragraph in box.iter(W + "p"))
        for box in body.iter(WPS + "txbx")
    ]


def org_chart(checks, expected, tests, docx, out, folder):
    """The labels of the chart's boxes, in the order of the file, are the start's with the
    department's new name, the page
    is one, and its lines of ink lie where the start's do (`same_lines`), on Word's pages (with
    PDF_PAGES) or on F-Office's: the lines of the chart join its boxes into one line of ink, the
    title and each line of the notes are lines of their own."""
    labels = chart_labels(docx)
    wanted = expected["labels"]
    missing = [label for label in wanted if label not in labels]
    other = [label for label in labels if label not in wanted]
    moved = [(index, label) for index, (label, start) in enumerate(zip(labels, wanted)) if label != start]
    checks.add(
        "the chart's boxes have the start's labels, each in its own box, with the department's new name",
        labels == wanted,
        f"{len(labels)} boxes; labels missing: {missing[:3]}; other labels: {other[:3]}; "
        f"boxes of another label: {moved[:3]}",
    )
    checks.add("the document has one page", out["page_count"] == 1, f"{out['page_count']} pages")
    kept_page_parts(checks, tests, expected, docx)
    same_ink(checks, expected, tests, docx, folder)


# The height from which a line of ink is a table, a chart or a picture rather than a line of
# text, in pixels at 96 dots per inch, for the comparison of the lines that cross it.
BLOCK_PX = 48


def same_columns(a, b, path_a, path_b):
    """Whether the lines of ink `a` of the page image `path_a` and `b` of `path_b`, which lie in
    the same places, have the same lines from top to bottom inside each line of ink that is
    BLOCK_PX high or more (`column_lines`), such as the borders between a table's columns, within
    TOLERANCE_PX: the first that differs, or None."""
    for index, (one, two) in enumerate(zip(a, b)):
        if one[1] - one[0] < BLOCK_PX:
            continue
        first = column_lines(path_a, (one[2], one[0], one[3], one[1]), "FFFFFF")
        second = column_lines(path_b, (two[2], two[0], two[3], two[1]), "FFFFFF")
        if len(first) != len(second) or any(
            abs(left - right) > TOLERANCE_PX for left, right in zip(first, second)
        ):
            return f"line {index + 1}: lines across it at {first} px at the start, {second} now"
    return None


def same_ink(checks, expected, tests, docx, folder, first=1, last=1, columns=False, ends=True):
    """The check that the lines of ink of the pages `first` to `last` of `docx`, or to the
    start's last page when `last` is None, lie where the start's do (`same_lines`, with their
    ends only with `ends`), and with
    `columns` that the lines across each table, chart or picture do too (`same_columns`), on
    Word's pages (with PDF_PAGES) or on F-Office's, with page images in `folder`."""
    start = os.path.join(tests, "start", expected["start"])
    pages = []
    for name, path in (("start", start), ("out", docx)):
        images = os.path.join(folder, f"{name}-pages")
        os.makedirs(images, exist_ok=True)
        pages.append(page_images(path, images))
    numbers = [number for number in sorted(pages[0]) if number >= first and (last is None or number <= last)]
    differs = None
    for number in numbers:
        if number not in pages[0] or number not in pages[1]:
            differs = f"no page {number}"
            break
        lines = [ink_lines(found[number]) for found in pages]
        found = same_lines(*lines, ends=ends)
        if found is None and columns:
            found = same_columns(*lines, pages[0][number], pages[1][number])
        if found is not None:
            differs = f"page {number}: {found}"
            break
    if first == 1 and last is None:
        where = "every page"
    elif first == last:
        where = f"page {first}"
    else:
        where = f"pages {first} to {'the last' if last is None else last}"
    across = ", and of the lines across its tables," if columns else ""
    rows = "" if ends else " from top to bottom"
    checks.add(
        f"the lines of ink of {where}{across} lie{rows} where the start's do", differs is None, differs,
    )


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


def edited(checks, expected, tests, app, folder):
    """The checks of a task that changes a document: those of every task, then the task's own."""
    docx, out = common(checks, expected, tests, app)
    task = expected["task"]
    if expected.get("kind") == KEPT_PAGES:
        kept_pages(checks, expected, tests, docx)
    elif expected.get("kind") == KEPT_TOGETHER:
        kept_together(checks, expected, tests, docx)
    elif expected.get("kind") == FEWER_PAGES:
        fewer_pages(checks, expected, tests, docx)
    elif expected.get("kind") == COMMENTED:
        commented(checks, expected, tests, docx)
    elif task == "full-width-table":
        full_width_table(checks, expected, docx, out, folder)
    elif task == "image-placement":
        image_placement(checks, expected, tests, docx, out, folder)
    elif task == "page-flow":
        page_flow(checks, expected, tests, docx, out, folder)
    elif task == "landscape-table":
        landscape_table(checks, expected, tests, docx, out, folder)
    elif task == "review-changes":
        review_changes(checks, expected, docx)
    elif task == "converted-report":
        converted_report(checks, expected, tests, docx, out)
    elif task == "blank-page":
        blank_page(checks, expected, tests, docx, out)
    elif task == "numbered-steps":
        numbered_steps(checks, expected, docx, out)
    elif task == "line-references":
        line_references(checks, expected, tests, docx, folder)
    elif task == "page-references":
        page_references(checks, expected, docx, out)
    elif task == "findings-page":
        findings_page(checks, expected, tests, docx, out)
    elif task == "footnote-marks":
        footnote_marks(checks, expected, docx)
    elif task == "running-head":
        running_head(checks, expected, docx, out)
    elif task == "title-page":
        title_page(checks, expected, tests, docx, out, folder)
    elif task == "page-footer":
        page_footer(checks, expected, docx, out)
    elif task == "first-page-border":
        first_page_border(checks, expected, docx, folder)
    elif task == "checklist":
        one_table(checks, expected, tests, docx, out)
        same_ink(checks, expected, tests, docx, folder, columns=True)
    elif task == "inventory":
        one_table(checks, expected, tests, docx, out)
    elif task == "rota":
        one_table(checks, expected, tests, docx, out)
        banded_rows(checks, expected, docx, folder)
    elif task == "paper-contents":
        paper_contents(checks, expected, tests, docx, out)
    elif task == "org-chart":
        org_chart(checks, expected, tests, docx, out, folder)
    elif task == "open-day":
        one_table(checks, expected, tests, docx, out)
        same_ink(checks, expected, tests, docx, folder, columns=True)
    elif task == "codebook":
        codebook(checks, expected, tests, docx, out, folder)
    else:
        checks.add("the task is known", False, task)


def main():
    tests, app, logs = sys.argv[1:4]
    with open(os.path.join(tests, "expected.json"), encoding="utf-8") as file:
        expected = json.load(file)
    if PDF_PAGES:
        with tempfile.TemporaryDirectory() as folder:
            if want_pages(expected, tests, app, folder):
                sys.exit(WANTED)
    checks = Checks()
    try:
        with tempfile.TemporaryDirectory() as folder:
            if expected.get("kind") == "question":
                question(checks, expected, app)
            else:
                edited(checks, expected, tests, app, folder)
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
