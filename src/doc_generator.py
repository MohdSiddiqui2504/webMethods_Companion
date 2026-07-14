"""
doc_generator.py
================
Converts structured text content into a Word document (.docx)
matching the processPurchaseOrder Developer Guide template style.

Template colours (extracted from reference .docx):
  BLUE_DARK   = 1F3864  — title text, H1 text
  BLUE_MED    = 2E75B6  — H1 bottom border, H2 text, table header
  BLUE_LIGHT  = EDF3FB  — alternating table row tint
  BLUE_HEADER = D6E4F7  — table header cell background
  GREY_TEXT   = 555555  — subtitle / secondary body text

Usage:
  pip install python-docx
  python doc_generator.py

Customise DOCUMENT_DATA at the bottom to change content.
"""

from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ── Palette ──────────────────────────────────────────────────────────────────
BLUE_DARK   = RGBColor(0x1F, 0x38, 0x64)
BLUE_MED    = RGBColor(0x2E, 0x75, 0xB6)
GREY_TEXT   = RGBColor(0x55, 0x55, 0x55)
BLACK       = RGBColor(0x00, 0x00, 0x00)
WARN_TEXT   = RGBColor(0xB4, 0x53, 0x09)

# ── OOXML pPr element order (per CT_PPrBase schema) ───────────────────────────
# Elements must appear in this order inside <w:pPr>
PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
    "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE",
    "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid",
    "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap",
    "jc", "textDirection", "textAlignment", "textboxTightWrap",
    "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange",
]


def _ppr_insert(pPr, element):
    """Insert *element* into *pPr* at the correct schema position."""
    tag_local = element.tag.split("}")[-1]          # strip namespace
    try:
        target_idx = PPR_ORDER.index(tag_local)
    except ValueError:
        pPr.append(element)
        return

    # Remove existing element with same tag first
    existing = pPr.find(qn(f"w:{tag_local}"))
    if existing is not None:
        pPr.remove(existing)

    # Find the right insertion point
    children = list(pPr)
    insert_pos = len(children)  # default: append
    for i, child in enumerate(children):
        child_local = child.tag.split("}")[-1]
        try:
            child_idx = PPR_ORDER.index(child_local)
        except ValueError:
            continue
        if child_idx > target_idx:
            insert_pos = i
            break

    pPr.insert(insert_pos, element)


# ── Low-level XML helpers ─────────────────────────────────────────────────────

def set_para_spacing(para, before=0, after=0):
    pPr = para._p.get_or_add_pPr()
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), str(before))
    spacing.set(qn("w:after"), str(after))
    _ppr_insert(pPr, spacing)


# Correct child order inside pBdr per OOXML schema
PBDR_ORDER = ["top", "left", "bottom", "right", "between", "bar"]


def _pbdr_insert(pBdr, element):
    """Insert border element into pBdr in correct schema order."""
    tag_local = element.tag.split("}")[-1]
    try:
        target_idx = PBDR_ORDER.index(tag_local)
    except ValueError:
        pBdr.append(element)
        return
    existing = pBdr.find(qn(f"w:{tag_local}"))
    if existing is not None:
        pBdr.remove(existing)
    children = list(pBdr)
    insert_pos = len(children)
    for i, child in enumerate(children):
        child_local = child.tag.split("}")[-1]
        try:
            if PBDR_ORDER.index(child_local) > target_idx:
                insert_pos = i
                break
        except ValueError:
            continue
    pBdr.insert(insert_pos, element)


def _get_or_create_pbdr(para):
    pPr = para._p.get_or_add_pPr()
    pBdr = pPr.find(qn("w:pBdr"))
    if pBdr is None:
        pBdr = OxmlElement("w:pBdr")
        _ppr_insert(pPr, pBdr)
    return pBdr


def set_para_bottom_border(para, color_hex="2E75B6", size="6"):
    pBdr = _get_or_create_pbdr(para)
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:color"), color_hex)
    bottom.set(qn("w:sz"), size)
    bottom.set(qn("w:space"), "1")
    _pbdr_insert(pBdr, bottom)


def set_para_left_border(para, color_hex="2E75B6", size="8"):
    pBdr = _get_or_create_pbdr(para)
    left = OxmlElement("w:left")
    left.set(qn("w:val"), "single")
    left.set(qn("w:color"), color_hex)
    left.set(qn("w:sz"), size)
    left.set(qn("w:space"), "4")
    _pbdr_insert(pBdr, left)


def set_para_shading(para, fill_hex: str):
    pPr = para._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    _ppr_insert(pPr, shd)


def set_para_indent(para, left=720):
    pPr = para._p.get_or_add_pPr()
    ind = OxmlElement("w:ind")
    ind.set(qn("w:left"), str(left))
    _ppr_insert(pPr, ind)


def set_para_align(para, align="center"):
    pPr = para._p.get_or_add_pPr()
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), align)
    _ppr_insert(pPr, jc)


def add_run(para, text: str, font_name="Arial", size_pt=10,
            bold=False, italic=False, color: RGBColor = None):
    """Add a formatted run to a paragraph."""
    run = para.add_run(text)
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bool(bold)
    run.italic = bool(italic)
    if color:
        run.font.color.rgb = color
    # Set all font variants
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), font_name)


def style_cell(cell, width_dxa: int, fill_hex: str,
               border_color="CCCCCC", border_size="1",
               margins=(80, 120, 80, 120), valign="center"):
    """
    Rebuild tcPr in correct OOXML schema order:
      tcW → tcBorders → shd → tcMar → vAlign
    """
    tc = cell._tc
    old = tc.find(qn("w:tcPr"))
    if old is not None:
        tc.remove(old)
    tcPr = OxmlElement("w:tcPr")
    tc.insert(0, tcPr)

    # 1. tcW
    tcW = OxmlElement("w:tcW")
    tcW.set(qn("w:type"), "dxa")
    tcW.set(qn("w:w"), str(width_dxa))
    tcPr.append(tcW)

    # 2. tcBorders (must precede shd)
    tcBorders = OxmlElement("w:tcBorders")
    for side in ("top", "left", "bottom", "right"):
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:color"), border_color)
        b.set(qn("w:sz"), border_size)
        tcBorders.append(b)
    tcPr.append(tcBorders)

    # 3. shd
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tcPr.append(shd)

    # 4. tcMar
    tcMar = OxmlElement("w:tcMar")
    for side, val in zip(("top", "left", "bottom", "right"), margins):
        m_el = OxmlElement(f"w:{side}")
        m_el.set(qn("w:type"), "dxa")
        m_el.set(qn("w:w"), str(val))
        tcMar.append(m_el)
    tcPr.append(tcMar)

    # 5. vAlign
    vAlignEl = OxmlElement("w:vAlign")
    vAlignEl.set(qn("w:val"), valign)
    tcPr.append(vAlignEl)


# ── High-level builder functions ──────────────────────────────────────────────

def add_heading1(doc: Document, text: str):
    """Bold dark-blue, 15pt Arial, bottom border. Matches H1 in template."""
    para = doc.add_paragraph()
    set_para_spacing(para, before=300, after=120)
    set_para_bottom_border(para, color_hex="2E75B6", size="6")
    add_run(para, text, font_name="Arial", size_pt=15, bold=True, color=BLUE_DARK)
    return para


def add_heading2(doc: Document, text: str):
    """Bold medium-blue, 12pt Arial. Matches H2 in template."""
    para = doc.add_paragraph()
    set_para_spacing(para, before=200, after=80)
    add_run(para, text, font_name="Arial", size_pt=12, bold=True, color=BLUE_MED)
    return para


def add_heading3(doc: Document, text: str):
    """Bold dark-blue, 11pt Arial."""
    para = doc.add_paragraph()
    set_para_spacing(para, before=160, after=60)
    add_run(para, text, font_name="Arial", size_pt=11, bold=True, color=BLUE_DARK)
    return para


def add_paragraph(doc: Document, text: str,
                  bold=False, italic=False,
                  color: RGBColor = None,
                  before=80, after=80):
    para = doc.add_paragraph()
    set_para_spacing(para, before=before, after=after)
    add_run(para, text, font_name="Arial", size_pt=10,
            bold=bool(bold), italic=bool(italic), color=color or BLACK)
    return para


def add_bullet(doc: Document, text: str, level: int = 0, bold=False):
    """
    Bullet list item.
      level 0 → •  (left indent 720)
      level 1 → –  (left indent 1080, sub-bullet)
    """
    para = doc.add_paragraph(style="List Paragraph")
    set_para_spacing(para, before=60, after=60)
    indent_val = 720 + level * 360
    set_para_indent(para, left=indent_val)
    bullet_char = "•" if level == 0 else "–"
    add_run(para, f"{bullet_char}  {text}", font_name="Arial",
            size_pt=10, bold=bool(bold), color=BLACK)
    return para


def add_warning(doc: Document, text: str):
    """⚠ Warning callout — amber background, left bar, bold prefix."""
    para = doc.add_paragraph()
    # Build pPr in order: pBdr → shd → spacing → ind
    set_para_bottom_border(para)          # ensures pBdr exists first
    set_para_left_border(para, color_hex="F9A825", size="8")
    set_para_shading(para, "FFF8E1")
    set_para_spacing(para, before=100, after=100)
    set_para_indent(para, left=400)
    add_run(para, "⚠  Warning: ", font_name="Arial", size_pt=10,
            bold=True, color=WARN_TEXT)
    add_run(para, text, font_name="Arial", size_pt=10,
            italic=True, color=WARN_TEXT)
    return para


def add_note(doc: Document, text: str):
    """📌 Note callout — light blue background, left bar."""
    para = doc.add_paragraph()
    set_para_left_border(para, color_hex="2E75B6", size="8")
    set_para_shading(para, "EBF3FB")
    set_para_spacing(para, before=100, after=100)
    set_para_indent(para, left=400)
    add_run(para, "📌  Note: ", font_name="Arial", size_pt=10,
            bold=True, color=BLUE_MED)
    add_run(para, text, font_name="Arial", size_pt=10,
            italic=True, color=BLUE_DARK)
    return para


def add_code_block(doc: Document, text: str):
    """Monospace code block — Courier New on light grey."""
    para = doc.add_paragraph()
    set_para_shading(para, "F0F4F8")
    set_para_spacing(para, before=40, after=40)
    set_para_indent(para, left=400)
    add_run(para, text, font_name="Courier New", size_pt=9, color=BLACK)
    return para


def add_divider(doc: Document):
    """Thin blue horizontal rule."""
    para = doc.add_paragraph()
    set_para_spacing(para, before=80, after=80)
    pPr = para._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:color"), "2E75B6")
    bottom.set(qn("w:sz"), "4")
    bottom.set(qn("w:space"), "1")
    pBdr.append(bottom)
    _ppr_insert(pPr, pBdr)


def add_table(doc: Document,
              headers: list,
              rows: list,
              col_widths_inches: list,
              header_bg="D6E4F7",
              alt_row_bg="EDF3FB"):
    """
    Styled table matching the reference template.

    Parameters
    ----------
    headers           : column header strings
    rows              : list of row data lists
    col_widths_inches : width per column in inches (should sum <= 8.6)
    header_bg         : hex fill for header row       (default D6E4F7)
    alt_row_bg        : hex fill for alternating rows (default EDF3FB)
    """
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"

    # Header row
    for i, header_text in enumerate(headers):
        cell = table.rows[0].cells[i]
        style_cell(cell, int(col_widths_inches[i] * 1440),
                   header_bg, border_color="AABBCC")
        para = cell.paragraphs[0]
        para.clear()
        set_para_spacing(para, before=0, after=0)
        add_run(para, header_text, font_name="Arial", size_pt=10,
                bold=True, color=BLUE_DARK)

    # Data rows
    for ri, row_data in enumerate(rows):
        row = table.add_row()
        bg = alt_row_bg if ri % 2 == 1 else "FFFFFF"
        for ci, cell_text in enumerate(row_data):
            cell = row.cells[ci]
            style_cell(cell, int(col_widths_inches[ci] * 1440),
                       bg, border_color="CCCCCC")
            para = cell.paragraphs[0]
            para.clear()
            set_para_spacing(para, before=0, after=0)
            add_run(para, cell_text, font_name="Arial",
                    size_pt=10, bold=False, color=BLACK)
    return table


def add_metadata_table(doc: Document, rows: list):
    """
    Centred 2-column metadata table for the title page.
    Even rows = white, odd rows = EDF3FB.
    """
    table = doc.add_table(rows=len(rows), cols=2)
    table.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for ri, (label, value) in enumerate(rows):
        bg = "FFFFFF" if ri % 2 == 0 else "EDF3FB"
        for ci, (text, is_label) in enumerate([(label, True), (value, False)]):
            cell = table.rows[ri].cells[ci]
            w_dxa = 3000 if ci == 0 else 6960
            style_cell(cell, w_dxa, bg, border_color="CCCCCC")
            para = cell.paragraphs[0]
            para.clear()
            set_para_spacing(para, before=0, after=0)
            add_run(para, text, font_name="Arial", size_pt=10,
                    bold=bool(is_label), color=BLACK)
    return table


def add_title_page(doc: Document, title: str, service_name: str,
                   subtitle: str, metadata: list):
    """
    Title page matching the reference template:
      spacers → main title → service name (Courier New) → subtitle → metadata table → page break
    """
    for _ in range(2):
        sp = doc.add_paragraph()
        set_para_spacing(sp, before=60, after=60)

    # Main title
    tp = doc.add_paragraph()
    set_para_align(tp, "center")
    set_para_spacing(tp, before=480, after=160)
    add_run(tp, title, font_name="Arial", size_pt=22, bold=True, color=BLUE_DARK)

    # Service name (Courier New)
    sp2 = doc.add_paragraph()
    set_para_align(sp2, "center")
    set_para_spacing(sp2, before=80, after=200)
    add_run(sp2, service_name, font_name="Courier New", size_pt=16,
            bold=True, color=BLUE_MED)

    # Subtitle
    sub = doc.add_paragraph()
    set_para_align(sub, "center")
    set_para_spacing(sub, before=0, after=480)
    add_run(sub, subtitle, font_name="Arial", size_pt=11, color=GREY_TEXT)

    add_metadata_table(doc, metadata)
    doc.add_page_break()


# ── Document assembler ────────────────────────────────────────────────────────

def build_document(data: dict, output_path: str):
    """
    Build the complete Word document from a data dictionary.

    data dict keys
    --------------
    title    : str          — main title on title page
    service  : str          — service name (shown in Courier New)
    subtitle : str          — subtitle / platform note
    metadata : list of (label, value) tuples
    sections : list of section dicts, each with:
        heading  : str      — H1 section heading
        content  : list of block dicts

    Block types
    -----------
    {"type": "paragraph", "text": str,  "bold": bool, "italic": bool}
    {"type": "heading2",  "text": str}
    {"type": "heading3",  "text": str}
    {"type": "bullet",    "text": str,  "level": int (0 or 1)}
    {"type": "warning",   "text": str}
    {"type": "note",      "text": str}
    {"type": "code",      "text": str}
    {"type": "divider"}
    {"type": "spacer"}
    {"type": "table",
     "headers":    [str, ...],
     "rows":       [[str, ...], ...],
     "col_widths": [float, ...]}          # inches, should sum <= 8.6
    """
    doc = Document()

    # Page setup — US Letter, 0.9" side margins
    section = doc.sections[0]
    section.page_width    = Inches(8.5)
    section.page_height   = Inches(11)
    section.left_margin   = Inches(0.9)
    section.right_margin  = Inches(0.9)
    section.top_margin    = Inches(0.75)
    section.bottom_margin = Inches(0.75)

    add_title_page(doc, data["title"], data["service"],
                   data["subtitle"], data["metadata"])

    for sec in data["sections"]:
        add_heading1(doc, sec["heading"])
        for block in sec.get("content", []):
            btype = block.get("type", "paragraph")
            if btype == "paragraph":
                add_paragraph(doc, block["text"],
                              bold=block.get("bold", False),
                              italic=block.get("italic", False))
            elif btype == "heading2":
                add_heading2(doc, block["text"])
            elif btype == "heading3":
                add_heading3(doc, block["text"])
            elif btype == "bullet":
                add_bullet(doc, block["text"],
                           level=block.get("level", 0),
                           bold=block.get("bold", False))
            elif btype == "warning":
                add_warning(doc, block["text"])
            elif btype == "note":
                add_note(doc, block["text"])
            elif btype == "code":
                add_code_block(doc, block["text"])
            elif btype == "table":
                add_table(doc,
                          headers=block["headers"],
                          rows=block["rows"],
                          col_widths_inches=block["col_widths"])
            elif btype == "divider":
                add_divider(doc)
            elif btype == "spacer":
                sp = doc.add_paragraph()
                set_para_spacing(sp, before=60, after=60)

    doc.save(output_path)
    # Fix python-docx omitting w:zoom/@w:percent in settings.xml
    import zipfile, shutil, os, re
    tmp = output_path + ".tmp"
    with zipfile.ZipFile(output_path, 'r') as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == 'word/settings.xml':
                xml = data.decode('utf-8')
                xml = xml.replace('<w:zoom w:val=', '<w:zoom w:percent="100" w:val=')
                data = xml.encode('utf-8')
            zout.writestr(item, data)
    os.replace(tmp, output_path)
    print(f"✅  Saved: {output_path}")


# ── Sample document data (processPurchaseOrder Developer Guide) ───────────────
# Replace / extend this dict with your own content.

DOCUMENT_DATA = {
    "title":    "Developer Implementation Guide",
    "service":  "processPurchaseOrder",
    "subtitle": "Platform-agnostic rebuild guide for .NET Core, Logic Apps, or any integration platform",
    "metadata": [
        ("Original Platform",  "webMethods Integration Server"),
        ("Original Package",   "Demo_PurchaseOrder"),
        ("Service",            "Demo_PurchaseOrder.services:processPurchaseOrder"),
        ("Target Platforms",   ".NET Core / Azure Logic Apps / Any"),
        ("Date",               "March 2026"),
    ],
    "sections": [
        {
            "heading": "1. What This Service Does",
            "content": [
                {"type": "paragraph",
                 "text": "Receives a Purchase Order input document, decodes its Base64-encoded payment terms, "
                         "compares two string fields as a routing decision, runs a normalisation and validation "
                         "pipeline, and returns a structured response document."},
                {"type": "paragraph", "text": "Three core concerns:", "bold": True},
                {"type": "bullet",
                 "text": "Decode & convert: Base64-decode paymentTerms; convert resulting bytes to a UTF-8 string"},
                {"type": "bullet",
                 "text": "Route: compare deliveryAddress vs notes — use result (isEqual) to branch into different calculation paths"},
                {"type": "bullet",
                 "text": "Normalise & validate: call mapPurchaseOrder pipeline "
                         "(normalizeOrder → parseDateAndTime → validateOrder) and return po_out response"},
                {"type": "warning",
                 "text": "The BRANCH logic (addInts / max / min) uses hardcoded demo values — "
                         "see Section 5 for details and recommended approach"},
                {"type": "warning",
                 "text": "normalizeOrder operates on a different document schema (docs:OrderRequest) — "
                         "verify if your platform needs this aligned to po_in"},
                {"type": "warning",
                 "text": "parseDateAndTime and validateOrder are stubs (empty flows) — "
                         "you will need to implement real logic"},
            ],
        },
        {
            "heading": "2. Input & Output",
            "content": [
                {"type": "heading2", "text": "Input (po_in — purchaseOrder_In)"},
                {"type": "table",
                 "headers": ["Field", "Type", "Notes"],
                 "col_widths": [1.8, 1.2, 5.6],
                 "rows": [
                     ["deliveryAddress",       "string",
                      "Delivery address — used as inString1 in compareStrings"],
                     ["paymentTerms",          "string",
                      "⚠ Base64-encoded — must be decoded before use"],
                     ["requestedDeliveryDate", "string",
                      "Requested delivery date (passed to parseDateAndTime stub)"],
                     ["notes",                 "string",
                      "Notes — used as inString2 in compareStrings"],
                 ]},
                {"type": "heading2", "text": "Output (po_out — purchaseOrder_Out)"},
                {"type": "table",
                 "headers": ["Field", "Type", "Notes"],
                 "col_widths": [2.8, 1.2, 4.6],
                 "rows": [
                     ["po_out.response.status",            "string", "Processing status"],
                     ["po_out.response.poNumber",          "string", "Assigned PO number"],
                     ["po_out.response.acknowledgementID", "string", "Acknowledgement ID"],
                     ["po_out.response.processedDate",     "string", "Date/time the PO was processed"],
                     ["po_out.response.message",           "string", "Human-readable result message"],
                 ]},
            ],
        },
        {
            "heading": "3. Sequence Diagram",
            "content": [
                {"type": "note",
                 "text": "Insert your sequence diagram image here. "
                         "Use doc.add_picture('diagram.png', width=Inches(6.5)) after calling build_document(), "
                         "or pass an image path in your data dict and extend the builder."},
            ],
        },
        {
            "heading": "4. Business Logic — Step by Step",
            "content": [
                {"type": "heading2", "text": "Step 1 — Initialise po_in"},
                {"type": "bullet",
                 "text": "Create a po_in object with empty string defaults for all fields"},
                {"type": "bullet",
                 "text": "Safe initialisation guard so downstream steps always have a document to work with"},

                {"type": "heading2", "text": "Step 2 — Decode paymentTerms from Base64"},
                {"type": "bullet",
                 "text": "Take po_in.paymentTerms (which arrives as a Base64-encoded string)"},
                {"type": "bullet", "text": "Base64-decode it → produces a byte array"},
                {"type": "bullet",
                 "text": "Convert the byte array to a UTF-8 string → decoded plain-text payment terms"},
                {"type": "bullet",
                 "text": "Result stored in pipeline as string "
                         "(not written back to po_in in the original — implement as needed)"},

                {"type": "heading2", "text": "Step 3 — Compare deliveryAddress vs notes"},
                {"type": "bullet",
                 "text": "Call compareStrings(inString1 = po_in.deliveryAddress, inString2 = po_in.notes)"},
                {"type": "bullet", "text": "Result: isEqual (string — \"true\" or \"false\")"},
                {"type": "bullet", "text": "This drives the BRANCH in Step 5"},
                {"type": "bullet",
                 "text": "Business meaning: in the original demo this is a routing condition — "
                         "align to your real routing rule"},

                {"type": "heading2",
                 "text": "Step 4 — Normalise & validate the order (mapPurchaseOrder pipeline)"},
                {"type": "bullet", "text": "Call normalizeOrder — performs string normalisation:"},
                {"type": "bullet", "text": "Trim whitespace from orderId and customer.name", "level": 1},
                {"type": "bullet", "text": "Lowercase customer.email",                        "level": 1},
                {"type": "bullet", "text": "Uppercase payment.currency",                      "level": 1},
                {"type": "warning",
                 "text": "normalizeOrder references docs:OrderRequest schema, not purchaseOrder_In — "
                         "align schemas in your implementation"},
                {"type": "bullet",
                 "text": "Call parseDateAndTime — currently a stub; implement real date/time parsing here"},
                {"type": "bullet",
                 "text": "Call validateOrder — currently a stub; implement real validation logic here"},
                {"type": "bullet", "text": "mapPurchaseOrder populates and returns po_out"},

                {"type": "heading2", "text": "Step 5 — Branch on isEqual"},
                {"type": "bullet", "text": "If isEqual == \"true\" (deliveryAddress matches notes):"},
                {"type": "bullet",
                 "text": "Call addInts(num1=\"12\", num2=\"21\") → value=\"33\"", "level": 1},
                {"type": "warning",
                 "text": "These are hardcoded demo values — replace with your real business calculation"},
                {"type": "bullet", "text": "If isEqual != \"true\" ($default):"},
                {"type": "bullet",
                 "text": "Calls pub.math:max() and pub.math:min() with no inputs — both are stubs",
                 "level": 1},
                {"type": "warning", "text": "Implement your real alternative-path logic here"},

                {"type": "heading2", "text": "Step 6 — Return"},
                {"type": "bullet",
                 "text": "Return po_out { response { status, poNumber, acknowledgementID, "
                         "processedDate, message } }"},

                {"type": "heading2", "text": "Step 7 — Error handling (catch)"},
                {"type": "bullet",
                 "text": "If any exception is thrown in the TRY block: capture it via getLastError()"},
                {"type": "bullet",
                 "text": "Re-throw as FAILURE with the original error message — unlike processPurchaseOrder "
                         "this service DOES propagate errors"},
            ],
        },
        {
            "heading": "5. Key Business Rules & Implementation Flags",
            "content": [
                {"type": "table",
                 "headers": ["Rule / Flag", "Detail"],
                 "col_widths": [2.4, 6.2],
                 "rows": [
                     ["paymentTerms is Base64",
                      "Always decode before use. Arrival format is base64-encoded string."],
                     ["Routing condition",
                      "isEqual = compareStrings(deliveryAddress, notes). In the demo this is a string "
                      "equality check. Replace with your real routing rule."],
                     ["addInts hardcoded values",
                      "num1=12, num2=21 are hardcoded demo values (result 33). "
                      "Replace with real calculation or remove."],
                     ["Stub services",
                      "parseDateAndTime and validateOrder have no logic. You must implement these."],
                     ["normalizeOrder schema mismatch",
                      "References docs:OrderRequest — not purchaseOrder_In. "
                      "Align this to your actual input schema."],
                     ["Errors are fatal",
                      "Unlike processEmployeeDetails, this service re-throws exceptions as FAILURE. "
                      "Errors stop the flow."],
                 ]},
            ],
        },
        {
            "heading": "6. Configuration Values",
            "content": [
                {"type": "paragraph",
                 "text": "No hardcoded external config (file paths, FTP credentials) in this service. "
                         "All values are inline or passed via po_in."},
                {"type": "table",
                 "headers": ["Item", "Notes"],
                 "col_widths": [2.4, 6.2],
                 "rows": [
                     ['addInts num1 = "12"',
                      "Hardcoded in flow — replace with real value or externalise as config"],
                     ['addInts num2 = "21"',
                      "Hardcoded in flow — replace with real value or externalise as config"],
                     ["compareStrings fields",
                      "deliveryAddress vs notes — make this a configurable routing expression if needed"],
                 ]},
            ],
        },
        {
            "heading": "7. Platform-Specific Notes",
            "content": [
                {"type": "heading2", "text": ".NET Core"},
                {"type": "bullet",
                 "text": "Use Convert.FromBase64String() for Base64 decode; "
                         "Encoding.UTF8.GetString() to convert bytes to string"},
                {"type": "bullet",
                 "text": "Use string.Equals() for the comparison "
                         "(case-sensitive by default, same as webMethods compareStrings)"},
                {"type": "bullet",
                 "text": "Implement normalizeOrder as string manipulation methods (Trim, ToLower, ToUpper)"},
                {"type": "bullet",
                 "text": "Stub parseDateAndTime / validateOrder as placeholder methods — fill in real logic"},

                {"type": "heading2", "text": "Azure Logic Apps"},
                {"type": "bullet",
                 "text": "Use a Compose + Expression for Base64 decode: "
                         "base64ToString(triggerBody()?['paymentTerms'])"},
                {"type": "bullet",
                 "text": "Use an Expression for comparison: "
                         "equals(triggerBody()?['deliveryAddress'], triggerBody()?['notes']) → isEqual"},
                {"type": "bullet",
                 "text": "Use an If condition branching on isEqual for Step 5"},
                {"type": "bullet",
                 "text": "Implement normalizeOrder steps as Expression transforms in a Compose action "
                         "(trim(), toLower(), toUpper())"},
                {"type": "bullet",
                 "text": "Use a Scope action for try/catch — configure run-after settings to catch failures"},
                {"type": "note",
                 "text": "Logic Apps will re-throw the error "
                         "(unlike processEmployeeDetails which logs and continues)"},

                {"type": "heading2", "text": "General Rules"},
                {"type": "bullet",
                 "text": "paymentTerms MUST be decoded before any downstream use"},
                {"type": "bullet",
                 "text": "The routing branch (isEqual) and the addInts calculation are demo placeholders — "
                         "clarify real business rules with your domain team"},
                {"type": "bullet",
                 "text": "Stubs (parseDateAndTime, validateOrder) must be implemented — "
                         "they are required for a production build"},
            ],
        },
        {
            "heading": "8. End-to-End Field Mapping",
            "content": [
                {"type": "paragraph",
                 "text": "This section traces every field from the raw service input (po_in) through each "
                         "processing stage to the final output (po_out) and the downstream systems it touches. "
                         "Use this as the authoritative mapping reference when re-implementing on any platform."},

                {"type": "heading2", "text": "8.1 Stage Overview"},
                {"type": "table",
                 "headers": ["Stage", "Component", "Input From", "Output To"],
                 "col_widths": [0.4, 2.1, 2.5, 3.6],
                 "rows": [
                     ["1", "Initialise po_in",
                      "Service caller",
                      "Pipeline (empty po_in with default empty strings)"],
                     ["2", "Decode paymentTerms",
                      "po_in.paymentTerms (Base64 string)",
                      "Pipeline variable: decoded UTF-8 string"],
                     ["3", "compareStrings",
                      "po_in.deliveryAddress, po_in.notes",
                      "Pipeline variable: isEqual (true / false)"],
                     ["4a", "normalizeOrder",
                      "docs:OrderRequest (orderId, customer.name, customer.email, payment.currency)",
                      "Normalised field values back to pipeline"],
                     ["4b", "parseDateAndTime (stub)",
                      "po_in.requestedDeliveryDate",
                      "No output currently — stub to implement"],
                     ["4c", "validateOrder (stub)",
                      "Normalised order fields",
                      "No output currently — stub to implement"],
                     ["4d", "mapPurchaseOrder",
                      "Normalised pipeline fields",
                      "po_out (response.status, poNumber, acknowledgementID, processedDate, message)"],
                     ["5a", "addInts [if isEqual=true]",
                      "num1=12 (hardcoded), num2=21 (hardcoded)",
                      "value=33 — pipeline variable (currently unused in output)"],
                     ["5b", "max / min [if isEqual≠true]",
                      "No inputs (stubs)",
                      "No output — stubs to implement"],
                     ["6", "Return",
                      "po_out (populated in stage 4d)",
                      "Caller receives po_out response document"],
                 ]},

                {"type": "heading2", "text": "8.2 po_in Input Fields — Full Trace"},
                {"type": "table",
                 "headers": ["Field", "Arrives As", "Stage Used", "Transformation", "Destination / Output Field"],
                 "col_widths": [1.6, 1.2, 0.8, 2.2, 2.8],
                 "rows": [
                     ["po_in.deliveryAddress",
                      "string (plain text)",
                      "3",
                      "Passed as inString1 to compareStrings()",
                      "isEqual pipeline var → BRANCH condition in stage 5"],
                     ["po_in.paymentTerms",
                      "Base64-encoded string",
                      "2",
                      "Base64 decode → bytes → UTF-8 string",
                      "Decoded string in pipeline (not mapped to po_out in original)"],
                     ["po_in.requestedDeliveryDate",
                      "string",
                      "4b",
                      "Passed to parseDateAndTime (stub — no transform yet)",
                      "Not currently mapped to po_out"],
                     ["po_in.notes",
                      "string (plain text)",
                      "3",
                      "Passed as inString2 to compareStrings()",
                      "isEqual pipeline var → BRANCH condition in stage 5"],
                 ]},

                {"type": "heading2", "text": "8.3 normalizeOrder Field Transformations"},
                {"type": "table",
                 "headers": ["Source Field (docs:OrderRequest)", "Transformation", "Result"],
                 "col_widths": [2.6, 2.4, 3.6],
                 "rows": [
                     ["orderId",           "Trim leading/trailing whitespace",  "Trimmed orderId"],
                     ["customer.name",     "Trim leading/trailing whitespace",  "Trimmed customer.name"],
                     ["customer.email",    "Convert to lowercase",              "Lowercased customer.email"],
                     ["payment.currency",  "Convert to uppercase",              "Uppercased payment.currency"],
                 ]},
                {"type": "warning",
                 "text": "normalizeOrder references docs:OrderRequest, not purchaseOrder_In (po_in). "
                         "In a re-implementation you must decide whether to align the input schema or "
                         "add an explicit mapping step from po_in fields to docs:OrderRequest fields before "
                         "calling normalize."},

                {"type": "heading2", "text": "8.4 po_out Output Fields — Populated By"},
                {"type": "table",
                 "headers": ["po_out Field", "Populated By", "Stage", "Notes"],
                 "col_widths": [2.4, 2.2, 0.6, 3.4],
                 "rows": [
                     ["response.status",          "mapPurchaseOrder pipeline", "4d",
                      "Processing status string"],
                     ["response.poNumber",         "mapPurchaseOrder pipeline", "4d",
                      "Assigned purchase order number"],
                     ["response.acknowledgementID","mapPurchaseOrder pipeline", "4d",
                      "Acknowledgement ID for the transaction"],
                     ["response.processedDate",    "mapPurchaseOrder pipeline", "4d",
                      "Timestamp of processing (parseDateAndTime stub feeds this when implemented)"],
                     ["response.message",          "mapPurchaseOrder pipeline", "4d",
                      "Human-readable result message"],
                 ]},

                {"type": "heading2", "text": "8.5 Branch Path Mapping (Stage 5)"},
                {"type": "table",
                 "headers": ["Condition", "isEqual Value", "Service Called", "Inputs", "Output", "Action Required"],
                 "col_widths": [0.9, 0.9, 1.5, 1.8, 1.2, 2.3],
                 "rows": [
                     ["TRUE path",
                      "true",
                      "addInts",
                      "num1=12 (hardcoded) / num2=21 (hardcoded)",
                      "value=33",
                      "Replace hardcoded values with real business inputs; map result to po_out if needed"],
                     ["FALSE path ($default)",
                      "!= true",
                      "pub.math:max / pub.math:min",
                      "None (stubs)",
                      "None",
                      "Implement real alternative-path logic; define inputs and outputs"],
                 ]},

                {"type": "heading2", "text": "8.6 Complete Source-to-Destination Summary"},
                {"type": "table",
                 "headers": ["Source", "Value / Field", "Transform", "Destination"],
                 "col_widths": [1.7, 1.9, 2.0, 3.0],
                 "rows": [
                     ["Caller",               "po_in.deliveryAddress",        "Pass-through → compareStrings inString1",   "isEqual (pipeline var)"],
                     ["Caller",               "po_in.notes",                   "Pass-through → compareStrings inString2",   "isEqual (pipeline var)"],
                     ["Caller",               "po_in.paymentTerms",            "Base64 decode → UTF-8 string",              "Decoded string (pipeline)"],
                     ["Caller",               "po_in.requestedDeliveryDate",   "Passed to parseDateAndTime (stub)",         "po_out.response.processedDate (when stub is implemented)"],
                     ["isEqual pipeline var", "true / false",           "BRANCH condition",                         "Routes to addInts (true) or max/min (false)"],
                     ["Hardcoded constant",   "12",                     "addInts num1 input (TRUE path only)",       "value=33 pipeline var"],
                     ["Hardcoded constant",   "21",                     "addInts num2 input (TRUE path only)",       "value=33 pipeline var"],
                     ["docs:OrderRequest",    "orderId",                        "trim()",                                    "Normalised orderId (pipeline)"],
                     ["docs:OrderRequest",    "customer.name",                  "trim()",                                    "Normalised customer.name (pipeline)"],
                     ["docs:OrderRequest",    "customer.email",                 "toLower()",                                 "Normalised customer.email (pipeline)"],
                     ["docs:OrderRequest",    "payment.currency",               "toUpper()",                                 "Normalised payment.currency (pipeline)"],
                     ["mapPurchaseOrder",     "(internal pipeline state)",       "Populate response fields",                  "po_out.response.status"],
                     ["mapPurchaseOrder",     "(internal pipeline state)",       "Populate response fields",                  "po_out.response.poNumber"],
                     ["mapPurchaseOrder",     "(internal pipeline state)",       "Populate response fields",                  "po_out.response.acknowledgementID"],
                     ["mapPurchaseOrder",     "(internal pipeline state)",       "Populate response fields",                  "po_out.response.processedDate"],
                     ["mapPurchaseOrder",     "(internal pipeline state)",       "Populate response fields",                  "po_out.response.message"],
                 ]},

                {"type": "heading2", "text": "8.7 Fields NOT Propagated to po_out"},
                {"type": "table",
                 "headers": ["Field", "Reason Not in po_out", "Recommendation"],
                 "col_widths": [1.9, 3.1, 3.6],
                 "rows": [
                     ["Decoded paymentTerms",
                      "Stored as a pipeline variable only — not written back to po_in or po_out in the original",
                      "Decide if the decoded value needs to be surfaced in the response or stored; "
                      "add an explicit mapping step if so"],
                     ["addInts result (value=33)",
                      "Result is computed but never mapped to any output field",
                      "Map to a meaningful po_out field (e.g., a calculated charge or quantity) "
                      "or remove if no longer needed"],
                     ["isEqual",
                      "Routing-only variable — consumed by BRANCH, not returned",
                      "No action needed unless the caller needs to know which path was taken"],
                     ["po_in.requestedDeliveryDate",
                      "Passed to parseDateAndTime stub which currently has no output",
                      "Implement parseDateAndTime to parse and write to po_out.response.processedDate"],
                 ]},

                {"type": "divider"},
                {"type": "paragraph", "text": "— End of Document —", "italic": True},
            ],
        },
    ],
}

if __name__ == "__main__":
    build_document(DOCUMENT_DATA, "processPurchaseOrder_DevGuide_Generated.docx")
