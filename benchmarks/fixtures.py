# SPDX-License-Identifier: Apache-2.0
"""Generate original office inputs with no WPS host, private data or network."""

import csv
from io import BytesIO
from zipfile import ZIP_DEFLATED, ZipFile

from docx import Document
from lxml import etree
from openpyxl import load_workbook
from PIL import Image
from pptx import Presentation
from pptx.util import Pt

from core._package import read_xml
from core.handoff import Handoff
from core.opc_parts import OFFICE, Parts
from core.package_edit import xml_bytes
from ir.plan_schema import WpsOpPlan
from ofd.ofd_engine import OFD, OfdDocument, create_ofd
from presentation._package import saved_slide, shape_tree
from presentation.document_features import DGM, REL_NS, a
from presentation.oxml_animations import q, sub


OPAQUE = {"vendor/layout-cache.bin": b"\x00saved vendor geometry\xff",
          "vendor/editor-journal.bin": b"\x01\x02opaque editor journal\x00"}
OFD_DOC = "Doc_0/Document.xml"
OFD_PAGE = "Doc_0/Pages/Page_0/Content.xml"
OFD_IMAGE = "Doc_0/Res/map-key.png"
OFD_PAGE_RES = "Doc_0/PageRes.xml"
OFD_SIGNATURE = "Doc_0/Signs/Sign_0/Signature.xml"
SMARTART_DATA = "ppt/diagrams/data1.xml"
SMARTART_NODE = "{11111111-1111-1111-1111-111111111111}"


def operation(name, **params):
    return {"op": name, "params": params}


def apply(root, key, *operations, **settings):
    plan = WpsOpPlan.model_validate({"operation_key": key, "operations": list(operations), **settings})
    return Handoff(root).apply(plan)


def official_spec():
    return {
        "organization": "青岚档案研究中心",
        "document_number": "青档〔2026〕17号",
        "title": "关于移交防汛巡检记录的通知",
        "recipients": "各巡检组",
        "signatory": "青岚档案研究中心",
        "date": "2026年10月28日",
        "body": [
            {"kind": "paragraph", "text": "移交范围", "level": 1, "bookmark": "TransferScope"},
            {"kind": "paragraph", "text": "请保留原始记录和现场照片的编号。"},
            {"kind": "table", "rows": [["档案号", "记录名称"], *[
                [f"{i:04d}", f"巡检记录 {i}"] for i in range(1, 35)
            ]]},
            {"kind": "reference", "target": "TransferScope", "prefix": "参见"},
        ],
    }


def writer_seed(path, text):
    document = Document()
    document.add_paragraph(text)
    document.save(path)
    return path


def csv_seed(path, rows):
    with path.open("w", encoding="utf-8", newline="") as stream:
        csv.writer(stream).writerows(rows)
    return path


def sheet_values(path, name=None, *, data_only=False):
    book = load_workbook(path, read_only=True, data_only=data_only)
    try:
        yield from (book[name] if name else book.active).values
    finally:
        book.close()


def deck_seed(path, *, linked=False):
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    for x, y, name in [(42, 40, "Trend"), (190, 40, "Evidence"), (42, 150, "Start"), (190, 150, "Detail")]:
        box = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(105), Pt(30))
        box.name = name
        box.text_frame.text = name
        box.text_frame.paragraphs[0].font.size = Pt(12)
    if linked:
        target = deck.slides.add_slide(deck.slide_layouts[5])
        target.shapes.title.text = "采样明细 / Sampling detail"
        slide.shapes[0].click_action.target_slide = target
    deck.save(path)
    return path


def add_opaque_parts(source, output, *, slide_extension=False):
    with ZipFile(source) as archive:
        package = Parts(archive)
        for name, data in OPAQUE.items():
            package.add(name, data, "application/vnd.wpsprobench.opaque")
        if slide_extension:
            name, root = saved_slide(archive, 1)
            extension = sub(sub(root, "extLst"), "ext", uri="urn:wpsprobench:editor")
            etree.SubElement(extension, "{urn:wpsprobench:editor}editorState").text = "preserve"
            package.set(name, root)
        package.commit(source, output)
    return output


def smartart_seed(source, output):
    definitions = {
        "dm": (SMARTART_DATA, "dataModel", "diagramData"),
        "lo": ("ppt/diagrams/layout1.xml", "layoutDef", "diagramLayout"),
        "qs": ("ppt/diagrams/quickStyle1.xml", "styleDef", "diagramQuickStyle"),
        "cs": ("ppt/diagrams/colors1.xml", "colorsDef", "diagramColors"),
    }
    with ZipFile(source) as archive:
        package = Parts(archive)
        owner, slide = saved_slide(archive, 1)
        frame = sub(shape_tree(slide), "graphicFrame")
        nv = sub(frame, "nvGraphicFramePr")
        sub(nv, "cNvPr", id=42).set("name", "Review flow")
        sub(nv, "cNvGraphicFramePr")
        sub(nv, "nvPr")
        transform = sub(frame, "xfrm")
        etree.SubElement(transform, a("off"), x="4000000", y="900000")
        etree.SubElement(transform, a("ext"), cx="3600000", cy="2200000")
        graph = etree.SubElement(frame, a("graphic"))
        data = etree.SubElement(graph, a("graphicData"), uri=DGM)
        links = etree.SubElement(data, f"{{{DGM}}}relIds")
        for attr, (part, tag, kind) in definitions.items():
            body = etree.Element(f"{{{DGM}}}{tag}")
            if attr == "dm":
                points = etree.SubElement(body, f"{{{DGM}}}ptLst")
                node = etree.SubElement(points, f"{{{DGM}}}pt", modelId=SMARTART_NODE)
                text = etree.SubElement(node, f"{{{DGM}}}t")
                etree.SubElement(text, a("bodyPr"))
                etree.SubElement(text, a("lstStyle"))
                etree.SubElement(etree.SubElement(etree.SubElement(text, a("p")), a("r")), a("t")).text = "待复核"
            package.add(part, body, "application/vnd.openxmlformats-officedocument.drawingml." + kind + "+xml")
            links.set(REL_NS + attr, package.relate(owner, part, OFFICE + kind))
        package.set(owner, slide)
        package.commit(source, output)
    return output


def rewrite_package(source, output, changes):
    """Build a fixture or mutant, bypassing production's edit guard on purpose."""
    remaining = dict(changes)
    with ZipFile(source) as previous, ZipFile(output, "w", compression=ZIP_DEFLATED) as current:
        for name in previous.namelist():
            data = remaining.pop(name, ...)
            if data is not None:
                current.writestr(name, previous.read(name) if data is ... else data)
        for name, data in remaining.items():
            if data is not None:
                current.writestr(name, data)
    return output


def ofd_tag(name):
    return f"{{{OFD}}}{name}"


def ofd_fixture(root, *, with_signature=False, partial=False):
    base, output = root / "generated.ofd", root / "package.ofd"
    spec = OfdDocument(text="巡查编号 0007\nArchive handoff 水位记录", title="巡查档案")
    create_ofd(base, spec)
    with ZipFile(base) as archive:
        declaration, document, page = [read_xml(archive, part) for part in ("OFD.xml", OFD_DOC, OFD_PAGE)]
    document.find(".//" + ofd_tag("MaxUnitID")).text = "22"
    page.insert(1, etree.Element(ofd_tag("PageRes")))
    page[1].text = "/"+OFD_PAGE_RES
    etree.SubElement(page.find(".//" + ofd_tag("Layer")), ofd_tag("ImageObject"),
                     ID="20", ResourceID="21", Boundary="35 55 20 20")
    resources = etree.Element(ofd_tag("Res"), BaseLoc="Res")
    images = etree.SubElement(resources, ofd_tag("MultiMedias"))
    entry = etree.SubElement(images, ofd_tag("MultiMedia"), ID="21", Type="Image")
    etree.SubElement(entry, ofd_tag("MediaFile")).text = "map-key.png"
    buffer = BytesIO()
    Image.new("RGB", (8, 8), (56, 101, 131)).save(buffer, format="PNG")
    changes = {OFD_DOC: xml_bytes(document), OFD_PAGE: xml_bytes(page), OFD_PAGE_RES: xml_bytes(resources),
               OFD_IMAGE: buffer.getvalue()}
    if with_signature:
        index = "Doc_0/Signs/Signatures.xml"
        etree.SubElement(declaration.find(ofd_tag("DocBody")), ofd_tag("Signatures")).text = index
        index_xml = etree.Element(ofd_tag("Signatures"))
        etree.SubElement(index_xml, ofd_tag("Signature"), ID="22", Type="Sign", BaseLoc="Sign_0/Signature.xml")
        signature = etree.Element(ofd_tag("Signature"))
        info = etree.SubElement(signature, ofd_tag("SignedInfo"))
        refs = etree.SubElement(info, ofd_tag("References"), CheckMethod="SM3")
        for part in (OFD_DOC,) if partial else (OFD_DOC, OFD_PAGE):
            record = etree.SubElement(refs, ofd_tag("Reference"), FileRef="/" + part)
            etree.SubElement(record, ofd_tag("CheckValue")).text = "c3ludGhldGlj"
        etree.SubElement(signature, ofd_tag("SignedValue")).text = "SignedValue.dat"
        changes.update({"OFD.xml": xml_bytes(declaration), index: xml_bytes(index_xml),
                        OFD_SIGNATURE: xml_bytes(signature),
                        "Doc_0/Signs/Sign_0/SignedValue.dat": b"synthetic declaration fixture"})
    return rewrite_package(base, output, changes)
