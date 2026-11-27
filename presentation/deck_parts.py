# SPDX-License-Identifier: Apache-2.0
"""Copy slide subgraphs and create PresentationML masters and layouts."""

from pathlib import Path, PurePosixPath
from zipfile import ZipFile

from lxml import etree

from core.opc_parts import OFFICE, RID, Parts, content_types, part_report, rel_part
from core.package_edit import internal_target, main_part, relationships
from ._package import A, deck_slides
from .oxml_animations import NS, q, sub


P = NS["p"]
PM = "application/vnd.openxmlformats-officedocument.presentationml."
_PRESENTATION_ORDER = (
    "sldMasterIdLst", "notesMasterIdLst", "handoutMasterIdLst", "sldIdLst",
    "sldSz", "notesSz", "smartTags", "embeddedFontLst", "custShowLst", "photoAlbum",
    "custDataLst", "defaultTextStyle", "modifyVerifier", "extLst",
)


def ppt_suffix(source, output):
    if Path(source).suffix.lower() not in {".pptx", ".pptm"}:
        raise ValueError("Use a PPTX or PPTM presentation")
    if Path(source).suffix.lower() != Path(output).suffix.lower():
        raise ValueError("The edited deck must keep its extension")


def a(name):
    return f"{{{A}}}{name}"


def build_part(kind):
    return etree.Element(q(kind), nsmap={"p": P, "a": A, "r": OFFICE.rstrip("/")})


def after_in_order(parent, name, order):
    found = parent.find(q(name))
    if found is not None:
        return found
    positions = {q(tag): index for index, tag in enumerate(order)}
    rank = positions[q(name)]
    at = next((index for index, item in enumerate(parent) if positions.get(item.tag, -1) > rank), len(parent))
    root = etree.Element(q(name))
    parent.insert(at, root)
    return root


def id_list(root, name):
    return after_in_order(root, name, _PRESENTATION_ORDER)


def relation_by_id(package, owner, rel_id):
    for relation in package.rels(owner):
        if relation.get("Id") == rel_id:
            return internal_target(owner, relation)
    raise ValueError(f"Unknown relationship {rel_id!r} in {owner}")


def masters(package, owner, root):
    return [relation_by_id(package, owner, item.get(RID)) for item in root.iter(q("sldMasterId"))]


def plain_shape_tree(root, name=None):
    common = sub(root, "cSld")
    if name:
        common.set("name", name)
    tree = sub(common, "spTree")
    attributes = sub(tree, "nvGrpSpPr")
    sub(attributes, "cNvPr", id=1).set("name", "")
    sub(attributes, "cNvGrpSpPr")
    sub(attributes, "nvPr")
    sub(tree, "grpSpPr")
    return tree


def placeholder(tree, identifier, kind, *, index=None, bounds=None):
    shape = sub(tree, "sp")
    nonvisual = sub(shape, "nvSpPr")
    sub(nonvisual, "cNvPr", id=identifier).set("name", f"{kind} {identifier}")
    sub(nonvisual, "cNvSpPr")
    extra = {} if index is None else {"idx": index}
    sub(sub(nonvisual, "nvPr"), "ph", type=kind, **extra)
    properties = sub(shape, "spPr")
    if bounds is not None:
        transform = etree.SubElement(properties, a("xfrm"))
        left, top, width, height = bounds
        etree.SubElement(transform, a("off"), x=str(left), y=str(top))
        etree.SubElement(transform, a("ext"), cx=str(width), cy=str(height))
    body = sub(shape, "txBody")
    for tag in ("bodyPr", "lstStyle", "p"):
        etree.SubElement(body, a(tag))
    return body


def _register(package, owner, presentation, part, kind, *, position=None):
    list_name, item_name, floor = {
        "slide": ("sldIdLst", "sldId", 255),
        "slideMaster": ("sldMasterIdLst", "sldMasterId", 2**31 - 1),
        "notesMaster": ("notesMasterIdLst", "notesMasterId", None),
    }[kind]
    listing = id_list(presentation, list_name)
    if position is not None and not 1 <= position <= len(listing) + 1:
        raise ValueError("Slide insertion position is outside the destination deck")
    link = package.relate(owner, part, OFFICE + kind)
    item = etree.Element(q(item_name), {RID: link})
    if floor is not None:
        identifier = max((int(item.get("id")) for item in listing if item.get("id")), default=floor) + 1
        item.set("id", str(identifier))
    listing.insert(len(listing) if position is None else position - 1, item)
    return link


def _layout_id(package, master_parts):
    return 1 + max((int(item.get("id")) for name in master_parts
                    for item in package.xml(name).iter(q("sldLayoutId"))), default=2**31 - 1)


class _CopyGraph:
    def __init__(self, donor, destination, mapping, should_copy):
        self.donor = donor
        self.destination = destination
        self.types = content_types(donor)
        self.mapping = dict(mapping)
        self.created = {}
        self.should_copy = should_copy

    def copy(self, old):
        if old in self.mapping:
            return self.mapping[old]
        if not self.should_copy(old, self.types[old]):
            return old
        path = PurePosixPath(old)
        name = self.destination.allocate(str(path.with_name(f"{path.stem}_wpscore{{}}{path.suffix}")))
        self.mapping[old] = self.created[old] = name
        self.destination.add(name, self.donor.read(old), self.types[old])
        for relation in relationships(self.donor, old):
            external = relation.get("TargetMode") == "External"
            target = relation.get("Target") if external else self.copy(internal_target(old, relation))
            self.destination.relate(name, target, relation.get("Type"), external=external,
                                    identifier=relation.get("Id"))
        return name


def _assign_layout_ids(package, donor, old_master, new_master, next_layout):
    from core._package import read_xml

    root = read_xml(donor, old_master)
    for item in root.iter(q("sldLayoutId")):
        item.set("id", str(next_layout))
        next_layout += 1
    package.set(new_master, root)
    return next_layout


def copy_slide(source, output, *, copy_source, copy_slide, position=None, slide_map=None):
    """Import the slide, layouts and all reachable relationships into the destination package."""
    ppt_suffix(source, output)
    same = Path(source).samefile(copy_source)
    with ZipFile(source) as destination, ZipFile(copy_source) as donor:
        owner, presentation, slides = deck_slides(destination)
        _, _, donor_slides = deck_slides(donor)
        if not 1 <= copy_slide <= len(donor_slides):
            raise ValueError("The source slide index is outside the donor deck")
        links = slide_map or {}
        if copy_slide in links:
            raise ValueError("The slide being copied cannot be mapped to an existing slide")
        if any(not 1 <= left <= len(donor_slides) or not 1 <= right <= len(slides) for left, right in links.items()):
            raise ValueError("A mapped slide index is outside its deck")
        package = Parts(destination)
        mapping = {donor_slides[left - 1]: slides[right - 1] for left, right in links.items()}
        if same:
            mapping.update({name: name for name in donor_slides if name != donor_slides[copy_slide - 1]
                            and name not in mapping})
        dst_notes = package.related(owner, OFFICE + "notesMaster")
        src_notes = Parts(donor).related(main_part(donor), OFFICE + "notesMaster")
        if dst_notes and src_notes:
            mapping[src_notes] = dst_notes
        copied = _CopyGraph(donor, package, mapping, lambda _, content: not same or content in {
            PM + "slide+xml", PM + "notesSlide+xml"})
        old = donor_slides[copy_slide - 1]
        new = copied.copy(old)
        slide_rid = _register(package, owner, presentation, new, "slide", position=position)
        next_layout = _layout_id(package, masters(package, owner, presentation))
        related_slides = []
        for original, target in copied.created.items():
            kind = copied.types[original]
            if kind == PM + "slideMaster+xml":
                _register(package, owner, presentation, target, "slideMaster")
                next_layout = _assign_layout_ids(package, donor, original, target, next_layout)
            elif kind == PM + "notesMaster+xml":
                _register(package, owner, presentation, target, "notesMaster")
            elif kind == PM + "slide+xml" and original != old:
                related_slides.append(donor_slides.index(original) + 1)
                _register(package, owner, presentation, target, "slide")
        package.set(owner, presentation)
        delta = package.commit(source, output)
    return {"slide": position or len(slides) + 1, "source_slide": copy_slide, "relationship_id": slide_rid,
            "copied_linked_slides": related_slides, "parts_copied": len(copied.created), **part_report(delta)}


def create_master(source, output, *, name, base_master=1):
    ppt_suffix(source, output)
    with ZipFile(source) as archive:
        owner, root, _ = deck_slides(archive)
        package = Parts(archive)
        items = masters(package, owner, root)
        if not 1 <= base_master <= len(items):
            raise ValueError("The base master index is outside the presentation")
        clone = _CopyGraph(archive, package, {}, lambda _, content: content in {
            PM + "slideMaster+xml", PM + "slideLayout+xml"})
        old = items[base_master - 1]
        new = clone.copy(old)
        _assign_layout_ids(package, archive, old, new, _layout_id(package, items))
        master = package.xml(new)
        master.find(q("cSld")).set("name", name)
        _register(package, owner, root, new, "slideMaster")
        package.set(owner, root)
        changes = package.commit(source, output)
    return {"master": len(items) + 1, "name": name, "part": new, **part_report(changes)}


def create_layout(source, output, *, master, name, placeholders):
    ppt_suffix(source, output)
    with ZipFile(source) as archive:
        owner, root, _ = deck_slides(archive)
        package = Parts(archive)
        items = masters(package, owner, root)
        if not 1 <= master <= len(items):
            raise ValueError("The selected master is outside the presentation")
        part = items[master - 1]
        master_root = package.xml(part)
        custom = build_part("sldLayout")
        custom.attrib.update({"type": "cust", "preserve": "1", "matchingName": name})
        tree = plain_shape_tree(custom, name)
        for index, item in enumerate(placeholders):
            placeholder(tree, index + 2, item.kind, index=index, bounds=item.bounds_emu)
        etree.SubElement(sub(custom, "clrMapOvr"), a("masterClrMapping"))
        new = package.allocate("ppt/slideLayouts/slideLayout{}.xml")
        package.add(new, custom, PM + "slideLayout+xml")
        rel = package.relate(part, new, OFFICE + "slideLayout")
        package.relate(new, part, OFFICE + "slideMaster")
        listing = after_in_order(master_root, "sldLayoutIdLst", ("cSld", "clrMap", "sldLayoutIdLst",
                                                               "transition", "timing", "hf", "txStyles", "extLst"))
        value = _layout_id(package, items)
        item = sub(listing, "sldLayoutId", id=value)
        item.set(RID, rel)
        package.set(part, master_root)
        changes = package.commit(source, output)
    return {"master": master, "name": name, "part": new, "layout_id": value, **part_report(changes)}


def notes_master(package, owner, root, slide):
    current = package.related(owner, OFFICE + "notesMaster")
    if current is not None:
        return current
    layout = package.related(slide, OFFICE + "slideLayout")
    template = package.related(layout, OFFICE + "slideMaster")
    theme = package.related(template, OFFICE + "theme")
    if theme is None:
        raise ValueError("The slide master has no theme")
    new = package.allocate("ppt/notesMasters/notesMaster{}.xml")
    master = build_part("notesMaster")
    tree = plain_shape_tree(master)
    placeholder(tree, 2, "sldImg")
    placeholder(tree, 3, "body", index=1)
    placeholder(tree, 4, "sldNum", index=2)
    sub(master, "clrMap", bg1="lt1", tx1="dk1", bg2="lt2", tx2="dk2", accent1="accent1", accent2="accent2",
        accent3="accent3", accent4="accent4", accent5="accent5", accent6="accent6", hlink="hlink", folHlink="folHlink")
    package.add(new, master, PM + "notesMaster+xml")
    package.relate(new, theme, OFFICE + "theme")
    _register(package, owner, root, new, "notesMaster")
    return new
