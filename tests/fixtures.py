"""Self-contained fixtures for saved package tests."""

from importlib.util import find_spec
from pathlib import Path
from zipfile import ZipFile


ROOT = Path(__file__).resolve().parents[1]


def _compatible_mcp():
    try:
        return find_spec("mcp.server.mcpserver.exceptions") is not None
    except ModuleNotFoundError:
        return False


HAS_MCP_2 = _compatible_mcp()
MCP_SKIP = "requires the legacy-compatible MCP 2.3 API (mcp.server.mcpserver)"


def write_zip(path, entries):
    with ZipFile(path, "w") as archive:
        for name, payload in entries.items():
            archive.writestr(name, payload)


def rewrite_zip(source, output, edits):
    pending = dict(edits)
    with ZipFile(source) as old, ZipFile(output, "w") as new:
        for item in old.infolist():
            replacement = pending.pop(item.filename, ...)
            if replacement is not None:
                new.writestr(item, old.read(item) if replacement is ... else replacement)
        for name, payload in pending.items():
            if payload is not None:
                new.writestr(name, payload)


def ofd_parts(*, signed=True):
    ns = 'xmlns="http://www.ofdspec.org/2016"'
    index = "<Signatures>Doc_0/Signs/Signatures.xml</Signatures>" if signed else ""
    package = {
        "OFD.xml": (
            f'<OFD {ns} Version="1.2" DocType="OFD"><DocBody><DocInfo/>'
            f'<DocRoot>Doc_0/Document.xml</DocRoot>{index}</DocBody></OFD>'
        ),
        "Doc_0/Document.xml": (
            f'<Document {ns}><CommonData><MaxUnitID>60</MaxUnitID><PublicRes>PublicRes.xml</PublicRes>'
            '<DocumentRes>/Doc_0/DocumentRes.xml</DocumentRes>'
            '<TemplatePage ID="3" BaseLoc="Tpl/Content.xml"/></CommonData>'
            '<Pages><Page ID="1" BaseLoc="Pages/P0/Content.xml"/>'
            '<Page ID="2" BaseLoc="/Doc_0/Pages/P1/Content.xml"/></Pages></Document>'
        ),
        "Doc_0/PublicRes.xml": f'<Res {ns} BaseLoc="Res"><Fonts><Font ID="5" FontName="Arial"/></Fonts></Res>',
        "Doc_0/DocumentRes.xml": f'<Res {ns} BaseLoc="Res"><DrawParams><DrawParam ID="6"/></DrawParams></Res>',
        "Doc_0/Tpl/Content.xml": f'<Page {ns}><Content><Layer ID="9"/></Content></Page>',
        "Doc_0/Pages/P0/Content.xml": (
            f'<Page {ns}><Template TemplateID="3"/><PageRes>PageRes.xml</PageRes><Content><Layer ID="10">'
            '<TextObject ID="20" Font="5" DrawParam="6"><TextCode X="0" Y="2">表格一</TextCode></TextObject>'
            '<ImageObject ID="30" ResourceID="7"/></Layer></Content></Page>'
        ),
        "Doc_0/Pages/P0/PageRes.xml": (
            f'<Res {ns} BaseLoc="../../Res"><MultiMedias><MultiMedia ID="7" Type="Image">'
            '<MediaFile>sample.png</MediaFile></MultiMedia></MultiMedias></Res>'
        ),
        "Doc_0/Res/sample.png": b"synthetic-image-bytes",
        "Doc_0/Pages/P1/Content.xml": (
            f'<Page {ns}><Content><Layer ID="11"><TextObject ID="21" Font="5">'
            '<TextCode>表格二</TextCode></TextObject></Layer></Content></Page>'
        ),
    }
    if signed:
        package.update({
            "Doc_0/Signs/Signatures.xml": (
                f'<Signatures {ns}><Signature ID="8" Type="Sign" BaseLoc="Sign_0/Signature.xml"/></Signatures>'
            ),
            "Doc_0/Signs/Sign_0/Signature.xml": (
                f'<Signature {ns}><SignedInfo><References CheckMethod="SM3">'
                '<Reference FileRef="/Doc_0/Document.xml"><CheckValue>YWJj</CheckValue></Reference>'
                '<Reference FileRef="../../Pages/P0/Content.xml"><CheckValue>ZGVm</CheckValue></Reference>'
                '</References></SignedInfo><SignedValue>SignedValue.dat</SignedValue></Signature>'
            ),
            "Doc_0/Signs/Sign_0/SignedValue.dat": b"synthetic-signature",
        })
    return package
