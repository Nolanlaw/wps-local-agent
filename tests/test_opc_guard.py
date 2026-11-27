"""OPC part boundaries, macro bytes, relationship targets and extensions."""

from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from core.opc_guard import OpcViolation, assert_local_edit
from tests.fixtures import rewrite_zip, write_zip


_O = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_R = "http://schemas.openxmlformats.org/package/2006/relationships"


class OpcGuardTests(unittest.TestCase):
    def setUp(self):
        self.temp = Path(self.enterContext(TemporaryDirectory()))
        self.original = self.temp / "original.docx"
        self.candidate = self.temp / "edited.docx"
        self.document = "word/document.xml"
        self.rels = "word/_rels/document.xml.rels"
        self.macro = "word/vbaProject.bin"
        self.parts = {
            "[Content_Types].xml": (
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Default Extension="bin" ContentType="application/octet-stream"/>'
                '<Override PartName="/word/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>'
                '</Types>'
            ),
            "_rels/.rels": (
                f'<Relationships xmlns="{_R}">'
                f'<Relationship Id="rId1" Type="{_O}/officeDocument" Target="word/document.xml"/>'
                '</Relationships>'
            ),
            self.document: (
                f'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="{_O}" '
                'xmlns:u="urn:example:unknown" u:policy="keep">'
                '<w:body><w:p><w:t>original</w:t><w:hyperlink r:id="rIdExternal"/></w:p></w:body>'
                '<u:extensions><u:payload revision="1"/></u:extensions></w:document>'
            ),
            self.rels: (
                f'<Relationships xmlns="{_R}">'
                f'<Relationship Id="rIdExternal" Type="{_O}/hyperlink" Target="https://example.com/sample" '
                'TargetMode="External"/>'
                '<Relationship Id="rIdMacro" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" '
                'Target="vbaProject.bin"/>'
                '<Relationship Id="rIdUnknown" Type="urn:example:unknown" Target="preserve.bin"/>'
                '</Relationships>'
            ),
            self.macro: b"test VBA bytes remain intact",
            "word/preserve.bin": b"opaque bytes",
        }
        write_zip(self.original, self.parts)

    def test_allow_declared_part_and_protect_all_other_bytes(self):
        rewrite_zip(self.original, self.candidate, {
            self.document: self.parts[self.document].replace(">original<", ">updated<"),
        })
        self.assertEqual(
            assert_local_edit(self.original, self.candidate, allow_changed={self.document}).changed,
            {self.document},
        )
        with self.assertRaisesRegex(OpcViolation, "Unauthorized changed"):
            assert_local_edit(self.original, self.candidate)
        rewrite_zip(self.original, self.candidate, {"word/preserve.bin": b"changed"})
        with self.assertRaisesRegex(OpcViolation, "Unauthorized changed"):
            assert_local_edit(self.original, self.candidate, allow_changed={self.document})

    def test_macro_external_and_extension_are_protected_within_allowlist(self):
        samples = (
            (self.macro, b"mutated VBA", "Macro payload"),
            (self.rels, self.parts[self.rels].replace("/sample", "/different"), "relationship changed"),
            (self.document, self.parts[self.document].replace('revision="1"', 'revision="2"'), "Extension markup"),
            (self.document, self.parts[self.document].replace('u:policy="keep"', 'u:policy="altered"'), "Extension markup"),
        )
        for part, edit, error in samples:
            with self.subTest(part=part, error=error):
                rewrite_zip(self.original, self.candidate, {part: edit})
                with self.assertRaisesRegex(OpcViolation, error):
                    assert_local_edit(self.original, self.candidate, allow_changed={part})

    def test_relationship_has_owner_target_and_valid_xml_reference(self):
        samples = (
            ({self.rels: self.parts[self.rels].replace('Target="preserve.bin"', 'Target="/missing.bin"')},
             "Dangling internal reference"),
            ({self.rels: self.parts[self.rels].replace('Target="preserve.bin"', 'Target="%2e%2e/missing.bin"')},
             "escaped dot segment"),
            ({self.document: self.parts[self.document].replace('r:id="rIdExternal"', 'r:id="rIdAbsent"')},
             "uses missing relationship"),
            ({"word/_rels/orphan.xml.rels": f'<Relationships xmlns="{_R}"/>'}, "no valid source"),
        )
        for edits, error in samples:
            with self.subTest(error=error):
                rewrite_zip(self.original, self.candidate, edits)
                with self.assertRaisesRegex(OpcViolation, error):
                    assert_local_edit(self.original, self.candidate, allow_changed=edits, allow_added=edits)

    def test_duplicate_case_folded_part_is_rejected(self):
        write_zip(self.candidate, self.parts | {"word/Preserve.bin": b"ambiguous"})
        with self.assertRaisesRegex(OpcViolation, "Duplicate ZIP part"):
            assert_local_edit(self.original, self.candidate)
