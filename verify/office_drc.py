# SPDX-License-Identifier: Apache-2.0
"""Uniform dispatch for the four Office formats."""

from pathlib import Path
from typing import Literal

from pydantic import BaseModel, ConfigDict, Field
from core.opc_guard import verify_opc

from ofd.ofd_engine import inspect_and_verify_ofd
from presentation.layout_drc import LayoutOptions, layout_drc


COMPONENTS = {
    ".docx": "writer", ".docm": "writer",
    ".xlsx": "et", ".xlsm": "et",
    ".pptx": "wpp", ".pptm": "wpp",
    ".ofd": "ofd",
}


class WriterChecks(BaseModel):
    model_config = ConfigDict(extra="forbid")

    profile: Literal["official", "thesis"] | None = None
    template: dict | None = None
    available_fonts: list[str] | None = None
    required_table_headers: bool | None = None


class EtChecks(BaseModel):
    model_config = ConfigDict(extra="forbid")

    expected_ids: dict[str, dict[str, str]] | None = None
    use_caches: bool = True


class WppChecks(BaseModel):
    model_config = ConfigDict(extra="forbid")

    slide: int | None = Field(None, ge=1)
    layout: LayoutOptions = Field(default_factory=LayoutOptions)


def component_for(path):
    extension = Path(path).suffix.lower()
    if extension not in COMPONENTS:
        raise ValueError(f"Unsupported Office package extension: {extension}")
    return COMPONENTS[extension]


def verify_office(path, *, baseline=None, options=None, font_file=None):
    component = component_for(path)
    if baseline is not None and (component != "et" or component_for(baseline) != "et"):
        raise ValueError("A baseline is supported for ET formula comparisons")
    if font_file is not None and component != "wpp":
        raise ValueError("A metric font file is supported for WPP layout checks")
    if component == "writer":
        from writer.official_doc import GB9704Template, ThesisTemplate
        from writer.oxml_writer import writer_drc

        params = WriterChecks.model_validate(options or {})
        if params.template is not None and params.profile is None:
            raise ValueError("Select an official or thesis profile for a custom template")
        templates = {"official": GB9704Template, "thesis": ThesisTemplate}
        template = templates[params.profile].model_validate(params.template or {}) if params.profile else None
        report = writer_drc(path, template=template, available_fonts=params.available_fonts,
                            required_table_headers=params.required_table_headers)
    elif component == "et":
        from spreadsheet.formula_drc import formula_drc

        params = EtChecks.model_validate(options or {})
        report = formula_drc(path, baseline=baseline, expected_ids=params.expected_ids, use_caches=params.use_caches)
    elif component == "wpp":
        params = WppChecks.model_validate(options or {})
        report = layout_drc(path, options=params.layout, slide=params.slide, font_file=font_file)
    else:
        if options:
            raise ValueError("OFD structure verification has no options")
        report = inspect_and_verify_ofd(path)
    if component != "ofd":
        report["opc"] = verify_opc(path)
    return {"component": component, **report}
