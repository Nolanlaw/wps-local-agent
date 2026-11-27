# SPDX-License-Identifier: Apache-2.0
"""Field refresh, pagination convergence and fixed-format Writer exports."""

from pathlib import Path
import re
import time

from core.com_ex import com_error
from core.native_host import HostFailure, open_working_copy
from core.package_edit import new_output
from ofd.ofd_engine import OfdDocument, create_ofd, inspect_and_verify_ofd


WD_EXPORT_PDF = 17
WD_SAVE_OFD = 25
WD_STATISTIC_PAGES = 2
_LOCAL_FIELDS = {"DATE", "TIME", "PAGE", "NUMPAGES", "SECTIONPAGES", "SEQ", "REF", "PAGEREF",
                 "STYLEREF", "NOTEREF", "DOCPROPERTY", "TITLE", "AUTHOR", "TOC", "="}


def wait_for_typography(extension, *, timeout=30, interval=.1, pump=lambda: None):
    if timeout <= 0 or interval <= 0:
        raise ValueError("The typography timeout and polling interval must be positive")
    states, consecutive = [], 0
    deadline = time.monotonic() + timeout
    while time.monotonic() <= deadline:
        pump()
        ready = bool(extension.IsTypographyFinished)
        if not states or states[-1] != ready:
            states.append(ready)
        consecutive = consecutive + 1 if ready else 0
        if consecutive >= 2:
            return {"status": "converged", "transitions": states}
        time.sleep(min(interval, max(0, deadline - time.monotonic())))
    raise HostFailure("TYPOGRAPHY_TIMEOUT", "WPS Writer pagination did not converge", transitions=states)


def _update_fields(document):
    updated, skipped = 0, set()
    for index in range(1, document.TablesOfContents.Count + 1):
        document.TablesOfContents.Item(index).Update()
        updated += 1
    stories = [document.Content]
    for index in range(1, document.Sections.Count + 1):
        section = document.Sections.Item(index)
        for collection in (section.Headers, section.Footers):
            for kind in range(1, collection.Count + 1):
                story = collection.Item(kind)
                if story.Exists:
                    stories.append(story.Range)
    for story in stories:
        fields = story.Fields
        # Updating fields can replace result runs, so iterate backwards.
        for index in range(fields.Count, 0, -1):
            field = fields.Item(index)
            name = re.match(r"[A-Za-z]+|=", field.Code.Text.strip())
            command = name[0].upper() if name else ""
            if command in _LOCAL_FIELDS - {"TOC"}:
                field.Update()
                updated += 1
            elif command != "TOC":
                skipped.add(command or "unknown")
    return {"fields_updated": updated, "field_types_skipped": sorted(skipped)}


def _export(document, target, kind):
    if kind == "pdf":
        document.ExportAsFixedFormat(str(target), WD_EXPORT_PDF)
        with target.open("rb") as output:
            header = output.read(5)
            output.seek(max(0, target.stat().st_size - 1024))
            if header != b"%PDF-" or b"%%EOF" not in output.read():
                raise ValueError("WPS did not produce a complete PDF file")
        return {"format": "pdf", "readback": "header_and_eof"}
    try:
        save_as = document.SaveAs2
    except AttributeError:
        save_as = document.SaveAs
    save_as(str(target), WD_SAVE_OFD)
    report = inspect_and_verify_ofd(target)
    if not report["ok"]:
        raise ValueError(f"WPS OFD readback failed: {report['issues']}")
    return {"format": "ofd", "page_count": report["page_count"], "signature_presence": report["signatures"]["presence"]}


def refresh_writer(source, output, *, timeout=30, fallback_ofd=False):
    """Publish a refreshed DOCX or a checked PDF/OFD from a disposable Writer copy."""
    output = Path(output)
    kind = output.suffix.lower().removeprefix(".")
    if kind not in {"docx", "pdf", "ofd"}:
        raise ValueError("Writer output must be .docx, .pdf or .ofd")
    try:
        with new_output(output) as candidate:
            with open_working_copy(source, "writer") as native:
                import pythoncom

                doc = native.document
                extension = native.extension("_DocumentEx", required=True)
                before = bool(extension.IsTypographyFinished)
                fields = _update_fields(doc)
                doc.Repaginate()
                pending = bool(extension.IsTypographyFinished)
                # With background pagination disabled in the hidden host,
                # asking for a page count completes the queued layout work.
                pages = int(doc.ComputeStatistics(WD_STATISTIC_PAGES, False))
                timing = wait_for_typography(extension, timeout=timeout, pump=pythoncom.PumpWaitingMessages)
                if pending != timing["transitions"][0]:
                    timing["transitions"].insert(0, pending)
                timing["before_refresh"] = before
                timing["page_count"] = pages
                font = native.font_status()
                if kind == "docx":
                    doc.SaveAs(str(candidate), 16)  # wdFormatDocumentDefault
                    from .oxml_writer import inspect_writer

                    inspect_writer(candidate, limit=1)
                    export = {"format": kind, "readback": "saved_ooxml"}
                else:
                    export = _export(doc, candidate, kind)
            return {"ok": True, "engine": "wps_com", "build": native.build, **fields,
                    "typography": timing, "font_missing": font, "host_options": native.options, **export}
    except HostFailure as error:
        failure = error
    except Exception as error:
        detail = com_error(error)
        message = detail["message"].casefold()
        exception_info = str(getattr(error, "excepinfo", "")).casefold()
        licensed = any(word in message + exception_info for word in
                       ("license", "subscription", "member", "授权", "会员", "訂閱", "订阅"))
        code = "LICENSE_REQUIRED_IN_HOST" if licensed else "HOST_EXPORT_FAILED"
        failure = HostFailure(code, "WPS Writer did not produce a verified export", native=detail)
    if kind == "ofd" and fallback_ofd:
        from .oxml_writer import inspect_writer

        summaries, offset = [], 0
        while offset is not None:
            inspected = inspect_writer(source, offset=offset, limit=200)
            summaries.extend(item["text"] for item in inspected["paragraphs"])
            offset = inspected["next_offset"]
        report = create_ofd(output, OfdDocument(text="\n".join(summaries)))
        return {"ok": True, "format": "ofd", "engine": "independent_text_ofd", "page_count": report["page_count"],
                "host_result": failure.report()}
    raise failure
