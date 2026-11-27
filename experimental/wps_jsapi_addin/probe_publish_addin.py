# SPDX-License-Identifier: Apache-2.0
"""Validate the optional JSAPI template without loading the add-in."""

import json
import os
from pathlib import Path
import sys
from urllib.parse import urlsplit
from xml.etree import ElementTree as ET


CUSTOM_UI = "http://schemas.microsoft.com/office/2006/01/customui"
COMPONENTS = {"wps", "et", "wpp"}


def _xml(path):
    data = path.read_bytes()
    if len(data) > 256 * 1024 or b"<!DOCTYPE" in data.upper():
        raise ValueError(f"Unexpected XML structure in {path.name}")
    return ET.fromstring(data)


def validate(directory):
    directory = Path(directory)
    manifest = json.loads((directory / "manifest.json").read_text(encoding="utf-8"))
    expected = {"ribbon": "ribbon.xml", "entry": "main.js", "bridge": "js/bridge.js",
                "publishTemplate": "publish.xml.template"}
    if manifest.get("schema") != "wps-core-jsapi-experiment/v1" or manifest.get("license") != "MIT":
        raise ValueError("Invalid experiment manifest")
    if set(manifest.get("components", ())) != COMPONENTS or any(
            manifest.get(key) != value for key, value in expected.items()):
        raise ValueError("The add-in paths or host components do not match the template")
    if any(not (directory / path).is_file() for path in expected.values()):
        raise ValueError("An add-in asset is missing")
    publish = _xml(directory / expected["publishTemplate"])
    if publish.tag != "jsplugins" or len(publish) != 3 or {item.get("type") for item in publish} != COMPONENTS:
        raise ValueError("The publish template needs one entry per host")
    names = set()
    for entry in publish:
        url = urlsplit(entry.get("url", ""))
        if (entry.tag != "jspluginonline" or not entry.get("name") or entry.get("name") in names
                or entry.get("enable") != "" or url.scheme != "https" or url.hostname != "addons.example.invalid"):
            raise ValueError("The sample must use distinct, disabled online entries with the placeholder URL")
        names.add(entry.get("name"))
    ribbon = _xml(directory / expected["ribbon"])
    callbacks = {button.get("onAction") for button in ribbon.iter(f"{{{CUSTOM_UI}}}button")}
    if ribbon.tag != f"{{{CUSTOM_UI}}}customUI" or callbacks != set(manifest.get("commands", ())):
        raise ValueError("The ribbon and manifest callbacks differ")
    return {"template_valid": True, "components": sorted(COMPONENTS), "callbacks": sorted(callbacks)}


def probe(directory):
    info = validate(directory)
    appdata = os.environ.get("APPDATA")
    installation = Path(appdata) / "kingsoft" / "wps" / "jsaddons" if sys.platform == "win32" and appdata else None
    return {**info, "platform": sys.platform,
            "user_addin_directory_present": bool(installation and installation.is_dir()),
            "user_publish_xml_present": bool(installation and (installation / "publish.xml").is_file()),
            "host_probe": "not_run", "installation": "manual_opt_in"}


if __name__ == "__main__":
    try:
        print(json.dumps(probe(Path(__file__).resolve().parent), ensure_ascii=False))
    except (OSError, ValueError, ET.ParseError) as error:
        print(json.dumps({"template_valid": False, "error": str(error)}, ensure_ascii=False))
        raise SystemExit(1) from error
