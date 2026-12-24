#!/usr/bin/env python3
"""Prevent AI/tool metadata traces in Office Open XML deliverables."""

from __future__ import annotations

import argparse
import os
import re
import sys
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile


MARKERS = ("openai", "codex", "chatgpt", "artifact-tool", "artifact_tool")
NS = {
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "dc": "http://purl.org/dc/elements/1.1/",
    "dcterms": "http://purl.org/dc/terms/",
    "ep": "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
    "cust": "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties",
    "vt": "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
}
for prefix, uri in NS.items():
    ET.register_namespace(prefix, uri)

NEUTRAL_APPLICATIONS = {
    ".docx": "Microsoft Office Word",
    ".xlsx": "Microsoft Excel",
    ".pptx": "Microsoft Office PowerPoint",
}


def contains_marker(value: str) -> bool:
    folded = value.casefold()
    return any(marker in folded for marker in MARKERS)


def xml_bytes(root: ET.Element) -> bytes:
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def set_or_remove(parent: ET.Element, tag: str, value: str | None) -> None:
    node = parent.find(tag)
    if value:
        if node is None:
            node = ET.SubElement(parent, tag)
        node.text = value
    elif node is not None:
        parent.remove(node)


def normalize_core(data: bytes, author: str | None) -> bytes:
    root = ET.fromstring(data)
    for tag in (
        f"{{{NS['dc']}}}creator",
        f"{{{NS['cp']}}}lastModifiedBy",
    ):
        if author is not None:
            set_or_remove(root, tag, author)
        else:
            node = root.find(tag)
            if node is not None and node.text and contains_marker(node.text):
                root.remove(node)
    for tag in (
        f"{{{NS['cp']}}}keywords",
        f"{{{NS['dc']}}}description",
    ):
        node = root.find(tag)
        if node is not None and node.text and contains_marker(node.text):
            root.remove(node)
    return xml_bytes(root)


def normalize_app(data: bytes, ext: str, company: str | None) -> bytes:
    root = ET.fromstring(data)
    app_tag = f"{{{NS['ep']}}}Application"
    company_tag = f"{{{NS['ep']}}}Company"
    manager_tag = f"{{{NS['ep']}}}Manager"
    app = root.find(app_tag)
    if app is not None and app.text and contains_marker(app.text):
        app.text = NEUTRAL_APPLICATIONS[ext]
    company_node = root.find(company_tag)
    if company is not None and company_node is not None and company_node.text and contains_marker(company_node.text):
        company_node.text = company
    manager = root.find(manager_tag)
    if manager is not None and manager.text and contains_marker(manager.text):
        root.remove(manager)
    return xml_bytes(root)


def normalize_custom(data: bytes) -> bytes:
    root = ET.fromstring(data)
    for prop in list(root.findall(f"{{{NS['cust']}}}property")):
        raw = ET.tostring(prop, encoding="unicode")
        if contains_marker(raw):
            root.remove(prop)
    return xml_bytes(root)


def normalize_theme(data: bytes) -> bytes:
    text = data.decode("utf-8")
    pattern = re.compile(r'(name=")([^"]*)(")', re.IGNORECASE)

    def repl(match: re.Match[str]) -> str:
        return match.group(1) + ("Office Theme" if contains_marker(match.group(2)) else match.group(2)) + match.group(3)

    return pattern.sub(repl, text).encode("utf-8")


def target_part(name: str) -> bool:
    lower = name.casefold()
    return (
        lower.startswith("docprops/")
        or lower.startswith("customxml/")
        or bool(re.match(r"(word|xl|ppt)/theme/theme\d+\.xml$", lower))
    )


def scan_part(data: bytes) -> list[str]:
    text = data.decode("utf-8", errors="ignore").casefold()
    return [marker for marker in MARKERS if marker in text]


def process(path: Path, author: str | None, company: str | None, check_only: bool) -> tuple[bool, list[str]]:
    ext = path.suffix.casefold()
    if ext not in NEUTRAL_APPLICATIONS:
        raise ValueError(f"Unsupported Office file: {path}")
    report: list[str] = []
    remaining: list[str] = []
    changed_parts: list[str] = []
    fd, temp_name = tempfile.mkstemp(prefix=f".{path.stem}.", suffix=path.suffix, dir=path.parent)
    os.close(fd)
    temp_path = Path(temp_name)
    try:
        with ZipFile(path, "r") as zin, ZipFile(temp_path, "w", ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                lower = item.filename.casefold()
                original = data
                if item.filename.endswith(".xml") and target_part(item.filename):
                    if check_only:
                        markers = scan_part(data)
                        if markers:
                            remaining.append(f"{item.filename}: {', '.join(markers)}")
                        zout.writestr(item, data)
                        continue
                    if lower == "docprops/core.xml":
                        data = normalize_core(data, author)
                    elif lower == "docprops/app.xml":
                        data = normalize_app(data, ext, company)
                    elif lower == "docprops/custom.xml":
                        data = normalize_custom(data)
                    elif re.match(r"(word|xl|ppt)/theme/theme\d+\.xml$", lower):
                        data = normalize_theme(data)
                    if data != original:
                        changed_parts.append(item.filename)
                    markers = scan_part(data)
                    if markers:
                        remaining.append(f"{item.filename}: {', '.join(markers)}")
                zout.writestr(item, data)

        if check_only:
            temp_path.unlink(missing_ok=True)
            return not remaining, remaining

        if remaining:
            temp_path.unlink(missing_ok=True)
            return False, remaining

        os.replace(temp_path, path)
        report.append(f"{path.name}: changed {', '.join(changed_parts) if changed_parts else 'no marker-bearing parts'}")
        return True, report
    finally:
        temp_path.unlink(missing_ok=True)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("files", nargs="+", type=Path)
    parser.add_argument("--author", default=None, help="Optional explicit author; omit to preserve native Office/user metadata, pass empty string only when explicitly requested")
    parser.add_argument("--company", default=None, help="Explicit company only when marker-bearing company metadata exists")
    parser.add_argument("--check-only", action="store_true")
    args = parser.parse_args()

    failed = False
    for path in args.files:
        ok, lines = process(path, args.author, args.company, args.check_only)
        for line in lines:
            print(line)
        if args.check_only:
            print(f"{path.name}: {'clean' if ok else 'MARKERS FOUND'}")
            if not ok:
                failed = True
        elif not ok:
            failed = True
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
