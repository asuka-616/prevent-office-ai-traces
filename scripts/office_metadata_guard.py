#!/usr/bin/env python3
"""Prevent AI/tool metadata traces in Office Open XML deliverables."""

from __future__ import annotations

import argparse
import getpass
import os
import re
import sys
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile


MARKERS = ("openai", "codex", "chatgpt", "artifact-tool", "artifact_tool")
PLACEHOLDER_ACCOUNTS = {"", "un-named", "unnamed", "unknown", "author", "user", "username", "-", "n/a", "none"}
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


def default_account() -> str:
    """Return the local Office display account or a native Windows fallback."""
    configured = os.environ.get("OFFICE_DEFAULT_ACCOUNT", "").strip()
    if configured:
        return configured
    account_file = Path.home() / ".codex" / "prevent-ai-traces-account.txt"
    if account_file.exists():
        configured = account_file.read_text(encoding="utf-8-sig").strip()
        if configured:
            return configured
    try:
        import winreg

        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Office\Common\UserInfo") as key:
            value, _ = winreg.QueryValueEx(key, "UserName")
            if isinstance(value, str) and value.strip():
                return value.strip()
    except (ImportError, OSError):
        pass
    return (os.environ.get("USERNAME") or getpass.getuser() or "").strip()


def is_placeholder_account(value: str | None) -> bool:
    return value is None or value.strip().casefold() in PLACEHOLDER_ACCOUNTS


def is_natural_account(value: str | None) -> bool:
    return not is_placeholder_account(value) and not contains_marker(value or "")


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


def normalize_core(
    data: bytes,
    account: str,
    author_override: str | None,
    modified_override: str | None,
    preserve_author: bool,
    preserve_modified: bool,
) -> bytes:
    root = ET.fromstring(data)
    creator_tag = f"{{{NS['dc']}}}creator"
    modified_tag = f"{{{NS['cp']}}}lastModifiedBy"
    creator = root.find(creator_tag)
    current_creator = creator.text.strip() if creator is not None and creator.text else None
    if author_override is not None:
        set_or_remove(root, creator_tag, author_override)
    elif not (preserve_author and is_natural_account(current_creator)):
        set_or_remove(root, creator_tag, account)
    modified = root.find(modified_tag)
    current_modified = modified.text.strip() if modified is not None and modified.text else None
    if modified_override is not None:
        set_or_remove(root, modified_tag, modified_override)
    elif not (preserve_modified and is_natural_account(current_modified)):
        set_or_remove(root, modified_tag, account)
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


def check_core(
    data: bytes,
    expected_account: str,
    author_override: str | None,
    modified_override: str | None,
    preserve_author: bool,
    preserve_modified: bool,
) -> list[str]:
    issues = []
    markers = scan_part(data)
    if markers:
        issues.append("AI/tool markers: " + ", ".join(markers))
    root = ET.fromstring(data)
    creator = root.find(f"{{{NS['dc']}}}creator")
    actual_creator = (creator.text or "").strip() if creator is not None else ""
    expected_creator = author_override if author_override is not None else expected_account
    if preserve_author:
        if not is_natural_account(actual_creator):
            issues.append(f"dc:creator is {actual_creator!r}; expected a natural account")
    elif actual_creator != expected_creator:
        issues.append(f"dc:creator is {actual_creator!r}; expected {expected_creator!r}")
    modified = root.find(f"{{{NS['cp']}}}lastModifiedBy")
    actual_modified = (modified.text or "").strip() if modified is not None else ""
    expected_modified = modified_override if modified_override is not None else expected_account
    if preserve_modified:
        if not is_natural_account(actual_modified):
            issues.append(f"cp:lastModifiedBy is {actual_modified!r}; expected a natural account")
    elif actual_modified != expected_modified:
        issues.append(f"cp:lastModifiedBy is {actual_modified!r}; expected {expected_modified!r}")
    return issues


def process(
    path: Path,
    account: str,
    author_override: str | None,
    modified_override: str | None,
    preserve_author: bool,
    preserve_modified: bool,
    company: str | None,
    check_only: bool,
) -> tuple[bool, list[str]]:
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
                        if lower == "docprops/core.xml":
                            issues = check_core(
                                data,
                                account,
                                author_override,
                                modified_override,
                                preserve_author,
                                preserve_modified,
                            )
                            if issues:
                                remaining.append(f"{item.filename}: {'; '.join(issues)}")
                        else:
                            markers = scan_part(data)
                            if markers:
                                remaining.append(f"{item.filename}: {', '.join(markers)}")
                        zout.writestr(item, data)
                        continue
                    if lower == "docprops/core.xml":
                        data = normalize_core(
                            data,
                            account,
                            author_override,
                            modified_override,
                            preserve_author,
                            preserve_modified,
                        )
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
    parser.add_argument("--account", default=None, help="Native account value for both fields; default reads OFFICE_DEFAULT_ACCOUNT, the local config file, Office UserInfo, then Windows username")
    parser.add_argument("--author", default=None, help="Optional explicit creator/author override")
    parser.add_argument("--last-modified-by", default=None, help="Optional explicit last-saved-by override")
    parser.add_argument("--preserve-author", action="store_true", help="Keep an existing natural creator instead of writing the native account")
    parser.add_argument("--preserve-last-modified-by", action="store_true", help="Keep an existing natural last-saved-by instead of writing the native account")
    parser.add_argument("--preserve-existing", action="store_true", help="Preserve natural existing values for both creator and lastModifiedBy")
    parser.add_argument("--company", default=None, help="Explicit company only when marker-bearing company metadata exists")
    parser.add_argument("--check-only", action="store_true")
    args = parser.parse_args()
    account = (args.account or default_account()).strip()
    if not account:
        print("ERROR: no native Office/Windows account could be determined", file=sys.stderr)
        return 1
    preserve_author = args.preserve_author or args.preserve_existing
    preserve_modified = args.preserve_last_modified_by or args.preserve_existing

    failed = False
    for path in args.files:
        ok, lines = process(
            path,
            account,
            args.author,
            args.last_modified_by,
            preserve_author,
            preserve_modified,
            args.company,
            args.check_only,
        )
        for line in lines:
            print(line)
        if args.check_only:
            print(f"{path.name}: {'clean' if ok else 'ISSUES FOUND'}")
            if not ok:
                failed = True
        elif not ok:
            failed = True
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
