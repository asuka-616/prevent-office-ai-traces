---
name: prevent-office-ai-traces
description: Create or export Word, Excel, and PowerPoint files without injected AI/tool metadata traces while preserving native Office and user metadata. Use when producing Office deliverables for external submission or publication.
---

# Prevent Office AI Traces

Prevent model or generator tool identifiers from entering Office deliverables. Treat this as part of file creation and export, not as a routine cleanup task.

## Generation Rules

- Do not invent metadata from the model's identity. Use the native application's defaults, the supplied template, or user-provided values.
- Preserve existing `creator` and `lastModifiedBy` values written by Word, Excel, WPS, or the Windows/Office account. Do not erase or replace a normal user name merely to make author metadata blank.
- Explicitly clear author fields only when the user asks for blank metadata or when a chosen generation library would itself stamp a tool name such as `OpenAI` or `artifact-tool`.
- Set title and subject from the deliverable itself. Do not add keywords, comments, company, manager, or generator fields unless they are already part of the template or the user requests them.
- Never write `OpenAI`, `Codex`, `ChatGPT`, `artifact-tool`, or similar tool names into file properties, themes, custom properties, or hidden XML.
- Use neutral theme names such as `Office Theme`. Some spreadsheet generators inject a theme name such as `ChatGPT` even when visible properties look clean.
- Start from a neutral template when practical. Still validate the exported package because a library or application may inject metadata.
- Native Word, Excel, and WPS saves normally set `lastModifiedBy` from the signed-in Office/Windows profile. Preserve that native behavior.

## Required Export Step

Run the metadata guard on the staging file before giving it its final deliverable name. By default it changes only marker-bearing metadata:

```bash
python scripts/office_metadata_guard.py /path/to/file.docx
python scripts/office_metadata_guard.py /path/to/file.xlsx
python scripts/office_metadata_guard.py /path/to/file.pptx
```

The guard operates on the Office package itself:

- removes `dc:creator`, `cp:lastModifiedBy`, or other metadata values only when they contain an AI/tool marker;
- removes marker-bearing custom properties;
- normalizes marker-bearing theme names to `Office Theme`;
- checks document properties, theme parts, and custom XML for remaining markers;
- leaves document body text, images, formulas, styles, tables, comments, and relationships unchanged.

Use `--check-only` for read-only validation:

```bash
python scripts/office_metadata_guard.py --check-only /path/to/file.xlsx
```

If the guard reports a remaining marker in a non-theme custom XML part, inspect that part instead of blindly replacing user content. Use `--author ""` only when the user explicitly asks to clear author metadata; use `--author "Display Name"` only when the user explicitly supplies a replacement author.

## Library-Specific Setup

- **docx-js:** set author fields only when the user supplies them or the template requires them. Do not let the library stamp a model/tool identity.
- **artifact-tool spreadsheets:** export to a staging file and run the guard before renaming it. Its default workbook theme can contain a `ChatGPT` theme name even when `docProps` are neutral.
- **PowerPoint libraries:** preserve user/template metadata and prevent the library from adding its own identity, then run the guard on the exported `.pptx`.

Do not report a file as clean merely because the normal File → Properties dialog looks clean. Validate the ZIP package before delivery.
