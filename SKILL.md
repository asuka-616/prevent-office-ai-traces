---
name: prevent-ai-traces
description: Mandatory companion to docx, spreadsheets, and presentations whenever creating or editing any Word, Excel, or PowerPoint file (.docx, .xlsx, .pptx). Makes generated files look like native Office documents by using the machine's default account for creator and lastModifiedBy, replacing generator placeholders, and preventing AI/tool traces.
---

# Prevent AI Traces

Make generated and edited Office deliverables look like ordinary documents saved by the local user. Prevent model, generator, and placeholder identities from entering Office metadata.

## Activation

Apply this skill together with the format-specific skill whenever a Word, Excel, or PowerPoint file is created, edited, regenerated, or exported, even when the user does not mention metadata. Do not wait for a separate metadata request. Load the format skill for the content workflow and this skill for the mandatory pre-delivery guard.

## Generation Rules

- For a new or regenerated deliverable, write the machine's native default account to both `creator` / 作者 and `lastModifiedBy` / 最后保存者. A normal new Word document uses the same account in both fields.
- Resolve the native account in this order: `--account`, `OFFICE_DEFAULT_ACCOUNT`, `~/.codex/prevent-ai-traces-account.txt`, Office `HKCU\Software\Microsoft\Office\Common\UserInfo\UserName`, then the Windows username. On this machine, the local account file supplies the Office display name used by Word when it differs from the registry value.
- When editing an existing file whose original author must remain, use `--preserve-author` or `--preserve-existing`. Without those flags, template authors and generator placeholders such as `课程项目组`, `Un-named`, `Unknown`, `Author`, or `User` are replaced by the native default account.
- Set title and subject from the deliverable itself. Do not add keywords, comments, company, manager, or generator fields unless they are already part of the template or the user requests them.
- Never write `OpenAI`, `Codex`, `ChatGPT`, `artifact-tool`, or similar tool names into file properties, themes, custom properties, or hidden XML.
- Use neutral theme names such as `Office Theme`. Some spreadsheet generators inject a theme name such as `ChatGPT` even when visible properties look clean.
- Start from a neutral template when practical. Still validate the exported package because a library or application may inject metadata.
- Native Word, Excel, and WPS saves normally set `lastModifiedBy` from the signed-in Office/Windows profile. Preserve that native behavior.

## Required Export Step

Run the metadata guard on the staging file before giving it its final deliverable name. By default it stamps both account fields with the native default account:

```bash
python scripts/office_metadata_guard.py /path/to/file.docx
python scripts/office_metadata_guard.py /path/to/file.xlsx
python scripts/office_metadata_guard.py /path/to/file.pptx
```

The guard operates on the Office package itself:

- writes the native default account to `dc:creator` and `cp:lastModifiedBy`;
- supports explicit `--author`, `--last-modified-by`, and `--account` overrides;
- keeps a normal existing value only when `--preserve-author`, `--preserve-last-modified-by`, or `--preserve-existing` is requested;
- removes other metadata values when they contain an AI/tool marker;
- removes marker-bearing custom properties;
- normalizes marker-bearing theme names to `Office Theme`;
- checks document properties, theme parts, and custom XML for remaining markers;
- leaves document body text, images, formulas, styles, tables, comments, and relationships unchanged.

Use `--check-only` for read-only validation. By default it requires `creator` and `lastModifiedBy` to match the native default account and metadata to be free of AI/tool/placeholder names:

```bash
python scripts/office_metadata_guard.py --check-only /path/to/file.xlsx
```

If the guard reports a remaining marker in a non-theme custom XML part, inspect that part instead of blindly replacing user content. Use `--author "Display Name"` or `--last-modified-by "Display Name"` only when the user explicitly requests different values. Use `--preserve-author` only when an existing template author must be retained.

## Library-Specific Setup

- **docx-js:** do not let a library write `Un-named` or a tool name into `creator` or `lastModifiedBy`; the export guard fills the native default account when needed.
- **artifact-tool spreadsheets:** export to a staging file and run the guard before renaming it. Its default workbook theme can contain a `ChatGPT` theme name even when `docProps` are neutral.
- **PowerPoint libraries:** preserve user/template metadata and prevent the library from adding its own identity, then run the guard on the exported `.pptx`.

Do not report a file as clean merely because the normal File → Properties dialog looks clean. Validate the ZIP package before delivery.
