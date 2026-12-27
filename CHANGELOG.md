# Changelog

## 1.1.0 · 2026-12-28

- Connect Microsoft's separately installed Visio Desktop MCP preview. One stdio session retains diagram IDs across eight drawing tools, from stencil search to validation and export.
- Keep the five original tools by default. Use `office_status` for provider readiness and `office_examples` with `app="visio"` for an example workflow.
- Add optional client adapters for Word MathType insertion and five Visio equation tools. The external providers and their dependencies are separate installations. Native Word equations still work without them.
- Upgrade in the existing environment and restart the client. Disable a duplicate standalone Visio entry after verifying the integrated tools. An active `OFFICE_MCP_ROOT` keeps both Visio providers disabled.
- Visio needs explicit saves. The preview can briefly show a startup window. Inspect PDFs containing multiple equations for horizontal distortion. See the [Visio guide](docs/visio.md).

## 1.0.0 · 2026-12-28

- First Windows desktop release, with a local stdio interface for Word, Excel and PowerPoint.
- Five tools expose runtime status, executable examples and 28 typed application actions.
- Read local documents, save native edits to a new path and export PDFs. No existing destination is overwritten.
- Requires desktop Office and a signed-in Windows account. The first version supports DOCX, XLSX and PPTX. PowerPoint must be closed before presentation jobs.
