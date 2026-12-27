# File and session safety

Use this local stdio server only with a trusted client and documents you trust. It runs with your Windows account. It cannot establish that an Office document is harmless. Review confidential content before sending a tool request or returning document text to a model.

## Optional local integrations

Only configure trusted executables, DLLs and scripts. Keep their installation directories under your control. The optional Word MathType feature runs the locally installed MathType Commands template in an isolated Word instance. Its files are checked before publication.

The [Visio tools](docs/visio.md) forward calls to separately installed local services. They have their own file and save policies. Use trusted files, work on copies, and explicitly save to a fresh path. Native Visio can save in place, overwrite files or discard changes when requested. `VISIO_MCP_ROOT` only supplies a default output directory. Setting `OFFICE_MCP_ROOT` disables both Visio providers to keep the Office path restriction effective.

## Word, Excel and PowerPoint

- The default allows local fixed-drive paths accessible to your account. Set the server environment variable `OFFICE_MCP_ROOT` to an existing folder for a narrower scope. This is a path check, not an operating system sandbox. Do not allow untrusted users to change the folder, junctions or files during a job.
- Input is limited to unencrypted local DOCX, XLSX and PPTX packages. The server rejects macro-enabled content types, common active components, linked data sources and most external relationships. Ordinary web and email hyperlinks are allowed. The server does not follow them. Files with a Windows zone marker are rejected. Do not use untrusted downloads or externally supplied templates.
- The server reads a temporary copy with automation macros disabled. It does not run user scripts. Excel text is written literally. Formula actions accept a small set of local expressions. Existing workbooks may still contain complex formulas or embedded objects. For sensitive files, inspect content and work in a dedicated account.
- Target names must be new. Word comments, document properties and generated PDFs may contain the Office user's identity. Remove personal metadata before sharing. Temporary cleanup may be interrupted by a crash.
- If a job times out, inspect the output path and possible Office prompts before retrying. Do not kill all Office processes. PowerPoint jobs refuse to attach to a running application. Close PowerPoint yourself only after saving your work.

This project targets an interactive desktop. See [Microsoft's guidance on unattended Office automation](https://support.microsoft.com/en-us/visio/considerations-for-server-side-automation-of-office).

To report a sensitive issue, contact the maintainer privately via their GitHub profile. For public reports use a synthetic file and remove private paths, tokens, personal information and document contents.
