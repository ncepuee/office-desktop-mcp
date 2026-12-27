# Desktop validation

## 1.1.0 integration checks

- The base server exposes five tools. Offline tests use simulated MCP sessions to check provider identity, tool discovery, response forwarding, serialization and failure handling. CI also checks the wheel allowlist against the checkout.
- A Windows desktop test connected the Microsoft Visio MCP preview and optional local equation providers to Codex. It exercised all 18 tools, including Excel and PowerPoint creation and readback. These integrations require separately installed software. Hosted CI does not run desktop Office.
- A synthetic drawing retained three native nodes and two connectors after a label update, save and reopen. Three equations imported from Word retained native data and previews after a second save in Visio. We checked the embedded data and the rendered output. Interactive double-click editing in Visio was outside this test.
- Hidden mode can show a splash screen and the main window briefly at startup. Both PDF export intents distorted some equations in the multi-equation drawing. PNG output at 300 dpi rendered correctly. Check the final output before distributing it.

## 1.0.0 baseline

The 1.0.0 implementation was exercised on Windows x64 with Office LTSC 2024 (16.0.17932.21236), Python 3.13 and Codex CLI 0.180.0. The local run used an ephemeral Codex session, the MCP tool inventory and actual tool calls. It opened no personal files. CI runs the offline suite and a stdio handshake without installed Office.

| App | Create, export and reopen | Edit a separate copy |
|---|---|---|
| Word | Heading, literal replacement, bold range, comment, built-up equation, three-line table | Replace text and verify it in the DOCX XML |
| Excel | Named sheet, styled range, SUM equal to 60, chart, formula and Markdown readback | Add a worksheet and copy a reordered range into another sheet |
| PowerPoint | One slide with named objects and two connected arrows | Edit text, move the title, change the background and add a slide with a table |

The run checked all three PDF exports, compared each source file's SHA-256 before and after editing, and confirmed that existing output names were refused. Created Office processes exited. No visible window was observed for those processes at roughly 50 ms sampling intervals. This cannot exclude a shorter transient. Add-ins and other Office versions may behave differently.

## Reproduce

From an installed source checkout, run `python scripts/smoke.py` for a stdio handshake and example lookup. Close PowerPoint and run `python scripts/smoke.py --office` to create, export and reopen all three examples in a temporary directory. The latter test requires desktop Office and checks COM readback, PDF headers, ZIP integrity, window samples and process exit. The separate edit-copy checks in the table were performed through Codex.

The server uses no UI input automation. The interactive Windows account and installed Office control document appearance, metadata and access permissions. Tests do not cover Office on a server, concurrent editing by multiple users, protected documents or recovery after a machine failure.
