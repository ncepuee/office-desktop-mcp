# Contributing

Use a separate virtual environment on Windows and an installed copy of the project. The worker starts in isolated Python mode and does not rely on the user site or a development PYTHONPATH.

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -e .
python -m unittest discover -s tests -v
python scripts/check_version.py
python scripts/smoke.py
office-desktop-mcp --doctor
```

The optional `python scripts/smoke.py --office` performs live checks on a signed-in desktop. Close PowerPoint first. See [validation](docs/validation.md).

Build wheels in a fresh checkout. Run `python scripts/check_wheel.py <wheel-path>` before installation. The script checks the exact file list and compares each shipped module and license with its source. Update the allowlist deliberately when adding a public module. Keep all external providers, desktop files, local configuration, binaries and real test outputs outside the source tree.

Submit focused pull requests with tests. Keep examples synthetic, retain licensing notices, and never commit local settings or generated Office files. Describe which checks ran on a real desktop. Avoid clipboard, active selection, window focus and global process termination.

## Releases

Use `pyproject.toml` as the version source. Update both READMEs, the changelog and applicable examples. Check the pull request, the merged commit on main and its Windows jobs. Tag that commit with an annotated `vX.Y.Z` tag and verify tag CI. Build from the clean tag with `python -m pip wheel --no-deps . -w dist` or `uv build --wheel`. Inspect the wheel contents, install it in a fresh environment and verify the stdio entry. Publish the verified wheel and SHA256SUMS.txt via a GitHub release draft. Download again and verify after publication. This project does not publish to PyPI.

Remove the integration with `codex mcp remove office-desktop-mcp`. To upgrade, install a new release wheel into the same environment, check `--doctor` and restart the client. To roll back, install the previous verified wheel. For a first installation, unregister the server.
