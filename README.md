# MCP acceptance

Reproducible external MCP service tests, on standard GitHub-hosted public runners.

## Excel MCP

The manual workflow compares exact PyPI universal wheels excel-mcp-server 2.3.7 and 2.3.8 on macOS ARM64 (CPython 3.12). It selects one common, compatible dependency set from the pinned upstream 2.3.8 lock; the package wheels and all 32 dependency wheels are bound to literal official files.pythonhosted.org URLs, sizes and SHA-256 digests. Wheel archives are inspected and installed offline into temporary virtual environments after hash checks. No source builds, model calls, credentials, user workbooks, or private product source are used.

The actual service entry point uses the catalog's runtime flags: stdio --allow-dir . --read-only --tools workbooks with EXCEL_FILES_PATH empty and selected synthetic cwd. Each version runs in a separate connection for each protocol era: modern MCP 2026-07-28 (server/discover and per-request protocol metadata, no initialize), and legacy MCP 2025-11-25 (initialize and initialized). Each era must list exactly five tools with schemas equal between versions, describe/read generated test workbooks, reject outside/traversal/symlink and unregistered write calls, preserve fixture hashes, and close their process group. A small cancellation probe reports the race outcome, not a guaranteed cancellation.

The workflow is manual only and uses a standard public macos-15 runner. This is upstream MCP service acceptance, not a test of uvx resolution, DesireCore client installation/catalog acquisition, Agent tool routing, production approvals or audit behavior. Do not infer marketplace readiness or claim independent security certification. Review results separately before any registry change.

Public source references:
- [Excel MCP v2.3.7](https://github.com/haris-musa/excel-mcp-server/tree/aa9c33d65d3967dd31723d165aa0526ccc952feb)
- [Excel MCP v2.3.8](https://github.com/haris-musa/excel-mcp-server/tree/5e144247e911fc242254559619e1bfce81d0ea58)
- [PyPI 2.3.7](https://pypi.org/project/excel-mcp-server/2.3.7/)
- [PyPI 2.3.8](https://pypi.org/project/excel-mcp-server/2.3.8/)
