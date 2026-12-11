# wordlive MCP bundle (`.mcpb`)

This directory packages wordlive's MCP server as an **MCP bundle** — a single
`.mcpb` file you drag onto Claude Desktop's *Extensions* pane to install the
server in one click, no JSON editing.

The bundle carries no wordlive code: `manifest.json` + `pyproject.toml` declare a
dependency on the published `wordlive[mcp,snapshot]` package, and `src/server.py`
is a thin launcher. At load time Claude Desktop's `uv` runtime installs and runs
`wordlive-mcp` from PyPI.

A released bundle also carries a `uv.lock`, which is **generated, not checked in**
(it is in `.gitignore`). It pins every dependency to an exact version and hash, so
an installed bundle keeps running the versions it was released with instead of
re-resolving against whatever PyPI serves that day. The release workflow writes it
after the PyPI publish, because it has to pin the wordlive version that was just
published.

## Requirements

- Windows with Microsoft Word installed (wordlive drives a live Word over COM).
- A recent Claude Desktop (the one with the *Extensions* / MCP-bundle installer).
- [`uv`](https://docs.astral.sh/uv/) on PATH — the bundle's declared runtime.

## Install (end users)

1. Download `wordlive.mcpb` (a release asset, or build it below).
2. Open Claude Desktop → **Settings → Extensions** and drop the file in (or
   double-click it).
3. Open a `.docx` in Word, and the `word_read` / `word_write` / `word_exec` /
   `word_snapshot` tools appear.

Prefer to wire it up by hand? `wordlive install-mcp` writes the same
`mcpServers` entry into your client config — see the
[MCP docs](https://thomas-villani.github.io/wordlive/mcp/).

## Privacy Policy

The bundle collects no data, sends nothing anywhere, and has no telemetry: it
runs `wordlive-mcp` locally and drives the Word instance already open on your
machine over COM. Your documents stay on that machine. What your MCP client
does with the content it reads is governed by that client's own policy.

Full text: <https://thomas-villani.github.io/wordlive/privacy/> (also declared as
`privacy_policies` in `manifest.json`).

## Build / repack

```bash
npm install -g @anthropic-ai/mcpb   # one-time
uv lock                              # writes uv.lock; pins the newest wordlive on PyPI
mcpb validate manifest.json
mcpb pack . wordlive.mcpb            # from this dir (bare `mcpb pack` names it mcpb.mcpb)
```

Don't skip `uv lock`: a bundle packed without `uv.lock` still works, but it
resolves fresh on each install. A local `.venv/` that `uv` may create here is
excluded by `.mcpbignore`.

## Why `mcp` is capped below 2

The server imports `mcp.server.fastmcp`, which `mcp` 2.0 removed (FastMCP became
`MCPServer`). wordlive releases up to 0.19.0 declared an uncapped `mcp>=1.2`, so
their bundles broke on a fresh install once 2.0 shipped. The cap is repeated in
this `pyproject.toml` so the bundle is safe whichever wordlive release it pulls.

The bundle version is kept in lock-step with the package by `bump-my-version`
(see `[tool.bumpversion]` in the root `pyproject.toml`): a release bumps
`manifest.json`, this `pyproject.toml`, and its `wordlive[mcp,snapshot]>=` pin
together.
