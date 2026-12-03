# Host integrations (draft)

| Host | Integration entry | Status |
|---|---|---|
| Codex | Original .codex-plugin/plugin.json and AGENTS.md | Original metadata copied; installation not tested |
| Claude Code | CLAUDE.md | Instruction adapter; not tested |
| Gemini CLI | GEMINI.md | Instruction adapter; not tested |
| Cursor | .cursor/rules/consulting-ppt-master.mdc | Proposed project rule; not tested |
| Windsurf | .windsurf/rules/consulting-ppt-master.md | Proposed project rule; not tested |
| OpenCode | AGENTS.md | Proposed instruction adapter; not tested |
| Local agent | apex_cli.py + AGENTS.md | CLI forwarding only; no bundled LLM or image API |

No host-specific image API, credentials, or automatic tool integration are included. Use actual host tools and the upstream evidence contract. A host without required capabilities must stop.
