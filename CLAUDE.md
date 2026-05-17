# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

Agent Skills for Context Engineering — an open collection of 15 Agent Skills teaching context engineering principles for production AI agent systems. Skills are platform-agnostic (Claude Code, Cursor, GitHub Copilot, any Open Plugins-conformant tool).

**Version**: 2.1.0 | **License**: MIT | **Author**: Muratcan Koylan

Context engineering is the discipline of curating everything that enters a model's context window (system prompts, tool definitions, retrieved documents, message history, tool outputs) to maximize signal within limited attention budget.

## Repository Structure

```
agent-skills-for-context-engineering/
├── SKILL.md                          # Collection-level metadata and skill map
├── CLAUDE.md                         # This file
├── README.md                         # Primary documentation (update when adding skills)
├── CONTRIBUTING.md                   # Contribution guidelines
├── template/SKILL.md                 # Canonical skill template — use for new skills
├── skills/                           # 15 skill directories (each with SKILL.md + references/)
├── examples/                         # 5 complete demonstration projects
├── docs/                             # Research materials and reference documentation
├── researcher/                       # Research output examples (llm-as-a-judge, example_output)
├── .claude-plugin/marketplace.json   # Claude Code marketplace manifest (1 plugin, 15 skills)
└── .plugin/plugin.json               # Open Plugins format manifest (v2.1.0)
```

## Build & Test Commands

No top-level build system. Individual example projects have their own tooling:

### examples/llm-as-judge-skills (TypeScript, Node >= 18)
```
cd examples/llm-as-judge-skills
npm install
npm run build        # tsc
npm test             # vitest (19 tests)
npm run lint         # eslint
npm run format       # prettier
npm run typecheck    # tsc --noEmit
```

### examples/interleaved-thinking (Python >= 3.10)
```
cd examples/interleaved-thinking
pip install -e ".[dev]"
pytest               # pytest + pytest-asyncio
ruff check .         # linting (100 char line length)
```

### examples/digital-brain-skill (Node.js)
```
cd examples/digital-brain-skill
npm run setup
npm run weekly-review
npm run content-ideas
npm run stale-contacts
```

## Skill Inventory

All 15 skills live under `skills/`. Each directory contains `SKILL.md` (required), `references/` (required), and optionally `scripts/`.

| Skill Directory | Activation Keywords |
|---|---|
| `context-fundamentals/` | understand context, explain context windows, design agent architecture |
| `context-degradation/` | diagnose context problems, fix lost-in-middle, debug agent failures |
| `context-compression/` | compress context, summarize conversation, reduce token usage |
| `context-optimization/` | optimize context, reduce token costs, implement KV-cache |
| `multi-agent-patterns/` | design multi-agent system, supervisor pattern, swarm architecture |
| `memory-systems/` | implement agent memory, persist state across sessions, knowledge graph |
| `tool-design/` | design agent tools, create tool descriptions, implement MCP tools |
| `filesystem-context/` | offload context to files, dynamic context discovery, filesystem memory |
| `hosted-agents/` | build background agent, hosted coding agent, sandboxed execution |
| `latent-briefing/` | share memory between agents, KV cache compaction, reduce worker tokens |
| `evaluation/` | evaluate agent performance, build test framework, measure agent quality |
| `advanced-evaluation/` | implement LLM-as-judge, compare model outputs, mitigate evaluation bias |
| `project-development/` | start an LLM project, design batch pipeline, evaluate task-model fit |
| `bdi-mental-states/` | model agent mental states, implement BDI architecture, cognitive agent, RDF context |
| `xlsx/` | read Excel file, parse xlsx, extract spreadsheet data, write to Excel, generate Excel report, handle merged cells |

`bdi-mental-states` is the most reference-heavy skill (4 reference files: bdi-ontology-core, framework-integration, rdf-examples, sparql-competency).

## Skill Authoring Rules

When creating or editing skills:

1. **SKILL.md must stay under 500 lines** — move detailed content to `references/` directory
2. **YAML frontmatter is required** — must include `name` and `description` fields
3. **Folder naming**: lowercase with hyphens (e.g., `context-fundamentals`)
4. **Write in third person** — descriptions are injected into system prompts; inconsistent POV causes discovery issues
5. **Platform-agnostic** — no vendor-locked examples or platform-specific tool names without abstraction
6. **Token-conscious** — challenge each paragraph: "Does Claude really need this?" Assume advanced audience
7. **Include a Gotchas section** — experience-derived failure modes are the highest-signal content in any skill
8. **Update root README.md** when adding new skills
9. **Update marketplace/plugin manifests** when adding skills (`.claude-plugin/marketplace.json`, `.plugin/plugin.json`)

### SKILL.md Required Sections (from template)

```
---
name: <skill-name>
description: <one-liner for discovery>
---
# Skill Name
## When to Activate
## Core Concepts
## Detailed Topics
## Practical Guidance
## Examples
## Guidelines
## Gotchas        ← highest-signal section; do not omit
## Integration    ← plain text skill names, not links
## References
## Skill Metadata (Created/Updated/Author/Version)
```

## Examples Projects

| Directory | Stack | Description |
|---|---|---|
| `digital-brain-skill/` | Node.js | Personal OS for founders/creators — 6 modules (identity, content, knowledge, network, operations, agents), 4 automation scripts |
| `x-to-book-system/` | Design doc only | Multi-agent system monitoring X accounts → daily synthesized books; demonstrates supervisor pattern + observation masking |
| `interleaved-thinking/` | Python 3.10+ | Debug/optimize agents via MiniMax M2.1 interleaved thinking; captures reasoning traces, detects patterns, generates prompts |
| `book-sft-pipeline/` | Python + scripts | Fine-tune models on author style (Gertrude Stein case study); LoRA training pipeline for ~$2 |
| `llm-as-judge-skills/` | TypeScript/Node 18+ | Production-ready LLM evaluation (direct scoring, pairwise comparison, rubric generation); 19 passing tests |

## Plugin Architecture

All 15 skills ship as a **single plugin** (`context-engineering`) in the marketplace manifest. This avoids cache duplication — Claude Code caches each plugin's `source` directory separately, so multiple plugins pointing to `source: "./"` would each cache a full copy of the repo.

Progressive disclosure pattern: only skill names/descriptions load at startup; full SKILL.md content loads on activation.

**Manifest files to keep in sync when adding/renaming skills:**
- `.claude-plugin/marketplace.json` — `plugins[0].skills` array
- `.plugin/plugin.json` — update `description` and `version`
- Root `README.md` — skills table and trigger keywords table

## Key Design Principles

- **Context quality over quantity** — attention scarcity and lost-in-middle phenomenon mean more context is not always better
- **Sub-agents isolate context** — they exist to manage attention budget, not simulate org roles
- **Skills reference each other** — use plain text skill names (not links) in Integration sections to avoid cross-directory reference issues
- **Examples use Python pseudocode** — conceptual demonstrations that work across environments, not production-ready implementations
- **Staged, idempotent pipelines** — acquire → prepare → process → parse → render, with filesystem state for caching/debugging

## Contribution Workflow

1. Fork → create feature branch
2. Copy `template/SKILL.md` for new skills
3. Keep SKILL.md under 500 lines; overflow goes to `references/`
4. Run tests for any modified example project (see Build & Test Commands above)
5. Update README.md, `.claude-plugin/marketplace.json`, and `.plugin/plugin.json`
6. Submit PR with description of changes

For questions, open a GitHub issue.
