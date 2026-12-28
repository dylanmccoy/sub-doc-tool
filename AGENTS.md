# sub-doc-tool

This repo and its issues are public. Never put text from real article drafts,
author names, or article titles in commits, issues, or docs.

## Referring to tickets

Always give a ticket's number and its short title together, such as
"#14 Carry sourcing into the new round". Never use the number or a label alone.
This applies everywhere: replies, commits, issues, pull requests, and docs.

## Agent skills

### Issue tracker

Specs and tickets are tracked in GitHub Issues. See `docs/agents/issue-tracker.md`.

### Triage labels

The five default labels are used as they are. See `docs/agents/triage-labels.md`.

### Domain docs

Single-context: one `CONTEXT.md` and `docs/adr/` at the repo root. See `docs/agents/domain.md`.

### Implementing a ticket

To implement a ticket from the tracker, follow `.agents/skills/sub-doc-implement/SKILL.md`
(`/sub-doc-implement <number>` in Claude, `$sub-doc-implement` in Codex).
