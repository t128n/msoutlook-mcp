# Decisions

## 2026-12-04 — Error Reporting, Docs Hosting, and Workflow Alignment
- **Agent wiki location**: Agreed to store the persistent agent wiki in `docs/agents/wiki/`.
- **GitHub Pages SSG**: Chose **Astro Starlight** to host `docs/` on GitHub Pages (error mode docs, API documentation, sequence diagrams).
- **`vercel-labs/nostics` integration**: Agreed to use the `nostics` package directly if compatible, otherwise follow its diagnostic pattern (stable error codes, actionable fixes, docs URLs).
- **Execution workflow**: Agreed to write a spec and break it into tickets locally in this branch, then implement them.
