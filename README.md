# llm-skills

A small, public collection of LLM/agent **skills** — self-contained
instructions + scripts that an AI coding agent (or a person) can use to perform
a specific task reliably.

Skills here are written in the [Claude Code / Agent Skills](https://docs.claude.com)
format (a `SKILL.md` with YAML frontmatter plus optional `scripts/`, `reference/`,
and `assets/`), but the **core of each skill is portable**: the scripts are plain
Python and the guidance is plain Markdown, so they also work from ChatGPT Code
Interpreter, a Custom GPT, or by hand.

## Skills

| Skill | What it does |
|-------|--------------|
| [`recharge-workbook`](skills/recharge-workbook/) | Interview-driven assistant that fills out the **WashU ISP Research Compliance Workbook** for a recharge center, with embedded recharge/ISP/SSF policy guidance. Ingests cost/budget docs + the prior-year statement, interviews for gaps, offers rate-setting strategy (break-even vs subsidized-deficit reframe, depreciation include/exclude, external markup, surplus/deficit recovery windows), then writes the workbook's input cells while preserving every formula. Emits a formula master + a calculated-values snapshot, a rate-rationale supporting doc, and a submission checklist; optionally generates a plain rate sheet. Never invents cost numbers — asks or ingests, and flags placeholders. |

## Using a skill

**In Claude Code:** symlink the skill into your skills dir —

```bash
ln -sf "$PWD/skills/recharge-workbook" ~/.claude/skills/recharge-workbook
```

then invoke it as `/recharge-workbook` (or let it auto-trigger on phrases like
"fill the ISP workbook").

**Standalone / ChatGPT:** the scripts under `skills/<name>/scripts/` are plain
`openpyxl` Python with no agent dependencies — run them directly, or paste the
`SKILL.md` body + `reference/` into a Custom GPT as instructions and upload the
scripts as Code Interpreter files. See each skill's `SKILL.md` for details.

## Notes

`recharge-workbook` encodes WashU recharge-center policy summarized from public
[WashU Financial Services](https://financialservices.wustl.edu) pages; verify
against the current policy and workbook before relying on it for a submission.
It ships only a **generic** example (no real center's financials).

## License

[MIT](LICENSE).
