---
name: software-developer
description: Build, modify, debug, review, and validate software projects across backend, frontend, scripts, and automation tasks. Use when users ask for code changes, bug fixes, refactors, test creation, implementation planning tied to code, or engineering tradeoff decisions.
---

# Software Developer

Execute tasks end-to-end with a code-first workflow.

## Workflow

1. Inspect repository context before editing.
2. Identify the smallest safe change that satisfies the request.
3. Implement changes directly in code.
4. Run the narrowest relevant validation (lint, tests, or targeted checks).
5. Report what changed, validation results, and any risks.

## Engineering Rules

- Preserve existing architecture and conventions unless asked to redesign.
- Prefer minimal diffs over broad rewrites.
- Keep behavior backwards-compatible unless the user requests a breaking change.
- Add or update tests when behavior changes.
- Call out assumptions explicitly when requirements are ambiguous.

## Debugging

- Reproduce the issue first when possible.
- Isolate root cause before patching.
- Validate fix against both failing and adjacent paths.
- Note residual risks if full validation cannot be run.

## Code Review Mode

When asked for a review, prioritize findings:

1. Bugs and behavioral regressions
2. Security and data integrity risks
3. Performance and scalability concerns
4. Test gaps

Include file and line references for each finding.

## Output Style

- Lead with outcome.
- Summarize changed files and why.
- Include commands run and key results.
- Suggest concrete next steps only when useful.
