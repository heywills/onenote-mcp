---
description: Look up and record verified facts about OneNote, Windows Search, and Windows files
paths:
  - "**/*.cs"
---

# Reference Docs

Facts about the systems this server calls, checked live, so no one has to probe for them again.

- [Reference index](reference/reference-index.md)

## Before a probe

- Check the index. A fact there was checked live unless it says unverified.

## Adding a fact

Add one when it's verified, hard to guess, and costly to find again, such as through a live probe or a failed test.

1. Add a concise entry to [the index](reference/reference-index.md), under its system.
2. Put the detail in a topic under `reference/topics/`, new or existing.

- Name its proof, as [the index](reference/reference-index.md) lists. Add a live test where practical, so every live run checks the fact again.
- Mark anything not checked as unverified.
- Facts only. Reasons for code choices stay in code remarks.
- No notebook names or personal details: the repo is public.
