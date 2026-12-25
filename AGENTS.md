---
description: Automatically commit and push changes to GitHub after completing edits in this repository.
---

# Project Git Workflow Rule

After completing any code, configuration, or documentation change in this repository:

1. Run `git status` to verify the modified/added files and confirm that no secrets (tokens, `.env`), cache folders, or ignored generated outputs are staged.
2. Stage the relevant changes (`git add`), create a clear and concise commit message describing what changed (`git commit -m "..."`), and push to the remote branch (`git push origin main`).
3. Skip committing/pushing only if no files were modified or if the user explicitly asks to leave changes uncommitted.
