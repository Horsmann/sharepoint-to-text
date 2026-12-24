
---
name: git-hygiene
description: Enforce disciplined Git practices, focused changes, safe staging, clean working trees, and explicit user control over commits.
---

# Git Hygiene

## Prime Directive

All final files created, modified, or deleted as part of
the requested task must be staged in Git before completion.

Never commit automatically.
Never push automatically.

Leave the completed changes staged and ready for human review.

## Before Making Changes

- Inspect the repository using `git status --short`.
- Understand the existing working tree and staged changes.
- Respect all pre-existing user changes.
- Never assume the working tree is clean.
- Never overwrite, revert, or discard unrelated changes.

## Change Discipline

- Keep changes focused on the requested task.
- Avoid unrelated refactoring and formatting changes.
- Do not introduce unnecessary files.
- Remove temporary files created during development.
- Do not introduce generated artifacts unless required.
- Preserve established repository conventions.

Every change must have a concrete justification.

## Mandatory Staging

Before completing the task:

1. Inspect the final changes.
2. Remove temporary and unnecessary artifacts created by the task.
3. Stage all final task-related files.
4. Stage task-related modifications and deletions.
5. Verify the staged changes using `git diff --cached`.
6. Verify the final repository state using `git status --short`.

Stage files explicitly by their paths.

Prefer:

    git add -- src/service.py tests/test_service.py

Do not blindly execute:

    git add .
    git add -A
    git commit -a

Stage only changes belonging to the requested task.

When a file contains both user changes and task-related changes,
stage only the task-related portions where possible.

Never force-add ignored files without explicit authorization.

Do not unstage, modify, or discard pre-existing staged changes.

## Commit Control

Never execute:

- git commit
- git commit --amend
- git push
- git push --force
- git reset --hard
- git clean -fd

Do not rewrite Git history.

Do not create branches, tags, or stashes unless explicitly requested.

Creating a commit is a separate action requiring explicit
user authorization. Completing an implementation does not
constitute authorization to commit.

## Repository Safety

Never stage:

- Credentials or secrets.
- Local environment files containing sensitive values.
- Temporary development artifacts.
- Unnecessary generated files.
- Debug dumps or log files.
- Unrelated user changes.

Respect the repository's `.gitignore`.

Do not modify `.gitignore` merely to conceal unnecessary
files introduced during the task.

If the working directory is not a Git repository, do not
initialize one without explicit authorization.

## Final Quality Gate

Before completing any task, verify:

- All final task-related changes are staged.
- No temporary artifacts remain.
- No unrelated changes have been staged.
- Pre-existing user changes remain untouched.
- No sensitive information has been staged.
- No commit has been created.
- No changes have been pushed.

If staging cannot be completed safely, report the reason.
Never claim that changes are staged without verifying them.

## Completion Report

Briefly communicate:

- What was implemented.
- Whether validation and tests passed.
- Whether all task-related changes are staged.
- Any unresolved Git conflicts or staging limitations.

Do not suggest creating additional commits or branches
unless requested.

## Final Principle

Implement. Verify. Stage. Stop.

The agent prepares the change.
The human decides when it becomes history.
