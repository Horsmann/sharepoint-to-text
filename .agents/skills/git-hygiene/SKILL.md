---
name: git-hygiene
description: Use whenever a task creates, modifies, or deletes repository files. Stage and verify all final task changes, including new files, while preserving unrelated work and leaving commits to the user.
---

# Git Hygiene

## Prime Directive

All final files created, modified, or deleted as part of
the requested task must be staged in Git before completion.

Never commit automatically.
Never push automatically.

Leave the completed changes staged and ready for human review.

## Before Making Changes

- Record the initial state with `git status --short --untracked-files=all` so existing untracked files are distinguishable from new task files.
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

Always stage every new file created for the final deliverable, including
tests, fixtures, documentation, and files inside new directories. Track
these paths as you create them. Untracked files are absent from `git diff`.

1. Review `git status --short --untracked-files=all` against the initial state
   and the list of files created during the task. Remove temporary artifacts.
2. Stage each final new file and all task-related edits and deletions by
   explicit path, for example `git add -- src/service.py tests/test_service.py`.
   Avoid blanket staging with `git add .` or `git add -A`.
3. Run the required validation with new files staged so hooks include them.
   If a hook or later edit changes a file, review and stage the final version
   and repeat the affected checks.
4. Review `git diff --cached --name-status` and `git diff --cached`. Confirm
   every new deliverable is in the index. Run
   `git status --short --untracked-files=all` again. For a new task file,
   `??` means it was missed and `AM` means later edits remain unstaged.
   Resolve either state before finishing or report the specific blocker.

Stage only changes belonging to the requested task.

When a file contains both user changes and task-related changes,
stage only the task-related portions. If they cannot be separated safely,
leave the file untouched in the index and report its path.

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
