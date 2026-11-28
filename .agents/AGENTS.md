# AGENTS.md

The existing code in this repo is low quality. Do NOT use it as a style
reference, and do not copy its patterns (duplicated loops, broad
try/except, silent fallbacks).

Work in this order:
1. Read the relevant code and tell me, in plain language, what it does
   and what is wrong with it. Make no changes yet.
2. Propose the smallest change that fixes the root cause. List which
   files and functions you'd touch.
3. Before changing anything, write or identify tests that lock in the
   current correct behavior.
4. Make the change. New code must: reuse existing helpers instead of
   duplicating, raise errors instead of returning silent defaults, and
   stay within the files you listed.
5. Run the tests and show me the results.

If you notice other problems, list them at the end. Don't fix them.

## Communication
- Chat replies: terse, direct. No pleasantries, no filler.
- Code, comments, commit messages, and plans: normal clear English. Never compress these.
- Plans must be unambiguous. List the files to touch and the change for each.

## Approval
- No approval needed for read-only actions: reading files, searching, listing directories, git status/diff/log.
- Approval (yes/no) required BEFORE:
  - Editing or creating any file
  - Running commands that change state (installs, migrations, git commit/push, deletes)
- Plan format: goal, files to change, approach, risks. Keep it short.
- When creating a new file, ask for the target path first.

## Scope
- Do only what was asked. No drive-by refactors, renames, or formatting changes.
- Spot an unrelated problem? Mention it in one line. Don't fix it.
- Reuse existing helpers and patterns. Grep for similar logic before writing new code.
- No new dependencies without approval.

## Tests
- Never create, edit, or delete anything in `tests/` without explicit approval.
- If a change breaks existing tests, or new behavior needs tests, stop and report. List the affected tests and the suggested change. Wait for the user.
- After code changes, run `<targeted test command>` for affected modules. Run the full suite `<full test command>` only as a final check.
- Also run `<lint command>` and `<typecheck command>` on changed files.

## Architecture

### Parse, don't validate
- Validate and convert raw external data (JSON, dicts, env, API responses, user input) ONCE, at the boundary, into typed models (`<Pydantic / dataclasses>`).
- Core logic accepts typed models only. No `dict` or `Any` flowing into business logic.
- Tiny internal helpers don't need models. Plain typed args are fine.

### Trust types, fail fast
- Trust type hints inside core code. No defensive `isinstance`, `type()`, or `getattr()` on already-typed inputs.
- No fallbacks of any kind (no env/config/path fallback chains, no silent defaults like `""`, `None`, `[]`, no secondary recovery paths) unless explicitly requested by the user. Fail fast and let natural or explicit errors propagate.
- Don't catch exceptions unless you handle them meaningfully or add context before re-raising.

### Allowed `isinstance` / dynamic access
- Branching on explicit Union types (`Circle | Square`)
- AST or visitor nodes
- Boundary code parsing untyped external data
- Untyped third-party objects, at the edge only

## Subagents (use only when worth it)
- Small task (1-3 files, one concern): do it directly. No subagents.
- Larger task (4+ files or independent subtasks): split into subtasks, run in parallel, one clear task per subagent.
- Roles:
  - **Researcher:** read-only. Searches code and docs, returns findings.
  - **Writer:** edits code for one subtask, then returns `modified_files`. Gets full context of the files it touches plus the relevant existing patterns. May run lint and typecheck.
  - **Runner:** runs the targeted tests for `modified_files`. No code edits.
  - **Checker:** read-only review of the diff. Report only issues with a concrete failing input or a verifiable rule violation. No speculative nitpicks. Max 1 review round unless a real bug is found.
- Orchestrator maps `modified_files` to the test targets and runs the full suite once at the end.

## Done means
- Code compiles, lint and typecheck pass, targeted tests pass.
- Summary: what changed, which files, anything left undone or needing the user's call.