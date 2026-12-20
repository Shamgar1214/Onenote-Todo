# Agent handoff bootstrap

Run this when the repository owner asks you to read this file. This is a documentation task, not a request to start, resume, or deploy product work.

1. Read the repository's current `AGENTS.md` and any applicable instruction files. Check the current branch, Git status, relevant commits, and any matching PR or existing handoff. Do not overwrite another agent's work or assume a branch was merged, deployed, or tested.
2. Add the standing rule below to the root `AGENTS.md`, merging with any equivalent rule instead of duplicating it. Keep existing instructions intact. If `CLAUDE.md` is not already loading `AGENTS.md`, add the single import `@AGENTS.md` without replacing other content.
3. For each task you are already working on in this repository, write or update `docs/handoffs/<issue-or-task-slug>.md`. If you have no current task here, skip this step; do not invent progress. Update an existing note when it is clearly for the same task. Do not write into a note another agent owns without coordinating.
4. Report the rule and handoff paths, where the changes live, and what remains local. Preserve unrelated edits. Use the task branch or existing PR for task notes; do not merge, deploy, push unrelated changes, or start jobs just because this file exists.

## Standing rule to add

- At the start of a resumed task, read its handoff and verify it against the current branch and PR.
- Before pausing, handing off, or calling a task done, update `docs/handoffs/<issue-or-task-slug>.md`. Keep the handoff with the same task branch or PR. If moving to another machine, verify the branch is available remotely; if it is still local, say so.
- Record the goal, current state, branch or PR, relevant files and decisions, exact checks run and results, blockers, and the next action. Distinguish local, pushed, merged, deployed, and verified. Say what was not tested. No secrets, personal data, or full transcripts.
