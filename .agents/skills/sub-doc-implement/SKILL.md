---
name: sub-doc-implement
description: Implement one sub-doc-tool ticket from GitHub Issues, prove it, review it and finish with a ready PR.
disable-model-invocation: true
---

Take one ticket to one ready PR. Use your host's column. Follow this skill once,
even if another implement skill also loaded.

| Role | Claude Code | Codex |
| --- | --- | --- |
| Behavior change | /mattpocock-skills:tdd | $tdd |
| Independent review | /mattpocock-skills:code-review | $code-review |
| Spec reviewer | opus high | gpt-6.2-sol high |
| Standards reviewer | sonnet high | gpt-6.2-sol high |
| Attacker | sonnet high | gpt-6.2-sol high |
| Diagnosis | fresh opus high | fresh gpt-6.2-sol high |

Use the named review skill, not a built-in review command. If a role or tool is
unavailable, say so. A review that did not run has not passed.

## Gates

The PR is ready only when all of these hold. There are no waivers.

- Every acceptance criterion passes and has a row in the [proof table](#proof-table).
- Both reviews ran on the final behavior and no **blocking** finding is open. Only a
  reviewer closes one, because it is fixed or because they withdraw it.
- The full test command passes on the final commit, and so do any CI checks.
- Nothing in the diff, the PR or its screenshots comes from a real article.
- Every leftover is on the [follow-ups](#follow-ups) ticket.

Until then the PR stays a draft and you keep working. Stop early only for something
you cannot obtain or decide.

## 1. Start

1. Read the ticket, its comments, its parent spec and the spec stories it names.
   Read `CONTEXT.md` and the ADRs that apply. In the [follow-ups](#follow-ups) ticket,
   find the items that name this ticket or concern what it changes. Plan the ones that
   its criteria cover.
2. Check that the ticket is open and labeled `ready-for-agent`, and that every
   blocker is closed:
   `gh api 'repos/{owner}/{repo}/issues/<n>/dependencies/blocked_by'`.
   If not, report the reason and stop.
3. Look for an open PR or a branch for the ticket. Resume it if it is yours to
   continue. Otherwise branch from the latest `origin/main` as `ticket/<n>-<slug>`,
   unless the host assigned a branch. If another session uses this checkout, work
   in `.claude/worktrees/<n>-<slug>`.
4. Keep `progress.md` in the folder that `git rev-parse --absolute-git-dir` prints,
   in under 20 lines: decisions, criteria done, current step, failing tests with the
   fixes tried, next action. Update it after each criterion and before a review. Read
   it first after a compaction or a restart.

**Prototype tickets** · If the ticket asks for throwaway code, build it with the
prototype skill on a `prototype/` branch. Skip steps 2 to 5 and the PR. Prove each
criterion in a comment on the ticket instead.

## 2. Plan

- The ticket's checklist is the contract. Leave the issue text alone, so reviewers can
  compare against it. If a criterion is wrong, impossible or contradicts the spec or an
  ADR, ask the user. Change it only once they approve, and note that in the PR.
- Before coding, name the test or inspection that will prove each criterion and each
  spec story the ticket names. The spec's **Testing Decisions** are the agreed test
  seams, so TDD needs no further approval for those.
- For an open choice, take the more cautious default, continue, and list it in the PR.

## 3. Build

- One behavior at a time, failing test first. Open a draft PR after the first commit.
  Title it like the ticket, `#14 Carry sourcing into the new round`, and put
  `Closes #14` with the title in the body.
- Make every test file up, and keep it under `tests/fixtures/`.
- Wording and Word files are open-ended. Accept only what proves the reading. Send
  the rest to the cautious result, such as Unsure or a warning. Collect real
  shapes with their expected readings in one table-driven test before writing a pattern.
- A bug that was there before: fix it if it is small and in code you are touching.
  Otherwise open an issue labeled `needs-triage`. It blocks if a criterion depends on it.
- An unmet criterion never becomes a new issue. It blocks this PR.
- After one failed fix use the diagnosing-bugs skill. After two on the same
  error, stop editing. Give the Diagnosis agent the failure output and both diffs, and
  ask for the root cause with evidence, the smallest fix and the test that fails
  without it.

**Needs a person** · Some criteria need desktop Word, a Mac or SharePoint. Prepare the
file, then give the user exact steps and what to look for. The criterion passes on
their answer, never on your expectation.

## 4. Attack

Once the tests pass, and before the first review, dispatch the Attacker once if the
ticket changes behavior. Give it the ticket, the diff command and
[attack.md](attack.md), without your reasoning. Write each credible scenario as a
test. Fix those that fail and keep the tests that protect a rule.

## 5. Review

1. Run the full tests, fill in the proof table and commit. Run the review skill with
   two fresh, parallel reviewers on `git diff origin/main...HEAD`. The ticket and its
   parent are the spec. Add [review.md](review.md) to both prompts.
2. Fix the blocking findings in one batch, test again, and return the fix commits to
   the same reviewers. Dispute a finding by giving its reviewer evidence.
3. If a fix adds a new blocking bug, or blocking findings survive two rounds, stop
   patching. Get a root cause from the Diagnosis agent and reconsider the design.
   That agent then takes over the unresolved review and checks the fix.
4. Post the attack and each round as one PR comment, blocking findings only:

   ```md
   **Review round 1** · `<sha>` · Spec (<model>) · Standards (<model>)
   - SPEC-1 · <finding in one line> → fixed in `<sha>`, `<test>`
   - Open blockers · <IDs, or none>
   ```

## 6. Deliver

- Merge `origin/main`. Then search the branch for old names, signatures and constants
  that main changed, since Git does not report those as conflicts. Test again. Return
  a resolution that changes behavior to the reviewers.
- Check every [gate](#gates), then mark the PR ready. If a gate stops holding, return it
  to draft. The user merges.
- Start the report with **finished**, or **not finished** and the exact blocker. Add the
  PR link, what was proved, findings fixed or withdrawn, defaults you chose, issues
  you opened and follow-ups you added.

### Follow-ups

#43 Follow-ups from finished tickets is the one list of leftovers: known limits, notes
from the attack and the reviews that still apply, and checks nobody has done. Leave out
choices made on purpose and what an open ticket's criteria already cover.

- Add each leftover as an unticked item under its area, with an invented example, the
  ticket it came from, whether you tested it on the final commit, and the open ticket
  that could take it.
- Tick each item that this PR fixes, and add the PR's link.
- Read the ticket's text again right before you edit it, because other sessions add to
  it too.

### Proof table

In the PR body, one row per criterion in the ticket's order and wording:

| Criterion | Proof | Result |
| --- | --- | --- |
| Deleted entries go in a section at the end | `<test file>` "<test name>" | Pass at `<sha>` |

Partial, failed and unverified all count as unmet. Give the reason in the row.
