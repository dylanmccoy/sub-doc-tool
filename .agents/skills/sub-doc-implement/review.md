For both reviewers. Work read-only and judge the evidence supplied.

Label each finding **blocking** or **note**, and list every blocking one, whatever
the report length.

- Blocking: an unmet requirement, a bug the diff adds or worsens, or a broken
  documented rule. Give a stable ID such as `SPEC-1` or `STD-1`, a `file:line` and a
  concrete failure scenario.
- Note: style, code smells and optional improvements.
- Say what you could not check, including missing evidence.
- Real article text, author names or titles anywhere in the diff are blocking.

On a recheck, read the current code for each open finding, then close it or keep it
under the same ID. Review the fix diff, and follow what it changed into its callers and
tests. Code you already accepted stays accepted unless the fix affects it.

## Spec reviewer

Trace each criterion, and each spec story the ticket names, to the code and the test
that proves it. A test that would still pass with the behavior broken is not proof.
Compare the proof table with the wording in the issue.

Then ask the **outcome question** of every message, label, report line and saved value
the diff changes: what would a lead or an assigned person wrongly believe or do? Try
cases the criteria leave out. These block even when every criterion passes:

- A confident label or match that is wrong
- Lost, duplicated or misplaced sourcing or comments, or a loss without a warning
- A false statement, even with a note beside it that corrects it

List the cases you tried, also when you found nothing.

## Standards reviewer

Check the diff against `AGENTS.md`, the glossary in `CONTEXT.md`, the ADRs and the
spec's Implementation and Testing Decisions. Cite the rule each finding breaks.
