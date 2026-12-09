# revise-existing-document, first check (2026-12-09)

## Setup

- One blind run: Claude Code with Sonnet, in an empty folder holding only the skill and
  `Supplier agreement.docx` (the engine's `complex-contract.docx` test fixture), with its own
  Python virtual environment.
- The agent had no other instructions than the task below and the skill.
- The library was `officeagent` 0.1.0 from PyPI, which the agent installed itself as the skill
  says.

## Task

> Redline 'Supplier agreement.docx' as Legal review: raise the liability cap to twice the fees
> paid in the preceding twelve months, extend the initial term from twelve to twenty-four months,
> reply to Priya's open comment that the cap is now twice the fees, and flag the late-payment
> interest rate for finance with a comment.

## Checked in the file, not from the agent's report

| Check | Result |
| --- | --- |
| Original file unchanged (SHA-256) | yes |
| Output saved as `Supplier agreement (revised).docx` | yes |
| Clause 4 with the changes accepted reads "capped at twice the fees paid in the twelve months preceding the claim." | yes |
| Clause 5 with the changes accepted reads "continues for twenty-four months" | yes, marked word by word |
| New tracked changes by "Legal review" | yes |
| The document's earlier tracked changes (by "OfficeAgent") kept, not accepted or rejected | yes |
| Reply threaded under Priya Raman's comment (`paraIdParent` set) | yes |
| New comment for finance on the interest rate | yes |
| The agent's report matched the file | yes |

## Not yet covered

- claude.ai, ChatGPT and Codex sandboxes: whether each can reach PyPI to install the package.
- Decks and workbooks.
