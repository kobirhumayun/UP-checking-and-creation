# Roadmap

The plan for documenting and refactoring this project, and where it stands. Work happens in many
sessions and on more than one computer, so **this file is the shared memory**: a new session must be
able to continue from here without any earlier conversation.

## Goal

Give this long-running production project a written architecture and confirmed business logic, then
refactor the whole codebase safely, without changing any result it produces today.

## Status

| Phase | State |
|---|---|
| 1. Documentation | Done |
| 2. Business logic review | Done |
| 3. Regression tests | Not started |
| 4. Refactoring | Not started |

**Next step:** phase 3, agree with the owner which real UPs to use as test cases, where their files
are kept outside git, and how both computers get them.

## Phases

### 1. Documentation

`AGENTS.md` and `docs/` describe the code as it is today. No source code changes. After the merge,
production fixes continue as usual and keep the documents up to date.

### 2. Business logic review

`docs/business-rules.md` started as a draft that said what the code does, not whether that is right.
The method was to go through one topic at a time with the project owner, on a branch such as
`docs/business-rules-review`.

For each topic:

1. Read all the code involved, not only the part already documented.
2. Explain to the owner in simple Bengali what the code does, and ask specific questions.
3. Record the confirmed rule and its reason in `docs/`, and remove the **[confirm]** mark.
4. If the code breaks a confirmed rule, add it to `docs/known-issues.md`. Do not fix it on this branch.
5. Tick the topic below and update "Status".

Topics:

- [x] 1. Terms and every open **[confirm]** item
- [x] 2. Clause 8: allocation, Mushak Pending, garments UPs, how a new raw material group is entered
- [x] 3. Yarn consumption: fabric width, yarn percentages, process detection
- [x] 4. Chemicals and DEDO rates: where rates come from, when the percentages change
- [x] 5. Clauses 6, 7, 9 and 11 to 14
- [x] 6. UP checking: each comparison and its accepted difference
- [x] 7. Reports and JSON files

### 3. Regression tests

There are no automated tests, so nothing yet proves that a refactor keeps the results the same.

- Choose real UPs that cover the main cases (normal, garments, Mushak Pending, several LCs).
- Keep their inputs and approved outputs, and compare new output with them after every change.
- Real business data stays out of git. Decide with the owner where it is stored and how both
  computers get it.

### 4. Refactoring

Start only when phases 2 and 3 are done. Use small pull requests merged often, not one long-lived
branch, because production fixes keep arriving on `main`.

First decide with the owner whether the project stays in VBA. If it does, the suggested order is:

1. Move the period, year, file names and paths into one configuration place.
2. Keep the raw material list in one place instead of four.
3. Replace `Application.Run "module.procedure"` with direct calls.
4. Split the very long procedures, and separate calculation from reading and writing Excel.

## Decisions

| Decision | Reason |
|---|---|
| `AGENTS.md` is the only agent instruction file; no `CLAUDE.md` or `GEMINI.md` | One source for all agents |
| `AGENTS.md` stays short; details go in `docs/` | It is loaded for every task |
| Repository content in English, conversation in Bengali | See the language policy in `AGENTS.md` |
| Business logic is confirmed before refactoring | Otherwise old bugs would be kept as rules |
| The shifted report columns (`docs/known-issues.md`) will be fixed later | Owner's choice |
| Merged branches are deleted locally and on GitHub | Owner's choice |
| The first UP of a year (`docs/known-issues.md`) will be fixed later; wait for the owner to ask | Documentation comes first |
| No warning for a raw material group missing from clause 8 | Not needed for now |
| Gaps in the check macro are closed during the refactor | Owner's choice; see `docs/known-issues.md` |
| A UP in a JSON file is never overwritten; delete the JSON and make it again | Recorded figures must not change |
| Tencel and Lyocell yarn count as cotton; change the code during the refactor | Owner's decision; see `docs/known-issues.md` |
| No code changes before the regression tests exist; ask the owner first even for an urgent production fix | Owner does not want the risk of an unproven change |
| Garments washing materials stay manual; automate them some day | Owner's choice |

## Working across sessions and computers

Only what is pushed to GitHub reaches the other computer. Chat history, agent memory and uncommitted
files do not.

At the start of a session:

1. Run `git status` and `git fetch`. If there are uncommitted changes, ask the user before switching
   branch or pulling.
2. Update the branch being worked on with `git pull --ff-only`. If that fails, both computers have
   commits: explain it to the user, and never force-push or discard work.
3. Read this file and check open pull requests, then tell the user the current state and next step.

At the end of a session:

1. Update "Status", "Next step", the topic list and "Decisions" here. Note a half-finished topic under
   "In progress".
2. Offer to commit and push, so that work continues on the other computer.

## In progress

Nothing is half-finished.

Decisions the owner will give later (details in `docs/known-issues.md`):

- DEDO items that are not counted: coating, ETP and Paper Tube.
- The first lowest and highest values of the value addition warning range.
- The items marked **[confirm]** in `docs/business-rules.md`: over-dyeing without a colour, and the DEDO grouping
  of rope opening chemical and of wetting agent and detergent.
