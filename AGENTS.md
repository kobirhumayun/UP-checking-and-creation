# AGENTS.md

Instructions for every AI agent working in this repository. This is the only agent instruction
file: do not add `CLAUDE.md` or `GEMINI.md`, update this one.

Keep this file short: rules that apply to every task go here, and everything else goes in `docs/`.

## What this project is

Excel VBA macros that create, check and report on **UP** documents for a denim fabric manufacturer.
Each UP is an Excel workbook with numbered clauses. The macros fill those clauses from several
source workbooks, check a finished UP against the same sources, and build period reports.

It runs in production, and its figures go into official documents. **A wrong number is worse than a
crash.** Never change a calculation, rounding, tolerance or allocation order as a side effect of
other work.

## Read before you work

Architecture and business logic live in `docs/`. Read the matching file before you start:

| Task | Read |
|---|---|
| New to the project, or unsure why something matters | `docs/business-overview.md` |
| Starting or ending a session, or continuing the documentation and refactoring plan | `docs/roadmap.md` |
| Changing a calculation, a clause or a check | `docs/business-rules.md`, `docs/workflows.md` |
| Troubleshooting a macro or a source workbook | `docs/workflows.md`, `docs/known-issues.md` |
| Adding a chemical, or changing the period or year | `docs/maintenance.md` |
| Renaming, moving or refactoring code | `docs/architecture.md` |
| Working on reports | `docs/workflows.md`, `docs/known-issues.md` |
| Meeting an unknown term (UP, UD, Mushak, DEDO) | `docs/glossary.md` |

Items marked **[confirm]** in these files are inferred from the code and have not been confirmed by
the project owner: ask before relying on them, and remove the mark once confirmed.

## Hard rules

1. **Put nothing except exported VBA modules in `src/`.** `Project.ExportComponentsToSourceFolder`
   deletes every file in that folder before exporting.
2. **Do not edit `src/vs_code_not_supported_text.bas` or `src/NumToBanglaWord.bas` as text.** They
   contain non-UTF-8 bytes that editors and agents corrupt. They must be changed in the Excel VBA
   editor and exported; give the user the exact change to make.
3. **Do not "fix" gibberish strings** such as `` 8|  Avg`vwb Gjwmi weeiY t ``. They are Bengali in a
   legacy (Bijoy-style) font encoding and are matched against worksheet cells. Spaces matter.
4. **Search for string references before renaming or moving anything.** Procedures are called as
   `Application.Run("module.procedure", ...)`, so a wrong name fails only at run time. Search the
   whole of `src/`, ignoring case. Many `Private` procedures are called from other modules this way:
   `Private` does not mean unused.
5. **Do not change dictionary keys, sheet names, column numbers or cell offsets** without tracing
   every reader and writer. They are the contracts between modules.
6. **Do not commit Excel files** or real business data. `*.xl*` is ignored on purpose.
7. Keep `Attribute VB_Name` as the first line of each module, matching the file name.
8. You cannot run or compile this code outside Excel. Never claim a change is tested: say what you
   checked by reading, and list what the user should run in Excel.

## Language policy

### Repository content

- Write everything you author in English: code, identifiers, comments, messages, documentation,
  tests, commit messages, branch names, and pull request titles and descriptions.
- When the user gives instructions in Bengali, put their meaning into clear English. Do not
  transliterate Bengali words, except established domain terms already used here, such as `Mushak`.
- This policy never justifies renaming existing identifiers, sheet names, files or dictionary keys
  (hard rules 4 and 5).

### Exceptions: feature text and business data

- Keep non-English text exactly as it is wherever the code matches, parses, writes or compares it.
  Never translate, transliterate or normalise it beyond what the code already does.
- This covers the Bengali labels in legacy font encoding, which look like random ASCII (hard rules 2
  and 3). Do not report them as policy violations.
- Limit new non-English text to the literal the feature needs, with an English comment giving its
  meaning. New Bengali labels belong in `vs_code_not_supported_text`, which the user edits in the
  VBA editor.
- For any other non-English content, tell the user and suggest English. Change it only with approval.
- If this policy conflicts with a hard rule or with data accuracy, the hard rule or the data wins.

### Talking to the user

- The user may write in Bengali, English or a mix. Reply in simple, clear Bengali, even to English
  messages, unless they ask for another language.
- Keep technical terms (function, commit, branch, workflow), code, commands, paths, identifiers and
  error messages in English, exactly as they appear.
- Show proposed repository content in English, even inside a Bengali explanation.
- If an ambiguity could affect business rules, data or anything irreversible, ask a short question
  in Bengali before that step.
- When a task is done, summarise in Bengali bullets: what changed or was concluded, which files, what
  was checked by reading, what the user must run in Excel, and what remains open.

## Working on the code

- There is no build, linter or automated test. The source of truth for review is `src/*.bas`.
- Setup and import/export are described in `README.md`. The code also needs the
  `Microsoft VBScript Regular Expressions 5.5` reference, because several modules use `New RegExp`.
- After editing `src/`, the user imports with `Project.DangerouslyImportComponentsFromSourceFolder`,
  which replaces the workbook's modules. Unexported work in the workbook is lost.
- Code behind worksheets or `ThisWorkbook` is not in this repository. If a button or event seems to
  be involved, ask the user.
- Keep changes small and match the surrounding style. Use `Option Explicit` and declare everything.
- `Dim a, b As String` makes `a` a `Variant`. This is common here; do not retype it in passing.
- Branch from `main` (`fix/...`, `feat/...`, `docs/...`) and merge by pull request. Commit messages
  use `fix:`, `feat:` or `docs:`.
- After a pull request is merged, delete its branch locally and on GitHub. First check that all its
  commits are in `main`.
- When behaviour changes, update the matching file in `docs/` in the same pull request.
