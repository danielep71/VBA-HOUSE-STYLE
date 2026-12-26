# 📝 Changelog

All notable changes to the `vba-house-style` plugin. Dates are in
Europe/Rome time. Versions follow `.claude-plugin/plugin.json`.

## [Unreleased]

## [2.2.0] - 2026-12-26

### ✨ Added

- `tests/fixtures/` holds 14 invented modules (4 clean, 10 wrong on purpose)
  and the checker output on them. `tests/test_fixtures.py` compares the report,
  the bytes after `--fix` and the report after `--fix` with the stored files,
  and fails with a diff when a rule change alters any finding.
  `python tests/fixtures/regenerate.py` rebuilds the expected files after a
  deliberate change. The plugin ZIP does not contain the fixtures (#107).

### 🔄 Changed

- A `PATH` that does not exist now stops the checker with exit code `2` and
  `path does not exist: <path>` on stderr, before anything is checked or
  fixed. Before, a missing folder was skipped and the run ended with `0`, so
  a typo in a CI job passed green; a missing `.bas` file ended with `1`.
  **Migration:** a job that passes a wrong path now fails; fix the path. A
  folder with no `.bas`, `.cls` or `.frm` file still ends with `0` and prints
  `no .bas/.cls/.frm file found: <path>` on stderr (#108).

### 📖 Documentation

- README, the wiki (Checker, FAQ, CI integration) and `SKILL.md` describe the
  new exit code `2` and no longer say a missing path "can still end with 0"
  (#108).

## [2.1.2] - 2026-12-19

### 🐛 Fixed

- `CompareMode` now reports `InStr` calls with a variable or an expression as
  the start (`InStr(StartAt, Text, Part)`) and calls that use named arguments
  without `Compare:=` (`InStr(Start:=1, String1:=A, String2:=B)`) (#98). VBA
  requires the start when a compare mode is given, so three positional
  arguments are never (string1, string2, compare). The rule only reports more
  calls, as WARN: the exit code does not change. A third argument that is a
  compare constant (`InStr(Text, Part, vbTextCompare)`) is still not reported.
- `NullString` no longer reports `#Const EMPTY_TEXT = ""` (#99). It is a
  compile-time constant and cannot use `vbNullString`; `Const` was already
  exempt.
- `Align` now includes a `Const` without an `As` clause (`Private Const
  FIRST = 1  'First`) in its group, so its trailing comment is compared with
  the group, and it no longer cuts the group in two (#99). There is no `As`
  column for such a line.
- `LineLength` no longer counts the padding before a trailing comment that is
  only a `style-ignore` directive (#99): a declaration with an ordinary
  comment was exempt, the same line with a directive was not.

### 🔄 Changed

- Removed a branch of the checker that could never run (#100): the procedures
  are read in order, so the start of the `#If` scan never moves backwards. The
  output does not change.

### 📖 Documentation

- The README says what state the project is in: feature-complete, open for
  bug and security reports, not archived (#100).

## [2.1.1] - 2026-12-19

### 🐛 Fixed

- A named `.bas`, `.cls` or `.frm` path that does not exist or cannot be read
  no longer ends with a Python traceback (#89): the checker prints
  `ERROR <path>: cannot read the file (<reason>)` (an `::error` annotation
  with `--format github`), counts it, checks the other files and exits 1. A
  missing folder is still skipped.
- The checker no longer reads the file from the top for every procedure to
  find the open `#If` regions (#89). The output is identical; the time no
  longer grows with the square of the number of procedures (a module of
  14,000 lines took 3.4 s; 12,000 empty procedures took 38 s).
- `tools/release_check.py --notes` failed with a `TypeError` on Python 3.9
  (#91): `Path.write_text(newline=)` exists only from Python 3.10. The release
  workflow runs on 3.12, so no release was affected.

### ✨ Added

- Tests with damaged input (#89): a seeded run of 300 damaged files checks
  that `check` and `fix` never raise, that `fix` is idempotent, keeps the line
  count and leaves only CRLF; a test that the work done per procedure stays
  constant; and a test that the example of `wiki/Before-and-after.md` gives
  the findings the page promises.
- `SECURITY.md`: how to report a vulnerability.
- Tests for the parts the unit tests did not run (#91): `--fix` writing the
  file from the command line, `tools/release_check.py` (tag, notes, `ref:`
  lines and exit codes) and `tools/build_plugin.py` (what the ZIP holds and
  when the build stops), each in a temporary folder.
- FAQ entries for `ParamByVal`, `Separator`, `CaseElse` and `Align`.

- CI also runs the tests, the style check of the worked example and the
  release self-test on Python 3.9, the oldest version the docs promise
  (#87), on `ubuntu-24.04`: `ubuntu-latest` has no 3.9 build.
- `tools/release_check.py` also checks that the `ref:` lines of `README.md`
  and `wiki/CI-integration.md` name the tag, and a test checks that the rule
  count in `README.md` matches the checker (#85). Both failed silently
  before: the wiki still showed `ref: v1.8.0`, and the README said 43 WARN
  rules instead of 44.

### 🔄 Changed

- `docs/ISSUE_LABELS.md`, `docs/TRAFFIC.md`, `SECURITY.md` and this changelog
  have a glyph in their headings, like the README and the wiki (#93). The
  version headings of the changelog are unchanged. The anchor of the App setup
  section is now `docs/TRAFFIC.md#-app-setup`, and the error message of the
  daily traffic workflow points to it.
- Documentation fixes (#85): the README counts 51 rules (7 ERROR, 44 WARN);
  the wiki workflow example pins the current tag; the FAQ says that `--fix`
  also widens banner lines; the wiki home table has the "No `VBA.`" row;
  `SKILL.md` says which date to keep or set (the `Updated:` line of a
  procedure, the `UPDATED` field of a module or class) and describes the
  checker in a short step 2 that points to the rule table, instead of a long
  list of checks that had fallen behind. Some paragraphs are re-wrapped.
- The plugin ZIP includes `LICENSE` (#87), so the MIT notice travels with
  every copy. `plugin.json` gains `license`, `repository` and `homepage`; the
  marketplace description no longer says "Private". The release dry run also
  starts on a pull request that changes `plugin.json`, `CHANGELOG.md`,
  `README.md` or `wiki/CI-integration.md`, which is the "Prepare release"
  pull request. The wiki no longer says that the checker "stops on 3.8".
- `wiki/Release-process.md` describes the dry run and the `ref:` check as
  they are now, uses `vX.Y.Z` in its examples, and says that deleting a tag
  needs the admin bypass when a tag ruleset restricts deletions.

## [2.1.0] - 2026-12-18

### 🔄 Changed

- Library calls are written without the `VBA.` qualifier (#81): `Len`,
  `Trim$`, `InStr`, not `VBA.Len`. `VBA.` stays only where a project name
  collides with a library function (`Format`, `Replace`), and the skill
  removes it in other places when it restyles a file. The checker does not
  change and still accepts both forms. `SKILL.md`, `README.md` and the wiki
  FAQ say the same.

## [2.0.0] - 2026-12-16

### 🔄 Changed

- **Breaking:** every procedure header ends with two inline lines instead
  of the `UPDATED` field (#73): `' Author: <name>`, then
  `' Updated: YYYY-MM-DD` on the next line, right before the closing
  banner. This holds for full, compact and reduced headers: a compact header
  is now `PURPOSE` and these two lines, a reduced one `PURPOSE`, `INPUTS`,
  `RETURNS`, `ERROR POLICY` and these two lines. The author is free text and
  must not be empty; extra sections go before the Author line. Module and
  class headers keep `UPDATED`. New WARN rule `AuthorUpdated`: the old
  `' UPDATED` label or an `' AUTHOR` label in a procedure header, an empty
  or misspelled Author line, a misspelled Updated line, and an Updated line
  that is not right after the Author line; `UpdatedDate` also reads the
  Updated line.
  `SKILL.md` tells Claude to keep an existing author and, for a new
  procedure, to use the name the user gives or `git config user.name`.
  `M_Example.bas`, `README.md` and the wiki use the new lines.

  To migrate, replace in each procedure header

  ```vb
  ' UPDATED
  '   2026-01-15
  ```

  with

  ```vb
  ' Author: Jane Doe
  ' Updated: 2026-01-15
  ```

  `AuthorUpdated` lists every header still in the old form.
- **Breaking:** banner lines are 80 characters, an apostrophe and 79 dashes
  (#76); they were 79, an apostrophe and 78 dashes. `BannerWidth` (ERROR)
  now expects 80, and procedure titles are centered in the 79 columns after
  the apostrophe, `(79 - len(title)) // 2` leading spaces. `--fix` brings a
  banner line of one character (all `-` or all `=`) to 80 characters at any
  width; it leaves banners that mix `-` and `=` and does not re-center
  titles. `M_Example.bas`, `SKILL.md`, `README.md` and the wiki use the new
  width.

  To migrate, commit first, then:

  ```text
  python check_vba_style.py --fix src\
  python check_vba_style.py src\
  ```

  The first command widens every 79-character banner; the second lists the
  titles to re-center (`TitleCenter`: a title of odd length moves one space
  to the right).

  ```vb
  ' 1.x: 79 characters
  '------------------------------------------------------------------------------
  ' 2.0: 80 characters
  '-------------------------------------------------------------------------------
  ```

## [1.9.0] - 2026-12-16

### ✨ Added

- Reduced header for small `Public` and `Friend` procedures (#71): a body of
  at most 5 code lines may carry `PURPOSE`, `INPUTS`, `RETURNS`,
  `ERROR POLICY` and `UPDATED` instead of all nine fields; other fields may
  be added. A procedure with no scope keyword counts as `Public`. In a class
  or form, a `Sub` with an underscore in its name is an event handler and
  keeps all nine fields. A `Private` procedure keeps the compact header
  (15 lines). The checker accepts the reduced header, still reports a short
  `Public` procedure that lacks one of the five, and still asks for all nine
  from 6 lines. `M_Example.bas` gains `M_Greeting_HasPrefix`.

## [1.8.1] - 2026-12-12

### 🐛 Fixed

- Checker: two WARN false positives found by review after the 1.8.0 merges
  (#66). `ErrorCapture` reads a handler with one `#If` ... `#End If` region
  once for each of its branches, so branches that each capture `Err` and
  then run `On Error` are no longer reported; a branch out of the pattern
  still is. A handler with two or more regions, whose conditions may depend
  on each other, is not checked. `ContinuationIndent` treats every line
  continued from a comment ending in ` _` as comment, so a continued
  statement written inside such a comment is no longer reported.

### 🔄 Changed

- CI and the label workflows use `actions/setup-node` v7.2.0, pinned to its
  commit SHA (#65, Dependabot).

## [1.8.0] - 2026-12-11

### ✨ Added

- Daily traffic export (#52): `.github/workflows/daily-traffic.yml` keeps
  the traffic history beyond GitHub's 14 days. It reads the traffic API
  with a short-lived token of the traffic GitHub App (`analytics`
  environment, `Administration: read`), appends CSV snapshots and
  shields.io badge files to the orphan `traffic-history` branch, and opens
  a **P3** alert issue on a views spike, a new star or fork, or a new
  referrer. Tests run its embedded scripts against fixtures;
  `docs/TRAFFIC.md` covers the App setup and key rotation; the README shows
  the clones, visitors and visits badges.
- Checker: two WARN rules for the error handling pattern (#44).
  `ErrorCapture` reports, in the `ERROR HANDLER` section, a first statement
  after the error label that does not read `Err`, and a statement that does
  not read `Err` before the last one that does (a cleanup call or
  `On Error` there loses the error). A nested block counts as one statement,
  by its opening line, so `Select Case Err.Number` is a capture.
  `RaiseSource` reports, in a procedure that declares `PROC_NAME`, an
  `Err.Raise` whose source (second argument or `Source:=`, also on a
  continuation line) is missing or is not `PROC_NAME`. Both rules are in the
  `SKILL.md` table and can be suppressed with `--ignore` and `style-ignore:`.
- Checker: WARN rule `ContinuationIndent` (#45). Inside a procedure, a
  statement continued with ` _` must put every continuation line 4 spaces
  right of its first line. One finding per statement, on the first wrong
  line; `style-ignore:` goes on the last line of the statement. Arguments
  aligned under an opening parenthesis are now reported (`--ignore
  ContinuationIndent` keeps the old behaviour); continued comments,
  module-level declarations and `#If` blocks are not checked.
- Checker: WARN rule `SetNothing` (#46). A local variable (`Dim` in the
  procedure) assigned with `Set` to an object must be released with
  `Set <name> = Nothing` in `EXIT PROCEDURE`, or, without that section,
  after its last `Set`. Reported on the `Dim` line; `Static`, module-level
  variables, locals of `Static` procedures, parameters, the function's
  return value, `For Each` counters and variables never set are not
  checked.
- Release workflow (#47): pushing a tag `vX.Y.Z` runs
  `.github/workflows/release.yml`. `tools/release_check.py` checks that the
  tag names the `plugin.json` version and that `CHANGELOG.md` has one dated
  `[X.Y.Z]` section; the job builds the ZIP and creates the GitHub Release,
  marked as latest, with that section as notes and the ZIP attached. It
  stops without changes when a check fails or the Release exists. Only the
  publish job has `contents: write`. A pull request that changes the
  workflow or the script, and a manual dispatch, run a dry run that uploads
  the notes and the ZIP as an artifact. CI runs the script's self-tests.
  README lists the release steps; the tag stays manual.
- `.github/dependabot.yml` (#47): weekly update PRs for the Actions, grouped
  and labelled `ci`.
- Wiki pages (#50), kept in `wiki/` as their reviewed source and published
  by hand to the repository wiki: Home, Installation, Before and after (a messy routine and
  the same routine in the house style, both run through the checker),
  Checker, CI integration (workflow, failing on warnings, checking only the
  changed files, adopting the style on legacy code one rule at a time), FAQ
  and Release process, with a sidebar and a footer. They link to the README
  and `SKILL.md` instead of copying the rule table. The README links to the
  wiki and lists publishing it as the last release step.
- README banner and social preview (#61, #51): `assets/readme-banner.jpg`
  at the top of the README, and `assets/social-preview.jpg` (1280x640), the
  image uploaded as the repository's social preview.

### 🔄 Changed

- CI pins every Action to a commit SHA, like the other workflows, and checks
  out without persisted credentials (#47).
- README reviewed against the checker and `SKILL.md` (#48): a short intro
  and a quick start at the top; one **Install** section (claude.ai, ZIP from
  the GitHub Release, local copy); the checker's exit codes (`0`, `1`, `2`),
  `--max-line` and a rule summary that covers all 50 rules, with the full
  table left in `SKILL.md`; the workflow example on `actions/checkout@v7`
  and `actions/setup-python@v7`; the release steps also raise the example's
  `ref:`. Fixes: the Python badge says 3.9+ (the checker fails on 3.8); the
  local install now creates `~\.claude\skills` before copying (without it
  the skill files landed loose in that folder) and can be re-run.

## [1.7.0] - 2026-12-10

### ✨ Added

- Checker: `--format github` prints each finding as a GitHub Actions
  annotation (#37): `::error` for ERROR and `::warning` for WARN, with
  `file=` (forward slashes), `line=` when the finding has one and
  `title=vba-house-style/<rule>`; message and properties are escaped as the
  workflow-command syntax requires. The `N error(s)` summary and the exit
  code are the same in both formats. README shows a workflow step that runs
  the checker on a VBA repository.
- Checker: rule IDs and suppression of WARN findings (#38). Every finding
  names one of 46 PascalCase rules, listed in `SKILL.md`. `--ignore
  RULE[,RULE...]` (repeatable) drops WARN findings of those rules; an
  unknown or ERROR rule exits with code 2. A trailing comment that ends in
  `style-ignore: RULE[, RULE]` drops them on that code line; the directive
  does not count toward the line length, and a comment that is only a
  directive does not count for declaration alignment. ERROR findings are
  never dropped and the exit code still depends only on them.

### 🔄 Changed

- Checker output (behavior change, #38): each text line shows the rule
  after the location (`WARN  path:12: [NextCounter] ...`), and the
  `--format github` title is `vba-house-style/<rule>`. A script that parses
  the text output must allow for the `[rule]` field.
- CI: the unit tests and the style check of the worked example now run on
  `ubuntu-latest` and `windows-latest` (#36). The label self-tests, the
  plugin ZIP build and its upload stay on Linux, so one artifact is
  produced per run.

## [1.6.0] - 2026-11-25

### ✨ Added

- Checker: WARN for header field values (#29): field text whose first line
  is not at 3 spaces, an `UPDATED` that is not a real `YYYY-MM-DD` date, a
  `Sub` whose `RETURNS` does not start with `Nothing`, procedure `INPUTS`
  that miss a parameter of the signature, list a name the signature does not
  declare or say `None` when there are parameters, and a component `INPUTS`
  that is not `None at module level` (`None at class level` in a class).
  `INPUTS` names are the lines at exactly 3 spaces holding one identifier;
  when another line sits at 3 spaces the names are not compared. Only the
  fields present are checked, so compact headers stay valid. Exit code and
  `--fix` are unchanged.
- Checker: WARN for blank lines out of place around headers and banners
  (#30): not exactly one blank line above a section banner or a blank line
  right below it (module top and procedure bodies), not exactly one blank
  line after a one-line signature or any after a multi-line one, not
  exactly one blank line before `End Sub` / `Function` / `Property`, and a
  group banner block without one blank line after the previous `End`, two
  after the declarations or one before the signature below it. Procedures
  with no header are not checked; blank lines inside a section are free.
  One finding per procedure and kind for section banners. Exit code and
  `--fix` are unchanged.

### 📖 Documentation

- `SKILL.md`: one blank line above a section banner and none below it.

## [1.5.0] - 2026-11-25

### ✨ Added

- Checker: WARN for a statement that is not at 8 spaces plus 4 per open
  block, and for an intent comment (text right after the apostrophe) outside
  any block that is not at 4 spaces, in every procedure body section except
  `DECLARE` (#25). Blocks are `If` / `ElseIf` / `Else` / `End If`, `For` /
  `Next`, `Do` / `Loop`, `While` / `Wend`, `With` / `End With` and
  `Select Case` / `Case` / `End Select`; a one-line `If` is not a block.
  Continuation lines, labels, `#If` lines, comments inside a block and
  commented-out code are not checked. A procedure with `:` between
  statements, a line number, unbalanced blocks or a block opened or closed
  inside `#If` ... `#End If` is not reported. One finding per section and
  kind. Exit code and `--fix` are unchanged.

### 📖 Documentation

- `SKILL.md`: `Case` is indented 4 from `Select Case` and its statements 4
  more; `Else`, `ElseIf` and the closing statements sit at the column of
  their opening statement.

## [1.4.0] - 2026-11-25

### ✨ Added

- Checker: WARN for a `Sub`, `Function` or `Property` signature without
  `Public`, `Private` or `Friend` (`Static` alone does not count), for a
  module-level `Const` whose name is not `UPPER_SNAKE_CASE` (constants inside
  a procedure are not checked), and for declarations whose `As` or trailing
  `'comment` is not in the column of the first declaration of their group
  (#15). A group is a run of consecutive one-line declarations in the module
  top or in a procedure `DECLARE` section; a blank line, a comment, a
  statement or a continued line ends it. `Declare`, `Enum` and `Type`
  members and conditional-compilation lines are not groups. One finding per
  group and kind. Exit code and `--fix` are unchanged.
- Checker: WARN for a procedure title banner whose title is not UPPERCASE or
  not centered (`(78 - len(title)) // 2` leading spaces, as in `SKILL.md`
  section 2, so no tolerance), and for a section banner whose label is not
  UPPERCASE, not one space after the apostrophe, or has a banner line on only
  one side (#16). Section banners are checked in the module top (after the
  component header) and in procedure bodies. Group banners, the component
  header, intent comments and header fields are not checked. Exit code and
  `--fix` are unchanged.

### 🔄 Changed

- Checker: the `VBA.` qualifier is optional. The WARN for VBA library calls
  written without `VBA.` (#8) is removed, together with its name list
  (`VBA_QUALIFIED`) and its tests; neither form is reported, and code that
  already uses `VBA.` stays valid. `SKILL.md` keeps the qualifier as a
  recommendation when a project may lose a reference or defines names that
  collide with the library, and `M_Example.bas` uses the plain form (#20).
  Exit code and `--fix` are unchanged.

### 📖 Documentation

- README: the feature table covers banner titles, visibility and constant
  names; the layout lists `.github/`, `docs/`, `CHANGELOG.md` and `LICENSE`;
  the release steps add the changelog and the release-branch flow; links to
  the changelog and the label guide.
- `M_Example.bas`: `M_Greeting_GetPrefix` now shows the compact header of a
  short `Private` procedure (`PURPOSE`, `RETURNS`, `UPDATED`); `SKILL.md`
  points to it. No checker change.

## [1.3.0] - 2026-11-21

### ✨ Added

- Checker: WARN findings for procedure body sections: local variables or an
  error handler without a `DECLARE` section, `DECLARE` not starting with
  `Const PROC_NAME As String = "<Component>.<Procedure>"` (or naming another
  procedure), the first `On Error GoTo` outside `INITIALIZE`, the error label
  not at column 0, sections out of order (`DECLARE`, `INITIALIZE`, task
  sections, `EXIT PROCEDURE`, `ERROR HANDLER`), and no clean exit in
  `EXIT PROCEDURE` before the error label (#7). One-line procedures and
  compact `Private` procedures are exempt. Exit code and `--fix` are
  unchanged.
- Checker: WARN for VBA library calls written without `VBA.` (`Len`, `Trim$`,
  `UCase$`, `InStr`, `CStr`...; the list is `VBA_QUALIFIED`) (#8). Members,
  names the file declares, the `Mid$` statement, the `Len =` clause of `Open`
  and `Len` / `LenB` of a user-defined type, an object or a `With` member
  (`Item.Inner`, `.Inner`) are not reported. No `--fix`.
- Checker: WARN for a `Select Case` without `Case Else` (nested blocks
  matched to their own `End Select`) and for a local variable (`Dim` or
  `Static` inside a procedure) with a Hungarian prefix (`strName`, `wsData`)
  or a name that is not PascalCase (#9). Module-level variables, constants
  and parameters are not checked; `Strength` and `Intent` are not reported.
  No `--fix`.

### 🔄 Changed

- Checker: one tokenizer (code, string, date literal, comment) now feeds every
  statement rule, replacing the per-rule regular expressions. What the rules
  report on valid VBA is unchanged (#6). Two edge cases follow the new
  classification: a comment (apostrophe or `Rem`) counts in full toward the
  line-length limit, even when it quotes text, and a `Rem` after a
  declaration is exempt like an apostrophe comment.

## [1.2.0] - 2026-11-21

### ✨ Added

- Checker: WARN findings for statement-level conventions: `Next` without its
  counter, `:` between statements, `InStr` / `StrComp` without a compare mode,
  parameters without `ByVal` / `ByRef` or `As`, a function without `As`, and
  `= ""` instead of `vbNullString` (#3). Exit code and `--fix` are unchanged.
- Issue label catalogue (`.github/labels.json`, 20 labels) with the sync and
  drift workflows and a guide, `docs/ISSUE_LABELS.md`.
- `LICENSE` (MIT); the repository is now public.

### 🗑️ Removed

- `AGENTS.md` and `CLAUDE.md` (working instructions, kept out of the public
  repository).

## [1.1.1] - 2026-11-21

### 🔄 Changed

- Raised the version to test the marketplace sync on claude.ai.

### 📖 Documentation

- README: the claude.ai steps after each release (**Check for updates**, then
  a new session) and the one-time setup, including pressing **Add** on the
  plugin so it gets updates.

## [1.1.0] - 2026-11-21

### 🔄 Changed

- Calibrated the checker on real code: small `Private` helpers may use a
  compact `PURPOSE` + `UPDATED` header; extra header sections are allowed;
  string contents and declaration comments do not count toward line length.

### ✨ Added

- Unit tests for the checker (standard library only).
- The plugin build stops when the README badge version differs from
  `plugin.json`.
- CI workflow: runs the tests and builds the plugin ZIP as an artifact.
- `AGENTS.md` with the working instructions for agents.
- `.claude-plugin/marketplace.json`: claude.ai can sync the plugin from this
  repository.

## [1.0.0] - 2026-11-20

### ✨ Added

- The `vba-house-style` skill: rules, workflow, a worked example
  (`M_Example.bas`) and the style checker with `--fix`.
- Plugin layout and the ZIP build script.
