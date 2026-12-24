# 🏷️ Issue labels & automation

`.github/labels.json` defines every issue label with its name, description, and colour, and is authoritative; edit it through a pull request. `prune: true` removes labels outside the catalogue, including their issue associations, so rename a live label on GitHub before renaming it in the catalogue.

## ⚙️ Automation

| Workflow | Purpose |
| --- | --- |
| Sync issue labels | Validates pull requests; reconciles labels after a catalogue change lands on the default branch or a manual run on the default branch. Verifies the exact live result. |
| Detect issue-label drift | Checks daily at 05:17 UTC and manually; PR runs use offline fixtures. Reports drift without modifying labels. |
| Issue triage | Audits open issues when run by hand. Reports a missing assignee, priority, open milestone or target end date, a target end date not before the milestone's due date, and invalid labels. |
| Keep milestones issue-only | Removes any milestone set on a pull request when the pull request is opened, reopened, edited, or given a milestone (`pull_request` event), and in a daily and manual scan of every pull request. A pull request from a fork or from Dependabot runs with a read-only token: its run reports a warning and the daily scan removes the milestone. It never checks out pull-request code. |
| Static checks | Runs the label scripts' self-tests, validates the issue forms against the catalogue (`python3 tools/check_issues.py --check-config`), and runs the unit tests, including the triage ones (`python3 tools/run_tests.py`). |

Among these workflows, only synchronization has `issues: write` and only *Keep milestones issue-only* has `pull-requests: write`. PR validation is read-only.

My GitHub account, `danielep71`, is the assignee in the four issue forms (`assignees`); the triage check reads it from `bug.yml` and fails if the forms disagree.

## 🧭 Using the labels

Every issue has exactly one priority, the type labels that fit the work, and the area labels it touches. Pull requests carry the labels of the work they deliver; milestones belong to issues only.

### Priorities

| Label | Use |
| --- | --- |
| `P1` | Reserved for a confirmed release-blocking correctness or safety defect, such as a failure that leaves Excel unrecoverable or applies state to the wrong window. Only together with `bug`; never for setup, documentation, or tooling work. |
| `P2` | Material correctness, robustness, or maintainability defect. Default of the bug and private security contact forms. |
| `P3` | Quality, testing, documentation, setup, or technical-debt work. Default of the enhancement and documentation forms. |

Every open issue or pull request in a release milestone blocks its tag, whatever its priority (`release.py ready`, [RELEASING.md](../RELEASING.md#release-proof)); move a P3 issue that will not make it to the next milestone. A form sets the default priority; triage confirms or changes it. Raise a bug to `P1` only once the defect is confirmed.

Every issue goes in the open milestone with the earliest due date and has a `## Planning` section with a start date and a target end date: ISO `YYYY-MM-DD` calendar dates (Europe/Rome), the target end date earlier than the due date of the milestone. The bug, enhancement, and documentation forms ask for the target end date in the *Target end date* field. Add the section during triage, on those issues and on every other one, including private security contacts:

```text
## Planning

- Start date: YYYY-MM-DD (Europe/Rome)
- Target end date: YYYY-MM-DD (Europe/Rome)
```

Triage reads the target end date, from the line or from the form field, and ignores the start date. A note may follow the time zone after a semicolon, as in `(Europe/Rome; moved from YYYY-MM-DD)`. When both are present, the line takes precedence over the form field, so edit the line to reschedule. Triage reports a missing or invalid date (`target-date`), and a milestone without a due date or a target end date on or after it (`milestone-due`).

A *Dependencies* section is optional: name there any issue or condition that must come first. Triage does not read it.

### Types

| Label | Use |
| --- | --- |
| `bug` | A confirmed defect. The bug form sets it. |
| `enhancement` | New capability or improvement. The enhancement form sets it. |
| `documentation` | Documentation work. The documentation form sets it. |
| `behavior-change` | Add to work that changes externally observable behavior, such as `UI_*` results, diagnostics, or restored state. |
| `refactor` | Restructuring that preserves supported behavior. If supported behavior changes, use `behavior-change` instead. |
| `tests` | Regression coverage, test harnesses, fixtures, or manual validation. |
| `ci` | Workflows, automated checks, and dependency updates. Release certification belongs to `release`. |
| `repository` | Repository structure, governance, metadata, or tooling. |
| `release` | Release preparation, certification, evidence, packaging, or publication. |
| `security` | Hardening and supply-chain work, and private security contact requests, which never contain vulnerability details. Never for an undisclosed vulnerability: report it as `SECURITY.md` describes. |

### Areas

| Label | Use |
| --- | --- |
| `api` | The supported `UI_*` facade: signatures, parameters, enums, results, or compatibility. |
| `runtime` | Shared runtime services, diagnostics, result buffers, or host-state management. |
| `ribbon` | Ribbon visibility, restoration, or Ribbon-specific policy. |
| `titlebar` | WinAPI title-bar and frame state, ownership, identity, or recovery. |
| `snapshots` | UI snapshot capture, identity, lifecycle, or restoration. |
| `sdi` | Excel SDI multi-window identity, targeting, or active-window behavior. |
| `demo` | Demo or add-in VBA source, their builders, or the distributed demo workbook or add-in. |

### Status and triage

| Label | Use |
| --- | --- |
| `blocked` | Something must happen before the work can start. Triage does not check it; remove it when the work can start. |
| `question` | I need information or a decision before the work can proceed. |
| `help wanted` | I welcome outside investigation, implementation, validation, or review. |
| `good first issue` | Well-scoped task suitable for a first contribution. |
| `duplicate` | Close the issue and link the issue or pull request that already covers the work. |
| `invalid` | Close the issue: it is incomplete, unsupported, or not actionable as submitted. |
| `wontfix` | Close the issue: I have decided not to do this work. |

## ✅ Closing issues

Close an issue only when its body records what was done. Before you close one, or when you find a closed issue without this record:

1. **Acceptance criteria.** Check each criterion against the merged result: the merge commit, CI on that commit, and the Codex review of the final head. Tick it only if it holds. If it does not hold, leave it unticked and say why, or keep the issue open.
2. **Resolution.** Right after the criteria, add a **Resolution** paragraph:
   `Done in #PR, merged into main as <short SHA> on YYYY-MM-DD; <checks that passed>; CI green on <short SHA>; Codex review of head <short SHA>: <no findings | findings fixed, answered and resolved>.`
   When several pull requests did the work, list each with its merge commit. Say what was not validated, and any accepted limitation.
3. **Scope.** Say in one sentence what the result does beyond or short of the written scope. If a later issue changed or replaced the work, say so and link it.
4. **Stale notes.** Remove or update every sentence that is no longer true, such as "still to do", with the date and the evidence of when it changed.
5. **Metadata.** Labels, assignee and milestone match the work done. The `## Planning` dates stay as planned; the Resolution gives the actual ones.
6. **Public text.** The title, body and comments name no other project, employer, client, machine, user path or personal data.
7. **Close reason.** `completed` when the work merged. Otherwise `not planned`, with a one-line reason and the `duplicate`, `invalid` or `wontfix` label that applies.

When the issue is a prerequisite of another, such as a release issue, update that issue in the same pass: tick its prerequisite line, and remove `blocked` once every prerequisite is closed.

Record material scope or policy decisions in the issue, pull request, or commit description.

## 🔍 Local issue audit

The audit needs Python 3.11+ and Node.js, because it validates the catalogue with the synchronization script. To audit the live issues with your GitHub CLI login:

```sh
GITHUB_TOKEN="$(gh auth token)" python3 tools/check_issues.py --repository danielep71/VBA-EXCEL_UI
```

To audit an export instead, pass a JSON array of issues in GitHub REST format; pull requests in it are skipped:

```sh
python3 tools/check_issues.py --input issues.json
```

Triage accepts only the labels defined in `.github/labels.json`.
