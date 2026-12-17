<!--
  Keep this pull request focused on one coherent outcome.
  Complete every section; the reference lists are in CONTRIBUTING.md.
  Use NOT RUN or NOT APPLICABLE with a reason; never manufacture PASS evidence.
  Record only checks and environments exercised against the exact candidate.
  Report vulnerabilities privately through SECURITY.md; do not disclose secrets,
  exploitable details, confidential workbooks, or restricted data in a pull request.
-->

# 🔀 VBA Excel UI Pull Request

Guides: [CONTRIBUTING](../CONTRIBUTING.md) · [SECURITY](../SECURITY.md) · [RELEASING](../RELEASING.md) · [CHANGELOG](../CHANGELOG.md)

> [!IMPORTANT]
> Static checks cannot prove window identity, title-bar behavior, or restoration. Executable changes require interactive Windows Excel evidence from the exact candidate.

## 📌 Summary

<!-- State the observable outcome and why it is needed. Prefer one precise purpose. -->

## 🔗 Related issues

```text
Refs #
Related to #
```

Into `release/vX.Y.Z`, write `Refs #N`, never a closing keyword (`Closes`, `Fixes`, `Resolves` and their other forms): a merge into a release branch closes no issue, and a keyword in a commit would close it later, when the release reaches `main`. I close the issue by hand after the merge. Use a closing keyword only in a pull request into `main` that satisfies the issue's complete acceptance criteria. See [closing issues](../CONTRIBUTING.md#closing-issues).

## 🧭 Classification and affected surface

```text
Classification:
Affected surface:
```

Pick from the [classification and surface lists](../CONTRIBUTING.md#pull-request-reference) in CONTRIBUTING.md; name every one that applies.

## 📐 Scope and contract impact

### In scope

- <!-- Deliberate outcome -->

### Out of scope

- <!-- Reasonable adjacent work deliberately deferred -->

### Supported behavior and compatibility

```text
Supported behavior changed:       Yes / No
Backward compatible:              Yes / No / Uncertain
Suggested release impact:         none / patch / minor / major / uncertain
New supported members:
Removed or renamed members:
Changed signatures or defaults:
Changed results, errors, state, or side effects:
Migration required:
Known limitation introduced or retained:
Production modules or import order:  unchanged / changed (INSTALLATION.md updated) / N/A
```

Assess compatibility against documented behavior, not merely the VBA `Public` keyword. Infrastructure callbacks, Ribbon entry points, test seams, and `Application.Run` targets are not automatically supported API.

## 🔧 Implementation notes

```text
Approach and key invariant:
Alternatives considered:
New dependency, reference, or generated input:
State ownership and cleanup:
Failure behavior:
```

Explain decisions a future reviewer cannot safely infer from the diff.

## ✅ Verification

### Candidate identity

| Evidence | Result |
| --- | --- |
| Exact PR HEAD SHA | <!-- Full 40-character SHA --> |
| Base branch and base SHA | <!-- Branch + full SHA --> |
| Working tree used locally | <!-- clean / dirty; explain --> |
| Source or package tested | <!-- Exact candidate source / artifact / N/A --> |

Evidence from another commit does not certify this candidate.

### Release pull request

Only for the pull request that merges `release/vX.Y.Z` into `main`; otherwise write N/A. See [release readiness](../RELEASING.md#release-readiness).

| Evidence | Result |
| --- | --- |
| Final PR head SHA | <!-- Full SHA of the head the readiness check judged --> |
| Reviewed SHA | <!-- commit_sha of the latest completed Codex review; must equal the final head --> |
| Certified SHA and tree | <!-- Full commit and tree SHAs of the Excel certification run --> |
| Final Wiki SHA | <!-- Full SHA of the reviewed Wiki commit --> |
| Tag candidate | <!-- vX.Y.Z on the merge commit on main, filled in after the merge --> |
| Release readiness | <!-- RESULT line of tools/release_readiness.py, or NOT RUN --> |

### Static and repository checks

| Check | Result / evidence |
| --- | --- |
| Hosted required checks | <!-- PASS / FAIL / NOT RUN + workflow URL --> |
| Local static command | <!-- python3 tools/verify.py --ci — its RESULT line, or NOT RUN --> |
| `git diff --check` | <!-- PASS / FAIL; house-style formatting is part of verify.py --> |
| Machine-readable artifact | <!-- Name / URL / not produced --> |

### Excel and VBA execution

- [ ] Required and completed against the exact PR HEAD.
- [ ] Required but incomplete — reason and merge/release consequence stated.
- [ ] Not required — documentation/repository-only change with no executable or packaging impact.

| Evidence | Result |
| --- | --- |
| Tested commit SHA | <!-- Full SHA or N/A --> |
| `Debug → Compile VBAProject` | <!-- PASS / FAIL / NOT RUN / N/A --> |
| Certification entry point | <!-- Test_EXCEL_UI_RunReleaseCertification, or NOT RUN / N/A with a reason --> |
| Focused and manual checks | <!-- Focused Test_EXCEL_UI_* runners, UI_HideExcelUI / UI_ShowExcelUI, capture/hide/reset scenarios + result --> |
| Evidence file or workflow | <!-- Name / URL / N/A --> |

```text
Certification verdict line:
```

Production changes require `Test_EXCEL_UI_RunReleaseCertification`; a focused runner does not substitute for it. Quote its verdict line exactly as printed, in the form `RESULT: PASS|FAIL | COMPLETE|INCOMPLETE | units= failed= skipped= cleanup=`. Only `PASS | COMPLETE` with `skipped=0` and `cleanup=OK` is a pass.

### Validation environment

```text
Excel product, version, and build:
Office bitness:                    64-bit (32-bit Office is not certified)
Windows version/build:
Workbook or add-in host:
Deployment model:
Workbook type and Excel window state
Number of open Excel windows
Other add-ins
Title-bar and Ribbon configuration
```

Record only tested environments. Source inspection does not constitute host execution, and one Office bitness does not execute the other conditional branch.

### Regression coverage

See the [regression coverage list](../CONTRIBUTING.md#regression-coverage) in CONTRIBUTING.md.

```text
Coverage rationale and new test names:
Unexecuted or deferred coverage:
```

## ⚠️ Risk, rollback, and recovery

```text
Risk level:                    Low / Medium / High (CONTRIBUTING.md → Risk levels)
Principal failure modes:
Residual risk after validation:
Rollback or revert procedure:
Excel-process, workbook, data, or artifact recovery:
Conditions that make rollback unsafe:
```

## 🔐 Security, data, and provenance

- [ ] Every item of the [security and provenance list](../CONTRIBUTING.md#security-and-provenance-review) in CONTRIBUTING.md holds, or the exception is stated below.

```text
Security or privacy impact:
Source/data provenance:
New trust boundary:
```

## 📚 Documentation and project-specific review

```text
Documents updated:
Release, artifact, or migration impact:
Review profiles applied:   module ownership / snapshots / Ribbon and WinAPI / diagnostics / none
Profile items not met:
```

Check the [documentation list](../CONTRIBUTING.md#documentation-and-release-hygiene) and apply each [review profile](../CONTRIBUTING.md#project-specific-review-profiles) your change touches; state "None" with a reason when no document changes.

## 👀 Reviewer focus

```text
Highest-risk decision:
Files and procedures to inspect first:
Evidence to challenge:
Known boundary not proved by this pull request:
Unresolved question or accepted trade-off:
```

## ☑️ Final author check

- [ ] The title describes the observable outcome.
- [ ] The pull request has one coherent purpose and no unrelated churn.
- [ ] Linked issue acceptance criteria are met or remaining work is explicit.
- [ ] Compatibility and release impact are assessed.
- [ ] Evidence belongs to the exact candidate claimed.
- [ ] Required checks are terminal and passing; incomplete work is not presented as PASS.
- [ ] Executable VBA was compiled and tested when required.
- [ ] Failure, cleanup, and recovery behavior were reviewed.
- [ ] The complete diff, including comments, metadata, binary companions, and documentation, was reviewed.
- [ ] No merge marker, stale placeholder, unexplained N/A, accidental binary, or private material remains.

---

**Review principle:** approve the smallest coherent change whose contract, evidence, risk, and recovery can all be explained from this pull request.
