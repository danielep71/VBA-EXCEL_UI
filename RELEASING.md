# 🚀 VBA Excel UI Release Guide

[![Release model: exact source](https://img.shields.io/badge/release-exact%20source-0969da)](#release-invariants)
[![Versioning: SemVer](https://img.shields.io/badge/versioning-SemVer-3f4551)](#versioning)
[![Evidence: required](https://img.shields.io/badge/evidence-required-success)](#evidence-record)
[![Security policy](https://img.shields.io/badge/security-policy-success)](SECURITY.md)
[![License: MIT](https://img.shields.io/badge/license-MIT-yellow.svg)](LICENSE)

This guide describes how I turn a reviewed commit into a traceable VBA Excel UI release. Source identity, validation, packaging, provenance, and publication must describe the same candidate.

> [!IMPORTANT]
> Certification must run in interactive Windows desktop Excel. Static checks alone cannot validate multi-window identity, title-bar integration, or restoration behavior.

## 🧭 Release profile

| Property | Requirement |
| --- | --- |
| Project maturity | Versioned Windows Excel UI library |
| Version source | [VERSION](VERSION) |
| Version scheme | Semantic Versioning |
| Tag format | Lower-case `vX.Y.Z` matching `VERSION` |
| Changelog | [CHANGELOG.md](CHANGELOG.md) |
| Installation contract | [INSTALLATION.md](INSTALLATION.md) |
| Vulnerability handling | [SECURITY.md](SECURITY.md) |
| License | [MIT](LICENSE) |

<a id="release-invariants"></a>
## 🔒 Release invariants

A release is valid only when all of these statements are true:

1. The candidate is identified by its full SHA and is reachable from protected `main`.
2. Release scope is frozen; unrelated work is deferred.
3. `VERSION`, changelog, source headers, package metadata, and documentation agree.
4. Static checks pass on the exact candidate.
5. VBA compiles and project-specific certification passes on that candidate.
6. Every binary artifact is built from that candidate, then tested as packaged.
7. Hashes and evidence bind artifacts to the candidate and tool environment.
8. The release pull request merges only after a completed review of its exact
   final head, with every review thread resolved (section 8).
9. The annotated lower-case tag points to the reviewed merge commit, which is
   the certified commit or carries only documentation changes after it.
10. The GitHub Release uses that tag and the reviewed notes and assets.
11. Post-publication checks confirm that a new user can retrieve and validate it.

If an invariant is false, stop and repair the candidate. Never compensate by editing an already-tested artifact manually.

## 🗂️ Authority map

| Concern | Authoritative record |
| --- | --- |
| Current project version | `VERSION` |
| User-visible changes | `CHANGELOG.md` |
| Released source identity | Annotated Git tag and full commit SHA |
| Supported installation | `INSTALLATION.md` |
| Published binaries | GitHub Release assets |
| Release notes | The version's section of `CHANGELOG.md` at the tagged commit |
| Integrity | `SHA256SUMS`, published with the release assets |
| Provenance | A build provenance attestation for each file of the bundle, signed by the Release workflow |
| Validation | Evidence record retained for the candidate |
| Vulnerability disclosure | `SECURITY.md` |

<a id="automation"></a>
## 🤖 Automated and manual steps

Pushing a `vX.Y.Z` tag starts the **Release** workflow
(`.github/workflows/release.yml`). It makes every decision with
`tools/release.py`, which you can also run locally:

| Step | `tools/release.py` | What it does |
| --- | --- | --- |
| Verify | `verify vX.Y.Z --repository danielep71/VBA-EXCEL_UI` | Checks that the tag is annotated and equals `v` + `VERSION` at the tagged commit, that `CHANGELOG.md` there has a dated section for the version, that the commit is reachable from `origin/main`, and that the required check **Repository and module checks** concluded success on that exact commit |
| Notes | `notes vX.Y.Z` | Prints that changelog section, which becomes the release body |
| Classify | `is-prerelease vX.Y.Z` | Prints `true` when the version has a pre-release suffix, such as `1.2.0-rc.1`, and `false` otherwise |
| Bundle | `bundle vX.Y.Z --out DIR` | Writes `git archive` output of the tag as `VBA-EXCEL_UI-X.Y.Z.zip` and `VBA-EXCEL_UI-X.Y.Z.tar.gz`, plus `SHA256SUMS`, and refuses an archive that still holds `AGENTS.md` or a path under `.github/`, two of the paths `.gitattributes` marks `export-ignore` |
| Bundle diff | `bundle-diff vPREVIOUS [--to REVISION]` (local) | Lists the archive paths added and removed since the previous release tag and the change in `.zip` size, for `HEAD` unless `--to` names another revision; it only reports |
| Attest | (workflow only) | Signs a build provenance attestation for every file of the bundle with `actions/attest-build-provenance`, binding it to the workflow run and the tagged commit |
| Publish | (workflow only) | Creates a draft GitHub Release from the tag with `gh release create --draft`, using the notes and the bundle, marked as a pre-release when `is-prerelease` prints `true`; checks the draft with `verify-published --draft` and every asset with `gh attestation verify`; only then publishes it and runs `verify-published` again |
| Evidence | `evidence vX.Y.Z --bundle DIR --repository danielep71/VBA-EXCEL_UI --out DIR` (local only) | Binds the Excel certification bundle to the tag: refuses a lightweight or ambiguous tag, a bundle that fails any check of `tools/check_excel_evidence.py`, an unknown or missing evidence field, a module digest that differs at the tag, a tag whose required check has not passed, and any change after the certified commit other than to a `.md` file or `docs/`; writes the evidence manifest as JSON and text, copies of the runtime evidence and a checksum file |
| Verify after publication | `verify-published vX.Y.Z --repository danielep71/VBA-EXCEL_UI --dir DIR [--asset NAME=SHA256] [--draft]` | Checks that the release exists and is not a draft (with `--draft`: that exactly one draft names the tag), that its pre-release flag matches the version, that its body equals the notes, and that its assets are exactly the files in `SHA256SUMS`, that file, and each asset declared with `--asset`, all with matching SHA-256 values |

The verify and bundle jobs only read the repository. The attest job runs after
both, only on a tag push, and holds `id-token: write` and `attestations: write`
to sign and store the attestations. The publish job runs after verify and
attest and is the one job with `contents: write`. Without `--repository`, `verify` checks everything except the
required check and reports `INCOMPLETE`.

To check an existing tag without publishing anything, run the workflow by hand
(**Actions → Release → Run workflow**) with the tag as input: it runs verify
and notes only.

These steps stay manual, and each must be complete before the tag is pushed:

- scope, version surfaces, the changelog and the installation guide (sections 1–4);
- Excel certification on the exact candidate (section 6), the evidence
  manifest of the tag (section 9) and the [evidence record](#evidence-record),
  which no workflow can produce;
- uploading the evidence files to the release and the `verify-published` run
  that includes them (section 11);
- any workbook artifact (section 7), which the workflow neither builds nor
  uploads, and the `verify-published` run that includes it (section 11);
- the readiness check of the release pull request
  (`tools/release_readiness.py`) and the merge into `main` (section 8), and
  creating and verifying the annotated tag (section 9);
- the post-publication checks the workflow cannot run (section 11).

<a id="versioning"></a>
## 🧮 Versioning

Use `MAJOR.MINOR.PATCH` without a leading `v` inside `VERSION`.

- **MAJOR**: incompatible public API, behavior, file-format, or migration change.
- **MINOR**: backward-compatible capability.
- **PATCH**: backward-compatible correction or package/documentation fix included in the release.
- Use pre-release identifiers only when their support meaning is documented.

The Git tag adds the lower-case prefix: version `1.2.3` becomes annotated tag `v1.2.3`. Do not use upper-case `V`, moving tags, or a tag that differs from `VERSION`.

`python3 tools/check_repo.py` enforces the changelog structure this depends on.
`## [Unreleased]` must be the first version section. Every release heading must
read `## [X.Y.Z] - YYYY-MM-DD` with a real calendar date, newest release first.
Every release needs a link reference to this repository, either
`compare/v<previous>...v<this>` or `releases/tag/v<this>`. `VERSION` must equal
the newest release heading, so I bump `VERSION` and date the changelog section
in the same change.

The release workflow publishes a version's whole changelog section as the
release body, and GitHub refuses a body longer than 125,000 characters. The
same check therefore fails when any version section, `[Unreleased]` included,
exceeds 100,000 characters, so the section is condensed in a pull request and
never after the tag.

## ✅ Readiness review

- The runtime, title-bar, snapshot, and facade modules match the installation manifest.
- The candidate introduces no unreviewed Windows API or host-state side effects.
- Every planned item is merged or explicitly deferred.
- Compatibility and migration consequences are understood.
- Security-sensitive work has completed private handling where necessary.
- The working tree and exported VBA sources are reproducible.
- I am available for the release, together with any required reviewers.
- I hold the release pull request until the final exact-head review has
  completed and every P1 and P2 finding is fixed or deferred (section 8).

I certify releases on 64-bit Office only; 32-bit Office is not certified ([#51](https://github.com/danielep71/VBA-EXCEL_UI/issues/51)). Record which Windows versions and Excel builds were exercised; do not generalize beyond them.

## 1. Freeze and identify the candidate

1. Update refs. The candidate is a commit of `main`; releases have no branch
   of their own ([docs/GOVERNANCE.md](docs/GOVERNANCE.md#base-branch)).
2. From the freeze until the tag, merge into `main` only the pull requests the
   release needs. Any other change waits for the tag.
3. Record the base and candidate full commit SHAs.
4. Review the complete diff from the previous release tag.
5. Confirm that generated and binary changes are intentional.

```bash
git fetch --tags --prune
git rev-parse HEAD
git status --short
git diff --stat <previous-tag>...HEAD
```

A dirty tree, unknown generated file, or unreviewed binary delta is blocking.

## 2. Synchronize version surfaces

Update every applicable surface in one reviewable change:

- `VERSION`
- `CHANGELOG.md`
- the four production VBA module headers
- test and demo version stamps
- README compatibility and installation examples

Search for the prior version and retain only intentional historical references. Never rewrite historical changelog sections or immutable evidence.

## 3. Finalize the changelog

Move relevant entries from **Unreleased** into a dated `[MAJOR.MINOR.PATCH] - YYYY-MM-DD` section.

- Describe user-visible behavior, not commit mechanics.
- Use Added, Changed, Deprecated, Removed, Fixed, and Security where applicable.
- Link issues or pull requests when they improve traceability.
- Do not claim an artifact, platform, or guarantee that was not certified.
- Do not call a P1 or P2 issue fixed until its acceptance criteria, its
  regressions, the review of the exact head and the Excel certification are all
  complete; until then, say what is implemented and what remains.
- Keep an empty Unreleased section for future work.
- Add or verify the comparison link for the new version.

## 4. Verify documentation and installation

- Follow [INSTALLATION.md](INSTALLATION.md) from a clean environment.
- Verify source paths, import order, module names, prerequisites, and upgrades.
- Confirm README examples use the supported API and current version.
- Check [CONTRIBUTING.md](CONTRIBUTING.md), [SECURITY.md](SECURITY.md), and license links.
- Remove stale commands and promises beyond the tested support matrix.

Then fill in the documentation-diff checklist for the release pull request
(section 8): one row for each behavior change in the release's changelog
section, with every place that has to describe it. Write the file, page or
module that now states it, or `NOT APPLICABLE` with the reason; an empty cell
blocks the release.

```text
| Change (changelog entry, issue) | README.md | INSTALLATION.md | Wiki page | Module header | CHANGELOG.md |
|---|---|---|---|---|---|
```

The Wiki column names the page and the Wiki revision that carries the change,
so the README, INSTALLATION and the Wiki state the same limitations and
recovery behavior.

## 5. Run static gates

- Run `python3 tools/verify.py --ci` on the candidate. It runs every static
  check of the required **Repository and module checks** job, including the
  gate's checks of the 32-bit and 64-bit declaration arms and the house-style
  normal form. It needs Node.js, plus Ruff and mypy from
  `tools/requirements-quality-ci.txt`; with `--ci`, a check whose tool is
  missing fails instead of being skipped.
- Run `tools/check_settings.py --strict` with my administrator token; it must
  end with `PASS`, so the live repository settings still match
  `.github/repository-settings.json`
  ([docs/GOVERNANCE.md](docs/GOVERNANCE.md)):

  ```text
  GITHUB_TOKEN="$(gh auth token)" python3 tools/check_settings.py --repository danielep71/VBA-EXCEL_UI --strict
  ```

- Scan for secrets or generated files.

Capture commands, tool versions, timestamps, and complete results. Rerun affected gates after any change.

## 6. Certify in Excel

- Run **Debug → Compile VBAProject** on the exact candidate.
- Run `Test_EXCEL_UI_RunReleaseCertification`.
- Preferably run both with `tools\Certify-EXCEL_UI.cmd` from a clean checkout
  of the candidate, and validate the evidence folder it writes with
  `python3 tools/check_excel_evidence.py <folder> --commit <sha>`
  ([docs/EXCEL_CERTIFICATION.md](docs/EXCEL_CERTIFICATION.md)).
- `tools\Check-EXCEL_UI.cmd` runs the same certification, then the regression
  runners and the demo checks, and writes a `summary.txt` to quote in the
  evidence record ([docs/EXCEL_CHECKS.md](docs/EXCEL_CHECKS.md)). It does not
  replace the checks below.
- Exercise hide/show, snapshot/restore, multi-window identity, and title-bar behavior.
- Confirm cleanup restores host UI state after success and error paths.

Certification rules:

- Use a clean workbook or documented clean fixture.
- Import only candidate files.
- Record Excel version, Windows version, and Office bitness.
- Certify on 64-bit Office, the only bitness the
  [support baseline](INSTALLATION.md) claims; 32-bit Office is not certified.
- Treat warnings, repairs, or unexplained numerical deltas as failures.
- Treat any case-inventory finding (`missing`, `duplicate`, `unexpected`, `noStart` or `noResult`)
  as a failed certification, whatever the unit counters say.
- Keep the bundle folder the certification wrote: section 9 binds it to the
  tag.
- If code changes after certification, restart static and Excel validation.
  Only a `.md` file or a path under `docs/` may change between the certified
  commit and the tagged one, and `release.py evidence` records each such path;
  any other change, including a tool or a test, needs a new certification run.

## 7. Build release artifacts

Planned outputs:

- Demo or certification `.xlsm` workbook, when published
- Source archives `VBA-EXCEL_UI-X.Y.Z.zip` and `VBA-EXCEL_UI-X.Y.Z.tar.gz`
  with `SHA256SUMS`, built from the tag by the Release workflow

The source archives need no manual step: the workflow builds them from the
pushed tag with `git archive`, so the `export-ignore` rules in `.gitattributes`
apply.

Before tagging, compare what the archive will hold with the previous release,
and explain every added or removed path and any large change in size; an
unexpected file blocks the tag:

```bash
python3 tools/release.py bundle-diff v<previous>
```

The demo workbook is built on Windows with Excel by one command, from a clean
checkout of the tag:

```powershell
git checkout vX.Y.Z
.\tools\Build-EXCEL_UI-Demo.cmd
```

It needs no key press and no click. It names the workbook
`EXCEL_UI_DEMO_vX.Y.Z.xlsm`, builds it with `Sync-EXCEL_UI-VBA.ps1 -Mode Demo
-NewWorkbook`, compiles it, runs `Demo_CreateDemoSheet` and saves it. Then it
checks the saved file:

- the exported VBA matches the source of the tag, and every document module
  holds nothing but `Option Explicit` (`compare_vba_export.py --mode demo`);
- every `OnAction` saved in the workbook names a public parameterless `Sub` of
  the demo configuration, and no module holds an `Auto_Open` procedure
  (`--macros`);
- a cold open with macros enabled runs no macro, shows the demo sheet with the
  check boxes and the LAST RESULT text it was saved with, and leaves the file
  byte for byte unchanged.

The workbook, `<workbook>.sha256`, `build.json` and `build.log` are written to
a new folder next to the checkout, and the script prints the `--asset`
argument for section 11. Record the file name and SHA-256 in the evidence
record. Publish only a workbook whose build ended with `RESULT: PASS`; on a
commit without a `vX.Y.Z` tag the workbook is named after the commit and is
not a release asset. Never edit or save the workbook after the build: open it
to look, and close it without saving.

Any other workbook is built by hand. For each such artifact:

1. Start from a clean build location.
2. Use only candidate-controlled inputs.
3. Preserve required form and resource companions.
4. Compile before saving.
5. Exclude developer-only tests unless the artifact promises them.
6. Reopen and run the packaged smoke or regression test.
7. Record filename, size, and SHA-256.
8. Never edit the artifact after hashing.

```powershell
Get-FileHash -Algorithm SHA256 .\dist\<artifact>
```

```bash
sha256sum dist/<artifact>
```

Publish only artifacts promised by the installation guide. A workbook is not
part of the bundle, so it is not in `SHA256SUMS`: record its file name and
SHA-256 in the evidence record, attach it to the published release, and then
verify the release with it declared, as section 11 describes.

Disposable mutants and their local output belong only in `/.mutation-scratch/`.
They are not release evidence and must never enter source archives or binary
assets. Package from tracked candidate inputs, not a recursive working-tree
copy. The directory is ignored and marked `export-ignore` as defense in depth;
never force-add it. Reviewed control results may be retained separately with
their exact source identity, but disposable source variants are not deliverables.

## 8. Review and merge

Where policy requires a pull request, make these items easy to verify:

- intended version, previous tag, and candidate SHA;
- changelog and version synchronization;
- the documentation-diff checklist from section 4;
- static and Excel results;
- artifact manifest and hashes;
- compatibility, migration, and security notes;
- remaining limitations.

Record in the description of the release pull request the final head SHA, the
reviewed SHA, the certified SHA and tree, the final Wiki SHA and, after the
merge, the tag candidate.

### Release readiness

The release pull request is the last pull request into `main` before the tag,
usually the one that records the certification. Merge it only
when `tools/release_readiness.py` ends with `RESULT: READY` on its final head.
Run it from a clone that has fetched that head, with a token in `GITHUB_TOKEN`
(the review threads are read with the GraphQL API, which refuses anonymous
requests), and save what it read:

```bash
git fetch --tags origin
python3 tools/release_readiness.py <pr-number> --repository danielep71/VBA-EXCEL_UI \
  --certified <certified-sha> --wiki <wiki-clone> --wiki-revision <wiki-sha> \
  --save-snapshot VBA-EXCEL_UI-X.Y.Z-readiness.json
```

It prints the head, the reviewed, certified and Wiki commits, and ends with
`RESULT: NOT READY` and a finding for each of these:

- the latest Codex review state on the pull request has not completed, names a
  commit other than the head, or reports unresolved findings;
- a review thread is unresolved, outdated or not;
- **Repository and module checks** has not concluded success on the head;
- a path other than documentation changed between the certified commit and
  the head, or the certified commit is not an ancestor of the head;
- the Wiki clone is missing, has uncommitted changes, is not at the recorded
  final Wiki commit, or fails a badge rule of `tools/wiki_badges.py` against
  `VERSION` at the head;
- the rules GitHub applies to `main` no longer dismiss stale approvals, require
  resolved threads, or require **Repository and module checks** as a strict
  check;
- no open milestone is titled `vX.Y.Z` (the version at the head), more than one
  is, or that milestone still holds an open issue or pull request;
- an issue labelled `P1` is open anywhere in the repository;
- a security alert is open: code scanning of security severity `high` or
  `critical` (or, for a rule without one, of severity `error`), Dependabot of
  severity `high` or `critical`, or any secret scanning alert. A dismissed
  alert is a recorded decision and does not block. An alert list the token
  cannot read blocks as well, so run the command with my administrator token
  (`gh auth token`); secret scanning alerts are visible only to administrators;
- any other check run on the head is still running or did not conclude
  `success`, `neutral` or `skipped`;
- the latest completed run on `main` of CodeQL, External links, Detect
  issue-label drift, OpenSSF Scorecard or Wiki badges did not conclude
  `success`. These workflows also, or only, run on a schedule, so they can fail
  without a pull request; re-run one by hand once its cause is fixed;
- a commit between the previous `vX.Y.Z` tag and the head, merges excluded, is
  not authored with my GitHub noreply address or a GitHub bot's, or carries a
  `Co-Authored-By` trailer whose address is an assistant's (an `anthropic.com`
  or `openai.com` address, GitHub Copilot's, or any GitHub bot's). The report prints the
  previous tag it used; fetch the tags first (`git fetch --tags`). A shallow
  clone is refused, because it hides commits; run
  `git fetch --unshallow --tags origin`.

An issue that the pull request closes (`Closes #N` in its description) does not
block. An issue that only the published release can close, such as one whose
acceptance needs the Release run, is named with `--allow-open <issue>`, once
per issue; the report lists it under *allowed open*.

A review applies to the commit it read. A new commit of any kind makes the
review stale, and a commit that changes anything other than documentation also
makes the certification stale, so run the command again after every push.
Waiting until no new review comment arrives is not a completed review: the
review may still be running, may have failed, or may have read an earlier
head. Only a review state that has completed on the exact head counts.

The saved file records the rules in force on `main` before the merge, together
with the head, the review state, the threads and the check runs it judged. It
is attached to the GitHub Release with the evidence files (section 11). The
rules require no approving review, because I am the only maintainer and no
reviewer other than the pusher is eligible; the completed Codex review of the
exact head stands in for that approval.

Require configured checks and record the resulting `main` SHA. The `main`
ruleset requires the pull request to be up to date, so the merge adds no change
to the reviewed head. If the merge
changes the source commit identity, every pre-merge binary artifact and its hash
are stale—even when the resulting source tree appears unchanged. Before tagging:

1. check out the resulting `main` SHA;
2. rerun static and Excel certification on that exact commit;
3. rebuild every published binary artifact from that commit;
4. reopen and test each rebuilt artifact as packaged;
5. recalculate its size and SHA-256; and
6. replace the pre-merge artifact evidence with the resulting `main` evidence.

Do not tag or upload an artifact built from the pull-request head while claiming
the merge commit as its source identity.

## 9. Create the annotated tag

Tag the merge commit of the release pull request on `main`. It contains the
reviewed head and carries exactly its tree, because the ruleset requires the
pull request to be up to date with `main` before the merge. Check both relations before tagging:

```bash
git fetch origin main
python3 tools/release_readiness.py <pr-number> --repository danielep71/VBA-EXCEL_UI \
  --certified <certified-sha> --wiki <wiki-clone> --wiki-revision <wiki-sha> \
  --tag-candidate origin/main
```

It accepts the merged pull request and adds a finding when the pull request is
not merged into `main`, when the tag candidate is not the pull request's merge
commit, and when it does not contain the reviewed head or has a different tree. Record the merge
commit and the reviewed head in the evidence record.

The tagged commit must be the certified commit, or a later one whose only
changes since it are documentation (section 6). A pushed `v*` tag cannot be deleted
or moved, and pushing it starts publication, so create the tag in your clone
and verify it there first:

```bash
git switch main
git pull --ff-only
git rev-parse HEAD
git tag -a vX.Y.Z -m "VBA Excel UI X.Y.Z"
git show --no-patch --decorate vX.Y.Z
git fetch origin main
python3 tools/release.py verify vX.Y.Z --repository danielep71/VBA-EXCEL_UI
```

`verify` reads the tag from your clone, so it runs before the tag is pushed. It
checks that the tag is annotated and equals `VERSION` at the tagged commit, that
`CHANGELOG.md` there has a dated section for the version, and that the commit is
reachable from `origin/main`, which is why `git fetch origin main` comes first.
It then asks GitHub for the **Repository and module checks** run on the tagged
commit's SHA. That commit is already on `main`, and every push to `main` runs
the check, so wait until that run has concluded. The gate's **branch
coverage** check keeps `main` in that push trigger.

Then bind the certification bundle of section 6 to the tag. The command reads
the tag from your clone and writes into a new folder:

```bash
python3 tools/release.py evidence vX.Y.Z --bundle <bundle-folder> \
  --repository danielep71/VBA-EXCEL_UI --out evidence
```

It ends with `RESULT: PASS` and writes five files into `evidence/`:

- `VBA-EXCEL_UI-X.Y.Z-evidence.json`, the manifest: the tag, the tagged and
  certified commits and their trees, the documentation paths that changed in
  between, the SHA-256 of every module, the run, the verdict and its case
  inventory, cleanup and achieved state, the host and the session times, and
  the **Repository and module checks** run on the tagged commit;
- `VBA-EXCEL_UI-X.Y.Z-evidence.txt`, the same record as text;
- `VBA-EXCEL_UI-X.Y.Z-certification.json` and `VBA-EXCEL_UI-X.Y.Z-certification.txt`,
  copies of the bundle's runtime evidence;
- `VBA-EXCEL_UI-X.Y.Z-evidence-SHA256SUMS.txt`, the SHA-256 of the other four.

When it ends with `RESULT: FAIL`, the findings say why. A finding about a path
changed after the certified commit, or about a module digest, means the tag
needs a new certification run.

Push the tag only when `verify` and `evidence` both end with `RESULT: PASS`:

```bash
git push origin vX.Y.Z
```

When it ends with `RESULT: FAIL`, do not push. If the check run on `main` was
only still in progress, run `verify` again once it has concluded. Otherwise
delete the local tag with `git tag -d vX.Y.Z` and fix the candidate; the new
`main` commit needs sections 5–8 again before you tag it.

The Release workflow runs the same verification again before it publishes
anything. Never delete and recreate a public tag to hide a mistake.

<a id="evidence-record"></a>
## 🧾 Evidence record

The evidence files of section 9 are attached to the GitHub Release
(section 11), so the commit, the tree, the module hashes, the certification
run, the host and the static check run are recorded by the tool, not copied by
hand. Retain in addition at least:

- candidate commit SHA
- static and formatting results
- Excel version and bitness
- release-certification result
- artifact SHA-256 hashes
- version and tag
- previous release tag
- release-preparation pull request
- the reviewed head, the merge commit and the tag, and the
  `release_readiness.py` result on each of the two runs of sections 8 and 9
- artifact filenames and sizes
- validation timestamps
- known deviations and approving reviewer

A release note summarizes evidence; it does not replace it.

## 10. Publish the GitHub Release

The Release workflow creates the release from the annotated tag. Its body is
the version's `CHANGELOG.md` section at the tagged commit, and its assets are
the source archives and `SHA256SUMS` from the bundle job; the publish job checks
the bundle against `SHA256SUMS` before it uploads anything. Write the release
text into that changelog section before tagging, including:

1. User-facing summary and highlights.
2. Upgrade or migration notes.
3. Supported platform statement.
4. Known limitations.
5. Installation link.
6. Full changelog comparison link.
7. Security-reporting link.

Do not edit the release body by hand: `verify-published` compares it with the
changelog section. Do not rebuild between tagging and upload.

## 11. Verify after publication

The publish job runs `verify-published` on the draft and again on the
published release, which covers the release state, the body and the asset
hashes, and `gh attestation verify` on every file of the bundle. The other
checks below stay manual.

Anyone can check the provenance of a downloaded source archive or
`SHA256SUMS` with the GitHub CLI:

```bash
gh attestation verify VBA-EXCEL_UI-X.Y.Z.zip --repo danielep71/VBA-EXCEL_UI
```

The attestation covers the bundle the workflow built. A workbook, the evidence
files and the readiness file are attached by hand afterwards, so they carry no
attestation: `verify-published --asset` checks them against the hashes in the
evidence record instead.

After attaching a workbook, run `verify-published` again with the workbook
declared by the name and SHA-256 in the evidence record. Download the bundle
artifact of the Release run first, because it holds the `SHA256SUMS` that the
workflow built; the run keeps it for 30 days:

```bash
gh run download <run-id> --repo danielep71/VBA-EXCEL_UI \
  --name release-bundle-<run-id> --dir dist
python3 tools/release.py verify-published vX.Y.Z \
  --repository danielep71/VBA-EXCEL_UI --dir dist \
  --asset <workbook>.xlsm=<sha256>
```

Repeat `--asset` for each additional asset. The check fails when an asset is
missing, when a hash differs, or when the release holds an asset that is neither
in `SHA256SUMS` nor declared.

Attach the evidence files of section 9 and the readiness file of section 8
the same way, and declare each one from the file itself or from the checksum
file the evidence command wrote, so no hash is copied by hand:

```bash
readiness=VBA-EXCEL_UI-X.Y.Z-readiness.json
gh release upload vX.Y.Z evidence/* "$readiness" --repo danielep71/VBA-EXCEL_UI
sums=evidence/VBA-EXCEL_UI-X.Y.Z-evidence-SHA256SUMS.txt
assets=(--asset "$(basename "$sums")=$(sha256sum "$sums" | cut -d ' ' -f 1)")
assets+=(--asset "$readiness=$(sha256sum "$readiness" | cut -d ' ' -f 1)")
while read -r hash name; do assets+=(--asset "$name=$hash"); done < "$sums"
python3 tools/release.py verify-published vX.Y.Z \
  --repository danielep71/VBA-EXCEL_UI --dir dist "${assets[@]}"
```

Add `--asset <workbook>.xlsm=<sha256>` to the same command when the release
also carries a workbook: `verify-published` accepts only the assets it is told
about.

| Check | Result |
| --- | :---: |
| Tag resolves to the certified SHA, or to a later one with documentation-only changes recorded in the evidence manifest | ☐ |
| `VERSION` and changelog match the tag (`verify`) | ☐ |
| Assets download and hashes match (`verify-published`) | ☐ |
| Each bundle file passes `gh attestation verify <file> --repo danielep71/VBA-EXCEL_UI` | ☐ |
| Evidence files and the readiness file attached and declared with `--asset` | ☐ |
| Installation links and examples work | ☐ |
| Packaged artifact opens and passes its smoke test | ☐ |
| Source archive contains expected release files (`bundle-diff` read before tagging) | ☐ |
| Default branch is ready for the next Unreleased cycle | ☐ |

Do not announce broad availability until these checks pass.

## 🧯 Recovery

### Before tag publication

Fix the branch or pull request, update evidence, and rerun affected gates. Rebuilding invalidates the prior hash and packaged-test result.

### After tag, before GitHub Release

If the verify job fails, nothing was published. The tag is protected and must
not be moved, so fix the cause in a new patch candidate. If the attest job or
the publish job failed before **Publish the release** finished, the release is
at most a draft that nobody else sees: read the failed step, delete the draft
release, and re-run the failed jobs from the workflow run. Two drafts for one
tag fail `verify-published --draft`.

If the release was created and only **Verify the published release** failed,
the release is already published, not a draft. Do not re-run the job: it
cannot create the release a second time. Download the bundle artifact and run
`verify-published` locally, as section 11 describes, and handle any finding
as **After public release** describes.

Pause publication and document the correction. Prefer a new patch candidate whenever the tag may have propagated.

### After public release

Do not silently replace assets or move the tag.

- Mark a dangerous release clearly and remove assets only for user safety.
- Publish a corrected patch with a new tag.
- Record the problem and remedy in the changelog.
- Use [SECURITY.md](SECURITY.md) for vulnerabilities.
- Preserve evidence explaining what users received.

## ☑️ Final release checklist

| # | Gate | Done |
| ---: | --- | :---: |
| 1 | Scope frozen and diff reviewed | ☐ |
| 2 | Version surfaces synchronized | ☐ |
| 3 | Changelog finalized | ☐ |
| 4 | Installation verified cleanly; documentation-diff checklist complete | ☐ |
| 5 | Static checks and `check_settings.py --strict` pass | ☐ |
| 6 | Excel certification passes | ☐ |
| 7 | Artifacts built and packaged-tested | ☐ |
| 8 | Hashes and evidence recorded; `release.py evidence` passes on the tag | ☐ |
| 9 | `release_readiness.py` READY on the final head; release pull request merged | ☐ |
| 10 | Annotated tag targets the reviewed merge commit, which is the certified `main` SHA or one whose later changes are documentation only | ☐ |
| 11 | GitHub Release published by the Release workflow | ☐ |
| 12 | Post-publication checks pass | ☐ |

## 📚 Related documents

- [README.md](README.md) — project overview
- [INSTALLATION.md](INSTALLATION.md) — deployment and removal
- [CONTRIBUTING.md](CONTRIBUTING.md) — change and review workflow
- [docs/GOVERNANCE.md](docs/GOVERNANCE.md) — base branch, rulesets and repository settings
- [CHANGELOG.md](CHANGELOG.md) — release history
- [SECURITY.md](SECURITY.md) — supported versions and private reporting
- [VERSION](VERSION) — authoritative version
- [LICENSE](LICENSE) — MIT license

---

**Release principle:** certify one exact source revision, build from it once, and publish only evidence-backed artifacts derived from it.
