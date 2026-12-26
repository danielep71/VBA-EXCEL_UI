# 🚀 VBA Excel UI Release Guide

[![Release model: exact source](https://img.shields.io/badge/release-exact%20source-0969da)](#release-invariants)
[![Versioning: SemVer](https://img.shields.io/badge/versioning-SemVer-3f4551)](#versioning)
[![Evidence: required](https://img.shields.io/badge/evidence-required-success)](#evidence-record)
[![Security policy](https://img.shields.io/badge/security-policy-success)](SECURITY.md)
[![License: MIT](https://img.shields.io/badge/license-MIT-yellow.svg)](LICENSE)

This guide describes how I turn a reviewed commit into a traceable VBA Excel UI release: I certify one exact source revision, build from it once, and publish only evidence-backed artifacts derived from it.

> [!IMPORTANT]
> Certification must run in interactive Windows desktop Excel. Static checks alone cannot validate multi-window identity, title-bar integration, or restoration behavior.

## 🗂️ Authority map

| Concern | Authoritative record |
| --- | --- |
| Current project version | [VERSION](VERSION), Semantic Versioning |
| Released source identity | Annotated lower-case `vX.Y.Z` tag equal to `v` + `VERSION`, and its full commit SHA |
| User-visible changes and release notes | [CHANGELOG.md](CHANGELOG.md); the version's section at the tagged commit is the release body |
| Supported installation | [INSTALLATION.md](INSTALLATION.md) |
| Published binaries | GitHub Release assets |
| Integrity | `SHA256SUMS`, published with the release assets |
| Provenance | A build provenance attestation for each file of the bundle, signed by the Release workflow |
| Validation | The [evidence record](#evidence-record) retained for the candidate |
| Vulnerability disclosure | [SECURITY.md](SECURITY.md) |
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
8. The release pull request merges only after a completed review of its exact final head, with every review thread resolved (section 8), and `release.py ready` confirms it on the tag (section 9).
9. The annotated tag points to the reviewed merge commit, which is the certified commit or carries only documentation changes after it.
10. The GitHub Release uses that tag and the reviewed notes and assets.
11. Post-publication checks confirm that a new user can retrieve and validate it.

If an invariant is false, stop and repair the candidate. Never compensate by editing an already-tested artifact manually.

<a id="automation"></a>
## 🤖 Automated and manual steps

Pushing a `vX.Y.Z` tag starts the **Release** workflow (`.github/workflows/release.yml`). It makes every decision with `tools/release.py`, which you can also run locally:

| Step | `tools/release.py` | What it does |
| --- | --- | --- |
| Verify | `verify vX.Y.Z --repository danielep71/VBA-EXCEL_UI` | Checks that the tag is annotated and equals `v` + `VERSION` at the tagged commit, that `CHANGELOG.md` there has a dated section for the version, that the commit is reachable from `origin/main`, and that the required check **Repository and module checks** concluded success on that exact commit. Without `--repository` it skips the required check and reports `INCOMPLETE` |
| Ready | `ready vX.Y.Z --repository danielep71/VBA-EXCEL_UI [--allow-open N]` (local only) | Runs before the tag is pushed; [section 9](#release-proof) lists what it checks |
| Notes | `notes vX.Y.Z` | Prints that changelog section, which becomes the release body |
| Classify | `is-prerelease vX.Y.Z` | Prints `true` when the version has a pre-release suffix, such as `1.2.0-rc.1`, and `false` otherwise |
| Bundle | `bundle vX.Y.Z --out DIR` | Writes `git archive` output of the tag as `VBA-EXCEL_UI-X.Y.Z.zip` and `VBA-EXCEL_UI-X.Y.Z.tar.gz`, plus `SHA256SUMS`, and refuses an archive that still holds `AGENTS.md` or a path under `.github/` or `images/`, three of the paths `.gitattributes` marks `export-ignore` |
| Bundle diff | `bundle-diff vPREVIOUS [--to REVISION]` (local) | Lists the archive paths added and removed since the previous release tag and the change in `.zip` size, for `HEAD` unless `--to` names another revision; it only reports |
| Attest | (workflow only) | Signs a build provenance attestation for every file of the bundle with `actions/attest-build-provenance`, binding it to the workflow run and the tagged commit |
| Publish | (workflow only) | Creates a draft GitHub Release from the tag with `gh release create --draft`, using the notes and the bundle, marked as a pre-release when `is-prerelease` prints `true`; checks the draft with `verify-published --draft --bundle-only` and every asset with `gh attestation verify`. It leaves the release a draft: section 11 attaches the hand-built assets, checks the whole draft and publishes it |
| Evidence | `evidence vX.Y.Z --bundle DIR --repository danielep71/VBA-EXCEL_UI --out DIR` (local only) | Binds the Excel certification bundle to the tag ([section 9](#release-proof)) |
| Verify after publication | `verify-published vX.Y.Z --repository danielep71/VBA-EXCEL_UI --dir DIR [--evidence DIR] [--asset-file PATH] [--draft [--bundle-only]]` | Checks that the release exists and is not a draft (with `--draft`: that exactly one draft names the tag), that its pre-release flag matches the version, that its body equals the notes, and that its assets are exactly the files in `SHA256SUMS`, that file, and each declared asset, all with matching SHA-256 values. `--evidence` declares the evidence checksum file and every file it lists; `--asset-file` declares a local file, such as the workbook or the add-in, by its own SHA-256. From v1.4.0 the check also fails when the demo workbook `EXCEL_UI_DEMO_vX.Y.Z.xlsm` or the add-in `EXCEL_UI_vX.Y.Z.xlam` is not declared; `--bundle-only`, which the workflow passes with `--draft` before they are attached, skips that requirement |

The verify and bundle jobs only read the repository. The attest job runs after both, only on a tag push, and holds `id-token: write` and `attestations: write`. The publish job runs after verify and attest and is the one job with `contents: write`; it creates the draft and never publishes it. To check an existing tag without publishing anything, run the workflow by hand (**Actions → Release → Run workflow**) with the tag as input: it runs verify and notes only.

These steps stay manual, and each must be complete before the tag is pushed, except the post-publication ones:

- scope, version surfaces, the changelog and the installation guide (sections 1–4);
- Excel certification on the exact candidate (section 6), the evidence manifest of the tag (section 9) and the [evidence record](#evidence-record);
- the demo workbook and the add-in (section 7), which the workflow neither builds nor uploads;
- the merge of the release pull request (section 8), and creating the annotated tag and checking it with `release.py ready` (section 9);
- uploading the evidence files, the workbook and the add-in to the draft, the `verify-published --draft` run that declares them, publishing the draft, and the other post-publication checks (section 11).

<a id="versioning"></a>
## 🧮 Versioning

Use `MAJOR.MINOR.PATCH` without a leading `v` inside `VERSION`.

- **MAJOR**: incompatible public API, behavior, file-format, or migration change.
- **MINOR**: backward-compatible capability.
- **PATCH**: backward-compatible correction or package/documentation fix included in the release.
- Use pre-release identifiers only when their support meaning is documented.

The Git tag adds the lower-case prefix: version `1.2.3` becomes annotated tag `v1.2.3`. Do not use upper-case `V`, moving tags, or a tag that differs from `VERSION`.

`python3 tools/check_repo.py` enforces the changelog structure:

- `## [Unreleased]` is the first version section;
- every release heading reads `## [X.Y.Z] - YYYY-MM-DD` with a real calendar date, newest release first;
- every release has a link reference to this repository, either `compare/v<previous>...v<this>` or `releases/tag/v<this>`;
- `VERSION` equals the newest release heading, so I bump `VERSION` and date the changelog section in the same change;
- no version section, `[Unreleased]` included, exceeds 100,000 characters, because the section becomes the release body and GitHub refuses a body longer than 125,000 characters. Condense a long section in a pull request, never after the tag.

## 🧊 1. Freeze and identify the candidate

1. Update refs. The candidate is a commit of `main`; releases have no branch of their own ([docs/GOVERNANCE.md](docs/GOVERNANCE.md#base-branch)).
2. From the freeze until the tag, merge into `main` only the pull requests the release needs. Any other change waits for the tag.
3. Record the base and candidate full commit SHAs.
4. Review the complete diff from the previous release tag: every planned item is merged or deferred, generated and binary changes are intentional, no unreviewed Windows API or host-state side effect is introduced, migration consequences are understood, and security-sensitive work has completed private handling.

```bash
git fetch --tags --prune
git rev-parse HEAD
git status --short
git diff --stat <previous-tag>...HEAD
```

A dirty tree, unknown generated file, or unreviewed binary delta is blocking.

## 🔄 2. Synchronize version surfaces

Update in one reviewable change: `VERSION`, `CHANGELOG.md`, the four production VBA module headers, the test, demo and add-in version stamps, and README compatibility and installation examples. Search for the prior version and retain only intentional historical references. Never rewrite historical changelog sections or immutable evidence.

## 📝 3. Finalize the changelog

Move relevant entries from **Unreleased** into a dated `[MAJOR.MINOR.PATCH] - YYYY-MM-DD` section, and keep an empty Unreleased section.

- Describe user-visible behavior, not commit mechanics, under Added, Changed, Deprecated, Removed, Fixed, and Security where applicable.
- Link issues or pull requests when they improve traceability, and add the comparison link for the new version.
- Do not claim an artifact, platform, or guarantee that was not certified.
- Do not call a P1 or P2 issue fixed until its acceptance criteria, its regressions, the review of the exact head and the Excel certification are all complete; until then, say what is implemented and what remains.
- If the `[supported]` facade of `tools/public_api_manifest.txt` differs from its `[baseline]`, the section has a `| Supported API contract | … |` row that names patch, minor or major; the gate fails without it.
- The section is the release body (section 10), so include the user-facing summary, upgrade or migration notes, the supported platform statement, known limitations, and the installation, comparison and security-reporting links.

## 📖 4. Verify documentation and installation

- Follow [INSTALLATION.md](INSTALLATION.md) from a clean environment: source paths, import order, module names, prerequisites, and upgrades.
- Confirm README examples use the supported API and current version.
- Check [CONTRIBUTING.md](CONTRIBUTING.md), [SECURITY.md](SECURITY.md), and license links.
- Remove stale commands and promises beyond the tested support matrix.

Then fill in the documentation-diff checklist for the release pull request (section 8): one row for each behavior change in the release's changelog section. In each cell, write the file, page or module that now states it, or `NOT APPLICABLE` with the reason; an empty cell blocks the release.

```text
| Change (changelog entry, issue) | README.md | INSTALLATION.md | docs/ | Module header | CHANGELOG.md |
|---|---|---|---|---|---|
```

Then review the [Wiki](https://github.com/danielep71/VBA-EXCEL_UI/wiki) against the candidate. It is a user guide built on these documents, so every behavior change of the checklist above can make a page wrong. Check each page whose subject the release touches, update every *Applies to* line to `vX.Y.Z`, and the version in `_Sidebar` and `_Footer`. The Wiki is a separate Git repository: prepare its changes now and push them once the release is published (section 11), so that the Wiki never describes a release nobody can download.

## 🔍 5. Run static gates

- Run `python3 tools/verify.py --ci` on the candidate. It runs every static check of the required **Repository and module checks** job except actionlint, which runs only in CI, and needs Node.js, plus Ruff and mypy from `tools/requirements-quality-ci.txt`; with `--ci`, a check whose tool is missing fails instead of being skipped.
- Run `tools/check_settings.py --strict` with my administrator token; it must end with `PASS`, so the live repository settings still match `.github/repository-settings.json` ([docs/GOVERNANCE.md](docs/GOVERNANCE.md)):

  ```text
  GITHUB_TOKEN="$(gh auth token)" python3 tools/check_settings.py --repository danielep71/VBA-EXCEL_UI --strict
  ```

- Scan for secrets or generated files.

Capture commands, tool versions, timestamps, and complete results. Rerun affected gates after any change.

<a id="6-certify-in-excel"></a>

## 🧪 6. Certify in Excel

- Run **Debug → Compile VBAProject** and `Test_EXCEL_UI_RunReleaseCertification` on the exact candidate, preferably with `tools\Certify-EXCEL_UI.cmd` from a clean checkout, and validate the evidence folder it writes with `python3 tools/check_excel_evidence.py <folder> --commit <sha>` ([docs/EXCEL.md](docs/EXCEL.md#certification)).
- `tools\Check-EXCEL_UI.cmd` runs the same certification, then the regression runners and the demo checks, and writes a `summary.txt` to quote in the evidence record ([docs/EXCEL.md](docs/EXCEL.md#checks)). It does not replace the checks below.
- Exercise hide/show, snapshot/restore, multi-window identity, and title-bar behavior, and confirm cleanup restores host UI state after success and error paths.

Certification rules:

- Use a clean workbook or documented clean fixture, and import only candidate files.
- Record Excel version, Windows version, and Office bitness, and do not generalize beyond them. I certify on 64-bit Office only, the bitness the [support baseline](INSTALLATION.md) claims; 32-bit Office is not certified ([#51](https://github.com/danielep71/VBA-EXCEL_UI/issues/51)).
- Treat warnings, repairs, or unexplained numerical deltas as failures.
- Treat any case-inventory finding (`missing`, `duplicate`, `unexpected`, `noStart` or `noResult`) as a failed certification, whatever the unit counters say.
- Keep the bundle folder the certification wrote: section 9 binds it to the tag.
- Only a `.md` file or a path under `docs/` may change between the certified commit and the tagged one, and `release.py evidence` records each such path; any other change, including a tool or a test, needs new static and Excel validation.

## 📦 7. Build release artifacts

The Release workflow builds the source archives `VBA-EXCEL_UI-X.Y.Z.zip` and `VBA-EXCEL_UI-X.Y.Z.tar.gz` with `SHA256SUMS` from the pushed tag with `git archive`, so the `export-ignore` rules in `.gitattributes` apply. Before tagging, compare what the archive will hold with the previous release, and explain every added or removed path and any large change in size; an unexpected file blocks the tag:

```bash
python3 tools/release.py bundle-diff v<previous>
```

### Demo workbook

Build the demo workbook on Windows with Excel by one command, from a clean checkout of the tag:

```powershell
git checkout vX.Y.Z
.\tools\Build-EXCEL_UI-Demo.cmd
```

It needs no key press and no click. It names the workbook `EXCEL_UI_DEMO_vX.Y.Z.xlsm`, builds it with `Sync-EXCEL_UI-VBA.ps1 -Mode Demo -NewWorkbook`, compiles it, runs `Demo_CreateDemoSheet` and saves it. Then it checks the saved file:

- the exported VBA matches the source of the tag, and every document module holds nothing but `Option Explicit` (`compare_vba_export.py --mode demo`);
- every `OnAction` saved in the workbook names a public parameterless `Sub` of the demo configuration, and no module holds an `Auto_Open`, `Auto_Close`, `Auto_Activate` or `Auto_Deactivate` procedure (`--macros`);
- a cold open with macros enabled runs no macro, shows the demo sheet with the check boxes and the LAST RESULT text it was saved with, and leaves the file byte for byte unchanged.

The workbook, `<workbook>.sha256`, `build.json` and `build.log` are written to a new folder next to the checkout, and the script prints the workbook's SHA-256, which `verify-published --asset-file` recomputes in section 11. Publish only a workbook whose build ended with `RESULT: PASS`; on a commit without a `vX.Y.Z` tag the workbook is named after the commit and is not a release asset. Never edit or save the workbook after the build: open it to look, and close it without saving.

### Excel add-in

Build the add-in the same way, from the same clean checkout of the tag:

```powershell
.\tools\Build-EXCEL_UI-AddIn.cmd
```

It needs no key press and no click. It names the add-in `EXCEL_UI_vX.Y.Z.xlam`, builds it with `Sync-EXCEL_UI-VBA.ps1 -Mode AddIn -NewWorkbook`, compiles it and saves it as an add-in. Then it checks the saved file:

- every callback of `addin/customUI14.xml` is a public `Sub` of `addin/M_EXCEL_UI_ADDIN.bas` with the signature Excel passes, and no module holds a procedure that Excel runs when the add-in opens; only then is the Ribbon written into the add-in (`addin_ribbon.py add`);
- the exported VBA matches the source of the tag, and every document module holds nothing but `Option Explicit` (`compare_vba_export.py --mode addin`);
- the add-in loads with a blank workbook, reads that workbook and runs its REFRESH action, and the load leaves the file byte for byte unchanged.

The add-in, `<add-in>.sha256`, `build.json` and `build.log` are written to a new folder next to the checkout, and the script prints the SHA-256. Publish only an add-in whose build ended with `RESULT: PASS`, and never open it in Excel's VBA editor and save it after the build.

### Attached assets

Publish only the artifacts the installation guide promises: the demo workbook and the add-in above. Neither is part of the bundle, so neither is in `SHA256SUMS`: record each file name and SHA-256 in the evidence record, attach both to the draft release, and declare them to `verify-published` (section 11).

Disposable mutants and their output belong only in `/.mutation-scratch/`, which is ignored and marked `export-ignore`; never force-add it. Package from tracked candidate inputs, never from a recursive working-tree copy.

## 🔀 8. Review and merge

Make these items easy to verify in the release pull request:

- intended version, previous tag, and the certified SHA and tree;
- changelog and version synchronization;
- the documentation-diff checklist from section 4;
- static and Excel results;
- artifact manifest and hashes;
- compatibility, migration, and security notes, and remaining limitations.

The release pull request is the last pull request into `main` before the tag, usually the one that records the certification. Merge it only once the Codex review has completed on its exact final head with no unresolved finding, and every review thread is resolved. A review applies to the commit it read: a new commit of any kind makes it stale, and a commit that changes anything other than documentation also makes the certification stale. Waiting until no new review comment arrives is not a completed review. The rules require no approving review, because no reviewer other than me, the pusher, is eligible; the completed Codex review of the exact head stands in for that approval. I hold the pull request until every P1 and P2 finding is fixed or deferred.

The `main` ruleset requires the pull request to be up to date, so the merge commit carries exactly the reviewed head's tree. Do not tag or upload an artifact built from the pull-request head while claiming the merge commit as its source identity: build published binaries from the tag (section 7).

<a id="release-proof"></a>

## 🏷️ 9. Create the annotated tag

Tag the merge commit of the release pull request on `main`. A pushed `v*` tag cannot be deleted or moved, and pushing it starts publication, so create the tag in your clone and check it there first, with a token in `GITHUB_TOKEN`:

```bash
git switch main
git pull --ff-only
git fetch --tags origin
git tag -a vX.Y.Z -m "VBA Excel UI X.Y.Z"
GITHUB_TOKEN="$(gh auth token)" python3 tools/release.py ready vX.Y.Z \
  --repository danielep71/VBA-EXCEL_UI
```

`ready` reads the tag from your clone. It prints the tagged commit, the pull request and head it merged and the previous release tag, and ends with `RESULT: NOT READY` and a finding for each of these:

- a check of `verify` fails: the tag is lightweight or differs from `v` + `VERSION` at the tagged commit, `CHANGELOG.md` there has no dated section for the version, the commit is not reachable from `origin/main` (which is why `main` is fetched first), or **Repository and module checks** has not concluded success on it. Every push to `main` runs that check, so wait until the run has concluded;
- the tagged commit is not the merge commit of a pull request into `main`, or does not carry the tree of that pull request's head;
- the latest Codex review state on that pull request has not completed, names a commit other than its head, or reports unresolved findings;
- the rules GitHub applies to `main` no longer dismiss stale approvals, require resolved threads, or require **Repository and module checks** as a strict check;
- no open milestone is titled `vX.Y.Z`, more than one is, or that milestone still holds an open issue or pull request;
- an issue labelled `P1` is open anywhere in the repository;
- a security alert is open: code scanning of security severity `high` or `critical` (or, for a rule without one, of severity `error`), Dependabot of severity `high` or `critical`, or any secret scanning alert. A dismissed alert is a recorded decision and does not block. An alert list the token cannot read blocks as well, so run the command with my administrator token (`gh auth token`); secret scanning alerts are visible only to administrators;
- any other check run on the tagged commit is still running or did not conclude `success`, `neutral` or `skipped`;
- the latest completed run on `main` of CodeQL, External links, Detect issue-label drift or OpenSSF Scorecard did not conclude `success`. These workflows also, or only, run on a schedule, so they can fail without a pull request; re-run one by hand once its cause is fixed;
- a commit between the previous `vX.Y.Z` tag and the tagged commit, merges excluded, is not authored with my GitHub noreply address or a GitHub bot's, or carries a `Co-Authored-By` trailer whose address is an assistant's (an `anthropic.com` or `openai.com` address, GitHub Copilot's, or any GitHub bot's). A shallow clone is refused, because it hides commits; run `git fetch --unshallow --tags origin`.

Name an issue that only the published release can close, such as one whose acceptance needs the Release run, with `--allow-open <issue>`, once per issue; the report lists it under *allowed open*.

Then bind the certification bundle of section 6 to the tag. The command reads the tag from your clone and writes into a new folder:

```bash
python3 tools/release.py evidence vX.Y.Z --bundle <bundle-folder> \
  --repository danielep71/VBA-EXCEL_UI --out evidence
```

It refuses a lightweight or ambiguous tag, a bundle that fails any check of `tools/check_excel_evidence.py`, an unknown or missing evidence field, a module digest that differs at the tag, a tag whose required check has not passed, and any change after the certified commit other than to a `.md` file or `docs/`. It ends with `RESULT: PASS` and writes five files into `evidence/`:

- `VBA-EXCEL_UI-X.Y.Z-evidence.json`, the manifest: the tag, the tagged and certified commits and their trees, the documentation paths that changed in between, the SHA-256 of every module, the run, the verdict and its case inventory, cleanup and achieved state, the host and the session times, and the **Repository and module checks** run on the tagged commit;
- `VBA-EXCEL_UI-X.Y.Z-evidence.txt`, the same record as text;
- `VBA-EXCEL_UI-X.Y.Z-certification.json` and `VBA-EXCEL_UI-X.Y.Z-certification.txt`, copies of the bundle's runtime evidence;
- `VBA-EXCEL_UI-X.Y.Z-evidence-SHA256SUMS.txt`, the SHA-256 of the other four.

When it ends with `RESULT: FAIL`, the findings say why. A finding about a path changed after the certified commit, or about a module digest, means the tag needs a new certification run.

Push the tag only when `ready` ends with `RESULT: READY` and `evidence` with `RESULT: PASS`:

```bash
git push origin vX.Y.Z
```

Otherwise, do not push. If a check run was only still in progress, run `ready` again once it has concluded. For any other finding, delete the local tag with `git tag -d vX.Y.Z` and fix the candidate; the new `main` commit needs sections 5–8 again before you tag it. The Release workflow runs the same verification again before it publishes anything.

<a id="evidence-record"></a>
## 🧾 Evidence record

The evidence files of section 9 are attached to the GitHub Release (section 11), so the commit, the tree, the module hashes, the certification run, the host and the static check run are recorded by the tool, not copied by hand. Retain in addition at least:

- version, tag, previous release tag and the release pull request;
- the reviewed head, the merge commit and the `release.py ready` result of section 9;
- static and formatting results, and validation timestamps;
- Excel version and bitness, and the release-certification result;
- artifact filenames, sizes and SHA-256 hashes;
- known deviations.

A release note summarizes evidence; it does not replace it.

## 📣 10. Publish the GitHub Release

The Release workflow creates the release from the annotated tag, as a draft that nobody else sees. Its body is the version's `CHANGELOG.md` section at the tagged commit (section 3), and its assets are the source archives and `SHA256SUMS` from the bundle job; the publish job checks the bundle against `SHA256SUMS` before it uploads anything. Do not edit the release body by hand: `verify-published` compares it with the changelog section. Do not rebuild between tagging and upload. The workflow does not publish the release: section 11 publishes it once the workbook, the add-in and the evidence are attached and checked, so the release is never public without them.

<a id="11-verify-after-publication"></a>

## 🔎 11. Verify after publication

The publish job runs `verify-published --draft --bundle-only` on the draft and `gh attestation verify` on every file of the bundle, and leaves the release a draft. Anyone can check the provenance of a downloaded source archive or `SHA256SUMS` with the GitHub CLI:

```bash
gh attestation verify VBA-EXCEL_UI-X.Y.Z.zip --repo danielep71/VBA-EXCEL_UI
```

The workbook, the add-in and the evidence files are attached by hand to the draft, so they carry no attestation: `verify-published` checks them against their own files instead. Download the bundle artifact of the Release run first, because it holds the `SHA256SUMS` that the workflow built; the run keeps it for 30 days. Then attach the evidence files of section 9 and the workbook and the add-in of section 7, check the whole draft, publish it, and check the published release. A draft is visible only to an authenticated request, and `release.py` reads the token from `GITHUB_TOKEN` alone, so export it first:

```bash
export GITHUB_TOKEN="$(gh auth token)"
gh run download <run-id> --repo danielep71/VBA-EXCEL_UI \
  --name release-bundle-<run-id> --dir dist
gh release upload vX.Y.Z evidence/* <workbook> <add-in> --repo danielep71/VBA-EXCEL_UI
python3 tools/release.py verify-published vX.Y.Z \
  --repository danielep71/VBA-EXCEL_UI --dir dist --evidence evidence \
  --asset-file <workbook> --asset-file <add-in> --draft
gh release edit vX.Y.Z --repo danielep71/VBA-EXCEL_UI --draft=false
python3 tools/release.py verify-published vX.Y.Z \
  --repository danielep71/VBA-EXCEL_UI --dir dist --evidence evidence \
  --asset-file <workbook> --asset-file <add-in>
```

Publish only after the draft check ends with `RESULT: PASS`.

The workbook's SHA-256 must equal the one `Build-EXCEL_UI-Demo.cmd` printed, and the add-in's the one `Build-EXCEL_UI-AddIn.cmd` printed. Repeat `--asset-file` for each other attached file. The check fails when an asset is missing, when a hash differs, when the release holds an asset that is neither in `SHA256SUMS` nor declared, or, from v1.4.0, when the workbook or the add-in is not declared.

| Check | Result |
| --- | :---: |
| Tag resolves to the certified SHA, or to a later one with documentation-only changes recorded in the evidence manifest | ☐ |
| `VERSION` and changelog match the tag (`verify`) | ☐ |
| The draft passes `verify-published --draft` before it is published, and the published release passes `verify-published` | ☐ |
| Each bundle file passes `gh attestation verify <file> --repo danielep71/VBA-EXCEL_UI` | ☐ |
| Evidence files, the workbook and the add-in attached and declared with `--evidence` and `--asset-file` | ☐ |
| Installation links and examples work | ☐ |
| Wiki pages reviewed for vX.Y.Z and their *Applies to* line updated | ☐ |
| Packaged artifact opens and passes its smoke test | ☐ |
| Source archive contains expected release files (`bundle-diff` read before tagging) | ☐ |
| Default branch is ready for the next Unreleased cycle, with the API baseline rebased to vX.Y.Z | ☐ |

Then open the next cycle on `main` in one pull request: freeze the released facade as the API baseline with `python3 tools/vba_api.py --rebase-baseline vX.Y.Z`, so that the next change to the facade has to be declared again.

Do not announce broad availability until these checks pass.

## 🧯 Recovery

### Before tag publication

Fix the branch or pull request, update evidence, and rerun affected gates. Rebuilding invalidates the prior hash and packaged-test result.

### After tag, before GitHub Release

If the verify job fails, nothing was published. The tag is protected and must not be moved, so fix the cause in a new patch candidate. If the attest job or the publish job failed, the release is at most a draft that nobody else sees: read the failed step, delete the draft release, and re-run the failed jobs from the workflow run. Two drafts for one tag fail `verify-published --draft`.

If `verify-published --draft` fails in section 11, the release is still a draft. Replace a wrong attached file with `gh release delete-asset` and `gh release upload`, and check the draft again before you publish it. If the check fails only after publishing, handle the finding as **After public release** describes.

### After public release

Do not silently replace assets, move the tag, or delete and recreate a public tag.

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
| 8 | Release pull request merged after a completed Codex review of its exact head | ☐ |
| 9 | `release.py ready` READY and `release.py evidence` PASS on the local tag | ☐ |
| 10 | Annotated tag targets the reviewed merge commit, which is the certified `main` SHA or one whose later changes are documentation only | ☐ |
| 11 | GitHub Release published by the Release workflow | ☐ |
| 12 | Post-publication checks pass | ☐ |

## 📚 Related documents

- [INSTALLATION.md](INSTALLATION.md) — deployment and removal
- [CONTRIBUTING.md](CONTRIBUTING.md) — change and review workflow
- [docs/GOVERNANCE.md](docs/GOVERNANCE.md) — base branch, rulesets and repository settings
- [SECURITY.md](SECURITY.md) — supported versions and private reporting
