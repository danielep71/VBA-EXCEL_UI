# 🏛️ Repository governance

These are the rules that protect the repository's branches and history: which
branch a change targets, the rulesets and settings GitHub enforces, how pull
requests and review threads are merged, how pinned dependencies are updated,
and where the issue-label rules live.
[CONTRIBUTING.md](../CONTRIBUTING.md) describes how to prepare and submit a
change within them.

<a id="base-branch"></a>

## Base branch

Start every change from the current `main`. I prepare, certify and tag
releases on `main` ([RELEASING.md](../RELEASING.md)). A release is a `v*` tag
on `main`, not the head of `main`.

A `release/x.y` branch exists only as an exception, when I must ship a fix for
an older version while `main` has moved on. The rulesets still protect such a
branch, but no workflow, check or document expects one.

<a id="rulesets"></a>

## Rulesets, pull requests and review threads

Every change to `main` goes through a pull request, including mine.
Repository rulesets enforce it: on `main`, and on a `release/**` branch if one
ever exists, a pull request must pass **Repository and module checks** on an up-to-date branch with every
review thread resolved, and is merged with a merge commit; a push to the pull
request dismisses earlier approvals. Force-pushes and deletion are blocked, and
`v*` tags cannot be moved or deleted. The rulesets are versioned in `.github/rulesets/`.
`python3 tools/check_rulesets.py --repository danielep71/VBA-EXCEL_UI`, run
with my own token, fails if a live ruleset differs from its copy. To change a ruleset, change it in the repository settings, run
`python3 tools/check_rulesets.py --repository danielep71/VBA-EXCEL_UI --export`,
and commit the result in a pull request that explains why.

**Repository and module checks** runs on every pull request, whatever its
base, so you can stack a pull request on another task branch and get the
check before it is retargeted. Its push trigger runs only on `main` and `v*`
tags, and the push run on `main` is the one
`tools/release.py verify` finds on a tag's commit. The workflow has no
job-level `if`: a skipped run of a required check would count as passing. The
gate's **branch coverage** check fails when the workflow filters pull
requests, when its push trigger omits `main` or `v*` tags, and
when any workflow's push branch filter omits `main`.

<a id="repository-settings"></a>

## Repository settings

The other settings that protect the repository are versioned in
`.github/repository-settings.json`: the merge methods and repository features,
secret scanning, push protection, Dependabot alerts and security updates,
private vulnerability reporting, and the GitHub Actions policy (allowed actions,
whether every action must be pinned to a full-length commit SHA, the default
`GITHUB_TOKEN` permissions, and whether Actions may approve pull requests). With
SHA pinning required, GitHub itself refuses a workflow that names an action by
a tag or a branch, even where the gate's pin policy did not run. `tools/check_settings.py` reports each setting as a match, a difference or not
verifiable, and fails only on a difference. The security and Actions settings
are shown only to administrators, so I check every setting with my own
administrator token:

```text
GITHUB_TOKEN="$(gh auth token)" python3 tools/check_settings.py --repository danielep71/VBA-EXCEL_UI --strict
```

`--strict` also fails when a setting is not verifiable, so a token without
administrator access cannot pass. To change a setting, change it in the
repository settings, update `.github/repository-settings.json` in a pull
request that explains why, and run the command again.

## Updating a pinned Action

Every `uses:` reference in `.github/workflows/` is pinned to a full 40-character
commit SHA with a trailing comment naming the release it is, and
`tools/check_repo.py` fails on anything else. A version tag is a mutable
pointer: `actions/checkout@v7` moved to a different commit as recently as the
pin currently in the tree, so a workflow referencing it runs whatever the
upstream account publishes next, including whatever an attacker publishes after
compromising it.

The comment is not decoration. A bare 40-hex string cannot be reviewed — nobody
can tell a real release from an arbitrary commit by reading it. The comment
states the claim, and resolving the tag is what checks it.

To move a pin:

1. Find the intended release in the official Action repository and note its tag,
   for example `v7.0.1`. Read its release notes; a pin bump is a dependency
   change, not housekeeping.
2. Resolve that tag to a commit without trusting a web page:

   ```text
   git ls-remote https://github.com/actions/checkout.git refs/tags/v7.0.1
   ```

   If the tag is annotated, resolve `refs/tags/v7.0.1^{}` as well and pin the
   commit it dereferences to, not the tag object.
3. Replace the SHA and the version comment **together**, in one edit. A SHA
   updated without its comment, or a comment updated without its SHA, is worse
   than no pin: it is a false statement a reviewer will believe.
4. Run `python3 tools/check_repo.py`.

A repository-local action — `uses: ./…` — is versioned by this repository's own
history and is exempt. Nothing else is.

## Dependabot

Dependabot (`.github/dependabot.yml`) opens a weekly grouped pull request when a
pinned Action has a newer release, and a monthly one for the hash-locked Python
quality tools. It changes the SHA and the version comment together; review it
with the steps in [Updating a pinned Action](#updating-a-pinned-action) before
merging. Each entry has a 14-day `cooldown`: a version is proposed only once it
has been published for 14 days, so a release withdrawn soon after publication
is never offered. Security updates are not delayed.

The gate's **branch coverage** check requires exactly one entry per ecosystem,
without `target-branch` and with a cooldown, so every update goes to `main`. The same check
requires **CodeQL** to run on pushes and pull requests to `main`, and rejects
negative (`!`) patterns in those branch lists.

The actionlint release that **Repository and module checks** downloads is
neither an Action nor a Python package, so Dependabot does not update it.
Update `ACTIONLINT_VERSION` and `ACTIONLINT_SHA256` in
`.github/workflows/static-checks.yml` by hand, together, in one edit.

## Labels and milestones

[ISSUE_LABELS.md](ISSUE_LABELS.md) is the reference for issue labels,
priorities, milestones, target dates, dependency status and the workflows
that keep them consistent. `.github/labels.json` is the authoritative label
catalogue; change it through a pull request.
