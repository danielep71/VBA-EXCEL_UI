# 🔒 Security Policy

This repository distributes plain-text VBA modules, a macro-enabled demo
workbook and, from v1.4.0, an Excel add-in (`.xlam`). They change workbook,
window, application, Ribbon and Windows-native UI state. Treat every macro-enabled file as executable content: establish where
it came from and apply your organization's macro controls before you enable it.
Hiding Excel UI is a presentation feature, not access control.

<a id="supported-versions"></a>

## 🗓️ Supported versions

| Source | Security support |
|---|---|
| Latest tagged release | ✅ Supported |
| `main` | ⚠️ Development code, best effort |
| Older releases | ❌ Upgrade first |
| Modified copies, forks, mirrors | ❌ Only if the issue reproduces in official source |

Fixes start from `main` ([base branch](docs/GOVERNANCE.md#base-branch)) and
ship in a new tagged release; I do not normally patch older releases.

<a id="reporting-a-vulnerability"></a>

## 📣 Reporting a vulnerability

Never disclose a suspected vulnerability in a public issue, pull request,
commit, Wiki page, workbook or screenshot. Use a private channel:

1. On the repository **Security** page, select **Report a vulnerability**.
2. Otherwise email **danielep71@gmail.com** with the subject
   **Private security report — VBA-EXCEL_UI**.

If you can use neither, open an issue with the **Private security contact**
form and give only a way to reach you: everyone who can read the issues sees
it. I reply with a private channel; send the report there.

Include the exact release tag or full commit SHA, the Excel build, Office
bitness and Windows version, the impact, minimal reproduction steps with
synthetic data, and any workaround you tested. Never send real client,
employer or personal workbooks, and remove credentials, metadata, hidden names,
links and connections. If a secret is exposed, revoke it before you report.

I acknowledge a report within 5 business days and update an active
investigation at least every 14 days; these are best-effort targets. When a
fix is ready I publish a corrected release and, where useful, a GitHub Security
Advisory, with the credit you ask for. Please keep the details private until
then. I will not pursue legal action over good-faith research that stays
within this repository and this policy.

<a id="security-scope"></a>

## 🎯 Scope

In scope:

- the VBA modules under `src/` and `addin/`, the demo workbook and the add-in,
  including process-wide effects that escape their documented scope or cannot
  be restored;
- the WinAPI title-bar code: stale or recycled window handles, pointer-width
  declarations, style masks and failed rollback;
- Ribbon and Excel macro commands that could become caller-controlled text;
- release assets, `SHA256SUMS` and their attestations, and the workflows and
  tools that build and verify them.

Out of scope: vulnerabilities in Excel, Office, Windows, GitHub or Python
themselves (report those to the vendor), macro policy controlled by your
organization, malicious VBA already trusted in the same Excel process, and
ordinary defects without a security impact.

Each source archive and `SHA256SUMS` of a release carries a build provenance
attestation from the Release workflow. Check it with
`gh attestation verify <file> --repo danielep71/VBA-EXCEL_UI`. A checksum or
attestation proves where a file came from, not that it is safe or that it ran
in Excel; [RELEASING.md](RELEASING.md) describes the release evidence.

<a id="automation"></a>

## ⚙️ Workflows

Every workflow has read-only default permissions, and only the jobs below hold
a write scope; `WORKFLOW_WRITES` in `tools/check_repo.py` lists them and the
gate fails on any other write. Third-party Actions are pinned to full commit
SHAs. No workflow exposes a secret to pull-request code, and no workflow runs
Excel or VBA.

| Workflow | Write scope | Boundary |
|---|---|---|
| Static checks, External links, Detect issue-label drift, Issue triage | none | Read-only; no secrets |
| CodeQL | `security-events` | A fork's pull request gets a read-only token and does not upload |
| OpenSSF Scorecard | `security-events`, `id-token` | Runs from `main` only |
| Sync issue labels | `issues` | Reconciles only from the default branch |
| Keep milestones issue-only | `pull-requests` | Never checks out or runs pull-request code |
| Daily traffic export | `contents` | Runs from `main`; pushes only to `traffic-history` |
| Release | `id-token`, `attestations` (attest); `contents` (publish) | Runs on a `v*` tag; only the publish job writes the release |

The Daily traffic export reads the GitHub traffic API through a GitHub App
whose client ID (`TRAFFIC_APP_CLIENT_ID`, a variable) and private key
(`TRAFFIC_APP_PRIVATE_KEY`, a secret) belong to the `analytics` environment,
which no other workflow uses. I compare the live rulesets and settings with
their copies by hand ([docs/GOVERNANCE.md](docs/GOVERNANCE.md#repository-settings)).
A green static check is not evidence that Excel ran or certified the code.
