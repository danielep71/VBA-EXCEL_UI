<div align="center">

# 📦 Installation and Upgrade Guide

### Install, validate, upgrade, recover, and remove the Windows Excel UI controller

[![Deployment](https://img.shields.io/badge/Deployment-Source--first-0969da?style=flat-square)](#deployment-model)
[![Validation](https://img.shields.io/badge/Validation-Required-d97706?style=flat-square)](#validation)
[![Security](https://img.shields.io/badge/Security-Review_before_enabling-d73a49?style=flat-square)](SECURITY.md)
[![Version](https://img.shields.io/badge/Version-VERSION_file-6f42c1?style=flat-square)](VERSION)
[![License](https://img.shields.io/badge/License-MIT-217346?style=flat-square)](LICENSE)

<br>

**Back up · Import one coherent version · Compile · Validate · Preserve caller state**

</div>

---

This guide covers installation, validation, upgrade, recovery, and removal of
**VBA Excel UI**.

> [!IMPORTANT]
> VBA source can execute with the user's Office permissions. Review the exact
> source or use a trusted tagged release, follow the organization's macro
> security policy, and never enable macros in an untrusted workbook.

---

## 🧭 Support baseline

| Item | Requirement |
|---|---|
| Host | Desktop Microsoft Excel for Windows |
| Office bitness | 64-bit Office only. I certify releases on 64-bit Office and have no 32-bit host; the 32-bit declarations are kept and checked statically, but 32-bit Office is not certified ([#51](https://github.com/danielep71/VBA-EXCEL_UI/issues/51)) |
| Version identity | Root `VERSION` file and the selected tag/commit |
| Source policy | Exported repository source is authoritative |
| Licence | MIT |
| Current deployment status | Four-module source-first library; all production modules must come from one release. |

Compatibility claims apply only to environments actually certified for the
selected release. Read [README.md](README.md), [CHANGELOG.md](CHANGELOG.md), and
the release notes before installation.

### Current release boundaries

v1.2.0 keeps every v1.1.3 correction below. It adds the optional
`RibbonPolicy` of snapshot restore
([#44](https://github.com/danielep71/VBA-EXCEL_UI/issues/44)) and stops a
Scroll Bars change from changing the Workbook Tabs
([#348](https://github.com/danielep71/VBA-EXCEL_UI/issues/348)). The final
v1.2.0 head `e63635f` was certified on Excel 16.0 build 20527 (64-bit) on
2026-12-20, with all 69 cases of the version 4 manifest
([#373](https://github.com/danielep71/VBA-EXCEL_UI/issues/373)).

Known defects of v1.1.2 and how v1.1.3 corrects them. Each correction was
certified on Excel on a candidate head, and the final v1.1.3 head `76db32c` was
certified on Excel 16.0 build 20527 (64-bit) on 2026-12-16
([#49](https://github.com/danielep71/VBA-EXCEL_UI/issues/49)).

| Area | v1.1.2 boundary | v1.1.3 state |
|---|---|---|
| Ribbon restore | A changed active window can make restore target the wrong window instead of failing closed. | Fail-closed restore merged and certified on Excel 16.0 build 20430 (64-bit); README describes it from v1.1.3; closed: [#23](https://github.com/danielep71/VBA-EXCEL_UI/issues/23) |
| Title-bar identity | The retained Window and native handle were proved independently, without proving that they still form the captured pair. | Pairing correction merged and certified on Excel 16.0 build 20430 (64-bit), including untouched-frame evidence on every public refusal; closed: [#45](https://github.com/danielep71/VBA-EXCEL_UI/issues/45). |
| Recycled hWnd | Equal owned style bits could let a recycled numeric handle retrieve stale registry state. | Retained-Window identity merged. The regression keeps the stored numeric handle and changes only the window generation, with equal-zero and equal-nonzero owned bits; certified on Excel 16.0 build 20430 (64-bit) on 2026-11-17; closed: [#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32). |
| Captionless baseline | A non-zero captionless baseline could bypass the all-zero recovery fallback. | A visible baseline requires the complete `WS_CAPTION` mask (`WS_BORDER` and `WS_DLGFRAME`), not merely a non-zero owned-bit value or either one of the two bits. The show fallback, both show readbacks and the visibility readers test `(style And WS_CAPTION) = WS_CAPTION`. Certified on Excel on a candidate head (2026-11-27). The bounded negative control for the v1.1.2 condition passed ([#66](https://github.com/danielep71/VBA-EXCEL_UI/issues/66)); closed: [#6](https://github.com/danielep71/VBA-EXCEL_UI/issues/6). |
| Self-test ownership | The tagged self-test can clear a snapshot it has just refused because the caller owns it. | The v1.1.2 refusal was incomplete. Corrected in v1.1.3 at `32baef384ee306082483ea5dcaf40abfe3224118`: [#43](https://github.com/danielep71/VBA-EXCEL_UI/issues/43) |
| Quiet-update ownership | A suppressed or ignored write can be recorded as an achieved transition. | Corrected in v1.1.3: [#26](https://github.com/danielep71/VBA-EXCEL_UI/issues/26) |

<a id="deployment-model"></a>

## 🎯 Deployment model

The public facade is not a standalone installation. Static checks cannot certify Excel behavior; release certification requires a real Windows Excel host.

Choose one supported model and keep its source identity explicit:

| Model | Use when | Trust boundary |
|---|---|---|
| Embedded source | The component must travel with a workbook or add-in | Destination project contains the reviewed source |
| Tagged source | You build or integrate the component yourself | Tag/commit and exported files define identity |
| Published binary | The project explicitly ships a workbook/add-in asset | Hash, tag binding, and package smoke evidence are required |
| Development source | Focused testing or contribution work | Not a supported release unless the project says otherwise |

Do not combine files from different tags, commits, release assets, local exports,
or copied workbooks.

---

## 📂 Production source package

<!-- generated:modules:production -->

| Order | Repository source | VBE component | Responsibility |
|---:|---|---|---|
| 1 | `src/M_EXCEL_UI_RUNTIME.bas` | `M_EXCEL_UI_RUNTIME` | Host operations, diagnostics, result buffers, and quiet-update scope |
| 2 | `src/M_EXCEL_UI_TITLEBAR.bas` | `M_EXCEL_UI_TITLEBAR` | WinAPI declarations, owned title-bar bits, and frame refresh |
| 3 | `src/M_EXCEL_UI_SNAPSHOT.bas` | `M_EXCEL_UI_SNAPSHOT` | Snapshot state, capture/restore, and window identity |
| 4 | `src/M_EXCEL_UI.bas` | `M_EXCEL_UI` | Public `UI_*` facade and targeting orchestration |

<!-- /generated:modules:production -->

Optional material is not part of the normal runtime unless stated otherwise.
The development configuration adds the test modules to the production
package, and the demo configuration adds the demo modules; their Order
continues the production import order:

<!-- generated:modules:development -->

| Order | Repository source | VBE component | Responsibility |
|---:|---|---|---|
| 5 | `test/M_EXCEL_UI_TEST_HARNESS.bas` | `M_EXCEL_UI_TEST_HARNESS` | Shared test harness: assertions, state capture and cleanup, certification records, and evidence files |
| 6 | `test/M_EXCEL_UI_TEST_RUNTIME.bas` | `M_EXCEL_UI_TEST_RUNTIME` | Runtime cases: visibility, structured results, target scope, failure list, and quiet-update scope |
| 7 | `test/M_EXCEL_UI_TEST_SNAPSHOT.bas` | `M_EXCEL_UI_TEST_SNAPSHOT` | Snapshot cases, the snapshot-identity runner, and the Ribbon SDI probe |
| 8 | `test/M_EXCEL_UI_TEST_TITLEBAR.bas` | `M_EXCEL_UI_TEST_TITLEBAR` | Title-bar cases, the title-bar pack, and the SDI title-bar identity runner |
| 9 | `test/M_EXCEL_UI_TEST_ACHIEVED.bas` | `M_EXCEL_UI_TEST_ACHIEVED` | Achieved-state verification: write, settle, read back and compare for every managed element, with its fault seams |
| 10 | `test/M_EXCEL_UI_TEST_CERTIFICATION.bas` | `M_EXCEL_UI_TEST_CERTIFICATION` | Release certification, the combined regression pack, and the certification cases |

<!-- /generated:modules:development -->

<!-- generated:modules:demo -->

| Order | Repository source | VBE component | Responsibility |
|---:|---|---|---|
| 5 | `demo/M_EXCEL_UI_DEMO.bas` | `M_EXCEL_UI_DEMO` | Demonstration actions |
| 6 | `demo/M_DEMO_BUILDER.bas` | `M_DEMO_BUILDER` | Demo worksheet construction |
| 7 | `demo/M_DEMO_CLEANUP_TESTS.bas` | `M_DEMO_CLEANUP_TESTS` | Excel harness for demo sheet reset and template cleanup |

<!-- /generated:modules:demo -->

---

## 🚀 Fresh installation

1. Back up the macro-enabled host and ensure Excel UI is currently recoverable.
2. Remove or replace any older complete production set; do not layer new modules over a mixed installation.
3. Import all four production modules in dependency-first order.
4. Compile the complete VBA project.
5. Run `UI_HideExcelUI` followed by `UI_ShowExcelUI`. In the Immediate Window,
   `Debug.Print UI_HasExcelUIStateSnapshot` prints `False` on a fresh install.
6. Capture, change, and restore a baseline with the public snapshot API.

### VBE import procedure

1. Open the destination workbook or add-in and press `Alt+F11`.
2. Select the intended project in Project Explorer.
3. Use **File → Import File…** for each exported `.bas` module.
4. Confirm component names match the repository source.
5. Run **Debug → Compile VBAProject**.
6. Save in a macro-capable format such as `.xlsm`, `.xlsb`, or `.xlam`
   when the project requires executable VBA.
7. Close and reopen the host before the clean-session smoke test.

Do not paste source into arbitrarily named modules when an exported component is
available. VBE attributes, component identity, and line endings are part of a
reproducible source installation.

From a clone of the repository on Windows, `tools\Sync-EXCEL_UI-VBA.cmd`
imports the modules of one configuration (production, development or demo)
into a closed `.xlsm` instead of steps 1–4, and keeps a backup until it has
saved. Compile afterwards as in step 5. See
[docs/WORKBOOK_SYNC.md](docs/WORKBOOK_SYNC.md).

---

<a id="validation"></a>

## ✅ Validation

A successful import is not sufficient evidence that the installation is correct.

`Test_EXCEL_UI_RunReleaseCertification` is defined in
`test/M_EXCEL_UI_TEST_CERTIFICATION.bas`, one of the six test modules of the
development configuration above; none of them is part of the four-module
production package. Before release or production certification, import all six
test modules from the **same tag or commit** as the production modules, in the
order above, compile the complete VBA project, and then run the certification
procedure. If the destination workbook is not intended to retain test code,
capture the result, remove the test modules afterward, recompile, and repeat
the public-API smoke test.

- Run `Test_EXCEL_UI_RunReleaseCertification` for production/release validation.
- Treat any incomplete, skipped, failed, or cleanup-failed unit as not passing.
- Verify multi-window identity, closed/recreated windows, snapshot reset, and emergency recovery.
- Exercise title-bar behavior on the affected Office bitness and confirm unrelated style bits remain intact.
- Confirm `ScreenUpdating` and other caller-owned state are restored after success and failure.

### Minimum installation evidence

~~~text
Source tag or full commit SHA:
VERSION:
Files imported:
Excel version/build:
Office bitness:
Operating system:
Compile:
Consumer smoke:
Regression/certification:
Cleanup:
Skipped or unverified:
~~~

Treat a skipped, incomplete, cleanup-failed, or wrong-environment run as not
certified. Static checks and source review do not replace execution in Excel.

---

## ⬆️ Upgrade

Before upgrading:

1. read the complete version-to-version changelog;
2. back up the host and export any local modifications;
3. stop or clean up active component state;
4. identify every required production component.

- Replace all four production modules together from the same tag.
- Re-import the matching optional test modules when validating an upgrade.
  Remove `M_EXCEL_UI_REGRESSION_TESTS` first if the project still holds it:
  the six test modules replace it and declare the same runners, so the
  project does not compile while both are present.
- Review newly observable diagnostics and recovery behavior even when public signatures are unchanged.
- Declare every `FailureList` argument `As Variant`. From v1.1.3 a variable
  that cannot take the list, such as a `String`, is left as it was and the
  call returns `False` with one more counted failure, where v1.1.2 looped
  ([#276](https://github.com/danielep71/VBA-EXCEL_UI/issues/276)).
- When the readback after suppressing `ScreenUpdating` fails, the component
  owns nothing and restores nothing, so redraw can stay off; turn it back on
  from your own code if you need it
  ([#26](https://github.com/danielep71/VBA-EXCEL_UI/issues/26)).
- Never restore per-window state by collection index or reuse a stale snapshot as current authority.

### Upgrade from the legacy single-module layout

Version 1.0.1 and earlier supported a single `M_EXCEL_UI` implementation module.
Do not import the current four-module package beside that legacy module: the VBE
can rename the incoming facade or report duplicate and ambiguous procedures
while leaving old code active.

1. Export and preserve any local modifications to the legacy module.
2. Return the Excel UI to a recoverable visible state and clear any snapshot.
3. Remove the legacy `M_EXCEL_UI` module completely.
4. Import all four current production modules from one tag or commit.
5. Compile, import the matching test modules for validation, and run the
   complete certification sequence.
6. Remove the test modules afterward when the production workbook should
   contain only the four supported runtime modules, then compile once more.

After replacement, compile and repeat the full installation validation. Do not
claim an upgrade is non-breaking solely because VBA signatures compile.

### Local modifications

A locally modified copy is a fork. Diff it against the old and new exported
source, reapply changes deliberately, and retest. Do not overwrite it and assume
the local behavior survived.

---

<a id="snapshot-lifetime-and-window-references"></a>

## 🪟 Snapshot lifetime and Window references

The component maintains one in-memory snapshot slot per loaded VBA project.
That snapshot retains the Excel `Window` objects captured for later identity-safe
restoration; a successful restore does **not** clear the slot automatically.

- Capture before applying a temporary UI mode and inspect the structured result.
- Restore while the captured windows still exist; a closed or recreated window
  must fail closed rather than redirect its state to another window.
- Call `UI_HasExcelUIStateSnapshot` before any helper or destructive test runner
  that might otherwise replace caller-owned state.
- Call `UI_ClearExcelUIStateSnapshot` as soon as the workflow no longer needs
  retry or inspection. Clearing releases the retained `Window` references.
- Do not leave a snapshot alive across unrelated work: retained references can
  delay workbook/window teardown and make later state appear current when it is
  not.

A new capture replaces the previous slot. Callers sharing the same VBA project
must therefore coordinate ownership explicitly.

---

## 🧯 Troubleshooting

| Symptom | Check |
|---|---|
| Compile error or missing procedure | Confirm all four production modules were imported from one version, and the regression or demo modules from that same version when they are present. |
| Ambiguous name | Remove duplicate/legacy modules; do not paste new source beside old components. |
| Behavior differs by workbook | Check which window was active and which `UIWindowTargetScope` the call used: all windows, the active window, or the active workbook's windows. |
| 32/64-bit failure | Confirm the tested Office bitness and conditional WinAPI declarations. |
| Excel left altered after failure | Run the documented recovery/cleanup path; do not blindly force global state. |
| Security warning | Verify source origin, signature/hash where provided, trusted location policy, and macro settings. |

[docs/TROUBLESHOOTING.md](docs/TROUBLESHOOTING.md) explains each failure entry
and what to do about it.

If recovery is uncertain, save user data separately, close Excel, reopen a clean
session, and reproduce with a minimal sanitized workbook before changing code.

Report suspected vulnerabilities privately under [SECURITY.md](SECURITY.md).

---

## 🗑️ Removal

1. Call `UI_ShowExcelUI` and clear any retained snapshot.
2. Remove all four production modules and optional demo/test modules.
3. Compile the remaining project and reopen Excel to confirm the normal shell is visible.

The production modules write no files, registry settings or workbook content.
Their only state is the in-memory snapshot and the UI state of the running Excel
instance, which steps 1 and 3 return to normal. The certification module writes
its evidence to `%TEMP%\EXCEL_UI_certification_*`; delete those files if you
do not keep them. Removing the modules does not undo trusted-location, add-in
or macro-security settings you changed to install them; revert those separately
if you no longer need them.

---

## 🔐 Security and privacy

- Obtain source and assets from the official repository or a verified release.
- Compare the selected tag, `VERSION`, release notes, and any published hash.
- Review VBA before enabling macros.
- Do not test with client, personal, regulated, or confidential workbooks.
- Inspect example and release workbooks for links, connections, names,
  properties, hidden content, and embedded code.
- Follow organizational macro, add-in, trusted-location, and signing policy.
- Report vulnerabilities through [SECURITY.md](SECURITY.md), not publicly.

---

## 📚 Related documentation

- [README.md](README.md) — capabilities, requirements, and public API
- [CHANGELOG.md](CHANGELOG.md) — version history and compatibility
- [CONTRIBUTING.md](CONTRIBUTING.md) — contribution and validation standards
- [docs/EXAMPLES.md](docs/EXAMPLES.md) — practical calls of the API
- [docs/TROUBLESHOOTING.md](docs/TROUBLESHOOTING.md) — symptoms and fixes
- [docs/VBA_HOUSE_STYLE.md](docs/VBA_HOUSE_STYLE.md) — source standards
- [RELEASING.md](RELEASING.md) — release and provenance procedure
- [SECURITY.md](SECURITY.md) — private vulnerability reporting
- [LICENSE](LICENSE) — MIT licence terms

---

### Installation principle

> Install one identifiable source version, compile it, exercise its real host
> behavior, and keep evidence of what was—and was not—validated.
