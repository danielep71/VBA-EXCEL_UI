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

> [!IMPORTANT]
> VBA source runs with your Office permissions. Review the exact source or use
> a trusted tagged release, follow your organization's macro security policy,
> and never enable macros in an untrusted workbook.

## 🧭 Support baseline

| Item | Requirement |
|---|---|
| Host | Desktop Microsoft Excel for Windows |
| Office bitness | 64-bit Office only. I certify releases on 64-bit Office and have no 32-bit host; the 32-bit declarations are kept and checked statically, but 32-bit Office is not certified ([#51](https://github.com/danielep71/VBA-EXCEL_UI/issues/51)) |
| Version identity | Root `VERSION` file and the selected tag/commit; the exported repository source is authoritative |
| Deployment | Four-module source-first library; all production modules must come from one release |

Compatibility claims apply only to environments certified for the selected
release; read [CHANGELOG.md](CHANGELOG.md) and the release notes first.

<a id="current-release-boundaries"></a>

### Current release boundaries

v1.3.0 changes no production behaviour of v1.2.0, whose head `e63635f` was
certified on Excel 16.0 build 20527 (64-bit) on 2026-12-20, with all 69 cases
of the version 4 manifest. The final v1.3.0 head `ca31694` was certified on
Excel 16.0 build 20625 (64-bit) on 2026-12-23, with all 69 cases of the same
manifest ([#385](https://github.com/danielep71/VBA-EXCEL_UI/issues/385)). The
release holds the behaviour below; [CHANGELOG.md](CHANGELOG.md) records when each was introduced.

| Area | Current behaviour |
|---|---|
| Ribbon restore | By default, restore writes the Ribbon only while the captured window is active and otherwise reports a failure without activating anything ([#23](https://github.com/danielep71/VBA-EXCEL_UI/issues/23)). `UI_RibbonActivateCapturedWindow` opts in to activating the captured window and returning focus ([#44](https://github.com/danielep71/VBA-EXCEL_UI/issues/44)). |
| Title-bar identity | Capture pairs the retained `Window` with the handle it reports, and every public refusal leaves the frame untouched ([#45](https://github.com/danielep71/VBA-EXCEL_UI/issues/45)). |
| Recycled hWnd | Frame state retains its owning `Window` as a generation identity; equal owned style bits cannot authenticate a recycled handle ([#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32)). |
| Captionless baseline | A visible frame requires the complete `WS_CAPTION` mask (`WS_BORDER` and `WS_DLGFRAME`); the show fallback, the show readbacks and the visibility readers all test `(style And WS_CAPTION) = WS_CAPTION` ([#6](https://github.com/danielep71/VBA-EXCEL_UI/issues/6)). |
| Self-test ownership | Destructive runners and the certification self-test leave a caller-owned snapshot in place ([#43](https://github.com/danielep71/VBA-EXCEL_UI/issues/43)). |
| Quiet-update ownership | The component claims a `ScreenUpdating` suppression only when a readback confirms it ([#26](https://github.com/danielep71/VBA-EXCEL_UI/issues/26)). |
| Scroll Bars | Changing the Scroll Bars leaves each window's Workbook Tabs as they were ([#348](https://github.com/danielep71/VBA-EXCEL_UI/issues/348)). |

<a id="deployment-model"></a>

## 🎯 Deployment model

The public facade is not a standalone installation, and static checks cannot
certify Excel behaviour: release certification needs a real Windows Excel host.

| Model | Use when | Trust boundary |
|---|---|---|
| Embedded source | The component must travel with a workbook or add-in | Destination project contains the reviewed source |
| Tagged source | You build or integrate the component yourself | Tag/commit and exported files define identity |
| Published binary | The project explicitly ships a workbook/add-in asset | Hash, tag binding, and package smoke evidence are required |
| Development source | Focused testing or contribution work | Not a supported release |

Do not combine files from different tags, commits, release assets, local
exports, or copied workbooks.

<a id="production-source-package"></a>

## 📂 Production source package

<!-- generated:modules:production -->

| Order | Repository source | VBE component | Responsibility |
|---:|---|---|---|
| 1 | `src/M_EXCEL_UI_RUNTIME.bas` | `M_EXCEL_UI_RUNTIME` | Host operations, diagnostics, result buffers, and quiet-update scope |
| 2 | `src/M_EXCEL_UI_TITLEBAR.bas` | `M_EXCEL_UI_TITLEBAR` | WinAPI declarations, owned title-bar bits, and frame refresh |
| 3 | `src/M_EXCEL_UI_SNAPSHOT.bas` | `M_EXCEL_UI_SNAPSHOT` | Snapshot state, capture/restore, and window identity |
| 4 | `src/M_EXCEL_UI.bas` | `M_EXCEL_UI` | Public `UI_*` facade and targeting orchestration |

<!-- /generated:modules:production -->

The development configuration adds the test modules to the production package,
the demo configuration adds the demo modules, and the addin configuration adds
the Ribbon module of the [Excel add-in](#excel-add-in); their Order continues
the production import order. None of them is needed to call the API from your
own workbook.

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
| 7 | `demo/M_DEMO_TESTS.bas` | `M_DEMO_TESTS` | Demo smoke test and the entry points the Excel scripts run |

<!-- /generated:modules:demo -->

<!-- generated:modules:addin -->

| Order | Repository source | VBE component | Responsibility |
|---:|---|---|---|
| 5 | `addin/M_EXCEL_UI_ADDIN.bas` | `M_EXCEL_UI_ADDIN` | Ribbon callbacks and the Ctrl+Shift+U shortcut of the add-in |

<!-- /generated:modules:addin -->

## 🚀 Fresh installation

1. Back up the macro-enabled host and make sure the Excel UI is currently
   recoverable.
2. Remove any older production set; do not layer new modules over a mixed
   installation.
3. Open the destination workbook or add-in, press `Alt+F11`, select its
   project, and use **File → Import File…** for each of the four production
   modules, in the order above. Use the exported files; do not paste source
   into arbitrarily named modules.
4. Run **Debug → Compile VBAProject**.
5. Save in a macro-capable format such as `.xlsm`, `.xlsb` or `.xlam`, then
   close and reopen the host.
6. Run `UI_HideExcelUI` followed by `UI_ShowExcelUI`. In the Immediate Window,
   `Debug.Print UI_HasExcelUIStateSnapshot` prints `False` on a fresh install.
7. Capture, change, and restore a baseline with the public snapshot API.

From a clone of the repository on Windows, `tools\Sync-EXCEL_UI-VBA.cmd`
imports the modules of one configuration (production, development, demo or add-in)
into a closed `.xlsm` instead of step 3, and keeps a backup until it has
saved. Compile afterwards as in step 4. See
[docs/EXCEL.md](docs/EXCEL.md#workbook-sync).

<a id="excel-add-in"></a>

## 🧩 Excel add-in

Each release from v1.4.0 on also carries `EXCEL_UI_vX.Y.Z.xlam`, an add-in for
people who do not write VBA. It holds the four production modules and
`addin/M_EXCEL_UI_ADDIN.bas`, and adds an **Excel UI** tab to the Ribbon:

| Group | Buttons |
|---|---|
| Elements (active window) | One toggle button per managed element: Ribbon, Status bar, Scroll bars, Formula bar, Headings, Sheet tabs, Gridlines, Title bar. A pressed button means the element is visible. |
| Snapshot | **Capture**, **Restore** and **Clear** the snapshot of every element. **Restore** and **Clear** are unavailable until you capture. |
| Recovery | **Show all UI** shows the Ribbon and the title bar of the active window, the headings, sheet tabs and gridlines of every window, and the Excel-wide elements; **Refresh** reads the elements again. |

The buttons act on the active window. Excel has one status bar, formula bar
and scroll-bar setting for all its windows, so those three change everywhere.
The tab reads the elements after each of its actions; after you switch
windows or open a workbook, press **Refresh**. A toggle button is unavailable
when the add-in cannot read its element, for example the headings, sheet tabs,
gridlines and title bar when no workbook is open. When an action fails, the
message names the button by its label on the tab. **Restore** follows the default Ribbon
policy: it restores the Ribbon only while the window that was active at the
capture is active again.

**Ctrl+Shift+U** runs **Show all UI**, also when the Ribbon, and with it the
tab, is hidden. While the add-in is loaded, the shortcut replaces Excel's own
Ctrl+Shift+U, which expands the formula bar; the add-in gives it back to Excel
when you unload it or close Excel.

The add-in keeps its own snapshot. A workbook that imports the modules itself
has a separate VBA project, and so a separate snapshot.

### Load the add-in

1. Download `EXCEL_UI_vX.Y.Z.xlam` from the release and compare its SHA-256
   with the digest GitHub shows next to the asset (`SHA256SUMS` covers only the
   source archives):

   ```powershell
   Get-FileHash -Algorithm SHA256 .\EXCEL_UI_vX.Y.Z.xlam
   ```

2. Right-click the file, choose **Properties**, tick **Unblock** and click
   **OK**. Excel blocks the macros of a downloaded file until you do.
3. Move the file to a folder you keep, for example
   `%APPDATA%\Microsoft\AddIns`.
4. In Excel, open **File → Options → Add-ins**, choose **Excel Add-ins** in
   **Manage**, click **Go…**, then **Browse…**, select the file and make sure
   its box is ticked.

The add-in is not signed. Excel applies your macro settings to it: with
**Disable VBA macros with notification**, Excel shows a security notice the
first time it loads the add-in, and the tab works only after you enable its
macros. If your organization allows it, put the file in a trusted location
instead. Do not lower your macro settings for it.

From a clone of the repository on Windows, `tools\Build-EXCEL_UI-AddIn.cmd`
builds the add-in from the checked-out commit, as
[RELEASING.md](RELEASING.md#excel-add-in) describes.

### Update or remove the add-in

1. Press **Show all UI** in each window where the Ribbon or the title bar is
   hidden: it shows them in the active window only. Check that every window
   shows its Ribbon and title bar before you go on, because once the add-in is
   unloaded neither the tab nor Ctrl+Shift+U can bring them back.
2. In **File → Options → Add-ins → Excel Add-ins → Go…**, clear the box of the
   add-in, then close Excel and delete the file.
3. To update, load the new file as above once the old one is cleared: each
   version has its own file name, and two loaded versions show two tabs.

<a id="validation"></a>

## ✅ Validation

A successful import is not evidence that the installation is correct.

`Test_EXCEL_UI_RunReleaseCertification` is in
`test/M_EXCEL_UI_TEST_CERTIFICATION.bas`, one of the six test modules of the
development configuration. To validate an installation, import all six from the
**same tag or commit** as the production modules, in the order above, compile,
and run it. If the workbook should not keep test code, record the result,
remove the test modules, recompile and repeat the smoke test.

- Treat any incomplete, skipped, failed or cleanup-failed run, or a run on the
  wrong environment, as not certified.
- Verify multi-window identity, closed and recreated windows, snapshot reset
  and emergency recovery.
- Exercise title-bar behaviour on your Office bitness and confirm that
  unrelated style bits stay intact.
- Confirm that `ScreenUpdating` and other caller-owned state are restored after
  success and failure.

Record at least the source tag or full commit SHA, `VERSION`, the files
imported, the Excel version and build, the Office bitness, the operating
system, and the outcome of the compile, the smoke test, the certification and
its cleanup, with anything skipped or unverified.

## ⬆️ Upgrade

1. Read the changelog from your version to the new one.
2. Back up the host and export any local modifications.
3. Return the Excel UI to a visible state and clear any snapshot.
4. Replace all four production modules together from the same tag, compile,
   and validate as above with the matching test modules.

- If the project still holds `M_EXCEL_UI_REGRESSION_TESTS`, remove it first:
  the six test modules declare the same runners, so the project does not
  compile while both are present.
- Declare every `FailureList` argument `As Variant`. A variable that cannot
  take the list, such as a `String`, is left as it was and the call returns
  `False` with one more counted failure.
- When the readback after suppressing `ScreenUpdating` fails, the component
  owns and restores nothing, so redraw can stay off; turn it back on from your
  own code if you need it.
- Review newly observable diagnostics even when public signatures are
  unchanged; compiling does not prove an upgrade is non-breaking.

**From the single-module layout (1.0.1 and earlier).** Do not import the
four-module package beside the old `M_EXCEL_UI` module: the VBE can rename the
incoming facade or report ambiguous names while leaving old code active. Remove
the old module completely, then import the four modules.

**Local modifications.** A locally modified copy is a fork. Diff it against the
old and new exported source, reapply your changes deliberately, and retest.

<a id="snapshot-lifetime-and-window-references"></a>

## 🪟 Snapshot lifetime and Window references

The component keeps one in-memory snapshot per loaded VBA project. It retains
the captured Excel `Window` objects, and a successful restore does **not** clear
it.

- Capture before applying a temporary UI mode and inspect the structured result.
- Restore while the captured windows still exist; a closed or recreated window
  is reported, never redirected to another window.
- Call `UI_HasExcelUIStateSnapshot` before any helper or destructive test runner
  that might replace caller-owned state.
- Call `UI_ClearExcelUIStateSnapshot` as soon as you no longer need to retry or
  inspect. Clearing releases the retained `Window` references, which can
  otherwise delay workbook and window teardown.

A new capture replaces the previous snapshot, so callers sharing one VBA project
must coordinate its ownership.

## 🧯 Troubleshooting

| Symptom | Check |
|---|---|
| Compile error or missing procedure | All four production modules come from one version, and any test or demo modules from that same version. |
| Ambiguous name | Remove duplicate or legacy modules; do not paste new source beside old components. |
| Behaviour differs by workbook | Which window was active, and which `UIWindowTargetScope` the call used. |
| Excel left altered after a failure | Run `UI_ShowExcelUI`; do not force global state blindly. |
| Security warning | Source origin, signature or hash where provided, trusted location policy and macro settings. |

[docs/TROUBLESHOOTING.md](docs/TROUBLESHOOTING.md) explains each failure entry.
If recovery is uncertain, save your data, close Excel, reopen a clean session,
and reproduce with a minimal sanitized workbook before you change code.

## 🗑️ Removal

1. Call `UI_ShowExcelUI` and clear any retained snapshot.
2. Remove all four production modules and any demo or test modules. To remove
   the add-in, follow [Update or remove the add-in](#update-or-remove-the-add-in).
3. Compile the remaining project and reopen Excel to confirm the normal shell is visible.

The production modules write no files, registry settings or workbook content.
The certification module writes its evidence to
`%TEMP%\EXCEL_UI_certification_*`; delete those files if you do not keep them.
Revert separately any trusted-location, add-in or macro-security settings you
changed for the installation.

## 🔐 Security and privacy

- Obtain source and assets from the official repository or a verified release,
  and compare the tag, `VERSION`, release notes and any published hash.
- Follow your organization's macro, add-in, trusted-location and signing policy.
- Do not test with client, personal, regulated, or confidential workbooks, and
  inspect release workbooks for links, connections, names, properties, hidden
  content and embedded code.
- Report vulnerabilities privately through [SECURITY.md](SECURITY.md).

## 📚 Related documentation

- [README.md](README.md) — capabilities, requirements, and public API
- [CHANGELOG.md](CHANGELOG.md) — version history and compatibility
- [docs/EXAMPLES.md](docs/EXAMPLES.md) — practical calls of the API
- [docs/TROUBLESHOOTING.md](docs/TROUBLESHOOTING.md) — symptoms and fixes
- [docs/EXCEL.md](docs/EXCEL.md) — workbook synchronization and Excel certification
- [RELEASING.md](RELEASING.md) — release and provenance procedure
- [SECURITY.md](SECURITY.md) — private vulnerability reporting
