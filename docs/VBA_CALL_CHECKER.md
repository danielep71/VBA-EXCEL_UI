# VBA call checker

`tools/check_vba_calls.py` resolves the calls between the modules of each VBA project this repository can build, and reports the ones that cannot work: a call to a procedure no module declares, a Private procedure called from another module, a wrong argument list, or a macro name that names no procedure. It reads the source only, so it runs anywhere Python runs, without Excel.

It is advisory. It is not a VBA compiler, and it does not replace **Debug > Compile VBAProject** in the VBE or `Test_EXCEL_UI_RunReleaseCertification` on a real Excel host, which stay the authoritative checks.

## What it checks

It reports only what it can resolve with certainty; a call it cannot resolve is counted as unknown, never reported as a defect.

| Code | Severity | Finding |
| --- | --- | --- |
| `VBA-CALL-001` | error | An unqualified call to a project procedure that no module of the project declares |
| `VBA-CALL-002` | error | A module-qualified call (`M_EXCEL_UI.UI_Name`) to a member the module does not declare |
| `VBA-CALL-003` | error | A Private procedure, variable or `AddressOf` target used from another module |
| `VBA-CALL-004` | error | An unqualified name that is Public in more than one standard module |
| `VBA-CALL-005` | error | A class without a default instance used as an object |
| `VBA-CALL-010` | error | A required argument is not supplied |
| `VBA-CALL-011` | error | More positional arguments than parameters, and no `ParamArray` |
| `VBA-CALL-012` | error | A required positional argument is left empty (`UI_Name , 2`) |
| `VBA-CALL-013` | error | A named argument that matches no parameter |
| `VBA-CALL-014` | error | An argument supplied twice, by name or by name and position |
| `VBA-CALL-015` | error | A `ParamArray` parameter passed by name |
| `VBA-CALL-016` | error | A positional argument after a named argument |
| `VBA-CALL-017` | error | A property used in a way that needs a `Get`, `Let` or `Set` the property does not declare |
| `VBA-CALL-020` | error | One name declared twice in a module |
| `VBA-CALL-030` | error | A literal macro or member target that names no procedure of the project |
| `VBA-CALL-031` | warning | A literal macro target that resolves only to a Private procedure |
| `VBA-CALL-032` | error | A literal target of `OnAction`, `OnTime`, `OnKey` or a macro-name function that has a required parameter, although that channel runs it with no argument |
| `VBA-CALL-040` | warning | A Public name exported by more than one standard module |
| `VBA-CALL-090` | failure | A module the checker could not read or parse |
| `VBA-CALL-091` | failure | Coverage is incomplete: a tracked module belongs to no project, or a listed module is missing |

- **Project names.** A name matching one of the `project_name_patterns` of [`tools/vba-projects.json`](../tools/vba-projects.json) (`^M_`, `^UI_`, `^TST_`, `^Test_EXCEL_UI_`, `^Demo_`, `^AddIn_`, any case) must resolve; any other unresolved name may be a VBA, Excel or library name and stays unknown. `Declare` statements resolve like any other module member.
- **Projects.** Each configuration of `tools/vba-projects.json` (`production`: `src/`; `development`: `src/` and `test/`; `demo`: `src/` and `demo/`; `addin`: `src/` and `addin/`) is analysed as a separate project, once per environment `vba7-x64`, `vba7-x86` and `legacy-x86`. A target that resolves only outside a configuration is a defect there. An error found in some environments but not all is reported as unknown with those environments. A conditional-compilation symbol other than `VBA7`, `Win64` or a module `#Const` makes the module unreadable (`VBA-CALL-090`).
- **Macro targets.** It resolves a macro name fixed in the source: the first argument of `Application.Run`; the procedure of `Application.OnTime` and `Application.OnKey`; a value assigned to `OnAction`; the member of `CallByName` on a project class; the target of `AddressOf`; and the first argument of a function listed in `macro_name_functions`. The name may be a literal, a constant or a concatenation of them; a leading `"'" & ThisWorkbook.Name & "'!"` or `ThisWorkbook.Name & "!"` is removed, also with the name quoted as `Replace(ThisWorkbook.Name, "'", "''")`, and a name qualified by another workbook is unknown. `OnAction`, `OnTime`, `OnKey` and macro-name functions pass no argument, so their targets may have only `Optional` or `ParamArray` parameters (`VBA-CALL-032`).
- **Forwarded macro names.** When a procedure assigns one of its own `ByVal` parameters to `OnAction` (or another target) and never assigns that parameter, each call's argument, or the literal default, is checked as a macro target. This is how `DEMO_Btn_Add` in `demo/M_DEMO_BUILDER.bas` is checked. A macro name that travels as data, such as an array element, needs a macro-name function where it is written: the demo uses `DEMO_Btn_Macro`, and `tests/test_vba_calls.py` requires every demo button to resolve this way.

It leaves unknown, counted by reason: names that match no project pattern; members of objects that are not a project module or class (`Object`, `Variant`, Excel types, an unresolved `With`); macro names computed at run time, read from arrays or cells, or held in a variable assigned more than once; `ByRef` parameters; argument types and callback signatures; whether a procedure is ever called.

## Run it

From the repository root, with Python 3.11 or later and nothing else installed:

```text
python3 tools/check_vba_calls.py
python3 tools/check_vba_calls.py --output test-results/check_vba_calls.json --summary summary.md
```

| Option | Effect |
| --- | --- |
| `--root PATH` | Analyse the repository at `PATH` instead of this checkout |
| `--output FILE` | Write the full report as JSON: every finding, the per-configuration counts, the macro entry points and the procedure inventory |
| `--summary FILE` | Append a Markdown summary to `FILE`, as a CI job summary expects |

It reads the modules Git tracks, so add a new module to the index and to a configuration of `tools/vba-projects.json` first. It prints a summary per configuration and every error, warning and analysis failure with its file and line.

| Exit status | Meaning |
| --- | --- |
| `0` | The analysis is complete and found no defect |
| `1` | It found a defect, or the analysis is incomplete |
| `2` | A usage error, or the manifest or a module could not be read |

## Advisory status

The `Static checks` workflow runs it as a non-blocking step after the required checks, and `tools/check_repo.py` does not include it, because a false defect must not block a merge that Excel would accept. Its verdict goes to the job summary and the `check-vba-calls-<run id>-<attempt>` artifact, where I review it. Its unit tests (`tests/test_vba_calls.py`: a fixture and a valid twin per rule, plus a run on this repository) are part of the required job.

When it reports a defect, compile the affected configuration in Excel. If Excel agrees, fix the VBA. If Excel compiles and runs the code, fix the checker and add the case to its tests.
