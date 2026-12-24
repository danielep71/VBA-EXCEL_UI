<!--
  One coherent outcome per pull request. Write NOT RUN with a reason rather
  than claim a check you did not run. Report vulnerabilities privately through
  SECURITY.md. Guides: CONTRIBUTING.md, RELEASING.md.
-->

## What changes and why

<!-- Two or three sentences: the observable outcome and why it is needed. -->

## Issue

Refs #

<!-- Write Closes #N only when every acceptance criterion is met, including the
     Excel check for a VBA change. -->

## Verification

```text
tools/verify.py --ci:   RESULT line, or NOT RUN with a reason
VBA changed:            Yes / No
CHANGELOG entry:        Yes / Not needed, with the reason
```

If VBA changed, run `Test_EXCEL_UI_RunReleaseCertification` on the head of
this pull request and quote its verdict line as printed:

```text
Tested commit:
Excel build and Windows build:
Certification verdict line:
```

## Compatibility

```text
Supported API or behavior changed:   Yes / No — if Yes, what and the migration
```
