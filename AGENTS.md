# Repository instructions

## Documentation voice

- Write my decisions and responsibilities in first person: “I”, “me”, and “my”.
- Do not describe me in third person as “the maintainer” or “the owner”.
- Address instructions for contributors and users directly to the reader.

## Repository scope

- Describe this repository's current files, configuration, and behavior.
- Do not insert references to other repositories, copied-from history, unrelated projects, or conversation context into operational documentation.
- Keep necessary platform/dependency documentation links and third-party license notices. Put licensing attribution in dedicated license files, not operational guides.
- Do not invent project history, capabilities, or dependencies.

## Branch names

Use descriptive prefixes such as `docs/`, `fix/`, `feat/`, `test/`, or `chore/`. Do not use `codex/` or `claude/`.

## Commit authorship

Author every commit as me, not under an assistant's identity. Before committing, set the repository's Git `user.name` and `user.email` to the name and GitHub noreply address (`<id>+<login>@users.noreply.github.com`) that my own commits in this repository use. Do not add a `Co-Authored-By` trailer that credits an assistant. Never rewrite existing history to change authors.

## Audience separation

Keep editorial rules, assistant instructions, branch-naming preferences, and collaboration conventions in this file. Reader-facing documentation must explain the repository and its usage, not our writing process. Apply the requested voice naturally; do not explain that prose is written “in my voice”.

## Review findings

When a review of this repository finds something to fix, record each finding, or each group of findings that one change will fix, as an issue before or instead of fixing it silently. Each issue must pass the triage rules in `docs/ISSUE_LABELS.md`; in short, it must be:

- assigned to me;
- labelled with exactly one priority label, plus the type and area labels that fit;
- placed in the open milestone with the earliest due date;
- given a `## Planning` section with a `- Start date: YYYY-MM-DD (Europe/Rome)` line and a
  `- Target end date: YYYY-MM-DD (Europe/Rome)` line, the end date earlier than that milestone's due date.

Name prerequisites in a *Dependencies* section when there are any; it is optional.

Every other issue you open meets the same rules, including the `## Planning` section with both dates.

Describe the finding with its file and line, the evidence, why it matters, and the proposed fix, so the issue can be resolved without the review that found it.

Close an issue only as the *Closing issues* section of `docs/ISSUE_LABELS.md` describes, and update any issue it blocks in the same pass.

## Proactive suggestions

Make these suggestions without waiting for me to ask.

- **Merging.** Tell me when a pull request is ready to merge, with a one-line reason. It is ready when CI is green on its final head, the Codex review state of that head is `completed` with no unresolved finding, every review thread is resolved, and the CHANGELOG has the entry the change needs. The release pull request also needs every issue of its milestone closed, the CHANGELOG section dated, and an Excel certification that `release.py evidence` binds to its head (`RELEASING.md`). If something is missing, say what. Never merge without my explicit go-ahead.
- **Compacting.** Tell me when it is a good moment for `/compact`: after a merge, at the end of an issue, before a change of topic, or when the context is nearly full. Each time, give the whole command, ready to paste, as `/compact Keep: <facts to keep> Drop: <details to drop>`. Keep the repository state (branch, open issues and pull requests, version), the decisions taken, the conventions to follow and the next step. Drop drafts, resolved conflicts, command output and finished explorations. Write it from the current session.
- **Model for an issue.** Before implementing an issue, analyse it and suggest Sonnet, Opus or Fable, with a one-line reason.
- **Session and sub-agent models.** Choose each sub-agent's model yourself, without asking. If another model would suit the main session better, ask me in one short question that names the model and the reason; I switch it with `/model`.

## Validation

Before pushing, run `python3 tools/verify.py --ci` and fix every finding. It runs every static check in one declared order (`--list` shows them) and needs Node.js, plus Ruff and mypy installed from `tools/requirements-quality-ci.txt`. Fix formatting drift with `python3 tools/reformat.py --write src/*.bas test/*.bas demo/*.bas addin/*.bas`.

Keep `tools/public_api_manifest.txt` in sync with the public `UI_*` API (`python3 tools/vba_api.py --write`). Code that changes VBA behaviour also needs `Test_EXCEL_UI_RunReleaseCertification` on a real Excel host; static checks cannot replace it.

## Static checks

Keep a check only when it caught a real problem in the last two releases or guards security, the public API or the Excel certification, and state that reason in the first line of its docstring. Do not add a check without naming the problem it would have caught.
