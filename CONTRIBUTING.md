# Contributing

Thanks for helping. Bug reports, new checks, fixes in the instructions and new eval scenarios are all welcome.

For a security problem, do not open an issue: follow [SECURITY.md](SECURITY.md). Everyone taking part follows the [code of conduct](CODE_OF_CONDUCT.md).

## Before you start

- For a bug, open an issue with the input file or JSON that reproduces it and the full report from the script (the `OK`, `WARN`, `ERR` lines and the `Result:` line).
- For a new skill, a new command or a change in the JSON formats, open an issue first and describe the case. A short talk saves a rewrite.
- A small fix (a typo, a wrong message, a missing check) can go straight to a pull request.

## Setup

You need Python 3.9 or newer.

```bash
git clone https://github.com/Arr41T3kt0R/pm-kit.git
cd pm-kit
python3 -m pip install -r skills/pptx-deck/requirements.txt -r skills/pm-kit/requirements.txt
./install.sh --link    # the installed skills point to this folder while you work
```

## Checks before a pull request

```bash
python3 -m unittest discover -s tests
python3 skills/pm-kit/scripts/pm.py plan build skills/pm-kit/examples/plan.json -o /tmp/Plan.xlsx
python3 skills/pptx-deck/scripts/deck.py build skills/pptx-deck/examples/example.json -o /tmp/example.pptx
```

All tests pass, and both builds end with `Result: errors 0`. If you changed a SKILL.md or a script message, also run the scenarios through a harness you have:

```bash
python3 evals/run.py --harness claude
```

`--harness codex` and `--harness opencode` work too; `--model` picks the model.

## Rules of the kit

Read [docs/DESIGN.md](docs/DESIGN.md) first. The rules that reviews check most often:

1. **The model writes only JSON.** Layout, font sizes, cell formatting and checks live in the scripts, not in the instructions.
2. **Every problem is text with an address.** A new check reports `WARN` or `ERR` with a JSON path (`tasks[3].end`) and a list of fixes, so a model without vision can act on it.
3. **No invented numbers.** Source values come from the sources; totals and slices are calculated by the script and checked against them.
4. **No overwrites.** A file the user may have edited gets a new `_vN` version next to it.
5. **Route by what the agent can do,** not by how strong the model is: "can open images", "has a Google connector", "has PowerPoint or LibreOffice".
6. **Nothing goes outside without a "yes":** emails stay drafts, uploads ask first.

## Releases

A release bumps `version` in `.claude-plugin/plugin.json` and in the `pm-kit` entry of `.claude-plugin/marketplace.json` (Claude Code updates the plugin only when the version changes), then gets a tag `vX.Y.Z` and a GitHub release.

## Pull requests

- One pull request, one change. Keep the diff small and leave unrelated code alone.
- A new check or a fixed bug comes with a test in `tests/`.
- Update the SKILL.md, `references/` and `docs/DESIGN.md` if you change behavior, a command or a JSON format.
- The scripts add labels in English and Russian. If you add a label, add both.
- Example data stays fictional and neutral, like the Harbor Bikes examples.
- Python code works on 3.9 and uses only the standard library, `openpyxl`, `python-pptx` and the optional PDF readers the kit already supports. A new dependency needs a reason in the pull request.

By contributing, you agree that your work is released under the [MIT License](LICENSE).
