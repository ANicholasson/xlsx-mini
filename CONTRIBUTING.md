# Contributing

Thank you for considering it. The project is small on purpose, and so is this guide.

## Before you start

- A new feature: open an issue first and say what you want to write to a workbook; a short discussion saves a long pull request.
- A bug: a pull request with a failing test is welcome straight away. If an application showed a repair dialog, the bug-report form asks for what we need.

## Working on it

```sh
pnpm install
pnpm verify
```

`pnpm verify` runs everything the pull request checks run: format, lint, typecheck, boundaries, knip, the tests with the coverage floor, and the package checks. The pre-commit hook runs the staged subset. `AGENTS.md` and `CODING_STANDARDS.md` say how the code is shaped; `GLOSSARY.md` gives the words.

## Opening a pull request

- Title in Conventional Commits form, such as `fix: keep a trailing space in cell text`; it becomes the commit on `main`.
- A change users notice gets a changeset: `pnpm changeset`, pick patch or minor, write one line a reader of the changelog understands.
- A change to a golden fixture opens it in Excel, Numbers, Google Sheets and LibreOffice and records the result in `docs/compatibility.md`.
- The benchmark comment on the pull request shows what the change did to performance, measured against `main` on the same machine; changes inside five percent are noise.

## Review and merging

- Two bots review a pull request, Codex and Cursor Bugbot. Each finding gets an answer in the pull request: a fix, or the reason it is declined. After a push, the comment `@codex review` asks Codex for a review of the new head.
- Bugbot does not run on a pull request from dependabot. A bump of development dependencies merges on `pnpm verify` and the checks.
- Codex often asks for a changeset. A change no user notices (tests, benchmarks, documentation, tooling) has none, and the request is declined with that reason.
- The required checks are `lint`, `typecheck`, `build`, `validate`, the four `test` jobs and `title`. The benchmark comment is information: it blocks nothing, and a loss it shows is still yours to explain.
- A bump of the bundler changes the bytes of the writer's bundles, and the size test then fails on their digests. `pnpm digests:update` records the new ones in the same pull request, and the sizes stay inside the budgets of `docs/adr/0021-performance-baseline-and-budgets.md`. In any other pull request a changed digest means the writer changed.
- A pull request merges by squash, once the required checks pass and Bugbot has finished on the last commit.

Reviews are kind and concrete. If something is unclear, ask in the pull request.
