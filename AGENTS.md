# Agent instructions

Guidance for coding agents working in `html2pptx-cli`.

## Project

Convert deck-shaped HTML (`#stage` 1280×720, `.slide` sections) to editable 16:9 PowerPoint. See [README.md](README.md) and [docs/input-contract.md](docs/input-contract.md).

## Commands

```bash
npm run build          # compile TypeScript
npm run typecheck      # tsc --noEmit
npm run test:unit      # fast tests (no browser)
npm test               # full suite (needs Playwright, LibreOffice for some tests)
```

Pre-commit runs typecheck and unit tests on staged TS changes.

## Git workflow

**Commit as you go.** Do not accumulate large uncommitted diffs across a session.

- After each logical unit of work completes and relevant tests pass, create a commit immediately.
- Do not wait for the user to ask — incremental commits during agent work are expected and required.
- Use [Conventional Commits](https://www.conventionalcommits.org/): `feat:`, `fix:`, `test:`, `refactor:`, `docs:`, etc.
- Keep commits focused: one concern per commit when practical.
- Never update git config. Do not force-push to `main`/`master`.
- Do not commit secrets (`.env`, credentials).

Example rhythm: implement a mapper → run affected tests → commit → move to the next piece.
