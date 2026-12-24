# AGENTS.md — Allo Recurring Task Tracker

Working rules for agents and humans in this repository. Read before touching
anything. Sections have stable anchors — cite them in review ("violates §2.1")
instead of pasting prose.

### §2.3 Push / PR flow

- Branch off `main` → Conventional Commit
  (`feat|fix|docs|test|refactor|ci|chore(scope):`) → push → `gh pr create`
  → wait for CI + CodeRabbit review → fix findings → merge
  (`--squash --delete-branch`).
- Never push straight to `main`; a direct push skips CodeRabbit and CI.
- Bounded waits: `gh pr checks --watch`, ≤2 repolls, 1 rerun for infra
  flakes — then stop and report.

## §3 Output

- Commits: Conventional Commits, focus on why.
- PRs: summary + test plan (see `.github/pull_request_template.md`).
- Behaviour changes to `Code.gs` → update `SOLUTION.md` and the relevant
  test in the same change.
