# personal-office-code

Private code and automations for Riley's Personal Office. On Riley's PC this repository lives in `C:\00_Personal Office\60_Code`.

## What goes here
Tools that make the consulting practice and the office run smoothly, for example client intake, engagement tracking, time and billing, report templates, and data cleanup or reconciliation scripts.

## Layout
- `tools/`: one subfolder per tool or automation, each with its own README.
- `shared/`: helpers used by more than one tool.
- `docs/`: notes on how things work and how to run them.

## Rules
- **No real data in this repository.** Client, municipal and personal financial data stay in their own folders in the Personal Office, never in Git. Use made-up sample data for tests.
- **No secrets.** Passwords, API keys and tokens go in a local `.env` file, which Git ignores.
- **Changes go through a branch.** Work happens on a branch; it reaches `main` (production) only after Riley approves.
