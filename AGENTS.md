# Agent instructions

Before answering or editing files in this repository:

1. Read `HANDOFF.md` for current state, confirmed matching rules, and counts.
2. Read `chat_history/transcript.md` for the full history of user requests and previous decisions.
3. Never overwrite `data/account_backup_original.xlsx`. All script paths are relative to the repository root.
4. After changing normalization rules in `scripts/apply_normalization.py`, run `python scripts/run_all.py` to rebuild `data/account.xlsx`.
