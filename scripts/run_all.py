import subprocess
import sys
from pathlib import Path

scripts_dir = Path(__file__).resolve().parent
steps = [
    'apply_normalization.py',
    'update_reconciliation.py',
    'build_order_match.py',
]

for script in steps:
    print(f'Running {script}...')
    res = subprocess.run([sys.executable, str(scripts_dir / script)], check=False)
    if res.returncode != 0:
        sys.exit(res.returncode)

print('Done. Updated data/account.xlsx.')
