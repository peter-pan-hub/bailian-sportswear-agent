import subprocess
from pathlib import Path

skills_base = Path(r'D:\panze（用户分身）\user\trae\.trae\skills')
target_dir = skills_base / '数据采集'
cli_path = r'C:\Users\panze\.skillhub\skills_store_cli.py'

new_skills = [
    'industry-stock-tracker',
    'jx76-industry-insight',
    'business-writing',
    'market-research-agent',
]

for skill in new_skills:
    cmd = ['python', cli_path, '--dir', str(target_dir), 'install', skill]
    print(f'Installing {skill}...')
    try:
        result = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
        if result.returncode == 0:
            print(f'  ✓ {skill}')
        else:
            print(f'  ✗ {skill} failed')
    except Exception as e:
        print(f'  ✗ {skill} error: {e}')

print('\nDone!')