"""Собирает плагин для Claude Desktop Cowork из .claude/skills и cowork/.

Структура zip:
  .claude-plugin/plugin.json
  skills/<имя>/SKILL.md      — копия .claude/skills
  commands/<имя>.md          — копия cowork/commands
  README.md                  — cowork/README_COWORK.md

Запуск: python3 tools/build_cowork_plugin.py
Результат: outputs/cowork/kbeauty-agent-plugin.zip
"""
import json
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SKILLS = ROOT / '.claude' / 'skills'
COWORK = ROOT / 'cowork'
OUT = ROOT / 'outputs' / 'cowork' / 'kbeauty-agent-plugin.zip'


def main():
    manifest = json.loads((COWORK / 'plugin.json').read_text(encoding='utf-8'))
    OUT.parent.mkdir(parents=True, exist_ok=True)
    n_skills = n_cmds = 0
    with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('.claude-plugin/plugin.json',
                   json.dumps(manifest, ensure_ascii=False, indent=2))
        for f in sorted(SKILLS.rglob('*')):
            if f.is_file():
                z.write(f, 'skills/' + f.relative_to(SKILLS).as_posix())
                n_skills += f.name == 'SKILL.md'
        for f in sorted((COWORK / 'commands').glob('*.md')):
            z.write(f, 'commands/' + f.name)
            n_cmds += 1
        z.write(COWORK / 'README_COWORK.md', 'README.md')
    print(f'{OUT.relative_to(ROOT)}: {n_skills} скилов, {n_cmds} команд, '
          f'версия {manifest["version"]}')


if __name__ == '__main__':
    main()
