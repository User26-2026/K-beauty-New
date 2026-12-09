"""Собирает пакет для обычного Claude (Projects) и Cowork в outputs/claude_projects/.

- instructions/<проект>.md — инструкции проекта (своё + общие правила);
- skills/<скил>.zip — каждый скил отдельным архивом для Settings → Skills;
- kbeauty-agent-plugin.zip — плагин Cowork;
- K-beauty_Claude_пакет.zip — инструкции и скилы папками (без вложенных zip).
"""
import shutil, subprocess, sys, zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "cowork" / "claude_projects"
OUT = ROOT / "outputs" / "claude_projects"

if OUT.exists():
    shutil.rmtree(OUT)
(OUT / "instructions").mkdir(parents=True)
(OUT / "skills").mkdir()

common = (SRC / "_common.md").read_text(encoding="utf-8")
for f in sorted(SRC.glob("[0-9]_*.md")):
    text = f.read_text(encoding="utf-8").rstrip() + "\n\n" + common
    (OUT / "instructions" / f.name).write_text(text, encoding="utf-8")

for d in sorted((ROOT / ".claude" / "skills").iterdir()):
    if not (d / "SKILL.md").exists():
        continue
    with zipfile.ZipFile(OUT / "skills" / f"{d.name}.zip", "w", zipfile.ZIP_DEFLATED) as z:
        for p in sorted(d.rglob("*")):
            if p.is_file():
                z.write(p, f"{d.name}/{p.relative_to(d)}")

subprocess.run([sys.executable, str(ROOT / "tools" / "build_cowork_plugin.py")], check=True)
shutil.copy(ROOT / "outputs" / "cowork" / "kbeauty-agent-plugin.zip", OUT)
shutil.copy(SRC / "README.md", OUT / "КАК_НАСТРОИТЬ.md")

bundle = OUT / "K-beauty_Claude_пакет.zip"
with zipfile.ZipFile(bundle, "w", zipfile.ZIP_DEFLATED) as z:
    for p in sorted(OUT.rglob("*")):
        if p.is_file() and p.suffix != ".zip":
            z.write(p, p.relative_to(OUT))
    # скилы — папками, без вложенных zip
    for d in sorted((ROOT / ".claude" / "skills").iterdir()):
        for p in sorted(d.rglob("*")):
            if p.is_file():
                z.write(p, f"skills/{d.name}/{p.relative_to(d)}")
print("Готово:", OUT)
