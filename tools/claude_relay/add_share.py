"""Подключить ещё одну папку окна чата (копия Tolubay-Passive у отдела/филиала без записи в Актпас).

python add_share.py <папка Tolubay-Passive или её claude-chat> <имя латиницей, напр. FTZ>
Дописывает shares.txt (порты — следующие свободные), кладёт ярлык «Claude relay <имя>» в «Автозагрузку»
и сразу запускает сторожа (start_share.py). Повторный запуск с тем же именем ничего не дублирует.
"""
import base64
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
LIST = HERE / "shares.txt"
BUSY = {8796, 8797, 8798, 8799}  # помощник, remote control, главный сторож и relay


def main():
    folder, name = Path(sys.argv[1]), sys.argv[2].upper()
    share = folder if folder.name == "claude-chat" else folder / "claude-chat"
    if not (share / "chat.ps1").exists():
        sys.exit(f"В {share} нет окна чата (chat.ps1) — скопируйте туда папку claude-chat из Актпаса.")
    rows = [r.split("|") for r in (LIST.read_text(encoding="utf-8").splitlines() if LIST.exists() else []) if r.count("|") == 3]
    row = next((r for r in rows if r[0] == name), None)
    if row is None:
        used = BUSY | {int(p) for r in rows for p in r[2:]}
        port = 8790
        while port in used or port + 1 in used:
            port += 2
        row = [name, str(share), str(port), str(port + 1)]
        rows.append(row)
        LIST.write_text("".join("|".join(r) + "\n" for r in rows), encoding="utf-8")
    pyw = str(Path(sys.executable).with_name("pythonw.exe"))
    args = f'-X utf8 "{HERE / "start_share.py"}" "{row[1]}" {row[0]} {row[2]} {row[3]}'
    ps = (f"$s=New-Object -ComObject WScript.Shell; $l=$s.CreateShortcut((Join-Path ([Environment]::GetFolderPath('Startup')) "
          f"'Claude relay {name}.lnk')); $l.TargetPath='{pyw}'; $l.Arguments='{args}'; $l.WorkingDirectory='{HERE}'; $l.Save()")
    subprocess.run(["powershell", "-NoProfile", "-EncodedCommand", base64.b64encode(ps.encode("utf-16-le")).decode()], check=True)
    subprocess.Popen([pyw, "-X", "utf8", str(HERE / "start_share.py"), row[1], row[0], row[2], row[3]], cwd=str(HERE))
    print(f"Подключено: {name} — {row[1]} (порты {row[2]}/{row[3]}), журнал %LOCALAPPDATA%\\TolubayClaudeRelay-{name}\\relay.log")


if __name__ == "__main__":
    main()
