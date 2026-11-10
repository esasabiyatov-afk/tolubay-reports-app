"""Второй (третий…) сторож relay для другой папки окна чата — у каждой свои порты-замки и рабочая папка.

Нужен, когда у сотрудников нет права записи в общую claude-chat (Актпас) и окно чата скопировано в свою папку.
Запуск (ярлык в «Автозагрузке»): pythonw start_share.py <папка claude-chat> <имя> <порт сторожа> <порт relay>
Например: ... start_share.py "R:\\Банк\\...\\Отдел вкладных операций\\Tolubay-Passive\\claude-chat" OVO 8790 8791
Журнал — %LOCALAPPDATA%\\TolubayClaudeRelay-<имя>\\relay.log.
"""
import os
import runpy
import sys
from pathlib import Path

share, name, sup_port, relay_port = sys.argv[1:5]
os.environ["TOLUBAY_WORK"] = str(Path(os.environ.get("LOCALAPPDATA", ".")) / ("TolubayClaudeRelay-" + name))
os.environ["TOLUBAY_SUP_PORT"] = sup_port
os.environ["TOLUBAY_RELAY_PORT"] = relay_port
sys.argv = [str(Path(__file__).with_name("supervisor.py")), share]
runpy.run_path(sys.argv[0], run_name="__main__")
