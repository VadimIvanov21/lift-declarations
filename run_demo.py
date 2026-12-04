"""
Полный прогон на демо-данных одной командой:  python run_demo.py

1) создаёт выдуманные выгрузки и выдуманный реестр (demo/make_demo_data.py);
2) по очереди выполняет все ноутбуки src/01 … src/12 и сохраняет их вместе с результатами.
Ноутбуки всегда используют локальный синтетический API и не обращаются к рабочему реестру.
"""
import subprocess
import sys
from pathlib import Path

import nbformat
from nbclient import NotebookClient

ROOT = Path(__file__).resolve().parent
for d in ["raw", "interim", "out"]:
    (ROOT / d).mkdir(exist_ok=True)

subprocess.run([sys.executable, str(ROOT / "demo" / "make_demo_data.py")], check=True)
for path in sorted((ROOT / "src").glob("[0-9][0-9]_*.ipynb")):
    print("▶", path.name, flush=True)
    nb = nbformat.read(path, as_version=4)
    for i, cell in enumerate(nb.cells):
        cell.setdefault("id", f"{path.stem}-{i}")
    NotebookClient(nb, timeout=1800, kernel_name="python3", resources={"metadata": {"path": str(path.parent)}}).execute()
    nbformat.write(nb, path)
print("готово: итоговая база и сводные — в out/, графики — в docs/img/")
