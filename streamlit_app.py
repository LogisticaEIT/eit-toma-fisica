from pathlib import Path
import runpy

target = Path(__file__).resolve().parent / "TomaFisicaApp_v9_16.py"
runpy.run_path(str(target), run_name="__main__")
