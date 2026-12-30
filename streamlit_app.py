import runpy, pathlib
target = pathlib.Path(__file__).resolve().parent / "TomaFisicaApp.py"
runpy.run_path(str(target), run_name="__main__")
