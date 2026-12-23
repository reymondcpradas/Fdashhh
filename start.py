"""Start the dashboard with project-local dependencies only."""
from pathlib import Path
import os
import subprocess
import sys
import sysconfig
import venv

ROOT = Path(__file__).resolve().parent
os.chdir(ROOT)
if sysconfig.get_config_var("Py_GIL_DISABLED") or sys.maxsize <= 2**32:
    sys.exit("Select a standard 64-bit Python installation (not free-threaded).")
if not (3, 11) <= sys.version_info[:2] <= (3, 14):
    sys.exit("Use standard Python 3.11 through 3.14.")
env = ROOT / (".palay-cp%d%d" % sys.version_info[:2])
python = env / ("Scripts/python.exe" if os.name == "nt" else "bin/python")
for key in ("PYTHONHOME", "PYTHONPATH", "PIP_TARGET", "PIP_PREFIX", "PIP_USER"):
    os.environ.pop(key, None)
os.environ["PIP_CONFIG_FILE"] = os.devnull
os.environ["PYTHONNOUSERSITE"] = "1"

def run(*args, check=True):
    return subprocess.run([str(python), "-I", *args], check=check).returncode

probe = """
import sys, sysconfig, pathlib
assert sys.prefix != sys.base_prefix
assert not sysconfig.get_config_var('Py_GIL_DISABLED')
import numpy, pandas, scipy.stats, streamlit, plotly.express, openpyxl, pyarrow
assert pathlib.Path(numpy.__file__).resolve().is_relative_to(pathlib.Path(sys.prefix).resolve())
assert numpy.sum([1, 2]) == 3
print('Python:', sys.executable, 'NumPy:', numpy.__version__)
"""
print("Dashboard environment:", env, flush=True)
try:
    first = not python.exists()
    if first:
        venv.EnvBuilder(with_pip=True).create(env)
    if first or run("-c", probe, check=False) != 0:
        print("Installing compatible binary packages. Please wait...", flush=True)
        run("-m", "pip", "--isolated", "install", "--no-cache-dir", "--upgrade", "pip")
        run("-m", "pip", "--isolated", "install", "--no-cache-dir", "--force-reinstall",
            "--only-binary=:all:", "-r", "requirements.txt")
        run("-m", "pip", "check")
        run("-c", probe)
    if "--check" not in sys.argv:
        run("-m", "streamlit", "run", "app.py", "--server.address=127.0.0.1")
except subprocess.CalledProcessError:
    sys.exit("Startup failed. Check the message above, your connection and the selected Python.")
except KeyboardInterrupt:
    pass
