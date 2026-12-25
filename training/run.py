"""Set up the training environment once, then run a script in it.

    python run.py train.py [options]      train
    python run.py use.py [options]        use the finished model

Needs only Python 3.10+; everything else is installed into ".venv" next to
this folder, so nothing on the computer is changed.
"""
import hashlib
import os
import shutil
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
ENV = HERE.parent / ".venv"
PYTHON = ENV / ("Scripts/python.exe" if os.name == "nt" else "bin/python")
# On Windows "pip install torch" gives a CPU-only build, so an NVIDIA card
# needs PyTorch's own index. Pick another from https://pytorch.org if this one
# does not suit your card.
CUDA_INDEX = os.environ.get("TORCH_INDEX",
                            "https://download.pytorch.org/whl/cu132")


def prepare() -> None:
    wanted = (HERE / "requirements.txt").read_text(encoding="utf-8")
    stamp = ENV / f"ready-{hashlib.sha256(wanted.encode()).hexdigest()[:12]}"
    if stamp.exists():
        return
    print("First run: installing PyTorch and Transformers. This downloads "
          "2 to 6 GB and can take a while.", flush=True)
    if not PYTHON.exists():
        subprocess.check_call([sys.executable, "-m", "venv", str(ENV)])
    pip = [str(PYTHON), "-m", "pip", "install", "--disable-pip-version-check"]
    if os.name == "nt" and shutil.which("nvidia-smi"):
        subprocess.check_call(pip + ["torch", "--index-url", CUDA_INDEX])
    subprocess.check_call(pip + ["-r", str(HERE / "requirements.txt")])
    stamp.write_text("ok")


def main() -> int:
    if len(sys.argv) < 2:
        print(__doc__)
        return 2
    if sys.version_info < (3, 10):
        print("Python 3.10 or newer is needed: https://www.python.org")
        return 2
    try:
        prepare()
    except subprocess.CalledProcessError as exc:
        print(f"Setting up failed (exit code {exc.returncode}). Check the "
              f"internet connection and free disk space, then try again.")
        return exc.returncode
    return subprocess.call(
        [str(PYTHON), "-u", str(HERE / sys.argv[1])] + sys.argv[2:], cwd=HERE,
        env={"HF_HUB_DISABLE_TELEMETRY": "1", **os.environ})


if __name__ == "__main__":
    raise SystemExit(main())
