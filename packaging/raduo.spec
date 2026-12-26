# Builds the packaged program in dist/RaDUO:
#   RaDUO        the window
#   raduo-cli    the same program for the command line
#
#   pip install -r requirements.txt faster-whisper pyinstaller
#   pyinstaller packaging/raduo.spec
import re
import sys
from pathlib import Path

from PyInstaller.utils.hooks import collect_dynamic_libs

ROOT = Path(SPECPATH).parent                                     # noqa: F821
SCRIPT = ROOT / "radio_dataset.py"
WINDOWS = sys.platform.startswith("win")
ICON = str(ROOT / "assets" / "raduo.ico") if WINDOWS else None


def constant(name):
    text = SCRIPT.read_text(encoding="utf-8")
    return re.search(rf'^{name} = "([^"]+)"', text, re.M).group(1)


def details(file_name):
    """What Windows shows under Properties > Details."""
    if not WINDOWS:
        return None
    from PyInstaller.utils.win32 import versioninfo as v
    version = constant("APP_VERSION").lstrip("Vv")
    numbers = tuple((list(map(int, re.findall(r"\d+", version)))
                     + [0, 0, 0, 0])[:4])
    return v.VSVersionInfo(
        ffi=v.FixedFileInfo(filevers=numbers, prodvers=numbers),
        kids=[v.StringFileInfo([v.StringTable("040904B0", [
                  v.StringStruct("CompanyName", constant("APP_AUTHOR")),
                  v.StringStruct("FileDescription", constant("APP_NAME")),
                  v.StringStruct("FileVersion", version),
                  v.StringStruct("OriginalFilename", file_name),
                  v.StringStruct("ProductName", "RaDUO"),
                  v.StringStruct("ProductVersion", version)])]),
              v.VarFileInfo([v.VarStruct("Translation", [0x0409, 1200])])])


a = Analysis(                                                    # noqa: F821
    [str(SCRIPT)],
    datas=[(str(ROOT / "training"), "training"),
           (str(ROOT / "assets"), "assets"),
           (str(ROOT / "source" / "stations.json"), "source"),
           *((str(ROOT / f"{name}.md"), ".")
             for name in ("DISCLAIMER", "TERMS", "PRIVACY"))],
    binaries=collect_dynamic_libs("ctranslate2"),
    # imported only if present, and RaDUO does not need them. The free model
    # gets its audio from FFmpeg, so PyAV and the ONNX runtime can stay out
    # (110 MB); see _load_local_model
    excludes=["PIL", "lxml", "pandas", "torch", "IPython", "av", "onnxruntime",
              "hf_xet", "transformers", "tensorflow"],
)
a.datas = [entry for entry in a.datas if "__pycache__" not in entry[0]
           and not entry[0].endswith(".onnx")]
pyz = PYZ(a.pure)                                                # noqa: F821


def program(name, console):
    return EXE(                                                  # noqa: F821
        pyz, a.scripts, exclude_binaries=True, name=name, console=console,
        icon=ICON, version=details(f"{name}.exe"), upx=False)


COLLECT(program("RaDUO", False), program("raduo-cli", True),     # noqa: F821
        a.binaries, a.datas, name="RaDUO", upx=False)
