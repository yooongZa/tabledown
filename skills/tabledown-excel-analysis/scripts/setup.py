"""Prepare an isolated Python environment for the Tabledown Excel reader."""
import os
import shutil
import subprocess
import sys
import venv
from pathlib import Path

PACKAGES = ("openpyxl==3.1.5", "defusedxml==0.7.1", "et-xmlfile==2.0.0")


def prepare(folder):
    python = folder / ("Scripts/python.exe" if os.name == "nt" else "bin/python")
    marker = folder / ".tabledown-excel-analysis"
    check = [
        str(python), "-I", "-c",
        "import defusedxml, openpyxl\nassert openpyxl.DEFUSEDXML",
    ]
    try:
        folder.mkdir()
    except FileExistsError:
        if folder.is_symlink() or not marker.is_file() or not python.is_file():
            sys.exit(f"Cannot set up {folder}. Existing files were left unchanged.")
        subprocess.run(check, check=True)
    else:
        try:
            venv.create(folder, with_pip=True)
            subprocess.run(
                [str(python), "-I", "-m", "pip", "--isolated", "--disable-pip-version-check",
                 "install", "--only-binary=:all:", *PACKAGES],
                check=True,
            )
            subprocess.run(check, check=True)
            marker.touch()
        except BaseException:
            # Only remove the new directory created by this invocation.
            shutil.rmtree(folder, ignore_errors=True)
            raise
    return python


if __name__ == "__main__":
    if sys.version_info < (3, 10):  # noqa: UP036 - check the caller before creating a venv.
        sys.exit("Run setup with Python 3.10 or newer.")
    executable = prepare(Path(__file__).resolve().parents[1] / ".venv")
    print(f"Tabledown Excel reader ready with {executable}")
