"""
Varioskan Analysis GUI - Entry Point
=====================================
Launches the Varioskan plate reader analysis GUI.
Auto-installs required packages on first run.

When frozen (.exe), also supports:
    VarioskanAnalyzer.exe --run-script <script_name>
to execute analysis scripts in a child process.
"""

import subprocess
import sys
import importlib
import os
import runpy

# Packages required at runtime: (import_name, pip_name)
REQUIRED_PACKAGES = [
    ("customtkinter", "customtkinter"),
    ("pandas", "pandas"),
    ("numpy", "numpy"),
    ("openpyxl", "openpyxl"),
    ("python_calamine", "python-calamine"),
    ("matplotlib", "matplotlib"),
    ("scipy", "scipy"),
    # olefile is needed by gui.xls_string_reader to recover string cells from
    # legacy Varioskan .xls files (calamine drops them silently).
    ("olefile", "olefile"),
]


def check_and_install():
    """Check for required packages and install any that are missing."""
    missing = []
    for import_name, pip_name in REQUIRED_PACKAGES:
        try:
            importlib.import_module(import_name)
        except ImportError:
            missing.append(pip_name)

    if not missing:
        return True

    print("=" * 60)
    print("  Varioskan Analyzer - First-Time Setup")
    print("=" * 60)
    print(f"\nInstalling {len(missing)} missing package(s):")
    for pkg in missing:
        print(f"  - {pkg}")
    print()

    try:
        subprocess.check_call(
            [sys.executable, "-m", "pip", "install"] + missing,
            stdout=sys.stdout,
            stderr=sys.stderr,
        )
        print("\nAll packages installed successfully.\n")
        return True
    except subprocess.CalledProcessError as e:
        print(f"\nError installing packages: {e}")
        print("Please install manually:  pip install " + " ".join(missing))
        input("Press Enter to exit...")
        return False


def get_scripts_dir():
    """Return the directory containing the analysis scripts.

    Works both when running from source and when frozen by PyInstaller.
    """
    if getattr(sys, "frozen", False):
        # PyInstaller --onedir: scripts are bundled next to the .exe
        return sys._MEIPASS
    return os.path.dirname(os.path.abspath(__file__))


def run_script(script_name):
    """Execute an analysis script by name (used in --run-script mode)."""
    scripts_dir = get_scripts_dir()
    script_path = os.path.join(scripts_dir, script_name)
    if not os.path.isfile(script_path):
        print(f"ERROR: Script not found: {script_path}")
        sys.exit(1)

    # Change to scripts dir so relative imports inside the script work
    os.chdir(scripts_dir)
    if scripts_dir not in sys.path:
        sys.path.insert(0, scripts_dir)

    runpy.run_path(script_path, run_name="__main__")


def main():
    """Entry point: install packages if needed, then launch the GUI."""
    # Handle --run-script mode (used by frozen exe to run analysis scripts)
    if len(sys.argv) >= 3 and sys.argv[1] == "--run-script":
        run_script(sys.argv[2])
        return

    # Only check packages when running from source (not bundled .exe)
    if not getattr(sys, "frozen", False):
        if not check_and_install():
            sys.exit(1)

    # Ensure we're in the Scripts directory for relative imports
    script_dir = get_scripts_dir()
    os.chdir(script_dir)
    if script_dir not in sys.path:
        sys.path.insert(0, script_dir)

    from gui.app import VarioskanApp
    app = VarioskanApp()
    app.mainloop()


if __name__ == "__main__":
    main()
