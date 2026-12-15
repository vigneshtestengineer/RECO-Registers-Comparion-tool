"""
Build script for app.exe — auto-increments the minor version on every run.

    python build.py           # auto-increment  1.1 → 1.2
    python build.py 2.0       # set explicit version

Steps:
  1. Reads current __version__ from app.py
  2. Increments minor part automatically (or uses the version passed on the command line)
  3. Rewrites app.py in-place with the new version
  4. Runs:  pyinstaller --clean app.spec
"""

import re
import subprocess
import sys
from pathlib import Path

APP_PY = Path(__file__).parent / "app.py"


def read_version() -> str:
    text = APP_PY.read_text(encoding="utf-8")
    m = re.search(r'^__version__\s*=\s*["\']([^"\']+)["\']', text, re.MULTILINE)
    return m.group(1) if m else "1.0"


def bump_version(current: str) -> str:
    """Increment the minor (last numeric) component.  1.1 → 1.2,  1.9 → 1.10"""
    parts = current.rsplit(".", 1)
    if len(parts) == 2 and parts[1].isdigit():
        return f"{parts[0]}.{int(parts[1]) + 1}"
    # Fallback: append .1
    return f"{current}.1"


def write_version(new_ver: str):
    text = APP_PY.read_text(encoding="utf-8")
    updated = re.sub(
        r'^(__version__\s*=\s*)["\'][^"\']+["\']',
        lambda m: f'{m.group(1)}"{new_ver}"',
        text,
        flags=re.MULTILINE,
    )
    APP_PY.write_text(updated, encoding="utf-8")


def main():
    current = read_version()

    # Allow an explicit version override via command-line argument
    if len(sys.argv) > 1:
        new_ver = sys.argv[1].lstrip("vV")
    else:
        new_ver = bump_version(current)

    print(f"\n{'='*50}")
    print(f"  RECO Registers Comparison Tool — Build")
    print(f"{'='*50}")
    print(f"  Current version : v{current}")
    print(f"  New version     : v{new_ver}")
    print()

    write_version(new_ver)

    print("  Running PyInstaller...")
    print(f"{'='*50}\n")

    result = subprocess.run(
        [sys.executable, "-m", "PyInstaller", "--clean", "app.spec"],
        cwd=str(Path(__file__).parent),
    )

    print(f"\n{'='*50}")
    if result.returncode == 0:
        print(f"  Build SUCCESS — dist/app.exe  (v{new_ver})")
    else:
        print(f"  Build FAILED   (exit code {result.returncode})")
        # Revert version bump if build failed
        write_version(current)
        print(f"  Version reverted to v{current}")
    print(f"{'='*50}\n")

    sys.exit(result.returncode)


if __name__ == "__main__":
    main()
