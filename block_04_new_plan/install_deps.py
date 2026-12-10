"""
Installs block pip dependencies into r14's persistent lib folder (/mnt/r14-os/app-module/lib).
"""
import os
import subprocess
import sys

LIB_PATH = r"/mnt/r14-os/app-module/lib"

PACKAGES = [
    ("requests", "2.32.3", []),
    ("python-dotenv", "1.0.1", []),
    ("openpyxl", "3.1.5", []),
    ("pydantic", "2.9.2", []),
    ("httpx", "0.27.0", []),
]

def main():
    if not os.path.isdir(LIB_PATH):
        print(f"Notice: {LIB_PATH} does not exist in this environment. Skipping.")
        return

    if not os.access(LIB_PATH, os.W_OK):
        print(f"Notice: {LIB_PATH} is not writable by this process. Skipping.")
        return

    print(f"\nInstalling dependencies into {LIB_PATH} ...\n")
    for package, version, extra_args in PACKAGES:
        spec = f"{package}=={version}" if version else package
        print(f"Installing {spec} ...")
        try:
            subprocess.check_call([
                sys.executable, "-m", "pip", "install",
                "--target", LIB_PATH,
                "--force-reinstall",
                "--only-binary=:all:",
                *extra_args,
                spec,
            ])
        except Exception as e:
            print(f"Warning: pip install for {spec} failed: {e}")

    print("Dependencies installation complete.")

if __name__ == "__main__":
    main()
