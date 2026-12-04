"""
Simple file system check
------------------------
Shows total/used/free space for one or more paths and flags any that are
above a usage threshold. Works on Windows and Linux, standard library only.

Usage:
    python fs_check.py                      # checks C:\\ (Windows) or / (Linux)
    python fs_check.py C:\\ D:\\            # check specific drives
    python fs_check.py /  /var /home -t 80  # custom warning threshold (%)
"""

import argparse
import os
import shutil
import sys


def gb(n):
    return n / (1024 ** 3)


def check(path, threshold):
    if not os.path.exists(path):
        print(f"{path:<15} NOT FOUND")
        return False

    total, used, free = shutil.disk_usage(path)
    pct = used / total * 100
    status = "WARNING" if pct >= threshold else "OK"
    print(f"{path:<15} total {gb(total):8.1f} GB   used {gb(used):8.1f} GB   "
          f"free {gb(free):8.1f} GB   {pct:5.1f}%   {status}")
    return status == "OK"


def main():
    default = "C:\\" if os.name == "nt" else "/"
    ap = argparse.ArgumentParser(description="Simple file system usage check")
    ap.add_argument("paths", nargs="*", default=[default])
    ap.add_argument("-t", "--threshold", type=float, default=85,
                    help="warn if usage %% is at or above this (default 85)")
    args = ap.parse_args()

    results = [check(p, args.threshold) for p in args.paths]
    sys.exit(0 if all(results) else 1)   # non-zero exit if any problem


if __name__ == "__main__":
    main()
