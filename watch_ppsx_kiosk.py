#!/usr/bin/env python3
"""Kiosk watcher for automatically running the latest .ppsx slideshow.

Usage:
    python watch_ppsx_kiosk.py --watch-dir "\\\\server\\share" [--interval 5] [--powerpnt "C:\\Program Files\\Microsoft Office\\root\\Office16\\POWERPNT.EXE"]

The script watches a folder and whenever a new or updated .ppsx file appears, it will
stop the currently running slideshow (if any) and start the latest one.

This is intended for a Windows kiosk where a remote folder is updated with a new
slide deck.

The default launcher uses PowerPoint (/s), but if PowerPoint is not available it will
fall back to opening the file with the default handler (os.startfile).
"""

from __future__ import annotations

import argparse
import datetime
import logging
import os
import subprocess
import sys
import time
from pathlib import Path
from typing import Optional, Tuple


def find_powerpoint_executable() -> Optional[Path]:
    """Try to guess the path to POWERPNT.EXE on common Office install locations."""
    candidates = [
        # Office 365 / 2019 / 2021
        r"C:\Program Files\Microsoft Office\root\Office16\POWERPNT.EXE",
        r"C:\Program Files (x86)\Microsoft Office\root\Office16\POWERPNT.EXE",
        # Office 2016
        r"C:\Program Files\Microsoft Office\Office16\POWERPNT.EXE",
        r"C:\Program Files (x86)\Microsoft Office\Office16\POWERPNT.EXE",
        # Office 2013
        r"C:\Program Files\Microsoft Office\Office15\POWERPNT.EXE",
        r"C:\Program Files (x86)\Microsoft Office\Office15\POWERPNT.EXE",
        # Office 2010
        r"C:\Program Files\Microsoft Office\Office14\POWERPNT.EXE",
        r"C:\Program Files (x86)\Microsoft Office\Office14\POWERPNT.EXE",
    ]

    for candidate in candidates:
        p = Path(candidate)
        if p.is_file():
            return p

    return None


def get_latest_ppsx(watch_dir: Path) -> Optional[Tuple[Path, float]]:
    """Return (latest_file, mtime) for .ppsx files inside watch_dir or None if none found.

    Office lock/temp files (prefixed with ~$) are intentionally excluded so that
    the lock file PowerPoint creates when it opens a .ppsx does not trigger a
    spurious restart loop.
    """
    if not watch_dir.is_dir():
        return None

    latest_file: Optional[Path] = None
    latest_mtime = 0.0

    for p in watch_dir.iterdir():
        # Skip Office temporary/lock files such as ~$filename.ppsx
        if p.name.startswith("~$"):
            continue
        if p.is_file() and p.suffix.lower() == ".ppsx":
            try:
                mtime = p.stat().st_mtime
            except OSError:
                continue
            if mtime > latest_mtime:
                latest_mtime = mtime
                latest_file = p

    if latest_file is None:
        return None

    return latest_file, latest_mtime


def run_slideshow(path: Path, powerpnt: Optional[Path] = None) -> Optional[subprocess.Popen]:
    """Start the slideshow. Returns the process or None if launched via os.startfile."""
    if powerpnt is not None and powerpnt.is_file():
        # Use PowerPoint's command line for slideshow mode (/s)
        logging.info("Starting slideshow via PowerPoint: %s", powerpnt)
        args = [str(powerpnt), "/s", str(path)]
        try:
            return subprocess.Popen(args, close_fds=True)
        except Exception as e:
            logging.warning("Failed to start PowerPoint slideshow (%s); falling back to os.startfile: %s", e, path)

    # Fall back to the system default handler.
    try:
        logging.info("Opening slideshow with default application: %s", path)
        os.startfile(str(path))
        return None
    except Exception as e:
        logging.exception("Unable to open slideshow (%s)", e)
        return None


def kill_powerpoint() -> None:
    """Kill running PowerPoint processes (if any)."""
    logging.info("Stopping any existing PowerPoint instances...")
    # Using taskkill to cleanly stop any running PowerPoint slideshows.
    subprocess.run(["taskkill", "/IM", "POWERPNT.EXE", "/F"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def parse_args(argv=None):
    parser = argparse.ArgumentParser(
        description="Watch a folder for .ppsx files and automatically show the latest slideshow in kiosk mode."
    )
    parser.add_argument(
        "--watch-dir",
        required=True,
        help="Folder to watch (can be a UNC path).",
    )
    parser.add_argument(
        "--interval",
        type=float,
        default=5.0,
        help="Polling interval in seconds (default: 5).",
    )
    parser.add_argument(
        "--powerpnt",
        default=None,
        help="Optional path to POWERPNT.EXE to use /s slideshow mode.",
    )
    parser.add_argument(
        "--no-kill",
        action="store_true",
        help="Do not kill existing PowerPoint instances when starting a new slideshow.",
    )
    parser.add_argument(
        "--log",
        default=None,
        help="Optional log file path.",
    )
    parser.add_argument(
        "--verbose",
        action="store_true",
        help="Enable debug logging.",
    )

    return parser.parse_args(argv)


def main(argv=None):
    args = parse_args(argv)

    log_level = logging.DEBUG if args.verbose else logging.INFO
    handlers = [logging.StreamHandler(sys.stdout)]
    if args.log:
        handlers.append(logging.FileHandler(args.log, encoding="utf-8"))

    logging.basicConfig(
        level=log_level,
        format="%(asctime)s [%(levelname)s] %(message)s",
        handlers=handlers,
    )

    watch_dir = Path(args.watch_dir)
    if not watch_dir.exists():
        logging.error("Watch directory does not exist: %s", watch_dir)
        return 1

    powerpnt_path: Optional[Path]
    if args.powerpnt:
        powerpnt_path = Path(args.powerpnt)
        if not powerpnt_path.is_file():
            logging.error("Specified PowerPoint executable not found: %s", powerpnt_path)
            powerpnt_path = None
    else:
        powerpnt_path = find_powerpoint_executable()
        if powerpnt_path:
            logging.info("Detected PowerPoint executable at %s", powerpnt_path)
        else:
            logging.info("PowerPoint executable not detected; falling back to default app handler.")

    # Track the currently-playing file by name and mtime.
    # We only react when BOTH the resolved file name AND mtime have genuinely
    # changed, which avoids re-triggering on each polling tick.
    current_file: Optional[Path] = None
    current_mtime: float = 0.0

    logging.info("Watching %s for .ppsx files (interval %.1fs)", watch_dir, args.interval)

    try:
        while True:
            result = get_latest_ppsx(watch_dir)

            if result is not None:
                latest_file, mtime = result

                # Determine whether we need to (re)launch:
                #   - First run: current_file is None
                #   - Different file pasted in (new name)
                #   - Same filename but mtime increased by > 2 s (file replaced/overwritten)
                #     We use a 2-second grace period to avoid reacting to minor timestamp
                #     noise on network shares.
                new_file = current_file is None or latest_file.name != current_file.name
                updated_file = (
                    not new_file
                    and latest_file.name == current_file.name
                    and mtime > current_mtime + 2.0
                )

                if new_file or updated_file:
                    if new_file:
                        logging.info("New slideshow detected: %s", latest_file.name)
                    else:
                        logging.info("Slideshow file updated: %s", latest_file.name)

                    if not args.no_kill:
                        kill_powerpoint()

                    run_slideshow(latest_file, powerpnt=powerpnt_path)
                    current_file = latest_file
                    current_mtime = mtime
                else:
                    logging.debug("No change detected (current: %s)", current_file.name if current_file else "none")
            else:
                logging.debug("No .ppsx files found in %s", watch_dir)

            time.sleep(args.interval)

    except KeyboardInterrupt:
        logging.info("Shutting down (keyboard interrupt).")
        return 0


if __name__ == "__main__":
    raise SystemExit(main())