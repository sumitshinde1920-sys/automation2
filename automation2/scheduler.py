"""
Automation Scheduler
====================
Runs the data cleaning pipeline on a schedule.
Cross-platform: works on Windows (Task Scheduler) and Linux/macOS (cron).

Usage
-----
  python scheduler.py                     # runs once immediately
  python scheduler.py --schedule daily    # runs every day at 06:00
  python scheduler.py --schedule hourly   # runs every hour
  python scheduler.py --schedule weekly   # runs every Monday at 06:00

Cron equivalent (Linux / macOS)
  0 6 * * *  cd /path/to/project && python scheduler.py
"""

import subprocess
import sys
import os
import time
import logging
import argparse
from datetime import datetime
from pathlib import Path

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
    handlers=[
        logging.FileHandler("pipeline.log"),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger(__name__)

PROJECT_DIR = Path(__file__).parent
PIPELINE_SCRIPT = PROJECT_DIR / "clean_and_report.py"

SCHEDULE_INTERVALS = {
    "hourly": 3600,
    "daily":  86400,
    "weekly": 604800,
}


def run_pipeline():
    log.info("=" * 55)
    log.info("Pipeline run started")
    start = time.time()
    try:
        result = subprocess.run(
            [sys.executable, str(PIPELINE_SCRIPT)],
            cwd=PROJECT_DIR,
            capture_output=True,
            text=True,
            timeout=300,
        )
        if result.returncode == 0:
            elapsed = time.time() - start
            log.info("Pipeline completed successfully in %.1fs", elapsed)
            for line in result.stdout.strip().splitlines():
                log.info("  %s", line)
        else:
            log.error("Pipeline FAILED (exit %s)", result.returncode)
            log.error(result.stderr)
    except subprocess.TimeoutExpired:
        log.error("Pipeline timed out after 300 seconds")
    except Exception as exc:
        log.error("Unexpected error: %s", exc)
    log.info("=" * 55)


def main():
    parser = argparse.ArgumentParser(description="Data pipeline scheduler")
    parser.add_argument(
        "--schedule",
        choices=["hourly", "daily", "weekly"],
        help="Run continuously on this schedule",
    )
    args = parser.parse_args()

    if args.schedule is None:
        run_pipeline()
        return

    interval = SCHEDULE_INTERVALS[args.schedule]
    log.info("Scheduler started — mode: %s (every %ds)", args.schedule, interval)
    while True:
        run_pipeline()
        next_run = datetime.fromtimestamp(time.time() + interval)
        log.info("Next run: %s", next_run.strftime("%Y-%m-%d %H:%M:%S"))
        time.sleep(interval)


if __name__ == "__main__":
    main()
