import argparse
import csv
import os
import subprocess
import sys
import time
from datetime import datetime

try:
    import psutil
except ImportError:
    psutil = None


def resource_snapshot():
    if not psutil:
        return {"handles": "", "memory_mb": "", "threads": "", "resource_error": "psutil not installed"}

    try:
        process = psutil.Process(os.getpid())
        handles = process.num_handles() if hasattr(process, "num_handles") else ""
        return {
            "handles": handles,
            "memory_mb": round(process.memory_info().rss / (1024 * 1024), 1),
            "threads": process.num_threads(),
            "resource_error": "",
        }
    except Exception as exc:
        return {"handles": "", "memory_mb": "", "threads": "", "resource_error": str(exc)}


def run_quick_test(timeout):
    started_at = time.time()
    try:
        result = subprocess.run(
            [sys.executable, "quick_test.py"],
            cwd=os.path.dirname(os.path.abspath(__file__)),
            capture_output=True,
            text=True,
            errors="replace",
            stdin=subprocess.DEVNULL,
            timeout=timeout,
        )
        output = "\n".join(part for part in (result.stdout, result.stderr) if part).strip()
        last_line = output.splitlines()[-1] if output else ""
        return result.returncode, round(time.time() - started_at, 2), last_line
    except subprocess.TimeoutExpired:
        return 124, round(time.time() - started_at, 2), f"timeout after {timeout}s"


def main():
    parser = argparse.ArgumentParser(description="Run repeated Outlook MAPI health checks and log timing/resources.")
    parser.add_argument("--cycles", type=int, default=12, help="Number of checks to run.")
    parser.add_argument("--interval", type=int, default=300, help="Seconds between checks.")
    parser.add_argument("--timeout", type=int, default=20, help="Seconds before one check is treated as timed out.")
    parser.add_argument("--output", default="mapi_durability_probe.csv", help="CSV output path.")
    args = parser.parse_args()

    fieldnames = [
        "cycle",
        "timestamp",
        "exit_code",
        "elapsed_seconds",
        "last_line",
        "handles",
        "memory_mb",
        "threads",
        "resource_error",
    ]

    output_exists = os.path.exists(args.output)
    with open(args.output, "a", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames)
        if not output_exists:
            writer.writeheader()

        for cycle in range(1, args.cycles + 1):
            exit_code, elapsed, last_line = run_quick_test(args.timeout)
            snapshot = resource_snapshot()
            row = {
                "cycle": cycle,
                "timestamp": datetime.now().isoformat(timespec="seconds"),
                "exit_code": exit_code,
                "elapsed_seconds": elapsed,
                "last_line": last_line,
                **snapshot,
            }
            writer.writerow(row)
            handle.flush()

            print(
                f"[{cycle}/{args.cycles}] exit={exit_code} elapsed={elapsed}s "
                f"handles={row['handles']} memory={row['memory_mb']}MB threads={row['threads']} :: {last_line}"
            )

            if cycle < args.cycles:
                time.sleep(args.interval)

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
