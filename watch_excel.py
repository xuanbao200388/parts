from __future__ import annotations

import subprocess
import shutil
import time
from datetime import datetime
from pathlib import Path


BASE_DIR = Path(r"D:\OneDrive - Suntory Group\QNP_Master Data\Web App Inventory")
SOURCE_EXCEL = (
    Path(r"D:\OneDrive - Suntory Group\QNP_Master Data\QUERY")
    / "Query_Master Item Code.xlsx"
)
APP_EXCEL = BASE_DIR / "Query_Master Item Code.xlsx"
SYNC_SCRIPT = BASE_DIR / "sync_parts.py"
PARTS_JSON = BASE_DIR / "docs" / "parts.json"
PYTHON_LAUNCHER = Path(
    r"C:\Users\60015240\AppData\Local\Programs\Python\Launcher\py.exe"
)
GIT_EXE = Path(
    r"C:\Users\60015240\AppData\Local\Programs\Git\cmd\git.exe"
)
LOG_FILE = BASE_DIR / "excel_watch.log"
POLL_SECONDS = 60


def log(message: str) -> None:
    line = f"{datetime.now().isoformat(timespec='seconds')} {message}"
    print(line, flush=True)
    with LOG_FILE.open("a", encoding="utf-8") as log_file:
        log_file.write(line + "\n")


def run_git(*args: str) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        [str(GIT_EXE), "-C", str(BASE_DIR), *args],
        check=False,
        text=True,
        capture_output=True,
    )


def push_parts_if_changed() -> None:
    add = run_git("add", "docs/parts.json")
    if add.returncode != 0:
        log(f"Git add failed: {add.stderr.strip()}")
        return
    diff = subprocess.run(
        [str(GIT_EXE), "-C", str(BASE_DIR), "diff", "--cached", "--quiet"],
        check=False,
        text=True,
        capture_output=True,
    )
    if diff.returncode == 0:
        log("parts.json unchanged; no commit/push.")
        return
    if diff.returncode != 1:
        log(f"Git diff failed: {diff.stderr.strip()}")
        return
    commit = run_git("commit", "-m", "Update parts data")
    if commit.returncode != 0:
        log(f"Git commit failed: {commit.stderr.strip()}")
        return
    push = run_git("push", "origin", "main")
    if push.returncode != 0:
        log(f"Git push failed: {push.stderr.strip()}")
        return
    log("parts.json committed and pushed.")


def run_sync() -> None:
    result = subprocess.run(
        [
            str(PYTHON_LAUNCHER),
            str(SYNC_SCRIPT),
            "--excel",
            str(APP_EXCEL),
        ],
        check=False,
        text=True,
        capture_output=True,
    )
    output = (result.stdout or "").strip()
    error = (result.stderr or "").strip()
    combined = "\n".join(part for part in (output, error) if part)
    if combined:
        log(combined.replace("\n", " | "))
    if result.returncode != 0:
        log(f"Excel sync failed rc={result.returncode} {error}")
        return
    if "Dữ liệu không thay đổi" in combined:
        log("Excel data unchanged.")
        return
    if "Đã xuất" in combined:
        push_parts_if_changed()


def main() -> int:
    log(f"Excel watcher started; source={SOURCE_EXCEL}")
    last_signature = ""
    while True:
        try:
            stat = SOURCE_EXCEL.stat()
            signature = f"{stat.st_size}:{stat.st_mtime_ns}"
            if signature != last_signature:
                last_signature = signature
                log(f"Source changed: {signature}")
                try:
                    shutil.copy2(SOURCE_EXCEL, APP_EXCEL)
                    log(f"Copied source -> {APP_EXCEL}")
                except PermissionError as exc:
                    log(f"Copy source failed, retry next poll: {exc}")
                    last_signature = ""
                    time.sleep(POLL_SECONDS)
                    continue
                run_sync()
        except FileNotFoundError:
            log(f"Source not found: {SOURCE_EXCEL}")
        except PermissionError as exc:
            log(f"Source permission error: {exc}")
        time.sleep(POLL_SECONDS)


if __name__ == "__main__":
    raise SystemExit(main())
