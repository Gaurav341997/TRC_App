import logging
import os
import subprocess
import sys
from pathlib import Path


logger = logging.getLogger(__name__)


def resolve_python_executable(project_dir: Path) -> str:
    """Find the best Python executable (virtual environment first, fallback to sys.executable)."""
    candidates = [
        project_dir / ".venv" / "bin" / "python",
        project_dir / "venv" / "bin" / "python",
        project_dir.parent / ".venv" / "bin" / "python",
        Path(sys.prefix) / "bin" / "python",
        project_dir / ".venv" / "Scripts" / "python.exe",
        project_dir / "venv" / "Scripts" / "python.exe",
        Path(sys.prefix) / "Scripts" / "python.exe",
    ]
    for cand in candidates:
        if cand.is_file() and (os.access(cand, os.X_OK) or os.name == "nt"):
            return str(cand)
    return sys.executable


def is_refresh_running(project_dir: Path):
    """Check if a refresh process is actively running via PID file."""
    pid_file = project_dir / "rates" / "comparison_engine" / "logs" / "refresh.pid"
    if not pid_file.exists():
        return False, None
    try:
        pid = int(pid_file.read_text(encoding="utf-8").strip())
        if os.name == "posix":
            os.kill(pid, 0)
            return True, pid
        elif os.name == "nt":
            import ctypes
            kernel32 = ctypes.windll.kernel32
            handle = kernel32.OpenProcess(0x1000, False, pid)
            if handle:
                kernel32.CloseHandle(handle)
                return True, pid
            return False, None
    except (OSError, ValueError):
        try:
            pid_file.unlink(missing_ok=True)
        except OSError:
            pass
        return False, None
    return False, None


def start_background_refresh(requested_page: str, project_dir: Path):
    """
    Launch Retail, Bulk, NRE/NRO, and Summary comparison scripts in a detached process.

    Returns (started: bool, message: str).
    """
    log_dir = project_dir / "rates" / "comparison_engine" / "logs"
    log_dir.mkdir(parents=True, exist_ok=True)

    is_running, running_pid = is_refresh_running(project_dir)
    if is_running:
        return (
            False,
            f"A rate refresh is already in progress (PID {running_pid}). "
            "Please wait a moment and reload the page.",
        )

    python_executable = resolve_python_executable(project_dir)

    all_scrapers = {
        "retail": ("Retail TD", "rates/comparison_engine/retail_main.py"),
        "bulk": ("Bulk TD", "rates/comparison_engine/bulk_main.py"),
        "nre_nro": ("NRE/NRO TD", "rates/comparison_engine/nre_nro_main.py"),
        "savings": ("Savings Account", "rates/comparison_engine/savings_main.py"),
        "summary": ("Summary", "rates/comparison_engine/summary_main.py"),
    }

    # Prioritize the module the user is currently viewing so it updates first
    ordered_keys = []
    if requested_page in all_scrapers and requested_page != "summary":
        ordered_keys.append(requested_page)
    for k in ("bulk", "retail", "nre_nro", "savings", "summary"):
        if k not in ordered_keys:
            ordered_keys.append(k)

    ordered_scrapers = [all_scrapers[k] for k in ordered_keys]

    runner_script = f"""
import os, sys, subprocess
from datetime import datetime
from pathlib import Path

project_dir = Path(r'{project_dir}')
log_path = project_dir / 'rates' / 'comparison_engine' / 'logs' / 'refresh_execution.log'
pid_path = project_dir / 'rates' / 'comparison_engine' / 'logs' / 'refresh.pid'

try:
    pid_path.write_text(str(os.getpid()), encoding='utf-8')
except Exception:
    pass

scrapers = {repr(ordered_scrapers)}

with open(log_path, 'a', encoding='utf-8') as log:
    now_str = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    log.write(f'\\n[{{now_str}}] ========================================================\\n')
    log.write(f'[{{now_str}}] Background rate refresh started (PID: {{os.getpid()}})\\n')
    log.write(f'[{{now_str}}] Python: {{sys.executable}}\\n')
    log.write(f'[{{now_str}}] Execution order: {{", ".join(s[0] for s in scrapers)}}\\n')
    log.flush()

    for name, rel_path in scrapers:
        script = project_dir / rel_path
        if not script.exists():
            log.write(f'[{{datetime.now():%Y-%m-%d %H:%M:%S}}] [ERROR] Script not found: {{script}}\\n')
            log.flush()
            continue

        log.write(f'[{{datetime.now():%Y-%m-%d %H:%M:%S}}] Starting {{name}} ({{script.name}})...\\n')
        log.flush()
        try:
            res = subprocess.run(
                [sys.executable, str(script)],
                cwd=str(project_dir),
                stdout=log,
                stderr=subprocess.STDOUT,
                timeout=900,
                check=False
            )
            log.write(f'[{{datetime.now():%Y-%m-%d %H:%M:%S}}] {{name}} finished with exit code {{res.returncode}}\\n')
        except subprocess.TimeoutExpired:
            log.write(f'[{{datetime.now():%Y-%m-%d %H:%M:%S}}] [TIMEOUT] {{name}} timed out after 900s\\n')
        except Exception as exc:
            log.write(f'[{{datetime.now():%Y-%m-%d %H:%M:%S}}] [EXCEPTION] {{name}} failed: {{exc}}\\n')
        log.flush()

    log.write(f'[{{datetime.now():%Y-%m-%d %H:%M:%S}}] Background rate refresh completed.\\n')
    log.flush()

try:
    pid_path.unlink(missing_ok=True)
except Exception:
    pass
"""

    popen_kwargs = {
        "cwd": str(project_dir),
        "stdin": subprocess.DEVNULL,
        "stdout": subprocess.DEVNULL,
        "stderr": subprocess.DEVNULL,
        "close_fds": True,
    }

    if os.name == "posix":
        # Detach completely on Linux so Gunicorn worker lifecycle does not kill the refresh
        popen_kwargs["start_new_session"] = True
    elif os.name == "nt":
        popen_kwargs["creationflags"] = (
            subprocess.CREATE_NEW_PROCESS_GROUP | subprocess.DETACHED_PROCESS
        )

    subprocess.Popen(
        [python_executable, "-c", runner_script],
        **popen_kwargs,
    )
    logger.info(
        "Detached rate refresh process spawned (requested: %s, python: %s)",
        requested_page,
        python_executable,
    )
    return True, None

