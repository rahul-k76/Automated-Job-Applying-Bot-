"""
MASTER RUNNER - Naukri + LinkedIn Auto Apply

USAGE:
    python run_all.py                  # Run both bots together
    python run_all.py --naukri-only    # Only Naukri
    python run_all.py --linkedin-only  # Only LinkedIn
"""

import argparse
import os
import subprocess
import sys
import threading
import time
from pathlib import Path

try:
    from colorama import Fore, Style, init
except Exception:
    class _DummyColors:
        BLACK = RED = GREEN = YELLOW = BLUE = MAGENTA = CYAN = WHITE = ""
        RESET = RESET_ALL = BRIGHT = DIM = NORMAL = ""

    Fore = Style = _DummyColors()

    def init(*args, **kwargs):
        return None


init(autoreset=True)

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")


def stream_output(label, pipe, color):
    try:
        for line in iter(pipe.readline, ""):
            text = line.rstrip()
            if text:
                print(f"{color}[{label}]{Style.RESET_ALL} {text}", flush=True)
    finally:
        pipe.close()


def launch_bot(base_dir, label, script_name, color):
    script_path = base_dir / script_name
    if not script_path.exists():
        print(f"{Fore.RED}[{label}] Missing script: {script_path.name}{Style.RESET_ALL}")
        return None

    env = os.environ.copy()
    env["PYTHONUNBUFFERED"] = "1"

    process = subprocess.Popen(
        [sys.executable, "-u", str(script_path)],
        cwd=str(base_dir),
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        encoding="utf-8",
        errors="replace",
        bufsize=1,
        env=env,
    )

    reader = threading.Thread(
        target=stream_output,
        args=(label, process.stdout, color),
        daemon=True,
    )
    reader.start()
    return {"label": label, "process": process, "reader": reader}


def main():
    parser = argparse.ArgumentParser(description="Auto Job Apply Bot")
    parser.add_argument("--naukri-only", action="store_true")
    parser.add_argument("--linkedin-only", action="store_true")
    args = parser.parse_args()

    print(f"""
{Fore.CYAN}
  ==========================================
   BOT BOT  |  Auto Apply Bot  |  v1.1
   Built by Rahul Kumar
  ==========================================
{Style.RESET_ALL}
""")

    run_naukri = not args.linkedin_only
    run_linkedin = not args.naukri_only
    base_dir = Path(__file__).resolve().parent
    bots = []

    try:
        from webdriver_manager.chrome import ChromeDriverManager

        shared_driver_path = ChromeDriverManager().install()
        os.environ["CHROMEDRIVER_PATH"] = shared_driver_path
        print(f"{Fore.CYAN}[RUNNER]{Style.RESET_ALL} Shared ChromeDriver ready.")
    except Exception as e:
        print(
            f"{Fore.YELLOW}[RUNNER]{Style.RESET_ALL} Could not pre-load ChromeDriver: {e}"
        )

    if run_naukri:
        print(f"\n{Fore.YELLOW}{'=' * 55}")
        print("   [*]  STARTING NAUKRI BOT  (parallel mode)")
        print(f"{'=' * 55}{Style.RESET_ALL}\n")
        bot = launch_bot(base_dir, "NAUKRI", "naukri_bot.py", Fore.YELLOW)
        if bot:
            bots.append(bot)

    if run_linkedin:
        print(f"\n{Fore.BLUE}{'=' * 55}")
        print("   [>]  STARTING LINKEDIN BOT  (parallel mode)")
        print(f"{'=' * 55}{Style.RESET_ALL}\n")
        bot = launch_bot(base_dir, "LINKEDIN", "linkedin_bot.py", Fore.BLUE)
        if bot:
            bots.append(bot)

    if not bots:
        print(f"{Fore.RED}No bot was started.{Style.RESET_ALL}")
        return

    exit_code = 0
    finished = set()
    try:
        while len(finished) < len(bots):
            for bot in bots:
                label = bot["label"]
                if label in finished:
                    continue
                code = bot["process"].poll()
                if code is None:
                    continue
                bot["reader"].join(timeout=2)
                finished.add(label)
                if code == 0:
                    print(f"{Fore.GREEN}[{label}] Finished successfully.{Style.RESET_ALL}")
                else:
                    exit_code = code or 1
                    print(f"{Fore.RED}[{label}] Stopped with exit code {code}.{Style.RESET_ALL}")
            time.sleep(1)
    except KeyboardInterrupt:
        print(f"\n{Fore.YELLOW}Stopping running bots...{Style.RESET_ALL}")
        for bot in bots:
            if bot["process"].poll() is None:
                bot["process"].terminate()
        for bot in bots:
            try:
                bot["process"].wait(timeout=10)
            except Exception:
                bot["process"].kill()
        raise SystemExit(1)

    if exit_code == 0:
        print(
            f"\n{Fore.GREEN}[DONE] All done! Both selected bots ran together. "
            f"Check data/ folder for application logs.{Style.RESET_ALL}"
        )
    else:
        print(
            f"\n{Fore.RED}[DONE] One or more bots exited with errors. "
            f"Check the prefixed logs above.{Style.RESET_ALL}"
        )
        raise SystemExit(exit_code)


if __name__ == "__main__":
    main()
