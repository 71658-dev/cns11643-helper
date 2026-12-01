"""Windows 打包：PyInstaller 打包，再把 cnsdata 複製到 dist，紀錄寫到 build.log（由 build.bat 呼叫）"""
import os
import shutil
import subprocess
import sys
import time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LOG = os.path.join(ROOT, "build.log")
APP = "全字庫小幫手"


def main():
    os.chdir(ROOT)
    with open(LOG, "w", encoding="utf-8") as log:
        def say(msg):
            print(msg)
            log.write(msg + "\n")
            log.flush()

        say(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] Python {sys.version.split()[0]} @ {sys.executable}")
        # PyInstaller --noconfirm 會清掉舊的 dist/全字庫小幫手（含 cache、history.json），先改名保留
        old = os.path.join(ROOT, "dist", APP)
        if os.path.isdir(old):
            backup = os.path.join(ROOT, "dist", f"{APP}_backup_{time.strftime('%Y%m%d-%H%M%S')}")
            os.rename(old, backup)
            say(f"old dist moved to {backup}")
        proc = subprocess.run([sys.executable, "-m", "PyInstaller", "--noconfirm", f"{APP}.spec"],
                              stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                              text=True, encoding="utf-8", errors="replace")
        log.write(proc.stdout)
        say(f"PyInstaller exit code: {proc.returncode}")
        if proc.returncode != 0:
            say("BUILD FAILED")
            return proc.returncode
        dest = os.path.join(ROOT, "dist", APP, "cnsdata")
        shutil.copytree(os.path.join(ROOT, "cnsdata"), dest, dirs_exist_ok=True)
        say(f"cnsdata copied to {dest}")
        say("BUILD OK")
        return 0


if __name__ == "__main__":
    sys.exit(main())
