# -*- coding: utf-8 -*-
"""在有網路的電腦上，替不能上網的電腦準備 lib 資料夾。

用法（在本資料夾執行）：
    python build_lib.py            # 預設給 Python 3.15
    python build_lib.py 3.16       # 公司 Python 升版時，改成對應版本

做的事：下載 requirements.txt 裡套件的「指定 Python 版本」安裝檔，直接解開到 lib/，
再打包成 Deskmate.zip。公司那邊解壓縮就能用，不必 pip install。
"""
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
# 功能頁一律自動收 *_tool.py（v1.3 手寫清單漏了 notes_tool、threads_tool，壓縮檔會缺頁）
FILES = ["app.py", "common.py", "cache.py", "deadline.py", "使用說明.txt"] + sorted(
    f for f in os.listdir(HERE) if f.endswith("_tool.py"))
# 公司防毒會擋壓縮檔裡的程式檔（2026-12-17 第一包含 pywin32 的 .dll／.exe 被攔）
# 壓縮檔裡一個都不能有；markupsafe 的加速檔刪掉也能跑（會改用純 Python 版）
BLOCKED = (".exe", ".dll", ".pyd", ".bat", ".cmd", ".ps1", ".vbs", ".msi", ".com", ".scr")


def main():
    ver = sys.argv[1] if len(sys.argv) > 1 else "3.15"
    lib = os.path.join(HERE, "lib")
    with tempfile.TemporaryDirectory() as whl:
        subprocess.check_call([sys.executable, "-m", "pip", "download", "-r",
                               os.path.join(HERE, "requirements.txt"),
                               "--python-version", ver, "--only-binary=:all:",
                               "--platform", "win_amd64", "-d", whl])
        # 先清空：舊版留下的套件（例如 v1.0 的 pywin32）不清掉會一起被包進去
        if os.path.isdir(lib):
            shutil.rmtree(lib)
        os.makedirs(lib)
        for f in os.listdir(whl):
            zipfile.ZipFile(os.path.join(whl, f)).extractall(lib)
    for d, ds, fs in os.walk(lib):
        for f in fs:
            if f.lower().endswith(BLOCKED):
                os.remove(os.path.join(d, f))
                print("拿掉程式檔：", f)
    import re
    ver_app = re.search(r'VERSION = "([^"]+)"', open(os.path.join(HERE, "app.py"), encoding="utf-8").read()).group(1)
    out = os.path.join(HERE, f"Deskmate_v{ver_app}.zip")   # 檔名帶版本，跟網頁左上角一致
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for f in FILES:
            z.write(os.path.join(HERE, f), "Deskmate/" + f)
        for d, ds, fs in os.walk(lib):
            ds[:] = [x for x in ds if x != "__pycache__"]
            for f in fs:
                p = os.path.join(d, f)
                z.write(p, "Deskmate/" + os.path.relpath(p, HERE).replace(os.sep, "/"))
    bad = [n for n in zipfile.ZipFile(out).namelist() if n.lower().endswith(BLOCKED)]
    if bad:
        os.remove(out)
        sys.exit("失敗：壓縮檔裡還有程式檔，會被公司防毒擋：" + ", ".join(bad))
    print("完成：", out, "（已檢查：沒有任何程式檔）")


if __name__ == "__main__":
    main()
