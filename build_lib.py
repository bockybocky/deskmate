# -*- coding: utf-8 -*-
"""在有網路的電腦上，替不能上網的電腦準備 lib 資料夾。

用法（在本資料夾執行）：
    python build_lib.py            # 預設給 Python 3.15
    python build_lib.py 3.16       # 公司 Python 升版時，改成對應版本

做的事：下載 requirements.txt 裡套件的「指定 Python 版本」安裝檔，直接解開到 lib/，
再打包成 Deskmate.zip。公司那邊解壓縮就能用，不必 pip install。
"""
import os
import subprocess
import sys
import tempfile
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
FILES = ["app.py", "common.py", "mail_tool.py", "sent_tool.py", "calendar_tool.py",
         "invite_tool.py", "attach_tool.py", "todo_tool.py", "weekly_tool.py",
         "start.bat", "使用說明.txt"]


def main():
    ver = sys.argv[1] if len(sys.argv) > 1 else "3.15"
    lib = os.path.join(HERE, "lib")
    with tempfile.TemporaryDirectory() as whl:
        subprocess.check_call([sys.executable, "-m", "pip", "download", "-r",
                               os.path.join(HERE, "requirements.txt"),
                               "--python-version", ver, "--only-binary=:all:",
                               "--platform", "win_amd64", "-d", whl])
        os.makedirs(lib, exist_ok=True)
        for f in os.listdir(whl):
            zipfile.ZipFile(os.path.join(whl, f)).extractall(lib)
    out = os.path.join(HERE, "Deskmate.zip")
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for f in FILES:
            z.write(os.path.join(HERE, f), "Deskmate/" + f)
        for d, ds, fs in os.walk(lib):
            ds[:] = [x for x in ds if x != "__pycache__"]
            for f in fs:
                p = os.path.join(d, f)
                z.write(p, "Deskmate/" + os.path.relpath(p, HERE).replace(os.sep, "/"))
    print("完成：", out)
    print(f"注意：app.py 裡檢查的版本是 3.15，換版本要一起改 sys.version_info 那一行。")


if __name__ == "__main__":
    main()
