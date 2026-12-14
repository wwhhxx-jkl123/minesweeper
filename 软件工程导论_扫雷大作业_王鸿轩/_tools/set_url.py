# -*- coding: utf-8 -*-
"""把正式部署地址一次性同步到报告、PPT 和二维码。

用法：
    python _tools/set_url.py https://minesweeper.vercel.app

它会：
1. 把地址写入 _tools/live_url.txt；
2. 用在线接口重新生成 assets/qr.png；
3. 重新生成实验报告 docx 与答辩 PPT pptx（表格、LIVE URL、二维码全部更新）。
"""
import os
import subprocess
import sys
import urllib.parse
import urllib.request

BASE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(BASE)
URL_FILE = os.path.join(BASE, "live_url.txt")
QR = os.path.join(ROOT, "assets", "qr.png")
PY = sys.executable


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return
    url = sys.argv[1].strip()
    if not url.startswith("http"):
        print("地址需要以 http(s):// 开头")
        return

    with open(URL_FILE, "w", encoding="utf-8") as f:
        f.write(url + "\n")
    print("已写入地址:", url)

    try:
        api = ("https://api.qrserver.com/v1/create-qr-code/?size=600x600&margin=0&data="
               + urllib.parse.quote(url, safe=""))
        urllib.request.urlretrieve(api, QR)
        print("二维码已更新:", QR)
    except Exception as exc:  # noqa: BLE001
        print("二维码生成失败（不影响文档，可稍后手动替换）:", exc)

    for script in ("make_report.py", "make_ppt.py"):
        path = os.path.join(BASE, script)
        print("重新生成:", script)
        subprocess.run([PY, path], check=True)
    print("完成。请打开两个文档确认地址与二维码。")


if __name__ == "__main__":
    main()
