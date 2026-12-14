"""Dang ky (hoac go) MCP hp-misa trong file cau hinh Claude Code ~/.claude.json (muc mcpServers, pham vi user).
Sao luu file cu thanh .claude.json.bak-hpmisa-<ngay gio> truoc khi ghi.

    python register.py [--server "TEN-MAY\\TEN-INSTANCE"] [--remove]
"""
import argparse
import datetime
import json
import os
import shutil
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
CFG = os.path.join(os.path.expanduser("~"), ".claude.json")

ap = argparse.ArgumentParser()
ap.add_argument("--server", default="")
ap.add_argument("--remove", action="store_true")
a = ap.parse_args()

data = {}
if os.path.exists(CFG):
    with open(CFG, encoding="utf-8") as f:
        data = json.load(f)
    bak = CFG + ".bak-hpmisa-" + datetime.datetime.now().strftime("%y%m%d-%H%M%S-%f")
    shutil.copy2(CFG, bak)
    print("Da sao luu:", bak)

servers = data.setdefault("mcpServers", {})
if a.remove:
    servers.pop("hp-misa", None)
    print("Da go hp-misa")
else:
    servers["hp-misa"] = {
        "type": "stdio",
        "command": os.path.join(HERE, ".venv", "Scripts", "python.exe"),
        "args": [os.path.join(HERE, "server.py")],
        "env": {"MISA_SQL_SERVER": a.server} if a.server else {},
    }
    print("Da dang ky hp-misa ->", servers["hp-misa"]["command"])

tmp = CFG + ".tmp-hpmisa"
with open(tmp, "w", encoding="utf-8") as f:
    json.dump(data, f, ensure_ascii=False, indent=2)
os.replace(tmp, CFG)
sys.exit(0)
