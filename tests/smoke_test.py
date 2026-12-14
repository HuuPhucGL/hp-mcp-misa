"""Kiem thu hp-mcp-misa qua giao thuc MCP that (stdio), tren CSDL GIA LAP HPMISA_GiaLap.

Chuan bi (mot lan): SQL Server LocalDB co instance HPMISATEST va chay tests/create_mock_db.sql (xem README).
    .venv\\Scripts\\python.exe tests\\smoke_test.py
Moi kiem tra in DAT/KHONG DAT; cuoi cung in tong ket. Ma thoat 1 neu co muc khong dat.
"""
import asyncio
import hashlib
import json
import os
import subprocess
import sys
import tempfile

from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SERVER = os.environ.get("MISA_TEST_SERVER", r"(localdb)\HPMISATEST")
DB = "HPMISA_GiaLap"
RESULTS = []


def check(name, cond, detail=""):
    RESULTS.append((name, bool(cond)))
    print(f"[{'DAT' if cond else 'KHONG DAT'}] {name} {detail}")


def sha(path):
    return hashlib.sha256(open(path, "rb").read()).hexdigest()


def make_template(path):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Khach hang"
    ws["A1"] = "MAU NHAP KHAU KHACH HANG (GIA LAP)"
    for i, h in enumerate(["Mã khách hàng (*)", "Tên khách hàng (*)", "Mã số thuế", "Ngày sinh", "Công nợ tối đa"], 1):
        ws.cell(3, i, h)
    wb.save(path)


async def session(env_extra, body):
    env = dict(os.environ, MISA_SQL_SERVER=SERVER, **env_extra)
    params = StdioServerParameters(command=sys.executable, args=[os.path.join(ROOT, "server.py")], env=env)
    async with stdio_client(params) as (r, w):
        async with ClientSession(r, w) as s:
            await s.initialize()
            await body(s)


async def call(s, name, args):
    res = await s.call_tool(name, args)
    text = res.content[0].text if res.content else ""
    if res.isError:
        return None, text
    return json.loads(text), text


async def main():
    tmp = tempfile.mkdtemp(prefix="hpmisa_test_")

    async def read_tests(s):
        tools = [t.name for t in (await s.list_tools()).tools]
        print("TOOLS:", tools)
        check("du 11 tool", len(tools) == 11, str(len(tools)))

        r, t = await call(s, "misa_ping", {})
        check("ping ket noi", r and r["connected"], (r or {}).get("info") or t)

        r, t = await call(s, "misa_list_databases", {})
        check("liet ke CSDL co HPMISA_GiaLap", r and any(d["name"] == DB for d in r["databases"]), t[:200])

        r, t = await call(s, "misa_list_tables", {"database": DB})
        counts = {x["table"]: x["row_count"] for x in (r or {}).get("tables", [])}
        check("liet ke bang + so dong", counts.get("ChungTu_GiaLap") == 3 and counts.get("DoiTuong_GiaLap") == 2, str(counts))

        r, t = await call(s, "misa_describe_table", {"database": DB, "table": "dbo.ChungTu_GiaLap"})
        ok = r and any(f["ref_table"] == "dbo.DoiTuong_GiaLap" for f in r["foreign_keys"]) \
            and any(c["name"] == "ChungTuID" and c["is_pk"] == 1 for c in r["columns"]) \
            and r["sample"][0]["DinhKem"].startswith("<nhi phan 2")
        check("mo ta bang: khoa chinh, khoa ngoai, dong mau, cot nhi phan", ok, t[:300])

        r, t = await call(s, "misa_describe_table", {"database": DB, "table": "KhongCo"})
        check("bang khong ton tai -> bao loi ro", r is None and "Khong co bang" in t, t[:120])

        r, t = await call(s, "misa_search_columns", {"database": DB, "keyword": "TaiKhoan"})
        check("tim cot theo ten", r and r["count"] == 2, t[:200])

        sql = ("SELECT c.SoChungTu, c.NgayChungTu, d.TenDoiTuong, c.SoTien FROM dbo.ChungTu_GiaLap c "
               "JOIN dbo.DoiTuong_GiaLap d ON d.DoiTuongID = c.DoiTuongID WHERE c.TaiKhoanNo = @tk")
        r, t = await call(s, "misa_query", {"database": DB, "sql": sql, "params": {"tk": "131"}})
        row = (r or {}).get("rows", [[None] * 4])[0]
        check("truy van co tham so, tieng Viet, so tien giu 4 so le",
              r and r["row_count"] == 1 and row[2] == "Công ty TNHH Xây dựng Phúc Thịnh (giả lập)"
              and row[3] == "25000000.1234" and row[1] == "2026-11-03T00:00:00", str(row))

        r, t = await call(s, "misa_query", {"database": DB, "sql": "SELECT SoChungTu FROM dbo.ChungTu_GiaLap", "max_rows": 2})
        check("gioi han so dong (truncated)", r and r["row_count"] == 2 and r["truncated"] is True, t[:200])

        r, t = await call(s, "misa_query", {"database": DB, "sql": "SELECT COUNT(*) AS n FROM dbo.ChungTu_GiaLap"})
        check("ket qua 1 cot 1 dong", r and r["rows"] == [[3]], t[:200])

        bad = {
            "UPDATE": "UPDATE dbo.ChungTu_GiaLap SET SoTien = 0",
            "2 lenh": "SELECT 1; DELETE FROM dbo.ChungTu_GiaLap",
            "SELECT INTO": "SELECT * INTO dbo.X FROM dbo.ChungTu_GiaLap",
            "an trong comment": "SELECT 1 /* x */ ; DROP TABLE dbo.ChungTu_GiaLap",
            "CTE + DELETE": "WITH a AS (SELECT 1 x) DELETE FROM dbo.ChungTu_GiaLap",
            "EXEC": "EXEC sp_who",
            "xp_": "SELECT * FROM OPENROWSET('a','b','c')",
        }
        for k, q in bad.items():
            r, t = await call(s, "misa_query", {"database": DB, "sql": q})
            check(f"chan lenh ghi trong misa_query: {k}", r is None, t[:100])
        r, t = await call(s, "misa_query", {"database": DB, "sql": "SELECT N'delete; drop' AS [Update] -- update"})
        check("tu khoa nam trong chuoi/ten cot/comment khong bi chan nham", r and r["rows"] == [["delete; drop"]], t[:150])

        r, t = await call(s, "misa_export_query", {"database": DB, "sql": sql.replace("WHERE c.TaiKhoanNo = @tk", ""),
                                                   "name": "so chi tiet", "out_dir": tmp})
        ok = False
        if r:
            from openpyxl import load_workbook
            ws = load_workbook(r["file"]).active
            ok = ws.max_row == 4 and isinstance(ws["D2"].value, float) and ws["B2"].value.year == 2026 \
                and ws["C3"].value.startswith("Cửa hàng")
        check("xuat Excel: 3 dong, so la so, ngay la ngay, tieng Viet", ok, t[:200])

        r, t = await call(s, "misa_export_query", {"database": DB, "sql": "SELECT * FROM dbo.DoiTuong_GiaLap",
                                                   "fmt": "csv", "out_dir": tmp})
        check("xuat CSV", r and r["row_count"] == 2 and os.path.exists(r["file"]), t[:200])

        tpl = os.path.join(tmp, "Mau nhap khau khach hang.xlsx")
        make_template(tpl)
        h0 = sha(tpl)
        r, t = await call(s, "misa_read_import_template", {"template_path": tpl})
        heads = [h["header"] for h in r["sheets"][0]["headers"]] if r else []
        check("doc mau nhap khau: dong tieu de 3, 5 cot, 2 cot bat buoc",
              r and r["sheets"][0]["header_row"] == 3 and len(heads) == 5
              and sum(h["required"] for h in r["sheets"][0]["headers"]) == 2, str(heads))
        rows = [{"mã khách hàng": "KH002", "Tên khách hàng": "Anh Nguyễn Văn A", "Ngày sinh": "1990-05-17",
                 "Công nợ tối đa": 50000000, "Cot la": "x"},
                {"Mã khách hàng (*)": "KH003"}]
        r, t = await call(s, "misa_fill_import_template", {"template_path": tpl, "rows": rows, "name": "KH thang 12"})
        ok = False
        if r:
            from openpyxl import load_workbook
            ws = load_workbook(r["file"]).active
            ok = ws["A4"].value == "KH002" and ws["B4"].value == "Anh Nguyễn Văn A" and ws["D4"].value.year == 1990 \
                and ws["E4"].value == 50000000 and ws["A5"].value == "KH003" \
                and r["khoa_khong_khop_cot"] == ["Cot la"] and r["thieu_cot_bat_buoc"][0]["dong_excel"] == 5
        check("dien mau nhap khau: ghep cot, ngay, bao cot la va cot bat buoc thieu", ok, t[:400])
        check("file mau goc khong bi sua", sha(tpl) == h0)
        r2, t2 = await call(s, "misa_fill_import_template", {"template_path": r["file"] if r else tpl,
                                                             "rows": [{"Mã khách hàng": "KH004", "Tên khách hàng": "B"}]})
        check("dien tiep vao file da co du lieu -> ghi sau dong cuoi", r2 and r2["first_row"] == 6, t2[:200])

        r, t = await call(s, "misa_execute_write", {"database": DB, "sql": "UPDATE dbo.ChungTu_GiaLap SET SoTien=0",
                                                    "confirm": True})
        check("ghi thang bi TAT mac dinh", r is None and "TAT" in t, t[:150])

        r, t = await call(s, "misa_backup_database", {"database": DB})
        check("sao luu CSDL COPY_ONLY", r and os.path.exists(r["backup_file"]), t[:200])
        if r:
            os.remove(r["backup_file"])

    async def write_tests(s):
        r, t = await call(s, "misa_execute_write", {"database": DB, "sql": "UPDATE dbo.ChungTu_GiaLap SET DienGiai=N'x'"})
        check("ghi thang: thieu confirm -> tu choi", r is None and "confirm" in t, t[:150])
        r, t = await call(s, "misa_execute_write", {"database": DB, "sql": "DROP TABLE dbo.ChungTu_GiaLap", "confirm": True})
        check("ghi thang: chan DROP", r is None, t[:150])
        r, t = await call(s, "misa_execute_write", {"database": DB, "confirm": True,
                                                    "sql": "UPDATE dbo.ChungTu_GiaLap SET DienGiai = @d WHERE SoChungTu = @s",
                                                    "params": {"d": "Đã sửa thử", "s": "MH0001"}})
        ok = r and r["rows_affected"] == 1 and os.path.exists(r["backup_file"])
        q, _ = await call(s, "misa_query", {"database": DB, "sql": "SELECT DienGiai FROM dbo.ChungTu_GiaLap WHERE SoChungTu='MH0001'"})
        check("ghi thang: sua 1 dong + co file sao luu", ok and q["rows"] == [["Đã sửa thử"]], t[:200])
        if r:
            os.remove(r["backup_file"])
        r, t = await call(s, "misa_execute_write", {"database": DB, "confirm": True, "max_affected": 1,
                                                    "sql": "UPDATE dbo.ChungTu_GiaLap SET SoTien = 0"})
        q, _ = await call(s, "misa_query", {"database": DB, "sql": "SELECT COUNT(*) FROM dbo.ChungTu_GiaLap WHERE SoTien = 0"})
        check("ghi thang: vuot max_affected -> hoan tac", r is None and q["rows"] == [[0]], t[:200])

    await session({"MISA_OUT_DIR": tmp}, read_tests)
    await session({"MISA_OUT_DIR": tmp, "MISA_ALLOW_WRITE": "1"}, write_tests)

    # Lop bao ve thu 2: goi thang worker voi lenh UPDATE (bo qua bo loc) -> giao dich phai hoan tac
    req = os.path.join(tmp, "req.json")
    res = os.path.join(tmp, "res.json")
    json.dump({"op": "query", "server": SERVER, "database": DB,
               "sql": "UPDATE dbo.ChungTu_GiaLap SET SoTien = 1; SELECT SUM(SoTien) FROM dbo.ChungTu_GiaLap"},
              open(req, "w", encoding="utf-8"))
    subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                    os.path.join(ROOT, "misa_worker.ps1"), "-Request", req, "-Response", res], capture_output=True)
    inside = json.load(open(res, encoding="utf-8-sig"))
    json.dump({"op": "query", "server": SERVER, "database": DB, "sql": "SELECT SUM(SoTien) FROM dbo.ChungTu_GiaLap"},
              open(req, "w", encoding="utf-8"))
    subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                    os.path.join(ROOT, "misa_worker.ps1"), "-Request", req, "-Response", res], capture_output=True)
    after = json.load(open(res, encoding="utf-8-sig"))
    check("lop 2: giao dich chi doc luon hoan tac (sua bi huy)",
          inside.get("ok") and after["result"]["rows"] == [["56250000.6234"]], f"{inside.get('result', {}).get('rows')} -> {after['result']['rows']}")

    fails = [n for n, ok in RESULTS if not ok]
    print(f"\nTONG KET: {len(RESULTS) - len(fails)}/{len(RESULTS)} DAT" + (f" | KHONG DAT: {fails}" if fails else ""))
    sys.exit(1 if fails else 0)


asyncio.run(main())
