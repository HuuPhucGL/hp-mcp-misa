"""HP_MCP_MISA - cau noi MCP giua Claude va phan mem ke toan MISA SME (ban cai tren may).

MISA SME luu du lieu trong SQL Server tren may khach va khong co cong lap trinh (API) chinh thuc,
cau truc bang khong cong bo. MCP nay:
  - DOC: ket noi SQL Server (System.Data.SqlClient qua PowerShell, khong can cai driver), tim hieu cau truc
    bang ngay tren may khach, chay cau truy van CHI DOC (loc lenh + giao dich luon hoan tac), xuat Excel.
  - GHI (cach an toan): dien du lieu vao file Excel mau cua MISA de ke toan bam "Nhap khau tu Excel" trong MISA.
  - GHI THANG SQL: co nhung TAT SAN; chi bat khi dat MISA_ALLOW_WRITE=1, tu sao luu CSDL truoc moi lan ghi.
"""
import datetime as _dt
import json
import os
import re
import shutil
import subprocess
import tempfile

from mcp.server.fastmcp import FastMCP

mcp = FastMCP("hp-misa")

HERE = os.path.dirname(os.path.abspath(__file__))
WORKER = os.path.join(HERE, "misa_worker.ps1")
PS = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32", "WindowsPowerShell", "v1.0", "powershell.exe")
OUT_DIR = os.environ.get("MISA_OUT_DIR") or os.path.join(os.path.expanduser("~"), "Documents", "HP-MISA-Ket-qua")
MAX_ROWS_VIEW = 1000
MAX_ROWS_EXPORT = 200000


# ---------------- Chay worker ----------------
def _run(req: dict, timeout: int = 600) -> dict:
    with tempfile.TemporaryDirectory(prefix="hpmisa_") as tmp:
        rq, rs = os.path.join(tmp, "req.json"), os.path.join(tmp, "res.json")
        with open(rq, "w", encoding="utf-8") as f:
            json.dump(req, f, ensure_ascii=False)
        p = subprocess.run([PS, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", WORKER,
                            "-Request", rq, "-Response", rs], capture_output=True, text=True, timeout=timeout,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        if not os.path.exists(rs):
            raise RuntimeError(f"Worker PowerShell khong tra ket qua (ma {p.returncode}): {(p.stderr or p.stdout)[-1500:]}")
        with open(rs, encoding="utf-8-sig") as f:
            res = json.load(f)
    if not res.get("ok"):
        raise RuntimeError(f"SQL Server bao loi: {res.get('error')}")
    return res


def _find_local() -> dict:
    return _run({"op": "find"}, timeout=120).get("local") or {}


def _server(server: str | None) -> str:
    """Thu tu: tham so -> bien MISA_SQL_SERVER -> instance co chu MISA -> instance dau tien."""
    if server:
        return server
    if os.environ.get("MISA_SQL_SERVER"):
        return os.environ["MISA_SQL_SERVER"]
    inst = _find_local().get("sql_instances") or []
    if not inst:
        raise RuntimeError("Khong tim thay SQL Server tren may. Truyen 'server' (vd 'TEN-MAY\\MISASME2023') "
                           "hoac dat bien moi truong MISA_SQL_SERVER.")
    misa = [i for i in inst if "MISA" in i.upper()]
    return (misa or inst)[0]


def _query(server, database, sql, params=None, max_rows=200, timeout=120) -> dict:
    return _run({"op": "query", "server": _server(server), "database": database, "sql": sql, "params": params,
                 "max_rows": max_rows, "timeout": timeout}, timeout=timeout + 60)["result"]


def _as_dicts(result: dict) -> list:
    cols = result.get("columns") or []
    return [dict(zip(cols, r if isinstance(r, list) else [r])) for r in (result.get("rows") or [])]


# ---------------- Loc cau lenh ----------------
_COMMENTS = re.compile(r"--[^\n]*|/\*.*?\*/", re.S)
_STRINGS = re.compile(r"N?'(?:[^']|'')*'")
_BRACKETS = re.compile(r"\[[^\]]*\]")
_READ_FORBIDDEN = re.compile(
    r"\b(INSERT|UPDATE|DELETE|MERGE|DROP|ALTER|CREATE|EXEC|EXECUTE|TRUNCATE|GRANT|REVOKE|DENY|BACKUP|RESTORE|DBCC|"
    r"INTO|OPENROWSET|OPENDATASOURCE|OPENQUERY|OPENXML|SHUTDOWN|KILL|RECONFIGURE|USE|WAITFOR|BULK|SETUSER|"
    r"SP_\w+|XP_\w+)\b", re.I)
_WRITE_FORBIDDEN = re.compile(
    r"\b(DROP|ALTER|CREATE|EXEC|EXECUTE|TRUNCATE|GRANT|REVOKE|DENY|BACKUP|RESTORE|DBCC|OPENROWSET|OPENDATASOURCE|"
    r"OPENQUERY|SHUTDOWN|KILL|RECONFIGURE|USE|WAITFOR|BULK|SETUSER|SP_\w+|XP_\w+)\b", re.I)


def _strip(sql: str) -> str:
    s = _COMMENTS.sub(" ", sql)
    s = _STRINGS.sub("''", s)
    s = _BRACKETS.sub("[x]", s)
    return s.strip().rstrip(";").strip()


def _check_read(sql: str) -> None:
    s = _strip(sql)
    if ";" in s:
        raise ValueError("Chi cho phep MOT cau lenh (khong dung dau ';' giua cac lenh).")
    if not re.match(r"^(SELECT|WITH)\b", s, re.I):
        raise ValueError("Chi cho phep cau truy van doc bat dau bang SELECT hoac WITH.")
    m = _READ_FORBIDDEN.search(s)
    if m:
        raise ValueError(f"Cau truy van chi doc khong duoc chua '{m.group(0)}'.")


def _check_write(sql: str) -> None:
    s = _strip(sql)
    if ";" in s:
        raise ValueError("Chi cho phep MOT cau lenh ghi.")
    if not re.match(r"^(INSERT|UPDATE|DELETE|MERGE|WITH)\b", s, re.I):
        raise ValueError("Lenh ghi phai la INSERT, UPDATE, DELETE hoac MERGE.")
    m = _WRITE_FORBIDDEN.search(s)
    if m:
        raise ValueError(f"Lenh ghi khong duoc chua '{m.group(0)}'.")


def _qname(name: str) -> str:
    return "[" + name.replace("]", "]]") + "]"


def _stamp() -> str:
    return _dt.datetime.now().strftime("%y%m%d-%H%M%S")


def _safe(name: str) -> str:
    return "".join(c if c.isalnum() or c in "-_ " else "_" for c in name).strip() or "ket_qua"


# =============================== TOOLS: KET NOI & CAU TRUC ===============================
@mcp.tool()
def misa_ping(server: str | None = None) -> dict:
    """Kiem tra ket noi: tim MISA da cai (registry, shortcut), cac SQL Server tren may, roi ket noi thu.
    server: vd 'TEN-MAY\\MISASME2023' (bo trong = tu chon). Dang nhap Windows, hoac SQL login qua bien
    MISA_SQL_USER / MISA_SQL_PASSWORD."""
    out = {"may": _find_local()}
    try:
        srv = _server(server)
        r = _run({"op": "ping", "server": srv}, timeout=120)
        out.update(connected=True, server=srv, info=_as_dicts(r["info"])[0])
    except Exception as e:  # noqa: BLE001
        out.update(connected=False, loi=str(e))
    return out


@mcp.tool()
def misa_list_databases(server: str | None = None) -> dict:
    """Liet ke co so du lieu (moi 'du lieu ke toan' MISA thuong la mot CSDL), kem dung luong va so bang."""
    r = _query(server, "master",
               "SELECT d.name, d.create_date, d.state_desc, "
               "CAST(SUM(m.size) * 8.0 / 1024 AS decimal(12,1)) AS size_mb "
               "FROM sys.databases d JOIN sys.master_files m ON m.database_id = d.database_id "
               "WHERE d.database_id > 4 GROUP BY d.name, d.create_date, d.state_desc ORDER BY d.name", max_rows=500)
    return {"server": _server(server), "databases": _as_dicts(r)}


@mcp.tool()
def misa_list_tables(database: str, name_filter: str | None = None, server: str | None = None) -> dict:
    """Liet ke bang (va view) trong CSDL kem so dong. name_filter: loc theo mot phan ten, vd 'Account', 'Voucher'."""
    sql = ("SELECT s.name AS [schema], o.name AS [table], o.type_desc AS kind, "
           "(SELECT SUM(p.rows) FROM sys.partitions p WHERE p.object_id = o.object_id AND p.index_id IN (0,1)) AS row_count "
           "FROM sys.objects o JOIN sys.schemas s ON s.schema_id = o.schema_id "
           "WHERE o.type IN ('U','V') AND o.is_ms_shipped = 0 AND (@f IS NULL OR o.name LIKE '%' + @f + '%') "
           "ORDER BY o.type, o.name")
    r = _query(server, database, sql, {"f": name_filter}, max_rows=5000)
    rows = _as_dicts(r)
    return {"database": database, "count": len(rows), "tables": rows}


@mcp.tool()
def misa_describe_table(database: str, table: str, sample_rows: int = 5, server: str | None = None) -> dict:
    """Cau truc mot bang: cot, kieu, cho phep rong, khoa chinh, khoa ngoai (lien ket sang bang nao) va vai dong mau.
    table: 'TenBang' hoac 'schema.TenBang'."""
    schema, _, name = table.rpartition(".")
    schema = schema or "dbo"
    obj = _as_dicts(_query(server, database,
                           "SELECT o.object_id FROM sys.objects o JOIN sys.schemas s ON s.schema_id=o.schema_id "
                           "WHERE o.name=@n AND s.name=@s AND o.type IN ('U','V')", {"n": name, "s": schema}, 1))
    if not obj:
        raise ValueError(f"Khong co bang {schema}.{name} trong {database}")
    oid = obj[0]["object_id"]
    cols = _as_dicts(_query(server, database,
                            "SELECT c.column_id, c.name, t.name AS type, c.max_length, c.precision, c.scale, c.is_nullable, "
                            "CASE WHEN EXISTS (SELECT 1 FROM sys.index_columns ic JOIN sys.indexes i ON i.object_id=ic.object_id "
                            "AND i.index_id=ic.index_id WHERE i.is_primary_key=1 AND ic.object_id=c.object_id AND ic.column_id=c.column_id) "
                            "THEN 1 ELSE 0 END AS is_pk "
                            "FROM sys.columns c JOIN sys.types t ON t.user_type_id=c.user_type_id WHERE c.object_id=@o "
                            "ORDER BY c.column_id", {"o": oid}, 2000))
    fks = _as_dicts(_query(server, database,
                           "SELECT COL_NAME(fc.parent_object_id, fc.parent_column_id) AS [column], "
                           "OBJECT_SCHEMA_NAME(fc.referenced_object_id) + '.' + OBJECT_NAME(fc.referenced_object_id) AS ref_table, "
                           "COL_NAME(fc.referenced_object_id, fc.referenced_column_id) AS ref_column "
                           "FROM sys.foreign_key_columns fc WHERE fc.parent_object_id=@o", {"o": oid}, 500))
    out = {"table": f"{schema}.{name}", "columns": cols, "foreign_keys": fks}
    if sample_rows > 0:
        sample = _query(server, database, f"SELECT TOP ({int(min(sample_rows, 50))}) * FROM {_qname(schema)}.{_qname(name)}",
                        None, 50)
        out["sample"] = _as_dicts(sample)
    return out


@mcp.tool()
def misa_search_columns(database: str, keyword: str, server: str | None = None) -> dict:
    """Tim cot theo ten tren moi bang (vd 'AccountNumber', 'TotalAmount', 'RefDate') de do cau truc MISA."""
    r = _query(server, database,
               "SELECT OBJECT_SCHEMA_NAME(c.object_id) + '.' + OBJECT_NAME(c.object_id) AS [table], c.name AS [column], "
               "t.name AS type FROM sys.columns c JOIN sys.types t ON t.user_type_id=c.user_type_id "
               "JOIN sys.objects o ON o.object_id=c.object_id "
               "WHERE o.type IN ('U','V') AND o.is_ms_shipped=0 AND c.name LIKE '%' + @k + '%' ORDER BY 1, 2",
               {"k": keyword}, 2000)
    rows = _as_dicts(r)
    return {"count": len(rows), "columns": rows}


# =============================== TOOLS: DOC DU LIEU ===============================
@mcp.tool()
def misa_query(database: str, sql: str, params: dict | None = None, max_rows: int = 200,
               server: str | None = None) -> dict:
    """Chay truy van CHI DOC (SELECT/WITH, mot lenh). Tham so dat ten @ten, truyen qua params {"ten": gia_tri}.
    Bao ve 2 lop: loc tu khoa ghi + chay trong giao dich luon hoan tac. So tien kieu decimal tra ve dang chuoi
    de giu nguyen do chinh xac."""
    _check_read(sql)
    r = _query(server, database, sql, params, max(1, min(max_rows, MAX_ROWS_VIEW)))
    return {"columns": r["columns"], "types": r.get("types"), "rows": r["rows"], "row_count": r["row_count"],
            "truncated": r["truncated"]}


def _write_xlsx(path, columns, types, rows, sheet="Du lieu"):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    wb = Workbook()
    ws = wb.active
    ws.title = sheet[:31]
    ws.append(columns)
    for c in ws[1]:
        c.font = Font(bold=True)
    num = {i for i, t in enumerate(types or []) if t in ("Decimal", "Double", "Single")}
    dates = {i for i, t in enumerate(types or []) if t == "DateTime"}
    for row in rows:
        row = list(row if isinstance(row, list) else [row])
        for i in num:
            if row[i] is not None:
                row[i] = float(row[i])
        for i in dates:
            if row[i]:
                row[i] = _dt.datetime.fromisoformat(row[i])
        ws.append(row)
    for i in dates:
        for cell in ws.iter_cols(min_col=i + 1, max_col=i + 1, min_row=2):
            for c in cell:
                c.number_format = "dd/mm/yyyy"
    ws.freeze_panes = "A2"
    wb.save(path)


@mcp.tool()
def misa_export_query(database: str, sql: str, name: str = "ket_qua", fmt: str = "xlsx", params: dict | None = None,
                      out_dir: str | None = None, server: str | None = None) -> dict:
    """Chay truy van CHI DOC va xuat ra file Excel (.xlsx) hoac .csv. Khong ghi de: ten file co ngay gio.
    Mac dinh luu o Documents\\HP-MISA-Ket-qua (hoac bien MISA_OUT_DIR)."""
    _check_read(sql)
    r = _query(server, database, sql, params, MAX_ROWS_EXPORT, timeout=600)
    folder = out_dir or OUT_DIR
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, f"{_stamp()} - {_safe(name)}.{fmt.lower()}")
    if fmt.lower() == "xlsx":
        _write_xlsx(path, r["columns"], r.get("types"), r["rows"])
    elif fmt.lower() == "csv":
        import csv
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            w.writerow(r["columns"])
            w.writerows(row if isinstance(row, list) else [row] for row in r["rows"])
    else:
        raise ValueError("fmt phai la 'xlsx' hoac 'csv'")
    return {"file": path, "row_count": r["row_count"], "truncated": r["truncated"]}


# =============================== TOOLS: GHI QUA EXCEL NHAP KHAU ===============================
def _norm(s) -> str:
    s = str(s or "").replace("(*)", "").replace("*", "")
    return re.sub(r"\s+", " ", s).strip().lower()


def _header_row(ws, max_scan=20) -> int:
    best, best_n = 1, -1
    for r in range(1, min(ws.max_row, max_scan) + 1):
        n = sum(1 for c in ws[r] if isinstance(c.value, str) and c.value.strip())
        if n > best_n:
            best, best_n = r, n
    return best


def _open_book(path):
    from openpyxl import load_workbook
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xls":
        raise ValueError("File .xls doi cu khong doc duoc. Mo bang Excel, Luu thanh .xlsx roi goi lai.")
    return load_workbook(path, keep_vba=(ext == ".xlsm"))


@mcp.tool()
def misa_read_import_template(template_path: str) -> dict:
    """Doc file Excel MAU NHAP KHAU tai tu MISA (vd mau Nhap khau khach hang, vat tu, chung tu ban hang...):
    tung sheet, dong tieu de, ten cot, so dong du lieu dang co. Cot co dau (*) la bat buoc theo mau MISA."""
    wb = _open_book(template_path)
    sheets = []
    for ws in wb.worksheets:
        hr = _header_row(ws)
        heads = [{"col": c.column_letter, "header": c.value, "required": "*" in str(c.value)}
                 for c in ws[hr] if c.value not in (None, "")]
        data_rows = sum(1 for r in ws.iter_rows(min_row=hr + 1) if any(c.value not in (None, "") for c in r))
        sheets.append({"sheet": ws.title, "header_row": hr, "headers": heads, "data_rows": data_rows,
                       "hidden": ws.sheet_state != "visible"})
    return {"file": template_path, "sheets": sheets}


@mcp.tool()
def misa_fill_import_template(template_path: str, rows: list[dict], sheet: str | None = None,
                              header_row: int | None = None, out_dir: str | None = None,
                              name: str | None = None) -> dict:
    """GHI DU LIEU VAO MISA (cach an toan): chep file mau nhap khau thanh file MOI (khong dong vao file mau),
    dien cac dong rows vao duoi dong tieu de, ghep theo TEN COT (khong phan biet hoa thuong, bo dau (*)).
    Ngay dang 'YYYY-MM-DD' duoc doi thanh ngay Excel. Sau do ke toan mo MISA -> Nhap khau tu Excel -> chon file nay.
    Tra ve cac khoa khong khop cot va cac cot bat buoc (*) con trong de soat truoc khi nhap."""
    if not rows:
        raise ValueError("rows rong")
    wb = _open_book(template_path)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    hr = header_row or _header_row(ws)
    cols = {}
    required = {}
    for c in ws[hr]:
        if c.value not in (None, ""):
            cols.setdefault(_norm(c.value), c.column)
            if "*" in str(c.value):
                required[_norm(c.value)] = str(c.value)
    start = hr + 1
    while any(c.value not in (None, "") for c in ws[start]):
        start += 1
    unmatched, missing_req = set(), []
    for i, row in enumerate(rows):
        r = start + i
        filled = set()
        for k, v in row.items():
            col = cols.get(_norm(k))
            if not col:
                unmatched.add(k)
                continue
            if isinstance(v, str) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", v):
                v = _dt.datetime.strptime(v, "%Y-%m-%d")
                ws.cell(r, col).number_format = "dd/mm/yyyy"
            ws.cell(r, col).value = v
            if v not in (None, ""):
                filled.add(_norm(k))
        lack = [required[k] for k in required if k not in filled]
        if lack:
            missing_req.append({"dong_excel": r, "thieu": lack})
    folder = out_dir or os.path.dirname(os.path.abspath(template_path))
    os.makedirs(folder, exist_ok=True)
    base, ext = os.path.splitext(os.path.basename(template_path))
    base = re.sub(r"^(\d{6}-\d{6} - )+", "", base)  # bo ngay gio cu khi dien tiep vao file da xuat
    out = os.path.join(folder, f"{_stamp()} - {_safe(name or base)}{ext}")
    wb.save(out)
    return {"file": out, "sheet": ws.title, "header_row": hr, "first_row": start, "rows_written": len(rows),
            "khoa_khong_khop_cot": sorted(unmatched), "thieu_cot_bat_buoc": missing_req[:50],
            "buoc_tiep": "Mo MISA SME -> Tep -> Nhap khau du lieu tu Excel (ten menu co the khac theo ban MISA) -> chon file tren."}


# =============================== TOOLS: SAO LUU & GHI THANG (TAT SAN) ===============================
def _backup(server, database, folder) -> str:
    srv = _server(server)
    if not folder:
        d = _as_dicts(_query(srv, database, "SELECT TOP 1 physical_name FROM sys.database_files WHERE type = 0", None, 1))
        folder = os.path.dirname(d[0]["physical_name"])
    path = os.path.join(folder, f"{_safe(database)}_hpmisa_{_stamp()}.bak")
    r = _run({"op": "write", "server": srv, "database": database, "backup_file": path,
              "sql": "SELECT 1 WHERE 1 = 0", "timeout": 60}, timeout=3700)
    return r.get("backup_file", path)


@mcp.tool()
def misa_backup_database(database: str, folder: str | None = None, server: str | None = None) -> dict:
    """Sao luu CSDL bang BACKUP ... COPY_ONLY (khong lam xao tron chuoi sao luu cua MISA). File .bak nam tren
    MAY CHU SQL; folder phai la thu muc ma dich vu SQL Server ghi duoc (bo trong = thu muc chua file du lieu)."""
    return {"backup_file": _backup(server, database, folder)}


@mcp.tool()
def misa_execute_write(database: str, sql: str, confirm: bool = False, params: dict | None = None,
                       max_affected: int = 100, backup_folder: str | None = None, server: str | None = None) -> dict:
    """GHI THANG vao CSDL MISA - TAT SAN, NGUY HIEM: bo qua kiem tra nghiep vu cua MISA, de lech so sach.
    Chi chay khi: bien moi truong MISA_ALLOW_WRITE=1 VA confirm=True (Claude phai hoi va duoc nguoi dung dong y
    tung lenh). Tu dong sao luu CSDL truoc, chay trong giao dich, vuot max_affected dong thi hoan tac.
    Chi nhan mot lenh INSERT/UPDATE/DELETE/MERGE. Uu tien dung misa_fill_import_template."""
    if os.environ.get("MISA_ALLOW_WRITE") != "1":
        raise PermissionError("Ghi thang SQL dang TAT. Dung misa_fill_import_template (nhap khau Excel). "
                              "Neu chu may thuc su muon bat: dat MISA_ALLOW_WRITE=1 trong cau hinh MCP.")
    if not confirm:
        raise PermissionError("Can confirm=True sau khi nguoi dung dong y ro rang voi lenh nay.")
    _check_write(sql)
    srv = _server(server)
    bak = _backup(srv, database, backup_folder)
    r = _run({"op": "write", "server": srv, "database": database, "sql": sql, "params": params,
              "max_affected": max_affected, "timeout": 300}, timeout=400)
    return {"rows_affected": r.get("rows_affected"), "backup_file": bak}


if __name__ == "__main__":
    mcp.run()
