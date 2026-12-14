# misa_worker.ps1 - tien trinh phu PowerShell, ket noi SQL Server cua MISA SME bang System.Data.SqlClient
# (co san trong .NET Framework cua Windows, khong can cai driver ODBC).
# Duoc server.py goi:  powershell -NoProfile -ExecutionPolicy Bypass -File misa_worker.ps1 -Request req.json -Response res.json
# Mat khau SQL (neu dung SQL login) lay tu bien moi truong MISA_SQL_PASSWORD, khong ghi vao file yeu cau.

param(
    [Parameter(Mandatory = $true)][string]$Request,
    [Parameter(Mandatory = $true)][string]$Response
)
$ErrorActionPreference = 'Stop'

function Write-Result($obj) {
    $json = $obj | ConvertTo-Json -Depth 8 -Compress
    [IO.File]::WriteAllText($Response, $json, (New-Object Text.UTF8Encoding($false)))
}

function Get-Inner($ex) { while ($null -ne $ex.InnerException) { $ex = $ex.InnerException }; return $ex }

# ---- Tim SQL Server va MISA da cai tren may ----
function Find-Local {
    $out = [ordered]@{ sql_instances = @(); sql_services = @(); misa_apps = @(); misa_shortcuts = @() }
    foreach ($k in 'HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL',
                   'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Microsoft SQL Server\Instance Names\SQL') {
        if (Test-Path $k) {
            (Get-ItemProperty $k).PSObject.Properties | Where-Object { $_.Name -notlike 'PS*' } | ForEach-Object {
                $name = if ($_.Name -eq 'MSSQLSERVER') { $env:COMPUTERNAME } else { "$env:COMPUTERNAME\$($_.Name)" }
                if ($out.sql_instances -notcontains $name) { $out.sql_instances += $name }
            }
        }
    }
    Get-Service -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '^(MSSQL\$|MSSQLSERVER$)|MISA' } | ForEach-Object {
        $out.sql_services += [ordered]@{ name = $_.Name; display = $_.DisplayName; status = $_.Status.ToString() }
    }
    $keys = 'HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*',
            'HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
            'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*'
    Get-ItemProperty $keys -ErrorAction SilentlyContinue | Where-Object { $_.DisplayName -match 'MISA' } | ForEach-Object {
        $out.misa_apps += [ordered]@{ name = $_.DisplayName; version = $_.DisplayVersion; location = $_.InstallLocation }
    }
    $sh = New-Object -ComObject WScript.Shell
    foreach ($d in @([Environment]::GetFolderPath('Desktop'), [Environment]::GetFolderPath('CommonDesktopDirectory')) | Where-Object { $_ -and (Test-Path $_) }) {
        Get-ChildItem $d -Filter '*.lnk' -ErrorAction SilentlyContinue | Where-Object { $_.Name -match 'MISA' } | ForEach-Object {
            $out.misa_shortcuts += [ordered]@{ shortcut = $_.Name; target = $sh.CreateShortcut($_.FullName).TargetPath }
        }
    }
    return $out
}

function Open-Conn($server, $database, $timeout) {
    $b = New-Object Data.SqlClient.SqlConnectionStringBuilder
    $b['Data Source'] = $server
    if ($database) { $b['Initial Catalog'] = $database }
    $user = $env:MISA_SQL_USER
    if ($user) { $b['User ID'] = $user; $b['Password'] = $env:MISA_SQL_PASSWORD }
    else { $b['Integrated Security'] = $true }
    $b['Connect Timeout'] = 15
    $b['Application Name'] = 'hp-mcp-misa'
    $c = New-Object Data.SqlClient.SqlConnection $b.ConnectionString
    $c.Open()
    return $c
}

# Chuyen gia tri SQL sang kieu JSON doc duoc
function Convert-Cell($v) {
    if ($v -is [DBNull] -or $null -eq $v) { return $null }
    if ($v -is [DateTime]) { return $v.ToString('yyyy-MM-ddTHH:mm:ss') }
    if ($v -is [Guid]) { return $v.ToString() }
    if ($v -is [byte[]]) { return "<nhi phan $($v.Length) byte>" }
    if ($v -is [decimal]) { return [string]$v }   # giu nguyen do chinh xac so tien
    return $v
}

# Chay cau lenh, tra ve {columns, rows, truncated}; params la bang ten -> gia tri
function Invoke-Sql($conn, $tran, [string]$sql, $params, [int]$maxRows, [int]$timeout) {
    $cmd = $conn.CreateCommand()
    $cmd.CommandText = $sql
    $cmd.CommandTimeout = $timeout
    if ($tran) { $cmd.Transaction = $tran }
    if ($params) {
        foreach ($p in $params.PSObject.Properties) {
            $val = if ($null -eq $p.Value) { [DBNull]::Value } else { $p.Value }
            [void]$cmd.Parameters.AddWithValue('@' + $p.Name, $val)
        }
    }
    $r = $cmd.ExecuteReader()
    try {
        $cols = @(); $types = @()
        for ($i = 0; $i -lt $r.FieldCount; $i++) { $cols += $r.GetName($i); $types += $r.GetFieldType($i).Name }
        $rows = New-Object Collections.ArrayList
        $trunc = $false
        while ($r.Read()) {
            if ($rows.Count -ge $maxRows) { $trunc = $true; break }
            $row = New-Object object[] $r.FieldCount
            for ($i = 0; $i -lt $r.FieldCount; $i++) { $row[$i] = Convert-Cell $r.GetValue($i) }
            [void]$rows.Add($row)
        }
        return [ordered]@{ columns = $cols; types = $types; rows = $rows.ToArray(); row_count = $rows.Count; truncated = $trunc }
    } finally { $r.Close() }
}

$req = $null
try {
    $req = Get-Content -Raw -Encoding UTF8 $Request | ConvertFrom-Json
    $res = [ordered]@{ ok = $true; op = $req.op }
    $timeout = if ($req.timeout) { [int]$req.timeout } else { 120 }
    $maxRows = if ($req.max_rows) { [int]$req.max_rows } else { 200 }

    switch ($req.op) {
        'find' { $res.local = Find-Local }

        'ping' {
            $c = Open-Conn $req.server $null $timeout
            try {
                $q = Invoke-Sql $c $null "SELECT @@SERVERNAME AS server_name, CAST(SERVERPROPERTY('ProductVersion') AS nvarchar(50)) AS version, CAST(SERVERPROPERTY('Edition') AS nvarchar(100)) AS edition, SUSER_SNAME() AS login_name" $null 1 $timeout
                $res.server = $req.server; $res.info = $q
            } finally { $c.Close() }
        }

        'query' {
            # CHI DOC: chay trong giao dich va LUON rollback, khoa ghi bang SET TRANSACTION READ ONLY khong co tren SQL Server
            # nen bao ve 2 lop: server.py loc cau lenh + giao dich luon rollback o day.
            $c = Open-Conn $req.server $req.database $timeout
            try {
                $t = $c.BeginTransaction()
                try { $res.result = Invoke-Sql $c $t $req.sql $req.params $maxRows $timeout }
                finally { $t.Rollback() }
            } finally { $c.Close() }
        }

        'write' {
            # GHI THANG: sao luu COPY_ONLY truoc, chay trong giao dich, loi thi rollback
            $c = Open-Conn $req.server $req.database $timeout
            try {
                if ($req.backup_file) {
                    $b = $c.CreateCommand(); $b.CommandTimeout = 3600
                    $b.CommandText = 'BACKUP DATABASE [' + $req.database.Replace(']', ']]') + '] TO DISK = @f WITH COPY_ONLY, INIT, CHECKSUM'
                    [void]$b.Parameters.AddWithValue('@f', $req.backup_file)
                    [void]$b.ExecuteNonQuery()
                    $res.backup_file = $req.backup_file
                }
                $t = $c.BeginTransaction()
                try {
                    $cmd = $c.CreateCommand(); $cmd.Transaction = $t; $cmd.CommandTimeout = $timeout
                    $cmd.CommandText = $req.sql
                    if ($req.params) { foreach ($p in $req.params.PSObject.Properties) { [void]$cmd.Parameters.AddWithValue('@' + $p.Name, $(if ($null -eq $p.Value) { [DBNull]::Value } else { $p.Value })) } }
                    $n = $cmd.ExecuteNonQuery()
                    if ($req.max_affected -and $n -gt [int]$req.max_affected) {
                        throw "So dong bi anh huong ($n) vuot gioi han max_affected=$($req.max_affected). Da hoan tac."
                    }
                    $t.Commit()
                    $res.rows_affected = $n
                } catch { try { $t.Rollback() } catch { }; throw }
            } finally { $c.Close() }
        }

        default { throw "Lenh khong ho tro: $($req.op)" }
    }
    Write-Result $res
    exit 0
} catch {
    $ex = Get-Inner $_.Exception
    Write-Result ([ordered]@{ ok = $false; op = $(if ($req) { $req.op } else { $null }); error = $ex.Message; error_type = $ex.GetType().FullName })
    exit 1
}
