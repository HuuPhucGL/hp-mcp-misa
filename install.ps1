# install.ps1 - Cai hp-misa (MCP cho MISA SME) tren may khach hang.
# Cach chay:  powershell -ExecutionPolicy Bypass -File install.ps1
# Tuy chon:   -Server "TEN-MAY\TEN-INSTANCE"   chi dinh SQL Server cua MISA (bo trong = tu tim)
#             -NoRegister                       chi tao moi truong Python, khong dang ky vao Claude
param([string]$Server = '', [switch]$NoRegister)

$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path

Write-Host '1) Kiem tra Python 3.10+ ...'
$py = $null
foreach ($c in @('py -3.13', 'py -3.12', 'py -3.11', 'py -3.10', 'python')) {
    try {
        $v = & cmd /c "$c --version" 2>$null
        if ($LASTEXITCODE -eq 0 -and $v -match 'Python 3\.(1[0-9])') { $py = $c; break }
    } catch { }
}
if (-not $py) { throw 'Chua co Python 3.10 tro len. Cai tu python.org (tick "Add python.exe to PATH") roi chay lai.' }
Write-Host "   Dung: $py"

Write-Host '2) Tao moi truong .venv va cai thu vien (mcp, openpyxl) ...'
& cmd /c "$py -m venv `"$here\.venv`""
& "$here\.venv\Scripts\python.exe" -m pip install -q -r "$here\requirements.txt"

Write-Host '3) Tim SQL Server tren may ...'
$inst = @()
foreach ($k in 'HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL') {
    if (Test-Path $k) { (Get-ItemProperty $k).PSObject.Properties | Where-Object { $_.Name -notlike 'PS*' } | ForEach-Object { $inst += $_.Name } }
}
if ($inst.Count) { Write-Host "   Instance: $($inst -join ', ')" } else { Write-Warning '   Khong thay SQL Server tren may nay (MISA co the dung may chu khac: dung -Server).' }

if (-not $NoRegister) {
    Write-Host '4) Dang ky MCP hp-misa vao Claude ...'
    & "$here\.venv\Scripts\python.exe" "$here\register.py" --server "$Server"
    Write-Host '   Xong. Khoi dong lai Claude, go: "kiem tra ket noi MISA" (tool misa_ping).'
}
