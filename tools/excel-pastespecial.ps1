# Esegue con Excel vero (istanza privata e nascosta) una serie di Copia + Incolla speciale su un foglio preparato e scrive formule e valori delle aree indicate.
# Specifica JSON: { setup: [{a:"A1", f:"2"}...], ops: [{src:"A1:C1", dst:"E7", what:-4104, op:-4142, tr:true}], out: ["E7:E9", ...] }
param([Parameter(Mandatory)][string]$Spec, [Parameter(Mandatory)][string]$Out)
. "$PSScriptRoot\Excel-Com.ps1"
$spec = Get-Content -Raw -Path $Spec | ConvertFrom-Json
$h = Start-Xl
$res = [ordered]@{ ok = $false; error = $null; cells = @() }
try {
    $xl = $h.App
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    foreach ($s in $spec.setup) { $ws.Range($s.a).Formula = $s.f }
    foreach ($o in $spec.ops) {
        [void]$ws.Range($o.src).Copy()
        [void]$ws.Range($o.dst).PasteSpecial([int]$o.what, [int]$o.op, $false, [bool]$o.tr)
        $xl.CutCopyMode = 0
    }
    $xl.CalculateFull()
    foreach ($rng in $spec.out) {
        foreach ($c in $ws.Range($rng).Cells) {
            $v = $c.Value2; $t = 'n'; $e = $null
            if ($v -is [int]) { $t = 'e'; $e = $v; $v = $null } elseif ($v -is [string]) { $t = 's' } elseif ($v -is [bool]) { $t = 'b' } elseif ($null -eq $v) { $t = 'z' }
            $res.cells += [ordered]@{ a = $c.Address($false, $false); f = $c.Formula; t = $t; v = $v; e = $e }
        }
    }
    $res.ok = $true
    $wb.Close($false)
} catch { $res.error = $_.Exception.Message }
finally { Stop-Xl $h }
$res | ConvertTo-Json -Depth 6 -Compress | Set-Content -Path $Out -Encoding UTF8
if (-not $res.ok) { Write-Error ("Excel: " + $res.error); exit 1 }
