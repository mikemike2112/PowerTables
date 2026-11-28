# Esegue con Excel vero (istanza privata e nascosta) una serie di Copia + Incolla speciale su un foglio preparato e scrive formule e valori delle aree indicate.
# Specifica JSON: { setup: [{a:"A1", f:"2"}...], ops: [{src:"A1:C1", dst:"E7", what:-4104, op:-4142, tr:true}], out: ["E7:E9", ...] }
param([Parameter(Mandatory)][string]$SpecPath, [Parameter(Mandatory)][string]$Out)
. "$PSScriptRoot\Excel-Com.ps1"
$specObj = Get-Content -Raw -Path $SpecPath | ConvertFrom-Json
# Windows PowerShell 5.1: ConvertFrom-Json può restituire gli array come un solo oggetto; ForEach-Object li srotola sempre
$setupList = @($specObj.setup | ForEach-Object { $_ }); $opsList = @($specObj.ops | ForEach-Object { $_ }); $outList = @($specObj.out | ForEach-Object { $_ })
$h = Start-Xl
$cells = New-Object System.Collections.ArrayList
$res = [ordered]@{ ok = $false; error = $null; log = @(); cells = $cells }
try {
    $xl = $h.App
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $ws.Activate()
    $res.log += "setup=" + $setupList.Count + " ops=" + $opsList.Count + " out=" + $outList.Count
    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    foreach ($st in $setupList) {
        $addr = [string]$st.a; $txt = [string]$st.f
        try {
            $cell = $ws.Range($addr)
            if ($txt.StartsWith('=')) { $cell.Formula = $txt }
            else { $d = 0.0; if ([double]::TryParse($txt, [System.Globalization.NumberStyles]::Float, $inv, [ref]$d)) { $cell.Value2 = $d } else { $cell.Formula = $txt } }   # ponytail: testo via .Formula (Value2 = stringa dà "cast non valido" via COM in PS 5.1)
            $res.log += ("setup " + $addr + " = " + $txt + " ok")
        } catch { $res.log += ("setup " + $addr + " = '" + $txt + "' ERRORE " + $_.Exception.Message); throw ("setup fallito su " + $addr + " = '" + $txt + "': " + $_.Exception.Message) }
    }
    foreach ($o in $opsList) {
        [void]$ws.Range([string]$o.src).Copy()
        $r = $ws.Range([string]$o.dst).PasteSpecial([int]$o.what, [int]$o.op, $false, [bool]$o.tr)
        $res.log += ("paste " + $o.src + " -> " + $o.dst + " = " + $r)
        # ponytail: CutCopyMode non resettato (l'interop tipizzato rifiuta 0/$false); la copia successiva sovrascrive gli appunti
    }
    $xl.CalculateFull()
    foreach ($rng in $outList) {
        $rg = $ws.Range([string]$rng)
        for ($i = 1; $i -le $rg.Rows.Count; $i++) { for ($j = 1; $j -le $rg.Columns.Count; $j++) {
            $c = $rg.Cells.Item($i, $j)
            $v = $c.Value2; $t = 'n'; $e = $null
            if ($v -is [int]) { $t = 'e'; $e = $v; $v = $null } elseif ($v -is [string]) { $t = 's' } elseif ($v -is [bool]) { $t = 'b' } elseif ($null -eq $v) { $t = 'z' }
            [void]$cells.Add([ordered]@{ a = [string]$c.Address($false, $false); f = [string]$c.Formula; t = $t; v = $v; e = $e })
        } }
    }
    $res.ok = $true
    $wb.Close($false)
} catch { $res.error = $_.Exception.Message + " @ " + $_.InvocationInfo.PositionMessage }
finally { Stop-Xl $h }
$res | ConvertTo-Json -Depth 6 -Compress | Set-Content -Path $Out -Encoding UTF8
if (-not $res.ok) { Write-Error ("Excel: " + $res.error); exit 1 }
