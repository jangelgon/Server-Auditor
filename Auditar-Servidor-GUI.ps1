<#
.SYNOPSIS
    Herramienta grafica (GUI) de auditoria y comparativa de hardware/firmware de servidores via Redfish (iDRAC, iLO, XCC, IMM, etc.).
.DESCRIPTION
    Permite auditar servidores individuales o comparar de 2 a 5 servidores simultaneamente,
    exportando los resultados a Excel (.xlsx) nativo con pestanas separadas por subsistema,
    informe HTML interactivo y CSV detallado.
.NOTES
    Autor: jangelgon1
    Licencia: MIT
#>

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

if (-not ("TrustAllCertsPolicy" -as [type])) {
    Add-Type @"
        using System.Net;
        using System.Security.Cryptography.X509Certificates;
        public class TrustAllCertsPolicy : ICertificatePolicy {
            public bool CheckValidationResult(
                ServicePoint srvPoint, X509Certificate certificate,
                WebRequest request, int certificateProblem) {
                return true;
            }
        }
"@
    [System.Net.ServicePointManager]::CertificatePolicy = New-Object TrustAllCertsPolicy
}

$Script:ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Path }
if (-not $Script:ScriptDir) { $Script:ScriptDir = (Get-Location).Path }

$Script:OutputFolder = $Script:ScriptDir
$Script:LastGeneratedFile = $null
$Script:HistoryFile = Join-Path $Script:ScriptDir "historial_bmc.json"

function Get-BmcHistory {
    if (Test-Path $Script:HistoryFile) {
        try {
            $raw = Get-Content -Path $Script:HistoryFile -Raw -Encoding UTF8
            $obj = $raw | ConvertFrom-Json
            if ($obj) { return $obj }
        } catch {}
    }
    return [PSCustomObject]@{ Ips = @(); LastUser = "root"; LastOutputFolder = $Script:ScriptDir }
}

function Save-BmcHistory {
    param(
        [string[]]$NewIps,
        [string]$User,
        [string]$OutFolder
    )
    $hist = Get-BmcHistory
    $ipList = @()
    if ($hist.Ips) { $ipList += $hist.Ips }
    foreach ($ip in $NewIps) {
        if ($ip -and ($ipList -notcontains $ip)) {
            $ipList += $ip
        }
    }
    $data = [PSCustomObject]@{
        Ips              = $ipList | Select-Object -Last 30
        LastUser         = $User
        LastOutputFolder = $OutFolder
    }
    $data | ConvertTo-Json -Depth 3 | Set-Content -Path $Script:HistoryFile -Encoding UTF8
}

function Escape-Xml {
    param([string]$Text)
    if ($null -eq $Text) { return "" }
    return $Text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace('"', "&quot;").Replace("'", "&apos;")
}

function Get-ExcelColumnName {
    param([int]$ColumnNumber)
    $dividend = $ColumnNumber
    $columnName = ""
    while ($dividend -gt 0) {
        $modulo = ($dividend - 1) % 26
        $columnName = [char](65 + $modulo) + $columnName
        $dividend = [math]::Floor(($dividend - $modulo) / 26)
    }
    return $columnName
}

function Export-ComparisonXlsx {
    param(
        [Parameter(Mandatory=$true)][array]$Rows,
        [Parameter(Mandatory=$true)][string]$FilePath
    )

    if (Test-Path $FilePath) { Remove-Item -Path $FilePath -Force }

    $subsystems = @("Resumen_Total", "Sistema", "BMC", "BIOS", "NIC", "RAID", "Sensores")
    $sheetMap = @{
        "Resumen_Total" = $Rows
        "Sistema"       = @($Rows | Where-Object { $_.Subsistema -eq "Sistema" })
        "BMC"           = @($Rows | Where-Object { $_.Subsistema -eq "BMC" })
        "BIOS"          = @($Rows | Where-Object { $_.Subsistema -eq "BIOS" })
        "NIC"           = @($Rows | Where-Object { $_.Subsistema -eq "NIC" })
        "RAID"          = @($Rows | Where-Object { $_.Subsistema -eq "RAID" })
        "Sensores"      = @($Rows | Where-Object { $_.Subsistema -eq "Sensores" })
    }

    $headers = @()
    if ($Rows.Count -gt 0) {
        $headers = $Rows[0].PSObject.Properties.Name
    } else {
        $headers = @("Subsistema", "Parametro", "Estado")
    }

    $zip = [System.IO.Compression.ZipFile]::Open($FilePath, [System.IO.Compression.ZipArchiveMode]::Create)

    function Add-ZipEntry {
        param($Archive, [string]$EntryName, [string]$Content)
        $entry = $Archive.CreateEntry($EntryName)
        $writer = New-Object System.IO.StreamWriter($entry.Open(), (New-Object System.Text.UTF8Encoding($false)))
        $writer.Write($Content)
        $writer.Close()
    }

    # [Content_Types].xml
    $overrides = ""
    for ($i = 1; $i -le $subsystems.Count; $i++) {
        $overrides += "<Override PartName=`"/xl/worksheets/sheet$i.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml`"/>`n"
    }
    $contentTypes = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  $overrides
</Types>
"@
    Add-ZipEntry $zip "[Content_Types].xml" $contentTypes

    # _rels/.rels
    $rels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
"@
    Add-ZipEntry $zip "_rels/.rels" $rels

    # xl/_rels/workbook.xml.rels
    $wbRelsItems = ""
    for ($i = 1; $i -le $subsystems.Count; $i++) {
        $wbRelsItems += "<Relationship Id=`"rId$i`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet`" Target=`"worksheets/sheet$i.xml`"/>`n"
    }
    $styleRelId = $subsystems.Count + 1
    $wbRelsItems += "<Relationship Id=`"rId$styleRelId`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles`" Target=`"styles.xml`"/>"
    $wbRels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  $wbRelsItems
</Relationships>
"@
    Add-ZipEntry $zip "xl/_rels/workbook.xml.rels" $wbRels

    # xl/workbook.xml
    $sheetsXml = ""
    for ($i = 0; $i -lt $subsystems.Count; $i++) {
        $idx = $i + 1
        $sName = Escape-Xml $subsystems[$i]
        $sheetsXml += "<sheet name=`"$sName`" sheetId=`"$idx`" r:id=`"rId$idx`"/>`n"
    }
    $workbookXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    $sheetsXml
  </sheets>
</workbook>
"@
    Add-ZipEntry $zip "xl/workbook.xml" $workbookXml

    # xl/styles.xml (0: normal, 1: header azul oscuro texto blanco, 2: fila DIFERENTE amarillo suave)
    $stylesXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="10"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
  </fonts>
  <fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1E3A8A"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF08A"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFD1D5DB"/></left>
      <right style="thin"><color rgb="FFD1D5DB"/></right>
      <top style="thin"><color rgb="FFD1D5DB"/></top>
      <bottom style="thin"><color rgb="FFD1D5DB"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="3">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1"/>
  </cellXfs>
</styleSheet>
"@
    Add-ZipEntry $zip "xl/styles.xml" $stylesXml

    # Generar cada hoja
    for ($sIdx = 0; $sIdx -lt $subsystems.Count; $sIdx++) {
        $subName = $subsystems[$sIdx]
        $dataRows = $sheetMap[$subName]
        $colCount = $headers.Count
        $lastColLetter = Get-ExcelColumnName $colCount
        $totalRowCount = $dataRows.Count + 1

        $colsXml = "<cols>`n"
        for ($c = 1; $c -le $colCount; $c++) {
            $width = if ($c -eq 1) { 16 } elseif ($c -eq 2) { 34 } else { 26 }
            $colsXml += "<col min=`"$c`" max=`"$c`" width=`"$width`" customWidth=`"1`"/>`n"
        }
        $colsXml += "</cols>"

        $sb = New-Object System.Text.StringBuilder
        [void]$sb.AppendLine('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
        [void]$sb.AppendLine('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
        [void]$sb.AppendLine($colsXml)
        [void]$sb.AppendLine('<sheetData>')

        # Fila 1: Encabezados
        [void]$sb.Append('<row r="1">')
        for ($c = 0; $c -lt $colCount; $c++) {
            $cellRef = "$(Get-ExcelColumnName ($c + 1))1"
            $val = Escape-Xml $headers[$c]
            [void]$sb.Append("<c r=`"$cellRef`" s=`"1`" t=`"inlineStr`"><is><t>$val</t></is></c>")
        }
        [void]$sb.AppendLine('</row>')

        # Filas de datos
        for ($r = 0; $r -lt $dataRows.Count; $r++) {
            $excelRow = $r + 2
            $rowObj = $dataRows[$r]
            $isDiff = ($rowObj.Estado -eq "DIFERENTE")
            $styleIdx = if ($isDiff) { "2" } else { "0" }

            [void]$sb.Append("<row r=`"$excelRow`">")
            for ($c = 0; $c -lt $colCount; $c++) {
                $propName = $headers[$c]
                $cellRef = "$(Get-ExcelColumnName ($c + 1))$excelRow"
                $rawVal = [string]$rowObj.$propName
                $val = Escape-Xml $rawVal
                [void]$sb.Append("<c r=`"$cellRef`" s=`"$styleIdx`" t=`"inlineStr`"><is><t>$val</t></is></c>")
            }
            [void]$sb.AppendLine('</row>')
        }

        [void]$sb.AppendLine('</sheetData>')
        [void]$sb.AppendLine("<autoFilter ref=`"A1:${lastColLetter}${totalRowCount}`"/>")
        [void]$sb.AppendLine('</worksheet>')

        Add-ZipEntry $zip "xl/worksheets/sheet$($sIdx + 1).xml" $sb.ToString()
    }

    $zip.Dispose()
}

function Invoke-RedfishGet {
    param(
        [string]$BaseUrl,
        [string]$Endpoint,
        [hashtable]$Headers
    )
    try {
        $uri = "$BaseUrl$Endpoint"
        return Invoke-RestMethod -Uri $uri -Method Get -Headers $Headers -TimeoutSec 15 -ErrorAction Stop
    } catch {
        return $null
    }
}

function Get-ServerAuditData {
    param(
        [string]$Ip,
        [string]$User,
        [string]$Pass
    )

    $baseUrl = "https://$Ip"
    $pair = "${User}:${Pass}"
    $bytes = [System.Text.Encoding]::ASCII.GetBytes($pair)
    $base64 = [Convert]::ToBase64String($bytes)
    $headers = @{
        "Authorization" = "Basic $base64"
        "Accept"        = "application/json"
    }

    $items = @()
    function Add-Metric {
        param([string]$Sub, [string]$Param, [string]$Val)
        $items += [PSCustomObject]@{
            Subsistema = $Sub
            Parametro  = $Param
            Valor      = if ([string]::IsNullOrWhiteSpace($Val)) { "N/D" } else { $Val.Trim() }
        }
    }

    $root = Invoke-RedfishGet -BaseUrl $baseUrl -Endpoint "/redfish/v1" -Headers $headers
    if (-not $root) {
        throw "No se pudo conectar con Redfish en $Ip (verifique IP, red o credenciales)."
    }

    # 1. Sistema
    $sysCol = Invoke-RedfishGet -BaseUrl $baseUrl -Endpoint "/redfish/v1/Systems" -Headers $headers
    $sysUri = if ($sysCol.Members -and $sysCol.Members.Count -gt 0) { $sysCol.Members[0].'@odata.id' } else { "/redfish/v1/Systems/System.Embedded.1" }
    $sys = Invoke-RedfishGet -BaseUrl $baseUrl -Endpoint $sysUri -Headers $headers

    if ($sys) {
        Add-Metric "Sistema" "Fabricante" $sys.Manufacturer
        Add-Metric "Sistema" "Modelo" $sys.Model
        Add-Metric "Sistema" "Numero de Serie / Service Tag" $sys.SerialNumber
        Add-Metric "Sistema" "SKU / Part Number" $sys.SKU
        Add-Metric "Sistema" "Hostname" $sys.HostName
        Add-Metric "Sistema" "Estado Energia" $sys.PowerState
        Add-Metric "Sistema" "Estado Salud Global" $sys.Status.Health
        Add-Metric "Sistema" "Version BIOS" $sys.BiosVersion
        if ($sys.ProcessorSummary) {
            Add-Metric "Sistema" "CPU Modelo" $sys.ProcessorSummary.Model
            Add-Metric "Sistema" "CPU Cantidad" ([string]$sys.ProcessorSummary.Count)
        }
        if ($sys.MemorySummary) {
            Add-Metric "Sistema" "Memoria RAM Total (GiB)" ([string]$sys.MemorySummary.TotalSystemMemoryGiB)
        }
    }

    # 2. BMC / Managers
    $mgrCol = Invoke-RedfishGet -BaseUrl $baseUrl -Endpoint "/redfish/v1/Managers" -Headers $headers
    $mgrUri = if ($mgrCol.Members -and $mgrCol.Members.Count -gt 0) { $mgrCol.Members[0].'@odata.id' } else { "/redfish/v1/Managers/iDRAC.Embedded.1" }
    $mgr = Invoke-RedfishGet -BaseUrl $baseUrl -Endpoint $mgrUri -Headers $headers

    if ($mgr) {
        Add-Metric "BMC" "Tipo Controladora" $mgr.ManagerType
        Add-Metric "BMC" "Modelo BMC" $mgr.Model
        Add-Metric "BMC" "Firmware BMC" $mgr.FirmwareVersion
        Add-Metric "BMC" "Estado Salud BMC" $mgr.Status.Health
    }

    # 3. BIOS Atributos clave
    if ($sys -and $sys.Bios.'@odata.id') {
        $bios = Invoke-RedfishGet -BaseUrl $baseUrl -Endpoint $sys.Bios.'@odata.id' -Headers $headers
        if ($bios -and $bios.Attributes) {
            $attrProps = $bios.Attributes.PSObject.Properties
            $interesting = @("BootMode", "SysProfile", "ProcVirtualization", "ProcHyperThreading", "SriovGlobalEnable", "MemOpMode", "SecureBoot")
            foreach ($key in $interesting) {
                $found = $attrProps | Where-Object { $_.Name -match $key } | Select-Object -First 1
                if ($found) {
                    Add-Metric "BIOS" $found.Name ([string]$found.Value)
                }
            }
        }
    }

    # 4. NIC / Interfaces de Red
    if ($sys -and $sys.EthernetInterfaces.'@odata.id') {
        $ethCol = Invoke-RedfishGet -BaseUrl $baseUrl -Endpoint $sys.EthernetInterfaces.'@odata.id' -Headers $headers
        if ($ethCol -and $ethCol.Members) {
            foreach ($m in $ethCol.Members) {
                $nic = Invoke-RedfishGet -BaseUrl $baseUrl -Endpoint $m.'@odata.id' -Headers $headers
                if ($nic) {
                    $nicLabel = if ($nic.Name) { $nic.Name } else { $nic.Id }
                    $mac = if ($nic.MACAddress) { $nic.MACAddress } else { "N/D" }
                    $spd = if ($nic.SpeedMbps) { "$($nic.SpeedMbps) Mbps" } else { "N/D" }
                    $lnk = if ($nic.LinkStatus) { $nic.LinkStatus } else { "N/D" }
                    Add-Metric "NIC" "$nicLabel (MAC / Velocidad / Enlace)" "$mac | $spd | $lnk"
                }
            }
        }
    }

    # 5. RAID / Storage
    if ($sys -and $sys.Storage.'@odata.id') {
        $stCol = Invoke-RedfishGet -BaseUrl $baseUrl -Endpoint $sys.Storage.'@odata.id' -Headers $headers
        if ($stCol -and $stCol.Members) {
            foreach ($m in $stCol.Members) {
                $st = Invoke-RedfishGet -BaseUrl $baseUrl -Endpoint $m.'@odata.id' -Headers $headers
                if ($st) {
                    $stName = if ($st.Name) { $st.Name } else { $st.Id }
                    $fw = if ($st.StorageControllers -and $st.StorageControllers.Count -gt 0) { $st.StorageControllers[0].FirmwareVersion } else { "N/D" }
                    $drvCount = if ($st.Drives) { $st.Drives.Count } else { 0 }
                    Add-Metric "RAID" "$stName (Firmware / Discos)" "FW: $fw | Discos: $drvCount"
                }
            }
        }
    }

    # 6. Sensores (Chasis -> Thermal & Power)
    $chasCol = Invoke-RedfishGet -BaseUrl $baseUrl -Endpoint "/redfish/v1/Chassis" -Headers $headers
    $chasUri = if ($chasCol.Members -and $chasCol.Members.Count -gt 0) { $chasCol.Members[0].'@odata.id' } else { "/redfish/v1/Chassis/System.Embedded.1" }
    $chas = Invoke-RedfishGet -BaseUrl $baseUrl -Endpoint $chasUri -Headers $headers

    if ($chas) {
        if ($chas.Thermal.'@odata.id') {
            $therm = Invoke-RedfishGet -BaseUrl $baseUrl -Endpoint $chas.Thermal.'@odata.id' -Headers $headers
            if ($therm -and $therm.Temperatures) {
                foreach ($t in ($therm.Temperatures | Select-Object -First 6)) {
                    if ($null -ne $t.ReadingCelsius) {
                        Add-Metric "Sensores" "Temp: $($t.Name)" "$($t.ReadingCelsius) C ($($t.Status.Health))"
                    }
                }
            }
            if ($therm -and $therm.Fans) {
                $fanOk = @($therm.Fans | Where-Object { $_.Status.Health -eq "OK" }).Count
                Add-Metric "Sensores" "Ventiladores Saludables" "$fanOk / $($therm.Fans.Count)"
            }
        }
        if ($chas.Power.'@odata.id') {
            $pwr = Invoke-RedfishGet -BaseUrl $baseUrl -Endpoint $chas.Power.'@odata.id' -Headers $headers
            if ($pwr -and $pwr.PowerControl -and $pwr.PowerControl.Count -gt 0) {
                $watts = $pwr.PowerControl[0].PowerConsumedWatts
                if ($null -ne $watts) {
                    Add-Metric "Sensores" "Consumo Electrico Actual" "$watts W"
                }
            }
            if ($pwr -and $pwr.PowerSupplies) {
                $psuOk = @($pwr.PowerSupplies | Where-Object { $_.Status.Health -eq "OK" }).Count
                Add-Metric "Sensores" "Fuentes Alimentacion (PSU) OK" "$psuOk / $($pwr.PowerSupplies.Count)"
            }
        }
    }

    return $items
}

function Export-ComparisonHtml {
    param(
        [array]$Rows,
        [string[]]$ServerIps,
        [string]$FilePath
    )

    $ths = "<th>Subsistema</th><th>Parámetro</th>"
    foreach ($ip in $ServerIps) { $ths += "<th>Servidor ($ip)</th>" }
    if ($ServerIps.Count -gt 1) { $ths += "<th>Estado</th>" }

    $trs = ""
    foreach ($r in $Rows) {
        $rowClass = if ($r.Estado -eq "DIFERENTE") { " class='diff'" } else { "" }
        $tds = "<td>$($r.Subsistema)</td><td><strong>$($r.Parametro)</strong></td>"
        foreach ($ip in $ServerIps) {
            $colName = "Srv_$ip"
            $tds += "<td>$($r.$colName)</td>"
        }
        if ($ServerIps.Count -gt 1) {
            $badge = if ($r.Estado -eq "DIFERENTE") { "<span class='badge-diff'>DIFERENTE</span>" } else { "<span class='badge-ok'>IGUAL</span>" }
            $tds += "<td>$badge</td>"
        }
        $trs += "<tr$rowClass>$tds</tr>`n"
    }

    $html = @"
<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<title>Informe de Auditoría Redfish</title>
<style>
  body { font-family: 'Segoe UI', Tahoma, sans-serif; background: #f1f5f9; color: #1e293b; margin: 20px; }
  h1 { color: #0f172a; border-bottom: 3px solid #1d4ed8; padding-bottom: 8px; }
  .meta { color: #475569; margin-bottom: 16px; font-size: 14px; }
  table { width: 100%; border-collapse: collapse; background: #fff; box-shadow: 0 1px 4px rgba(0,0,0,0.1); }
  th { background: #1e3a8a; color: #fff; text-align: left; padding: 10px; font-size: 13px; }
  td { padding: 8px 10px; border-bottom: 1px solid #e2e8f0; font-size: 13px; }
  tr.diff { background-color: #fef08a; }
  .badge-diff { background: #dc2626; color: #fff; padding: 2px 6px; border-radius: 4px; font-weight: bold; font-size: 11px; }
  .badge-ok { background: #16a34a; color: #fff; padding: 2px 6px; border-radius: 4px; font-size: 11px; }
</style>
</head>
<body>
  <h1>Auditoría y Comparativa de Servidores (Redfish)</h1>
  <div class="meta">Generado el $(Get-Date -Format "dd/MM/yyyy HH:mm:ss") | Servidores analizados: $($ServerIps -join ", ")</div>
  <table>
    <thead><tr>$ths</tr></thead>
    <tbody>$trs</tbody>
  </table>
</body>
</html>
"@
    $utf8Bom = New-Object System.Text.UTF8Encoding($true)
    [System.IO.File]::WriteAllText($FilePath, $html, $utf8Bom)
}

# ==============================================================================
# INTERFAZ GRAFICA (WINDOWS FORMS)
# ==============================================================================
$hist = Get-BmcHistory
if ($hist.LastOutputFolder -and (Test-Path $hist.LastOutputFolder)) {
    $Script:OutputFolder = $hist.LastOutputFolder
}

$form = New-Object System.Windows.Forms.Form
$form.Text = "Auditor y Comparador de Servidores Redfish (BMC / iDRAC / iLO / XCC)"
$form.Size = New-Object System.Drawing.Size(740, 560)
$form.StartPosition = "CenterScreen"
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox = $false
$form.Font = New-Object System.Drawing.Font("Segoe UI", 9.5)

# Grupo 1: Servidores
$grpServers = New-Object System.Windows.Forms.GroupBox
$grpServers.Text = "1. Direcciones IP de las BMC (minimo 1, maximo 5 para comparar)"
$grpServers.Location = New-Object System.Drawing.Point(15, 12)
$grpServers.Size = New-Object System.Drawing.Size(695, 185)
$form.Controls.Add($grpServers)

$ipBoxes = @()
for ($i = 0; $i -lt 5; $i++) {
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = "Servidor $($i + 1) IP:"
    $lbl.Location = New-Object System.Drawing.Point(15, (28 + $i * 30))
    $lbl.Size = New-Object System.Drawing.Size(105, 22)
    $grpServers.Controls.Add($lbl)

    $cmb = New-Object System.Windows.Forms.ComboBox
    $cmb.Location = New-Object System.Drawing.Point(125, (25 + $i * 30))
    $cmb.Size = New-Object System.Drawing.Size(230, 24)
    $cmb.DropDownStyle = "DropDown"
    if ($hist.Ips) {
        foreach ($savedIp in $hist.Ips) { [void]$cmb.Items.Add($savedIp) }
    }
    $grpServers.Controls.Add($cmb)
    $ipBoxes += $cmb
}

$lblHint = New-Object System.Windows.Forms.Label
$lblHint.Text = "• Si rellenas 1 IP: genera auditoría individual.`n• Si rellenas 2 a 5 IPs: compara parámetro a parámetro y resalta diferencias.`n• Las IPs usadas se guardan automáticamente en el historial."
$lblHint.Location = New-Object System.Drawing.Point(375, 28)
$lblHint.Size = New-Object System.Drawing.Size(305, 130)
$lblHint.ForeColor = [System.Drawing.Color]::DimGray
$grpServers.Controls.Add($lblHint)

# Grupo 2: Credenciales
$grpCreds = New-Object System.Windows.Forms.GroupBox
$grpCreds.Text = "2. Credenciales Redfish (comunes para los servidores)"
$grpCreds.Location = New-Object System.Drawing.Point(15, 205)
$grpCreds.Size = New-Object System.Drawing.Size(695, 65)
$form.Controls.Add($grpCreds)

$lblUser = New-Object System.Windows.Forms.Label
$lblUser.Text = "Usuario BMC:"
$lblUser.Location = New-Object System.Drawing.Point(15, 28)
$lblUser.Size = New-Object System.Drawing.Size(90, 22)
$grpCreds.Controls.Add($lblUser)

$txtUser = New-Object System.Windows.Forms.TextBox
$txtUser.Location = New-Object System.Drawing.Point(110, 25)
$txtUser.Size = New-Object System.Drawing.Size(200, 24)
$txtUser.Text = if ($hist.LastUser) { $hist.LastUser } else { "root" }
$grpCreds.Controls.Add($txtUser)

$lblPass = New-Object System.Windows.Forms.Label
$lblPass.Text = "Contraseña:"
$lblPass.Location = New-Object System.Drawing.Point(340, 28)
$lblPass.Size = New-Object System.Drawing.Size(85, 22)
$grpCreds.Controls.Add($lblPass)

$txtPass = New-Object System.Windows.Forms.TextBox
$txtPass.Location = New-Object System.Drawing.Point(430, 25)
$txtPass.Size = New-Object System.Drawing.Size(245, 24)
$txtPass.UseSystemPasswordChar = $true
$grpCreds.Controls.Add($txtPass)

# Grupo 3: Carpeta de salida personalizada
$grpOut = New-Object System.Windows.Forms.GroupBox
$grpOut.Text = "3. Carpeta de destino para los informes (.xlsx, .html, .csv)"
$grpOut.Location = New-Object System.Drawing.Point(15, 278)
$grpOut.Size = New-Object System.Drawing.Size(695, 65)
$form.Controls.Add($grpOut)

$txtOutFolder = New-Object System.Windows.Forms.TextBox
$txtOutFolder.Location = New-Object System.Drawing.Point(15, 26)
$txtOutFolder.Size = New-Object System.Drawing.Size(535, 24)
$txtOutFolder.ReadOnly = $true
$txtOutFolder.BackColor = [System.Drawing.Color]::White
$txtOutFolder.Text = $Script:OutputFolder
$grpOut.Controls.Add($txtOutFolder)

$btnBrowseFolder = New-Object System.Windows.Forms.Button
$btnBrowseFolder.Text = "Examinar..."
$btnBrowseFolder.Location = New-Object System.Drawing.Point(560, 24)
$btnBrowseFolder.Size = New-Object System.Drawing.Size(120, 28)
$grpOut.Controls.Add($btnBrowseFolder)

$btnBrowseFolder.Add_Click({
    $fbd = New-Object System.Windows.Forms.FolderBrowserDialog
    $fbd.Description = "Selecciona la carpeta donde guardar los informes de auditoria"
    $fbd.SelectedPath = $Script:OutputFolder
    $fbd.ShowNewFolderButton = $true
    if ($fbd.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $Script:OutputFolder = $fbd.SelectedPath
        $txtOutFolder.Text = $Script:OutputFolder
        Save-BmcHistory -NewIps @() -User $txtUser.Text.Trim() -OutFolder $Script:OutputFolder
    }
})

# Consola de estado
$txtLog = New-Object System.Windows.Forms.TextBox
$txtLog.Location = New-Object System.Drawing.Point(15, 353)
$txtLog.Size = New-Object System.Drawing.Size(695, 110)
$txtLog.Multiline = $true
$txtLog.ScrollBars = "Vertical"
$txtLog.ReadOnly = $true
$txtLog.BackColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
$txtLog.ForeColor = [System.Drawing.Color]::FromArgb(56, 189, 248)
$txtLog.Font = New-Object System.Drawing.Font("Consolas", 9)
$txtLog.Text = "Listo. Introduce al menos una IP de BMC y las credenciales para iniciar.`r`n"
$form.Controls.Add($txtLog)

function Write-GuiLog {
    param([string]$Msg)
    $ts = Get-Date -Format "HH:mm:ss"
    $txtLog.AppendText("[$ts] $Msg`r`n")
    [System.Windows.Forms.Application]::DoEvents()
}

# Botones inferiores
$btnOpenFolder = New-Object System.Windows.Forms.Button
$btnOpenFolder.Text = "Abrir carpeta"
$btnOpenFolder.Location = New-Object System.Drawing.Point(365, 474)
$btnOpenFolder.Size = New-Object System.Drawing.Size(140, 36)
$btnOpenFolder.Enabled = $false
$form.Controls.Add($btnOpenFolder)

$btnOpenFolder.Add_Click({
    if ($Script:LastGeneratedFile -and (Test-Path $Script:LastGeneratedFile)) {
        Start-Process "explorer.exe" -ArgumentList "/select,`"$($Script:LastGeneratedFile)`""
    } elseif (Test-Path $Script:OutputFolder) {
        Start-Process "explorer.exe" -ArgumentList "`"$($Script:OutputFolder)`""
    }
})

$btnRun = New-Object System.Windows.Forms.Button
$btnRun.Text = "Iniciar Auditoría / Comparativa"
$btnRun.Location = New-Object System.Drawing.Point(515, 474)
$btnRun.Size = New-Object System.Drawing.Size(195, 36)
$btnRun.BackColor = [System.Drawing.Color]::FromArgb(29, 78, 216)
$btnRun.ForeColor = [System.Drawing.Color]::White
$btnRun.FlatStyle = "Flat"
$btnRun.Font = New-Object System.Drawing.Font("Segoe UI", 9.5, [System.Drawing.FontStyle]::Bold)
$form.Controls.Add($btnRun)

$btnRun.Add_Click({
    $ips = @()
    foreach ($box in $ipBoxes) {
        $val = $box.Text.Trim()
        if ($val -and ($ips -notcontains $val)) {
            $ips += $val
        }
    }

    $user = $txtUser.Text.Trim()
    $pass = $txtPass.Text

    if ($ips.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("Debes introducir al menos una dirección IP.", "Faltan datos", "OK", "Warning") | Out-Null
        return
    }
    if ([string]::IsNullOrWhiteSpace($user) -or [string]::IsNullOrWhiteSpace($pass)) {
        [System.Windows.Forms.MessageBox]::Show("Debes introducir usuario y contraseña de la BMC.", "Faltan credenciales", "OK", "Warning") | Out-Null
        return
    }
    if (-not (Test-Path $Script:OutputFolder)) {
        try {
            New-Item -ItemType Directory -Path $Script:OutputFolder -Force | Out-Null
        } catch {
            [System.Windows.Forms.MessageBox]::Show("No se pudo crear la carpeta de destino seleccionada.", "Error de ruta", "OK", "Error") | Out-Null
            return
        }
    }

    $btnRun.Enabled = $false
    $btnBrowseFolder.Enabled = $false
    $txtLog.Clear()

    Save-BmcHistory -NewIps $ips -User $user -OutFolder $Script:OutputFolder

    $allServerResults = @{}
    $orderedKeys = New-Object System.Collections.Generic.List[string]
    $keyMeta = @{}

    foreach ($ip in $ips) {
        Write-GuiLog "Conectando por Redfish a $ip..."
        try {
            $data = Get-ServerAuditData -Ip $ip -User $user -Pass $pass
            $allServerResults[$ip] = $data
            foreach ($row in $data) {
                $compositeKey = "$($row.Subsistema)|||$($row.Parametro)"
                if (-not $orderedKeys.Contains($compositeKey)) {
                    $orderedKeys.Add($compositeKey)
                    $keyMeta[$compositeKey] = @{ Subsistema = $row.Subsistema; Parametro = $row.Parametro }
                }
            }
            Write-GuiLog "OK -> $($data.Count) métricas extraídas de $ip."
        } catch {
            Write-GuiLog "ERROR en ${ip}: $($_.Exception.Message)"
        }
    }

    $validIps = @($ips | Where-Object { $allServerResults.ContainsKey($_) })
    if ($validIps.Count -eq 0) {
        Write-GuiLog "No se obtuvieron datos de ningún servidor. Proceso cancelado."
        $btnRun.Enabled = $true
        $btnBrowseFolder.Enabled = $true
        return
    }

    Write-GuiLog "Consolidando resultados y detectando diferencias..."
    $finalRows = @()

    foreach ($cKey in $orderedKeys) {
        $meta = $keyMeta[$cKey]
        $obj = [ordered]@{
            Subsistema = $meta.Subsistema
            Parametro  = $meta.Parametro
        }

        $distinctVals = @()
        foreach ($ip in $validIps) {
            $found = $allServerResults[$ip] | Where-Object { $_.Subsistema -eq $meta.Subsistema -and $_.Parametro -eq $meta.Parametro } | Select-Object -First 1
            $val = if ($found) { $found.Valor } else { "N/D" }
            $obj["Srv_$ip"] = $val
            if ($distinctVals -notcontains $val) { $distinctVals += $val }
        }

        if ($validIps.Count -gt 1) {
            $obj["Estado"] = if ($distinctVals.Count -gt 1) { "DIFERENTE" } else { "IGUAL" }
        } else {
            $obj["Estado"] = "INDIVIDUAL"
        }

        $finalRows += [PSCustomObject]$obj
    }

    $timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
    $prefix = if ($validIps.Count -gt 1) { "Comparativa_Servidores" } else { "Auditoria_$($validIps[0])" }

    $xlsxPath = Join-Path $Script:OutputFolder "${prefix}_${timestamp}.xlsx"
    $htmlPath = Join-Path $Script:OutputFolder "${prefix}_${timestamp}.html"
    $csvPath  = Join-Path $Script:OutputFolder "${prefix}_${timestamp}.csv"

    try {
        Export-ComparisonXlsx -Rows $finalRows -FilePath $xlsxPath
        Write-GuiLog "Excel generado: $xlsxPath"

        Export-ComparisonHtml -Rows $finalRows -ServerIps $validIps -FilePath $htmlPath
        Write-GuiLog "HTML generado: $htmlPath"

        $finalRows | Export-Csv -Path $csvPath -NoTypeInformation -Delimiter ";" -Encoding UTF8
        Write-GuiLog "CSV generado: $csvPath"

        $Script:LastGeneratedFile = $xlsxPath
        $btnOpenFolder.Enabled = $true
        Write-GuiLog "Proceso completado con éxito."
    } catch {
        Write-GuiLog "Error al guardar los informes: $($_.Exception.Message)"
    }

    $btnRun.Enabled = $true
    $btnBrowseFolder.Enabled = $true
})

[void]$form.ShowDialog()
