#Requires -Version 5.1
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.Windows.Forms.Application]::EnableVisualStyles()

if (-not ([System.Management.Automation.PSTypeName]'TrustAllCertsPolicy').Type) {
    Add-Type @"
    using System.Net;
    using System.Security.Cryptography.X509Certificates;
    public class TrustAllCertsPolicy : ICertificatePolicy {
        public bool CheckValidationResult(ServicePoint srvPoint, X509Certificate certificate, WebRequest request, int certificateProblem) {
            return true;
        }
    }
"@
}
[System.Net.ServicePointManager]::CertificatePolicy = New-Object TrustAllCertsPolicy
[System.Net.SecurityProtocolType]::Tls12 -bor [System.Net.SecurityProtocolType]::Tls11 -bor [System.Net.SecurityProtocolType]::Tls | ForEach-Object {
    [System.Net.ServicePointManager]::SecurityProtocol = $_
}

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $ScriptDir) { $ScriptDir = Get-Location }
$HistoryFile = Join-Path $ScriptDir "historial_bmc.json"

function Get-BmcHistory {
    if (Test-Path $HistoryFile) {
        try {
            $data = Get-Content $HistoryFile -Raw -Encoding UTF8 | ConvertFrom-Json
            if ($data -is [Array]) { return @($data) }
            elseif ($data) { return @([string]$data) }
        } catch {}
    }
    return @()
}

function Save-BmcHistory($newIps) {
    $current = [System.Collections.Generic.List[string]]::new()
    foreach ($ip in $newIps) {
        $clean = $ip.Trim()
        if ($clean -and -not $current.Contains($clean)) { $current.Add($clean) }
    }
    foreach ($old in (Get-BmcHistory)) {
        if ($old -and -not $current.Contains($old) -and $current.Count -lt 20) { $current.Add($old) }
    }
    $current | ConvertTo-Json | Set-Content -Path $HistoryFile -Encoding UTF8
}

function Invoke-Redfish {
    param([string]$BaseUrl, [string]$Path, [hashtable]$Headers, [int]$Timeout = 15)
    $uri = if ($Path -match '^https?://') { $Path } else { "$BaseUrl$Path" }
    try {
        return Invoke-RestMethod -Uri $uri -Headers $Headers -Method Get -TimeoutSec $Timeout -ErrorAction Stop
    } catch {
        return $null
    }
}

function Test-ServerRedfishConnection {
    param([string]$HostAddress, [string]$User, [string]$Pass)
    $baseUrl = if ($HostAddress -match '^https?://') { $HostAddress.TrimEnd('/') } else { "https://$($HostAddress.Trim())" }
    $b64 = [Convert]::ToBase64String([System.Text.Encoding]::ASCII.GetBytes("${User}:${Pass}"))
    $headers = @{ "Authorization" = "Basic $b64"; "Accept" = "application/json" }

    $sysCol = Invoke-Redfish -BaseUrl $baseUrl -Path "/redfish/v1/Systems" -Headers $headers -Timeout 8
    if (-not $sysCol) {
        return [PSCustomObject]@{ Ok = $false; Message = "No se pudo autenticar o conectar con $baseUrl (revisa IP, puerto 443 o credenciales)." }
    }
    $sysUrl = if ($sysCol.Members -and $sysCol.Members.Count -gt 0) { $sysCol.Members[0].'@odata.id' } else { "/redfish/v1/Systems/System.Embedded.1" }
    $sys = Invoke-Redfish -BaseUrl $baseUrl -Path $sysUrl -Headers $headers -Timeout 8
    $modelo = if ($sys.Model) { $sys.Model } else { "Equipo Redfish" }
    $serial = if ($sys.SKU) { $sys.SKU } elseif ($sys.SerialNumber) { $sys.SerialNumber } else { "N/D" }
    $estado = if ($sys.PowerState) { $sys.PowerState } else { "OK" }
    return [PSCustomObject]@{ Ok = $true; Message = "Conexión exitosa con $baseUrl`nModelo: $modelo`nS/N: $serial`nEnergía: $estado" }
}

function Get-ServerRedfishConfig {
    param(
        [string]$HostAddress,
        [string]$User,
        [string]$Pass,
        [string]$VendorHint,
        [string]$Alias
    )

    $baseUrl = if ($HostAddress -match '^https?://') { $HostAddress.TrimEnd('/') } else { "https://$($HostAddress.Trim())" }
    $b64 = [Convert]::ToBase64String([System.Text.Encoding]::ASCII.GetBytes("${User}:${Pass}"))
    $headers = @{ "Authorization" = "Basic $b64"; "Accept" = "application/json" }

    $result = [ordered]@{
        Success      = $false
        ErrorMsg     = ""
        Host         = $HostAddress
        Alias        = if ($Alias) { $Alias } else { $HostAddress }
        Vendor       = "Desconocido"
        Model        = "N/D"
        Serial       = "N/D"
        BmcFirmware  = "N/D"
        BiosVersion  = "N/D"
        Params       = [ordered]@{}
    }

    $root = Invoke-Redfish -BaseUrl $baseUrl -Path "/redfish/v1" -Headers $headers
    if (-not $root) {
        $result.ErrorMsg = "No se pudo conectar o autenticar con $baseUrl (Redfish /redfish/v1 inaccesible)."
        return $result
    }

    $oemStr = ($root.Oem | ConvertTo-Json -Compress -Depth 2)
    if ($VendorHint -ne "Autodetectar") {
        $result.Vendor = $VendorHint
    } elseif ($oemStr -match "Dell") {
        $result.Vendor = "Dell (iDRAC)"
    } elseif ($oemStr -match "Hpe|Hewlett") {
        $result.Vendor = "HPE (iLO)"
    } elseif ($oemStr -match "Lenovo") {
        $result.Vendor = "Lenovo (XClarity)"
    } else {
        $result.Vendor = "Genérico Redfish"
    }

    $addParam = {
        param($Cat, $Key, $Val)
        if ($null -ne $Val -and "$Val" -ne "") {
            $fullKey = "[$Cat] $Key"
            $result.Params[$fullKey] = [PSCustomObject]@{ Category = $Cat; Name = $Key; Value = "$Val" }
        }
    }

    # 1. SYSTEMS (Hardware y BIOS)
    $sysCol = Invoke-Redfish -BaseUrl $baseUrl -Path "/redfish/v1/Systems" -Headers $headers
    $sysUrl = if ($sysCol.Members -and $sysCol.Members.Count -gt 0) { $sysCol.Members[0].'@odata.id' } else { "/redfish/v1/Systems/System.Embedded.1" }
    $sys = Invoke-Redfish -BaseUrl $baseUrl -Path $sysUrl -Headers $headers

    if ($sys) {
        $result.Model       = $sys.Model
        $result.Serial      = if ($sys.SKU) { $sys.SKU } else { $sys.SerialNumber }
        $result.BiosVersion = $sys.BiosVersion
        if ($result.Vendor -eq "Genérico Redfish" -and $sys.Manufacturer) { $result.Vendor = $sys.Manufacturer }

        & $addParam "Sistema" "Fabricante" $sys.Manufacturer
        & $addParam "Sistema" "Modelo" $sys.Model
        & $addParam "Sistema" "Número de Serie / Service Tag" $result.Serial
        & $addParam "Sistema" "Hostname" $sys.HostName
        & $addParam "Sistema" "Estado Salud" $sys.Status.Health
        & $addParam "Sistema" "Estado Energía" $sys.PowerState
        & $addParam "Sistema" "Procesadores (Cantidad)" $sys.ProcessorSummary.Count
        & $addParam "Sistema" "Procesador Modelo" $sys.ProcessorSummary.Model
        & $addParam "Sistema" "Memoria RAM Total (GiB)" $sys.MemorySummary.TotalSystemMemoryGiB
        & $addParam "BIOS" "Versión BIOS" $sys.BiosVersion

        if ($sys.Boot) {
            & $addParam "BIOS" "Modo Arranque (BootMode)" $sys.Boot.BootSourceOverrideMode
            & $addParam "BIOS" "Origen Arranque Override" $sys.Boot.BootSourceOverrideTarget
        }

        $biosUrl = if ($sys.Bios.'@odata.id') { $sys.Bios.'@odata.id' } else { "$sysUrl/Bios" }
        $bios = Invoke-Redfish -BaseUrl $baseUrl -Path $biosUrl -Headers $headers
        if ($bios -and $bios.Attributes) {
            $bios.Attributes.PSObject.Properties | Sort-Object Name | ForEach-Object {
                & $addParam "BIOS" $_.Name $_.Value
            }
        }

        # 2. RED (NIC)
        $ethUrl = if ($sys.EthernetInterfaces.'@odata.id') { $sys.EthernetInterfaces.'@odata.id' } else { "$sysUrl/EthernetInterfaces" }
        $ethCol = Invoke-Redfish -BaseUrl $baseUrl -Path $ethUrl -Headers $headers
        if ($ethCol -and $ethCol.Members) {
            foreach ($m in $ethCol.Members) {
                $nic = Invoke-Redfish -BaseUrl $baseUrl -Path $m.'@odata.id' -Headers $headers
                if ($nic) {
                    $nicId = $nic.Id
                    & $addParam "NIC" "$nicId - Descripción" $nic.Description
                    & $addParam "NIC" "$nicId - MAC" $nic.MACAddress
                    & $addParam "NIC" "$nicId - Velocidad (Mbps)" $nic.SpeedMbps
                    & $addParam "NIC" "$nicId - LinkStatus" $nic.LinkStatus
                }
            }
        }

        # 3. ALMACENAMIENTO (RAID / Discos)
        $stUrl = if ($sys.Storage.'@odata.id') { $sys.Storage.'@odata.id' } else { "$sysUrl/Storage" }
        $stCol = Invoke-Redfish -BaseUrl $baseUrl -Path $stUrl -Headers $headers
        if ($stCol -and $stCol.Members) {
            foreach ($m in $stCol.Members) {
                $st = Invoke-Redfish -BaseUrl $baseUrl -Path $m.'@odata.id' -Headers $headers
                if ($st) {
                    $ctrlName = $st.Id
                    if ($st.StorageControllers) {
                        foreach ($c in $st.StorageControllers) {
                            & $addParam "RAID" "$ctrlName - Controladora" $c.Model
                            & $addParam "RAID" "$ctrlName - Firmware" $c.FirmwareVersion
                        }
                    }
                    if ($st.Drives) {
                        foreach ($dRef in $st.Drives) {
                            $drv = Invoke-Redfish -BaseUrl $baseUrl -Path $dRef.'@odata.id' -Headers $headers
                            if ($drv) {
                                $capGB = if ($drv.CapacityBytes) { [math]::Round($drv.CapacityBytes / 1GB, 1) } else { "N/D" }
                                & $addParam "RAID" "Disco $($drv.Id) ($($drv.MediaType))" "$($drv.Model) | ${capGB} GB | $($drv.Protocol) | Estado: $($drv.Status.Health)"
                            }
                        }
                    }
                    if ($st.Volumes.'@odata.id') {
                        $volCol = Invoke-Redfish -BaseUrl $baseUrl -Path $st.Volumes.'@odata.id' -Headers $headers
                        if ($volCol -and $volCol.Members) {
                            foreach ($vRef in $volCol.Members) {
                                $vol = Invoke-Redfish -BaseUrl $baseUrl -Path $vRef.'@odata.id' -Headers $headers
                                if ($vol) {
                                    $vGB = if ($vol.CapacityBytes) { [math]::Round($vol.CapacityBytes / 1GB, 1) } else { "N/D" }
                                    & $addParam "RAID" "Volumen $($vol.Id) ($($vol.Name))" "RAID: $($vol.RAIDType) | ${vGB} GB | Estado: $($vol.Status.Health)"
                                }
                            }
                        }
                    }
                }
            }
        }
    }

    # 4. MANAGERS (BMC / iDRAC / iLO / XCC)
    $mgrCol = Invoke-Redfish -BaseUrl $baseUrl -Path "/redfish/v1/Managers" -Headers $headers
    $mgrUrl = if ($mgrCol.Members -and $mgrCol.Members.Count -gt 0) { $mgrCol.Members[0].'@odata.id' } else { "/redfish/v1/Managers/iDRAC.Embedded.1" }
    $mgr = Invoke-Redfish -BaseUrl $baseUrl -Path $mgrUrl -Headers $headers

    if ($mgr) {
        $result.BmcFirmware = $mgr.FirmwareVersion
        & $addParam "BMC" "Firmware BMC" $mgr.FirmwareVersion
        & $addParam "BMC" "Modelo BMC" $mgr.Model
        & $addParam "BMC" "Zona Horaria / Fecha" $mgr.DateTimeLocalOffset

        $bmcEthUrl = if ($mgr.EthernetInterfaces.'@odata.id') { $mgr.EthernetInterfaces.'@odata.id' } else { "$mgrUrl/EthernetInterfaces" }
        $bmcEthCol = Invoke-Redfish -BaseUrl $baseUrl -Path $bmcEthUrl -Headers $headers
        if ($bmcEthCol -and $bmcEthCol.Members) {
            foreach ($m in $bmcEthCol.Members) {
                $bNic = Invoke-Redfish -BaseUrl $baseUrl -Path $m.'@odata.id' -Headers $headers
                if ($bNic -and $bNic.IPv4Addresses) {
                    $ipInfo = ($bNic.IPv4Addresses | ForEach-Object { "$($_.Address) ($($_.AddressOrigin))" }) -join ", "
                    & $addParam "BMC" "Red BMC ($($bNic.Id)) IPv4" $ipInfo
                    & $addParam "BMC" "Red BMC ($($bNic.Id)) MAC" $bNic.MACAddress
                    & $addParam "BMC" "Red BMC ($($bNic.Id)) VLAN" "$($bNic.VLAN.VLANEnable) (ID: $($bNic.VLAN.VLANId))"
                }
            }
        }

        $mgrAttr = Invoke-Redfish -BaseUrl $baseUrl -Path "$mgrUrl/Attributes" -Headers $headers
        if ($mgrAttr -and $mgrAttr.Attributes) {
            $mgrAttr.Attributes.PSObject.Properties | Sort-Object Name | ForEach-Object {
                & $addParam "BMC" $_.Name $_.Value
            }
        }
    }

    # 5. CHASSIS (Sensores: Temperaturas, Ventiladores y Fuentes PSU)
    $chsCol = Invoke-Redfish -BaseUrl $baseUrl -Path "/redfish/v1/Chassis" -Headers $headers
    $chsUrl = if ($chsCol.Members -and $chsCol.Members.Count -gt 0) { $chsCol.Members[0].'@odata.id' } else { "/redfish/v1/Chassis/System.Embedded.1" }
    $chs = Invoke-Redfish -BaseUrl $baseUrl -Path $chsUrl -Headers $headers

    if ($chs) {
        $thermUrl = if ($chs.Thermal.'@odata.id') { $chs.Thermal.'@odata.id' } else { "$chsUrl/Thermal" }
        $thermal = Invoke-Redfish -BaseUrl $baseUrl -Path $thermUrl -Headers $headers
        if ($thermal) {
            if ($thermal.Temperatures) {
                foreach ($t in $thermal.Temperatures) {
                    if ($null -ne $t.ReadingCelsius) {
                        $tState = if ($t.Status.Health) { $t.Status.Health } else { "OK" }
                        & $addParam "Sensores" "Temp - $($t.Name)" "$($t.ReadingCelsius) °C (Estado: $tState)"
                    }
                }
            }
            if ($thermal.Fans) {
                foreach ($f in $thermal.Fans) {
                    $fName = if ($f.Name) { $f.Name } elseif ($f.FanName) { $f.FanName } else { $f.MemberId }
                    $fRead = if ($null -ne $f.Reading) { "$($f.Reading) $($f.ReadingUnits)" } else { "N/D" }
                    $fState = if ($f.Status.Health) { $f.Status.Health } else { "OK" }
                    & $addParam "Sensores" "Ventilador - $fName" "$fRead (Estado: $fState)"
                }
            }
        }

        $pwrUrl = if ($chs.Power.'@odata.id') { $chs.Power.'@odata.id' } else { "$chsUrl/Power" }
        $power = Invoke-Redfish -BaseUrl $baseUrl -Path $pwrUrl -Headers $headers
        if ($power) {
            if ($power.PowerControl) {
                foreach ($pc in $power.PowerControl) {
                    if ($null -ne $pc.PowerConsumedWatts) {
                        & $addParam "Sensores" "Consumo Total Sistema" "$($pc.PowerConsumedWatts) W"
                    }
                }
            }
            if ($power.PowerSupplies) {
                foreach ($psu in $power.PowerSupplies) {
                    $pName = if ($psu.Name) { $psu.Name } else { $psu.MemberId }
                    $pState = if ($psu.Status.Health) { $psu.Status.Health } else { $psu.Status.State }
                    $pCap = if ($psu.PowerCapacityWatts) { "$($psu.PowerCapacityWatts) W" } else { "" }
                    $pOut = if ($null -ne $psu.LastPowerOutputWatts) { " | Salida: $($psu.LastPowerOutputWatts) W" } else { "" }
                    $pModel = if ($psu.Model) { " ($($psu.Model))" } else { "" }
                    & $addParam "Sensores" "Fuente PSU - $pName" "Estado: $pState | Cap: $pCap$pOut$pModel"
                }
            }
        }
    }

    $result.Success = $true
    return $result
}

function Export-ComparisonHtml {
    param([array]$ServerResults, [string]$OutFile)

    $isSingle = ($ServerResults.Count -eq 1)
    $titleText = if ($isSingle) { "Auditoría de Configuración de Servidor" } else { "Comparativa de Configuración Multi-Servidor ($($ServerResults.Count) equipos)" }

    $allKeys = [System.Collections.Generic.List[string]]::new()
    foreach ($srv in $ServerResults) {
        foreach ($k in $srv.Params.Keys) {
            if (-not $allKeys.Contains($k)) { $allKeys.Add($k) }
        }
    }

    $cardsHtml = ""
    foreach ($srv in $ServerResults) {
        $cardsHtml += '<div class="srv-card">' +
            '<div class="srv-title">' + $srv.Alias + ' <span class="badge-vendor">' + $srv.Vendor + '</span></div>' +
            '<div class="srv-meta"><b>IP/DNS:</b> ' + $srv.Host + ' | <b>Modelo:</b> ' + $srv.Model + '</div>' +
            '<div class="srv-meta"><b>S/N:</b> ' + $srv.Serial + ' | <b>BMC:</b> ' + $srv.BmcFirmware + ' | <b>BIOS:</b> ' + $srv.BiosVersion + '</div>' +
            '</div>'
    }

    $thCols = "<th>Subsist.</th><th>Parámetro</th>"
    foreach ($srv in $ServerResults) {
        $thCols += '<th>' + $srv.Alias + '<br><small style="font-weight:normal;color:#94a3b8">' + $srv.Host + '</small></th>'
    }
    if (-not $isSingle) { $thCols += "<th>Estado</th>" }

    $rowsHtml = ""
    $totalCount = 0
    $diffCount = 0
    $catCounts = @{ "Sistema" = 0; "BMC" = 0; "BIOS" = 0; "NIC" = 0; "RAID" = 0; "Sensores" = 0 }

    foreach ($k in $allKeys) {
        $totalCount++
        $sampleObj = $null
        $vals = @()
        foreach ($srv in $ServerResults) {
            if ($srv.Params.Contains($k)) {
                $obj = $srv.Params[$k]
                if (-not $sampleObj) { $sampleObj = $obj }
                $vals += $obj.Value
            } else {
                $vals += "-"
            }
        }
        $cat = $sampleObj.Category
        if ($catCounts.ContainsKey($cat)) { $catCounts[$cat]++ }

        $uniqueVals = $vals | Select-Object -Unique
        $isDiff = (-not $isSingle) -and ($uniqueVals.Count -gt 1)
        if ($isDiff) { $diffCount++ }

        $rowClass = if ($isDiff) { "row-diff" } elseif (-not $isSingle) { "row-same" } else { "" }
        $tds = '<td><span class="cat-tag cat-' + $cat + '">' + $cat + '</span></td><td><b>' + $sampleObj.Name + '</b></td>'
        foreach ($v in $vals) {
            $safeV = [System.Net.WebUtility]::HtmlEncode($v)
            $tds += '<td>' + $safeV + '</td>'
        }
        if (-not $isSingle) {
            $stBadge = if ($isDiff) { '<span class="st-diff">DIFERENTE</span>' } else { '<span class="st-ok">IGUAL</span>' }
            $tds += '<td>' + $stBadge + '</td>'
        }
        $rowsHtml += '<tr class="' + $rowClass + '" data-cat="' + $cat + '" data-diff="' + $isDiff.ToString().ToLower() + '">' + $tds + "</tr>`n"
    }

    $diffBtnHtml = if (-not $isSingle) {
        '<button class="filter-btn diff-btn" onclick="filterRows(''DIFF'', this)">Solo Diferencias (' + $diffCount + ')</button>'
    } else { "" }

    $genDate = Get-Date -Format "dd/MM/yyyy HH:mm:ss"

    $lines = @(
        '<!DOCTYPE html>',
        '<html lang="es">',
        '<head>',
        '<meta charset="UTF-8">',
        "<title>$titleText</title>",
        '<style>',
        'body { font-family: "Segoe UI", system-ui, sans-serif; background: #f1f5f9; color: #1e293b; margin: 0; padding: 20px; }',
        '.header { background: #0f172a; color: #fff; padding: 20px 25px; border-radius: 10px; margin-bottom: 20px; }',
        '.header h1 { margin: 0 0 8px 0; font-size: 22px; }',
        '.cards { display: grid; grid-template-columns: repeat(auto-fit, minmax(240px, 1fr)); gap: 12px; margin-top: 15px; }',
        '.srv-card { background: #1e293b; border: 1px solid #334155; border-radius: 8px; padding: 12px; }',
        '.srv-title { font-weight: bold; font-size: 15px; color: #38bdf8; margin-bottom: 5px; }',
        '.badge-vendor { background: #0284c7; color: #fff; font-size: 11px; padding: 2px 6px; border-radius: 4px; float: right; }',
        '.srv-meta { font-size: 12px; color: #cbd5e1; margin-top: 3px; }',
        '.toolbar { background: #fff; padding: 14px; border-radius: 8px; box-shadow: 0 1px 3px rgba(0,0,0,0.1); margin-bottom: 15px; display: flex; flex-wrap: wrap; gap: 8px; align-items: center; }',
        '.filter-btn { border: 1px solid #cbd5e1; background: #f8fafc; padding: 6px 12px; border-radius: 6px; cursor: pointer; font-weight: 600; font-size: 13px; }',
        '.filter-btn.active { background: #0f172a; color: #fff; border-color: #0f172a; }',
        '.diff-btn { border-color: #f59e0b; color: #b45309; background: #fef3c7; }',
        '.diff-btn.active { background: #d97706; color: #fff; }',
        '.search-box { margin-left: auto; padding: 7px 12px; border: 1px solid #cbd5e1; border-radius: 6px; width: 250px; font-size: 13px; }',
        '.print-btn { background: #10b981; color: #fff; border: none; padding: 7px 14px; border-radius: 6px; cursor: pointer; font-weight: bold; }',
        'table { width: 100%; border-collapse: collapse; background: #fff; border-radius: 8px; overflow: hidden; box-shadow: 0 1px 3px rgba(0,0,0,0.1); font-size: 13px; }',
        'th { background: #1e293b; color: #fff; text-align: left; padding: 10px 12px; position: sticky; top: 0; }',
        'td { padding: 8px 12px; border-bottom: 1px solid #e2e8f0; vertical-align: top; word-break: break-word; }',
        'tr.row-diff { background: #fffbeb; }',
        'tr.row-diff td { border-bottom-color: #fde68a; }',
        '.cat-tag { padding: 2px 7px; border-radius: 4px; font-size: 11px; font-weight: bold; color: #fff; }',
        '.cat-Sistema { background: #64748b; }',
        '.cat-BMC { background: #2563eb; }',
        '.cat-BIOS { background: #7c3aed; }',
        '.cat-NIC { background: #0d9488; }',
        '.cat-RAID { background: #ea580c; }',
        '.cat-Sensores { background: #dc2626; }',
        '.st-diff { background: #fee2e2; color: #b91c1c; padding: 2px 6px; border-radius: 4px; font-weight: bold; font-size: 11px; }',
        '.st-ok { background: #dcfce7; color: #15803d; padding: 2px 6px; border-radius: 4px; font-weight: bold; font-size: 11px; }',
        '@media print { .toolbar { display: none; } body { padding: 0; } }',
        '</style>',
        '</head>',
        '<body>',
        '<div class="header">',
        "<h1>$titleText</h1>",
        "<div style='font-size:13px;color:#94a3b8;'>Generado el $genDate</div>",
        "<div class='cards'>$cardsHtml</div>",
        '</div>',
        '<div class="toolbar">',
        "<button class='filter-btn active' onclick=`"filterRows('ALL', this)`">Todos ($totalCount)</button>",
        $diffBtnHtml,
        "<button class='filter-btn' onclick=`"filterRows('Sistema', this)`">Sistema ($($catCounts['Sistema']))</button>",
        "<button class='filter-btn' onclick=`"filterRows('BMC', this)`">BMC / iDRAC / iLO ($($catCounts['BMC']))</button>",
        "<button class='filter-btn' onclick=`"filterRows('BIOS', this)`">BIOS ($($catCounts['BIOS']))</button>",
        "<button class='filter-btn' onclick=`"filterRows('NIC', this)`">NIC ($($catCounts['NIC']))</button>",
        "<button class='filter-btn' onclick=`"filterRows('RAID', this)`">RAID / Disco ($($catCounts['RAID']))</button>",
        "<button class='filter-btn' onclick=`"filterRows('Sensores', this)`">Sensores ($($catCounts['Sensores']))</button>",
        '<input type="text" id="searchInput" class="search-box" onkeyup="applySearch()" placeholder="Buscar parámetro o valor...">',
        '<button class="print-btn" onclick="window.print()">Imprimir / PDF</button>',
        '</div>',
        '<table id="cfgTable">',
        "<thead><tr>$thCols</tr></thead>",
        "<tbody>$rowsHtml</tbody>",
        '</table>',
        '<script>',
        'let currentFilter = "ALL";',
        'function filterRows(cat, btn) {',
        '    currentFilter = cat;',
        '    document.querySelectorAll(".filter-btn").forEach(b => b.classList.remove("active"));',
        '    btn.classList.add("active");',
        '    applySearch();',
        '}',
        'function applySearch() {',
        '    const q = document.getElementById("searchInput").value.toLowerCase();',
        '    document.querySelectorAll("#cfgTable tbody tr").forEach(tr => {',
        '        const rowCat = tr.getAttribute("data-cat");',
        '        const isDiff = tr.getAttribute("data-diff") === "true";',
        '        const text = tr.innerText.toLowerCase();',
        '        let matchCat = (currentFilter === "ALL") || (currentFilter === "DIFF" && isDiff) || (rowCat === currentFilter);',
        '        let matchText = !q || text.includes(q);',
        '        tr.style.display = (matchCat && matchText) ? "" : "none";',
        '    });',
        '}',
        '</script>',
        '</body>',
        '</html>'
    )

    ($lines -join "`r`n") | Set-Content -Path $OutFile -Encoding UTF8
}

function Export-ComparisonCsv {
    param([array]$ServerResults, [string]$OutFile)

    $allKeys = [System.Collections.Generic.List[string]]::new()
    foreach ($srv in $ServerResults) {
        foreach ($k in $srv.Params.Keys) {
            if (-not $allKeys.Contains($k)) { $allKeys.Add($k) }
        }
    }

    $csvRows = foreach ($k in $allKeys) {
        $sample = $null
        foreach ($srv in $ServerResults) { if ($srv.Params.Contains($k)) { $sample = $srv.Params[$k]; break } }
        $row = [ordered]@{
            Subsistema = $sample.Category
            Parametro  = $sample.Name
        }
        $vals = @()
        foreach ($srv in $ServerResults) {
            $v = if ($srv.Params.Contains($k)) { $srv.Params[$k].Value } else { "" }
            $row["$($srv.Alias) ($($srv.Host))"] = $v
            $vals += $v
        }
        if ($ServerResults.Count -gt 1) {
            $row["Estado"] = if (($vals | Select-Object -Unique).Count -gt 1) { "DIFERENTE" } else { "IGUAL" }
        }
        [PSCustomObject]$row
    }
    $csvRows | Export-Csv -Path $OutFile -NoTypeInformation -Delimiter ";" -Encoding UTF8
}

# Exportación nativa a Excel (.xlsx) con pestañas separadas por subsistema (sin requerir Excel instalado)
function Export-ComparisonXlsx {
    param([array]$ServerResults, [string]$OutFile)

    $isSingle = ($ServerResults.Count -eq 1)
    $allKeys = [System.Collections.Generic.List[string]]::new()
    foreach ($srv in $ServerResults) {
        foreach ($k in $srv.Params.Keys) {
            if (-not $allKeys.Contains($k)) { $allKeys.Add($k) }
        }
    }

    $headers = [System.Collections.Generic.List[string]]::new()
    $headers.Add("Subsistema")
    $headers.Add("Parámetro")
    foreach ($srv in $ServerResults) {
        $headers.Add("$($srv.Alias) ($($srv.Host))")
    }
    if (-not $isSingle) { $headers.Add("Estado") }

    $sheetsData = [ordered]@{
        "Resumen_Total" = [System.Collections.Generic.List[array]]::new()
        "Sistema"       = [System.Collections.Generic.List[array]]::new()
        "BMC"           = [System.Collections.Generic.List[array]]::new()
        "BIOS"          = [System.Collections.Generic.List[array]]::new()
        "NIC"           = [System.Collections.Generic.List[array]]::new()
        "RAID"          = [System.Collections.Generic.List[array]]::new()
        "Sensores"      = [System.Collections.Generic.List[array]]::new()
    }

    foreach ($sName in $sheetsData.Keys) {
        $sheetsData[$sName].Add([string[]]$headers)
    }

    foreach ($k in $allKeys) {
        $sample = $null
        foreach ($srv in $ServerResults) {
            if ($srv.Params.Contains($k)) { $sample = $srv.Params[$k]; break }
        }
        $cat = $sample.Category
        $rowList = [System.Collections.Generic.List[string]]::new()
        $rowList.Add([string]$cat)
        $rowList.Add([string]$sample.Name)

        $vals = @()
        foreach ($srv in $ServerResults) {
            $v = if ($srv.Params.Contains($k)) { [string]$srv.Params[$k].Value } else { "" }
            $rowList.Add($v)
            $vals += $v
        }
        if (-not $isSingle) {
            $st = if (($vals | Select-Object -Unique).Count -gt 1) { "DIFERENTE" } else { "IGUAL" }
            $rowList.Add($st)
        }

        $rowArr = [string[]]$rowList
        $sheetsData["Resumen_Total"].Add($rowArr)
        if ($sheetsData.Contains($cat)) {
            $sheetsData[$cat].Add($rowArr)
        }
    }

    function Get-ExcelColName([int]$colIndex) {
        $dividend = $colIndex
        $colName = ""
        while ($dividend -gt 0) {
            $modulo = ($dividend - 1) % 26
            $colName = [char](65 + $modulo) + $colName
            $dividend = [math]::Floor(($dividend - $modulo) / 26)
        }
        return $colName
    }

    function Escape-XmlText([string]$txt) {
        if ($null -eq $txt) { return "" }
        $clean = [regex]::Replace($txt, '[\x00-\x08\x0B\x0C\x0E-\x1F]', '')
        return [System.Security.SecurityElement]::Escape($clean)
    }

    $tmpDir = Join-Path ([System.IO.Path]::GetTempPath()) ("xlsx_" + [guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path "$tmpDir\_rels" -Force | Out-Null
    New-Item -ItemType Directory -Path "$tmpDir\xl\_rels" -Force | Out-Null
    New-Item -ItemType Directory -Path "$tmpDir\xl\worksheets" -Force | Out-Null

    $sheetNames = @($sheetsData.Keys)
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)

    $ctLines = [System.Collections.Generic.List[string]]::new()
    $ctLines.Add('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    $ctLines.Add('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">')
    $ctLines.Add('<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>')
    $ctLines.Add('<Default Extension="xml" ContentType="application/xml"/>')
    $ctLines.Add('<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>')
    $ctLines.Add('<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>')
    for ($idx = 1; $idx -le $sheetNames.Count; $idx++) {
        $ctLines.Add("<Override PartName=`"/xl/worksheets/sheet$idx.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml`"/>")
    }
    $ctLines.Add('</Types>')
    [System.IO.File]::WriteAllText("$tmpDir\[Content_Types].xml", ($ctLines -join "`r`n"), $utf8NoBom)

    $relsRoot = @(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>',
        '</Relationships>'
    )
    [System.IO.File]::WriteAllText("$tmpDir\_rels\.rels", ($relsRoot -join "`r`n"), $utf8NoBom)

    $stylesXml = @(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
        '<fonts count="3">',
        '<font><sz val="10"/><name val="Calibri"/></font>',
        '<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>',
        '<font><b/><sz val="10"/><color rgb="FF9C0006"/><name val="Calibri"/></font>',
        '</fonts>',
        '<fills count="4">',
        '<fill><patternFill patternType="none"/></fill>',
        '<fill><patternFill patternType="gray125"/></fill>',
        '<fill><patternFill patternType="solid"><fgColor rgb="FF1E293B"/></patternFill></fill>',
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFFEB9C"/></patternFill></fill>',
        '</fills>',
        '<borders count="2">',
        '<border><left/><right/><top/><bottom/><diagonal/></border>',
        '<border><left style="thin"><color rgb="FFD9D9D9"/></left><right style="thin"><color rgb="FFD9D9D9"/></right><top style="thin"><color rgb="FFD9D9D9"/></top><bottom style="thin"><color rgb="FFD9D9D9"/></bottom><diagonal/></border>',
        '</borders>',
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>',
        '<cellXfs count="3">',
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>',
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>',
        '<xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>',
        '</cellXfs>',
        '</styleSheet>'
    )
    [System.IO.File]::WriteAllText("$tmpDir\xl\styles.xml", ($stylesXml -join "`r`n"), $utf8NoBom)

    $wbLines = [System.Collections.Generic.List[string]]::new()
    $wbLines.Add('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    $wbLines.Add('<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
    $wbLines.Add('<sheets>')

    $wbRels = [System.Collections.Generic.List[string]]::new()
    $wbRels.Add('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    $wbRels.Add('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')

    for ($idx = 1; $idx -le $sheetNames.Count; $idx++) {
        $sName = $sheetNames[$idx - 1]
        $wbLines.Add("<sheet name=`"$sName`" sheetId=`"$idx`" r:id=`"rId$idx`"/>")
        $wbRels.Add("<Relationship Id=`"rId$idx`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet`" Target=`"worksheets/sheet$idx.xml`"/>")

        $rows = $sheetsData[$sName]
        $colCount = $headers.Count
        $lastColLetter = Get-ExcelColName $colCount
        $lastRowNum = $rows.Count

        $ws = [System.Text.StringBuilder]::new()
        [void]$ws.AppendLine('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
        [void]$ws.AppendLine('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
        [void]$ws.AppendLine('<cols>')
        [void]$ws.AppendLine('<col min="1" max="1" width="14" customWidth="1"/>')
        [void]$ws.AppendLine('<col min="2" max="2" width="38" customWidth="1"/>')
        for ($c = 3; $c -le $colCount; $c++) {
            $w = if ((-not $isSingle) -and ($c -eq $colCount)) { 15 } else { 32 }
            [void]$ws.AppendLine("<col min=`"$c`" max=`"$c`" width=`"$w`" customWidth=`"1`"/>")
        }
        [void]$ws.AppendLine('</cols>')
        [void]$ws.AppendLine('<sheetData>')

        for ($r = 0; $r -lt $rows.Count; $r++) {
            $excelRow = $r + 1
            $rowVals = $rows[$r]
            $isRowDiff = ($r -gt 0) -and (-not $isSingle) -and ($rowVals[$colCount - 1] -eq "DIFERENTE")
            $styleId = if ($r -eq 0) { "1" } elseif ($isRowDiff) { "2" } else { "0" }

            [void]$ws.Append("<row r=`"$excelRow`">")
            for ($c = 0; $c -lt $colCount; $c++) {
                $colRef = (Get-ExcelColName ($c + 1)) + $excelRow
                $valEsc = Escape-XmlText $rowVals[$c]
                [void]$ws.Append("<c r=`"$colRef`" t=`"inlineStr`" s=`"$styleId`"><is><t>$valEsc</t></is></c>")
            }
            [void]$ws.AppendLine('</row>')
        }

        [void]$ws.AppendLine('</sheetData>')
        [void]$ws.AppendLine("<autoFilter ref=`"A1:${lastColLetter}${lastRowNum}`"/>")
        [void]$ws.AppendLine('</worksheet>')

        [System.IO.File]::WriteAllText("$tmpDir\xl\worksheets\sheet$idx.xml", $ws.ToString(), $utf8NoBom)
    }

    $styleRelId = $sheetNames.Count + 1
    $wbRels.Add("<Relationship Id=`"rId$styleRelId`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles`" Target=`"styles.xml`"/>")
    $wbRels.Add('</Relationships>')

    $wbLines.Add('</sheets>')
    $wbLines.Add('</workbook>')

    [System.IO.File]::WriteAllText("$tmpDir\xl\workbook.xml", ($wbLines -join "`r`n"), $utf8NoBom)
    [System.IO.File]::WriteAllText("$tmpDir\xl\_rels\workbook.xml.rels", ($wbRels -join "`r`n"), $utf8NoBom)

    if (Test-Path $OutFile) { Remove-Item $OutFile -Force }
    [System.IO.Compression.ZipFile]::CreateFromDirectory($tmpDir, $OutFile)
    Remove-Item $tmpDir -Recurse -Force -ErrorAction SilentlyContinue
}

# ================= INTERFAZ GRÁFICA (WINDOWS FORMS) =================
$form = New-Object System.Windows.Forms.Form
$form.Text = "Auditor y Comparador de Servidores Redfish (1 a 5)"
$form.StartPosition = "CenterScreen"
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox = $false
$form.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
$form.Font = New-Object System.Drawing.Font("Segoe UI", 9.5)

# Panel superior de control
$topPanel = New-Object System.Windows.Forms.Panel
$topPanel.Location = New-Object System.Drawing.Point(12, 12)
$topPanel.Size = New-Object System.Drawing.Size(790, 82)
$topPanel.BackColor = [System.Drawing.Color]::White
$topPanel.BorderStyle = "FixedSingle"
$form.Controls.Add($topPanel)

$lblCount = New-Object System.Windows.Forms.Label
$lblCount.Text = "Servidores a auditar/comparar:"
$lblCount.Location = New-Object System.Drawing.Point(12, 14)
$lblCount.AutoSize = $true
$lblCount.Font = New-Object System.Drawing.Font("Segoe UI", 9.5, [System.Drawing.FontStyle]::Bold)
$topPanel.Controls.Add($lblCount)

$cmbCount = New-Object System.Windows.Forms.ComboBox
$cmbCount.Location = New-Object System.Drawing.Point(215, 11)
$cmbCount.Size = New-Object System.Drawing.Size(60, 25)
$cmbCount.DropDownStyle = "DropDownList"
@("1", "2", "3", "4", "5") | ForEach-Object { [void]$cmbCount.Items.Add($_) }
$cmbCount.SelectedIndex = 0
$topPanel.Controls.Add($cmbCount)

$chkSharedCreds = New-Object System.Windows.Forms.CheckBox
$chkSharedCreds.Text = "Usar mismo Usuario y Contraseña para todos"
$chkSharedCreds.Location = New-Object System.Drawing.Point(300, 13)
$chkSharedCreds.AutoSize = $true
$chkSharedCreds.Checked = $true
$topPanel.Controls.Add($chkSharedCreds)

$lblSharedUser = New-Object System.Windows.Forms.Label
$lblSharedUser.Text = "Usuario común:"
$lblSharedUser.Location = New-Object System.Drawing.Point(12, 47)
$lblSharedUser.AutoSize = $true
$topPanel.Controls.Add($lblSharedUser)

$txtSharedUser = New-Object System.Windows.Forms.TextBox
$txtSharedUser.Location = New-Object System.Drawing.Point(110, 44)
$txtSharedUser.Size = New-Object System.Drawing.Size(140, 24)
$txtSharedUser.Text = "root"
$topPanel.Controls.Add($txtSharedUser)

$lblSharedPass = New-Object System.Windows.Forms.Label
$lblSharedPass.Text = "Contraseña común:"
$lblSharedPass.Location = New-Object System.Drawing.Point(270, 47)
$lblSharedPass.AutoSize = $true
$topPanel.Controls.Add($lblSharedPass)

$txtSharedPass = New-Object System.Windows.Forms.TextBox
$txtSharedPass.Location = New-Object System.Drawing.Point(390, 44)
$txtSharedPass.Size = New-Object System.Drawing.Size(160, 24)
$txtSharedPass.UseSystemPasswordChar = $true
$topPanel.Controls.Add($txtSharedPass)

$btnTogglePass = New-Object System.Windows.Forms.Button
$btnTogglePass.Text = "Ver / Ocult."
$btnTogglePass.Location = New-Object System.Drawing.Point(558, 43)
$btnTogglePass.Size = New-Object System.Drawing.Size(85, 26)
$btnTogglePass.Add_Click({
    $newState = -not $txtSharedPass.UseSystemPasswordChar
    $txtSharedPass.UseSystemPasswordChar = $newState
    foreach ($slot in $serverSlots) { $slot.PassBox.UseSystemPasswordChar = $newState }
})
$topPanel.Controls.Add($btnTogglePass)

# Crear los 5 bloques de servidor
$historyList = Get-BmcHistory
$serverSlots = @()

for ($i = 0; $i -lt 5; $i++) {
    $num = $i + 1
    $grp = New-Object System.Windows.Forms.GroupBox
    $grp.Text = "Servidor #$num"
    $grp.Location = New-Object System.Drawing.Point(12, (102 + ($i * 88)))
    $grp.Size = New-Object System.Drawing.Size(790, 80)
    $grp.BackColor = [System.Drawing.Color]::White
    $form.Controls.Add($grp)

    $lblIp = New-Object System.Windows.Forms.Label
    $lblIp.Text = "IP / DNS BMC:"
    $lblIp.Location = New-Object System.Drawing.Point(12, 23)
    $lblIp.AutoSize = $true
    $grp.Controls.Add($lblIp)

    $cmbIp = New-Object System.Windows.Forms.ComboBox
    $cmbIp.Location = New-Object System.Drawing.Point(100, 20)
    $cmbIp.Size = New-Object System.Drawing.Size(175, 24)
    foreach ($h in $historyList) { [void]$cmbIp.Items.Add($h) }
    $grp.Controls.Add($cmbIp)

    $lblAlias = New-Object System.Windows.Forms.Label
    $lblAlias.Text = "Alias (opcional):"
    $lblAlias.Location = New-Object System.Drawing.Point(290, 23)
    $lblAlias.AutoSize = $true
    $grp.Controls.Add($lblAlias)

    $txtAlias = New-Object System.Windows.Forms.TextBox
    $txtAlias.Location = New-Object System.Drawing.Point(390, 20)
    $txtAlias.Size = New-Object System.Drawing.Size(140, 24)
    $txtAlias.Text = "SRV-$num"
    $grp.Controls.Add($txtAlias)

    $lblVendor = New-Object System.Windows.Forms.Label
    $lblVendor.Text = "Fabricante:"
    $lblVendor.Location = New-Object System.Drawing.Point(545, 23)
    $lblVendor.AutoSize = $true
    $grp.Controls.Add($lblVendor)

    $cmbVendor = New-Object System.Windows.Forms.ComboBox
    $cmbVendor.Location = New-Object System.Drawing.Point(615, 20)
    $cmbVendor.Size = New-Object System.Drawing.Size(160, 24)
    $cmbVendor.DropDownStyle = "DropDownList"
    @("Autodetectar", "Dell (iDRAC)", "HPE (iLO)", "Lenovo (XClarity)") | ForEach-Object { [void]$cmbVendor.Items.Add($_) }
    $cmbVendor.SelectedIndex = 0
    $grp.Controls.Add($cmbVendor)

    $lblU = New-Object System.Windows.Forms.Label
    $lblU.Text = "Usuario:"
    $lblU.Location = New-Object System.Drawing.Point(12, 51)
    $lblU.AutoSize = $true
    $grp.Controls.Add($lblU)

    $txtU = New-Object System.Windows.Forms.TextBox
    $txtU.Location = New-Object System.Drawing.Point(100, 48)
    $txtU.Size = New-Object System.Drawing.Size(175, 24)
    $txtU.Enabled = $false
    $grp.Controls.Add($txtU)

    $lblP = New-Object System.Windows.Forms.Label
    $lblP.Text = "Contraseña:"
    $lblP.Location = New-Object System.Drawing.Point(290, 51)
    $lblP.AutoSize = $true
    $grp.Controls.Add($lblP)

    $txtP = New-Object System.Windows.Forms.TextBox
    $txtP.Location = New-Object System.Drawing.Point(390, 48)
    $txtP.Size = New-Object System.Drawing.Size(175, 24)
    $txtP.UseSystemPasswordChar = $true
    $txtP.Enabled = $false
    $grp.Controls.Add($txtP)

    # Botón de prueba rápida de conexión por fila
    $btnTest = New-Object System.Windows.Forms.Button
    $btnTest.Text = "Probar conexión"
    $btnTest.Location = New-Object System.Drawing.Point(615, 47)
    $btnTest.Size = New-Object System.Drawing.Size(160, 26)
    $btnTest.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
    $btnTest.Tag = $i
    $btnTest.Add_Click({
        $idx = [int]$this.Tag
        $s = $serverSlots[$idx]
        $shared = $chkSharedCreds.Checked
        $tIp = $s.IpBox.Text.Trim()
        $tUser = if ($shared) { $txtSharedUser.Text.Trim() } else { $s.UserBox.Text.Trim() }
        $tPass = if ($shared) { $txtSharedPass.Text } else { $s.PassBox.Text }

        if (-not $tIp -or -not $tUser -or -not $tPass) {
            [System.Windows.Forms.MessageBox]::Show("Introduce IP, Usuario y Contraseña para probar el Servidor #$($idx+1).", "Datos incompletos", "OK", "Warning")
            return
        }
        $lblStatus.Text = "Probando conexión rápida con $tIp..."
        $form.Refresh()
        $testRes = Test-ServerRedfishConnection -HostAddress $tIp -User $tUser -Pass $tPass
        if ($testRes.Ok) {
            $lblStatus.Text = "Prueba OK en $tIp."
            [System.Windows.Forms.MessageBox]::Show($testRes.Message, "Conexión Correcta - Servidor #$($idx+1)", "OK", "Information")
        } else {
            $lblStatus.Text = "Fallo de prueba en $tIp."
            [System.Windows.Forms.MessageBox]::Show($testRes.Message, "Error de Conexión - Servidor #$($idx+1)", "OK", "Error")
        }
    })
    $grp.Controls.Add($btnTest)

    $serverSlots += [PSCustomObject]@{
        Group     = $grp
        IpBox     = $cmbIp
        AliasBox  = $txtAlias
        VendorBox = $cmbVendor
        UserBox   = $txtU
        PassBox   = $txtP
        TestBtn   = $btnTest
    }
}

# Barra inferior de estado y botones de acción
$bottomPanel = New-Object System.Windows.Forms.Panel
$bottomPanel.Size = New-Object System.Drawing.Size(790, 55)
$form.Controls.Add($bottomPanel)

$lblStatus = New-Object System.Windows.Forms.Label
$lblStatus.Text = "Listo. Selecciona la cantidad de servidores (1 a 5) e introduce sus datos."
$lblStatus.Location = New-Object System.Drawing.Point(5, 18)
$lblStatus.Size = New-Object System.Drawing.Size(440, 24)
$lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(51, 65, 85)
$bottomPanel.Controls.Add($lblStatus)

$btnOpenFolder = New-Object System.Windows.Forms.Button
$btnOpenFolder.Text = "Abrir carpeta"
$btnOpenFolder.Location = New-Object System.Drawing.Point(455, 10)
$btnOpenFolder.Size = New-Object System.Drawing.Size(115, 36)
$btnOpenFolder.BackColor = [System.Drawing.Color]::FromArgb(226, 232, 240)
$btnOpenFolder.ForeColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
$btnOpenFolder.FlatStyle = "Flat"
$btnOpenFolder.Font = New-Object System.Drawing.Font("Segoe UI", 9.5, [System.Drawing.FontStyle]::Bold)
$btnOpenFolder.Enabled = $false
$btnOpenFolder.Add_Click({
    if ($script:LastGeneratedFile -and (Test-Path $script:LastGeneratedFile)) {
        Start-Process "explorer.exe" -ArgumentList "/select,`"$($script:LastGeneratedFile)`""
    } elseif (Test-Path $ScriptDir) {
        Start-Process "explorer.exe" -ArgumentList "`"$ScriptDir`""
    }
})
$bottomPanel.Controls.Add($btnOpenFolder)

$btnRun = New-Object System.Windows.Forms.Button
$btnRun.Text = "Extraer y Generar Informe"
$btnRun.Location = New-Object System.Drawing.Point(578, 10)
$btnRun.Size = New-Object System.Drawing.Size(207, 36)
$btnRun.BackColor = [System.Drawing.Color]::FromArgb(14, 165, 233)
$btnRun.ForeColor = [System.Drawing.Color]::White
$btnRun.FlatStyle = "Flat"
$btnRun.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
$bottomPanel.Controls.Add($btnRun)

# Lógica dinámica de redimensionado y credenciales
$UpdateLayout = {
    $count = [int]$cmbCount.SelectedItem
    $shared = $chkSharedCreds.Checked

    $txtSharedUser.Enabled = $shared
    $txtSharedPass.Enabled = $shared

    for ($i = 0; $i -lt 5; $i++) {
        $visible = ($i -lt $count)
        $serverSlots[$i].Group.Visible = $visible
        $serverSlots[$i].UserBox.Enabled = (-not $shared)
        $serverSlots[$i].PassBox.Enabled = (-not $shared)
    }

    $bottomY = 108 + ($count * 88)
    $bottomPanel.Location = New-Object System.Drawing.Point(12, $bottomY)
    $form.ClientSize = New-Object System.Drawing.Size(814, ($bottomY + 62))
    $btnRun.Text = if ($count -eq 1) { "Auditar Servidor (1)" } else { "Comparar Servidores ($count)" }
}

$cmbCount.Add_SelectedIndexChanged($UpdateLayout)
$chkSharedCreds.Add_CheckedChanged($UpdateLayout)
& $UpdateLayout

$script:LastGeneratedFile = $null

# Acción principal
$btnRun.Add_Click({
    $count = [int]$cmbCount.SelectedItem
    $shared = $chkSharedCreds.Checked
    $results = @()
    $usedIps = @()

    $btnRun.Enabled = $false
    for ($i = 0; $i -lt $count; $i++) {
        $slot = $serverSlots[$i]
        $ip = $slot.IpBox.Text.Trim()
        $alias = $slot.AliasBox.Text.Trim()
        $vendor = $slot.VendorBox.SelectedItem
        $user = if ($shared) { $txtSharedUser.Text.Trim() } else { $slot.UserBox.Text.Trim() }
        $pass = if ($shared) { $txtSharedPass.Text } else { $slot.PassBox.Text }

        if (-not $ip -or -not $user -or -not $pass) {
            [System.Windows.Forms.MessageBox]::Show("Faltan datos (IP, Usuario o Contraseña) en el Servidor #$($i+1).", "Datos incompletos", "OK", "Warning")
            $btnRun.Enabled = $true
            return
        }

        $usedIps += $ip
        $lblStatus.Text = "Conectando y extrayendo datos de $($alias) ($ip) [$($i+1)/$count]..."
        $form.Refresh()

        $res = Get-ServerRedfishConfig -HostAddress $ip -User $user -Pass $pass -VendorHint $vendor -Alias $alias
        if (-not $res.Success) {
            [System.Windows.Forms.MessageBox]::Show($res.ErrorMsg, "Error de conexión en Servidor #$($i+1)", "OK", "Error")
            $lblStatus.Text = "Error en $ip."
            $btnRun.Enabled = $true
            return
        }
        $results += $res
    }

    Save-BmcHistory -newIps $usedIps

    $stamp    = Get-Date -Format "yyyyMMdd_HHmmss"
    $prefix   = if ($count -eq 1) { "Auditoria_$($results[0].Alias -replace '[^a-zA-Z0-9_-]','')" } else { "Comparativa_${count}_Servidores" }
    $htmlPath = Join-Path $ScriptDir "${prefix}_${stamp}.html"
    $csvPath  = Join-Path $ScriptDir "${prefix}_${stamp}.csv"
    $xlsxPath = Join-Path $ScriptDir "${prefix}_${stamp}.xlsx"

    $lblStatus.Text = "Generando informes HTML, CSV y Excel (.xlsx)..."
    $form.Refresh()

    Export-ComparisonHtml -ServerResults $results -OutFile $htmlPath
    Export-ComparisonCsv  -ServerResults $results -OutFile $csvPath
    Export-ComparisonXlsx -ServerResults $results -OutFile $xlsxPath

    $script:LastGeneratedFile = $xlsxPath
    $btnOpenFolder.Enabled = $true

    $lblStatus.Text = "¡Completado! Informes HTML, CSV y XLSX guardados."
    $btnRun.Enabled = $true

    Start-Process $htmlPath
})

[void]$form.ShowDialog()
