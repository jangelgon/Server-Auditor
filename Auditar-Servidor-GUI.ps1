#Requires -Version 5.1
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

# Ignorar errores de certificado SSL autofirmado (habitual en iDRAC / iLO / XCC)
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
[System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12 -bor [System.Net.SecurityProtocolType]::Tls11 -bor [System.Net.SecurityProtocolType]::Tls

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
    param([string]$BaseUrl, [string]$Path, [hashtable]$Headers)
    $uri = if ($Path -match '^https?://') { $Path } else { "$BaseUrl$Path" }
    try {
        return Invoke-RestMethod -Uri $uri -Headers $Headers -Method Get -TimeoutSec 15 -ErrorAction Stop
    } catch {
        return $null
    }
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
    $pair = "${User}:${Pass}"
    $bytes = [System.Text.Encoding]::ASCII.GetBytes($pair)
    $b64 = [Convert]::ToBase64String($bytes)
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

    # Detección de fabricante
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

        # Atributos detallados de BIOS
        $biosUrl = if ($sys.Bios.'@odata.id') { $sys.Bios.'@odata.id' } else { "$sysUrl/Bios" }
        $bios = Invoke-Redfish -BaseUrl $baseUrl -Path $biosUrl -Headers $headers
        if ($bios -and $bios.Attributes) {
            $bios.Attributes.PSObject.Properties | Sort-Object Name | ForEach-Object {
                & $addParam "BIOS" $_.Name $_.Value
            }
        }

        # 2. RED (EthernetInterfaces del Sistema y del BMC)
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

        # 3. ALMACENAMIENTO (Storage / RAID / Discos)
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

    # 4. MANAGERS (iDRAC / iLO / XCC)
    $mgrCol = Invoke-Redfish -BaseUrl $baseUrl -Path "/redfish/v1/Managers" -Headers $headers
    $mgrUrl = if ($mgrCol.Members -and $mgrCol.Members.Count -gt 0) { $mgrCol.Members[0].'@odata.id' } else { "/redfish/v1/Managers/iDRAC.Embedded.1" }
    $mgr = Invoke-Redfish -BaseUrl $baseUrl -Path $mgrUrl -Headers $headers

    if ($mgr) {
        $result.BmcFirmware = $mgr.FirmwareVersion
        & $addParam "BMC" "Firmware BMC" $mgr.FirmwareVersion
        & $addParam "BMC" "Modelo BMC" $mgr.Model
        & $addParam "BMC" "Zona Horaria / Fecha" $mgr.DateTimeLocalOffset

        # Red del BMC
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

        # Atributos específicos de BMC (Dell Attributes / HPE / Lenovo)
        $mgrAttr = Invoke-Redfish -BaseUrl $baseUrl -Path "$mgrUrl/Attributes" -Headers $headers
        if ($mgrAttr -and $mgrAttr.Attributes) {
            $mgrAttr.Attributes.PSObject.Properties | Sort-Object Name | ForEach-Object {
                & $addParam "BMC" $_.Name $_.Value
            }
        }
    }

    $result.Success = $true
    return $result
}

function Export-ComparisonHtml {
    param([array]$ServerResults, [string]$OutFile)

    $isSingle = ($ServerResults.Count -eq 1)
    $titleText = if ($isSingle) { "Auditor�a de Configuraci�n de Servidor" } else { "Comparativa de Configuraci�n Multi-Servidor ($($ServerResults.Count) equipos)" }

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

    $thCols = "<th>Subsist.</th><th>Par�metro</th>"
    foreach ($srv in $ServerResults) {
        $thCols += '<th>' + $srv.Alias + '<br><small style="font-weight:normal;color:#94a3b8">' + $srv.Host + '</small></th>'
    }
    if (-not $isSingle) { $thCols += "<th>Estado</th>" }

    $rowsHtml = ""
    $totalCount = 0
    $diffCount = 0
    $catCounts = @{ "Sistema" = 0; "BMC" = 0; "BIOS" = 0; "NIC" = 0; "RAID" = 0 }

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
        '<input type="text" id="searchInput" class="search-box" onkeyup="applySearch()" placeholder="Buscar par�metro o valor...">',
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

    $serverSlots += [PSCustomObject]@{
        Group     = $grp
        IpBox     = $cmbIp
        AliasBox  = $txtAlias
        VendorBox = $cmbVendor
        UserBox   = $txtU
        PassBox   = $txtP
    }
}

# Barra inferior de estado y botón de ejecución
$bottomPanel = New-Object System.Windows.Forms.Panel
$bottomPanel.Size = New-Object System.Drawing.Size(790, 55)
$form.Controls.Add($bottomPanel)

$lblStatus = New-Object System.Windows.Forms.Label
$lblStatus.Text = "Listo. Selecciona la cantidad de servidores (1 a 5) e introduce sus datos."
$lblStatus.Location = New-Object System.Drawing.Point(5, 18)
$lblStatus.Size = New-Object System.Drawing.Size(550, 24)
$lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(51, 65, 85)
$bottomPanel.Controls.Add($lblStatus)

$btnRun = New-Object System.Windows.Forms.Button
$btnRun.Text = "Extraer y Generar Informe"
$btnRun.Location = New-Object System.Drawing.Point(575, 10)
$btnRun.Size = New-Object System.Drawing.Size(210, 36)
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
    $prefix   = if ($count -eq 1) { "Auditoria_$($results[0].Alias -replace '[^a-zA-Z0-9_-]','')" } else { "Comparativa_${count}Servidores" }
    $htmlPath = Join-Path $ScriptDir "${prefix}_${stamp}.html"
    $csvPath  = Join-Path $ScriptDir "${prefix}_${stamp}.csv"

    $lblStatus.Text = "Generando informes HTML y CSV..."
    $form.Refresh()

    Export-ComparisonHtml -ServerResults $results -OutFile $htmlPath
    Export-ComparisonCsv  -ServerResults $results -OutFile $csvPath

    $lblStatus.Text = "¡Completado! Informes guardados en la carpeta del script."
    $btnRun.Enabled = $true

    Start-Process $htmlPath
})

[void]$form.ShowDialog()
