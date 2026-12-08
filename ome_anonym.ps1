#Requires -Version 5.1
<#
.SYNOPSIS
    Exportiert ALLE Geraeteinformationen MEHRERER Server aus Dell OME
    in EINE gemeinsame CSV-Datei (eine Zeile pro Server).
    Inkl. Summary-Spalten fuer NIC, FC, SSD, HDD, Memory, PSU, DeviceCards.

.NOTES
    Output: C:\Temp\OME_Export\OME_MultiServer_FULL.csv
#>

# +--------------------------------------------------------------+
# ¦  TLS / Zertifikatseinstellungen                             ¦
# +--------------------------------------------------------------+
[System.Net.ServicePointManager]::ServerCertificateValidationCallback = { $true }
[System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12
[System.Net.ServicePointManager]::Expect100Continue = $false

# +--------------------------------------------------------------+
# ¦  Konfiguration                                              ¦
# +--------------------------------------------------------------+
$omeIp   = "10.10.10.10"
$username = "user@test.com"

$securePass = Read-Host -Prompt "Passwort fuer $username" -AsSecureString
$password   = [System.Runtime.InteropServices.Marshal]::PtrToStringAuto(
    [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($securePass)
)

# -- Serverliste --
$targetServers = @(
    "server1"
    "server2"
    "server3"
    "server4"
    "server5"
    "server6"
    "server7"
    "server8"
)

$outDir  = "\\pfad\DOKU\1_doku\anwendungen\Netbox\SACK\csv"
$csvPath = Join-Path $outDir "OME_MultiServer_FULL.csv"
New-Item -ItemType Directory -Path $outDir -Force | Out-Null

$baseUrl    = "https://$omeIp"
$loginUrl   = "$baseUrl/api/SessionService/Sessions"
$devicesUrl = "$baseUrl/api/DeviceService/Devices"

# +--------------------------------------------------------------+
# ¦  Hilfsfunktionen                                            ¦
# +--------------------------------------------------------------+

function Invoke-OmeApi {
    param(
        [string]$Method = "Get",
        [string]$Uri,
        [hashtable]$Headers,
        [string]$Body = $null
    )
    try {
        $params = @{
            Method          = $Method
            Uri             = $Uri
            Headers         = $Headers
            UseBasicParsing = $true
        }
        if ($Body) {
            $params.Body        = $Body
            $params.ContentType = "application/json"
        }
        $response = Invoke-WebRequest @params
        if ([string]::IsNullOrWhiteSpace($response.Content)) { return $null }
        return ($response.Content | ConvertFrom-Json)
    }
    catch {
        Write-Warning "API-Fehler bei $Uri : $($_.Exception.Message)"
        return $null
    }
}

function Get-AllOdataPages {
    param(
        [string]$Uri,
        [hashtable]$Headers
    )
    $allResults = @()
    $currentUri = $Uri
    while ($currentUri) {
        $response = Invoke-OmeApi -Uri $currentUri -Headers $Headers
        if ($response -and $response.value) {
            $allResults += $response.value
        }
        if ($response.'@odata.nextLink') {
            $currentUri = "$baseUrl$($response.'@odata.nextLink')"
        }
        else {
            $currentUri = $null
        }
    }
    return $allResults
}

function Convert-MemoryMBToGB {
    param($ValueMB)
    if ($null -eq $ValueMB -or "$ValueMB".Trim() -eq "") { return $null }
    try { return [math]::Round(([double]$ValueMB / 1024), 2) }
    catch { return $null }
}

function Convert-PowerState {
    param($PowerState)
    switch ($PowerState) {
        17      { return "On" }
        18      { return "Off" }
        20      { return "Powering On" }
        21      { return "Powering Off" }
        default { return $PowerState }
    }
}

function Convert-ConnectionState {
    param($Value)
    if ($Value -eq $true)  { return "Connected" }
    if ($Value -eq $false) { return "Disconnected" }
    return $Value
}

function Convert-LicenseStatus {
    param($Status)
    switch ($Status) {
        1000    { return "Installed" }
        2000    { return "Warning" }
        3000    { return "Critical" }
        4000    { return "Unknown" }
        default { return $Status }
    }
}

function Convert-DateTimeDisplay {
    param($Value)
    if ($null -eq $Value -or "$Value".Trim() -eq "") { return $null }
    try { return ([datetime]$Value).ToString("dd.MM.yyyy HH:mm:ss") }
    catch { return $Value }
}

function Convert-DateDisplay {
    param($Value)
    if ($null -eq $Value -or "$Value".Trim() -eq "") { return $null }
    try { return ([datetime]$Value).ToString("dd.MM.yyyy") }
    catch { return $Value }
}

function Convert-RollupStatus {
    param($StatusCode)
    switch ($StatusCode) {
        1000    { return "Unknown" }
        2000    { return "Healthy" }
        3000    { return "Normal" }
        4000    { return "Warning" }
        5000    { return "Critical" }
        default { return $StatusCode }
    }
}

function Join-MultiValue {
    param(
        [array]$Values,
        [string]$Separator = " | "
    )
    $clean = @()
    foreach ($v in $Values) {
        if ($null -ne $v) {
            $text = "$v".Trim()
            if ($text -ne "") { $clean += $text }
        }
    }
    if ($clean.Count -gt 0) { return ($clean -join $Separator) }
    return $null
}

function Get-UniqueValues {
    param(
        [array]$Items,
        [string]$Property,
        [string]$Separator = " | "
    )
    if (-not $Items -or $Items.Count -eq 0) { return $null }
    $unique = $Items | ForEach-Object { $_.$Property } |
        Where-Object { $_ -and "$_".Trim() -ne "" } |
        Select-Object -Unique
    if ($unique) { return ($unique -join $Separator) }
    return $null
}

function Get-InventoryBlock {
    param(
        $InventoryDetails,
        [string]$InventoryType
    )
    if ($null -eq $InventoryDetails) { return $null }
    $block = $InventoryDetails |
        Where-Object { $_.InventoryType -eq $InventoryType } |
        Select-Object -First 1
    if ($block -and $block.InventoryInfo) {
        return @($block.InventoryInfo)
    }
    return $null
}

function Get-ExpressServiceCode {
    param([string]$ServiceTag)
    if (-not $ServiceTag) { return $null }
    try {
        $tag = $ServiceTag.ToUpper()
        $base36 = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ"
        [long]$decimal = 0
        for ($i = 0; $i -lt $tag.Length; $i++) {
            $decimal = $decimal * 36 + $base36.IndexOf($tag[$i])
        }
        return $decimal
    }
    catch { return $null }
}

# +--------------------------------------------------------------+
# ¦  Login                                                      ¦
# +--------------------------------------------------------------+
Write-Host "=============================================="
Write-Host "  OME Multi-Server Export -> SINGLE CSV"
Write-Host "  Server:  $($targetServers.Count) Geraete"
Write-Host "  OME:     $omeIp"
Write-Host "=============================================="
Write-Host ""

$loginBody = @{
    UserName    = $username
    Password    = $password
    SessionType = "API"
} | ConvertTo-Json

try {
    $loginResponse = Invoke-WebRequest `
        -Method Post `
        -Uri $loginUrl `
        -Body $loginBody `
        -ContentType "application/json" `
        -UseBasicParsing
}
catch {
    Write-Host "LOGIN FEHLGESCHLAGEN: $($_.Exception.Message)" -ForegroundColor Red
    return
}

$token = $loginResponse.Headers["X-Auth-Token"]
if (-not $token) {
    Write-Host "Kein X-Auth-Token erhalten." -ForegroundColor Red
    return
}
Write-Host "Login erfolgreich." -ForegroundColor Green

$headers = @{
    "X-Auth-Token" = $token
    "Accept"       = "application/json"
}

# +--------------------------------------------------------------+
# ¦  Alle Devices + Warranties einmalig laden                   ¦
# +--------------------------------------------------------------+
Write-Host ""
Write-Host "Lade Device-Liste ..." -ForegroundColor Cyan
$allDevices = Get-AllOdataPages -Uri $devicesUrl -Headers $headers
Write-Host "  $($allDevices.Count) Geraete gefunden."

Write-Host "Lade Warranty-Liste ..." -ForegroundColor Cyan
$allWarranties = Get-AllOdataPages -Uri "$baseUrl/api/WarrantyService/Warranties" -Headers $headers
Write-Host "  $($allWarranties.Count) Warranty-Eintraege gefunden."

# +--------------------------------------------------------------+
# ¦  Server-Schleife                                            ¦
# +--------------------------------------------------------------+
$allExports    = @()
$serverCount   = $targetServers.Count
$currentIndex  = 0
$failedServers = @()

foreach ($targetServer in $targetServers) {

    $currentIndex++
    $pct = [math]::Round(($currentIndex / $serverCount) * 100)
    Write-Host ""
    Write-Host "----------------------------------------------" -ForegroundColor Yellow
    Write-Host "  [$currentIndex/$serverCount] ($pct%) $targetServer" -ForegroundColor Yellow
    Write-Host "----------------------------------------------" -ForegroundColor Yellow

    # -- Device finden --
    $targetDevice = $allDevices |
        Where-Object { $_.DeviceName -eq $targetServer } |
        Select-Object -First 1

    if (-not $targetDevice) {
        Write-Host "  NICHT GEFUNDEN - uebersprungen." -ForegroundColor Red
        $failedServers += $targetServer
        continue
    }

    $deviceId = $targetDevice.Id
    Write-Host "  DeviceId=$deviceId, Model=$($targetDevice.Model)"

    # -- Device-Details laden --
    $detail = Invoke-OmeApi -Uri "$baseUrl/api/DeviceService/Devices($deviceId)" -Headers $headers
    if (-not $detail) {
        Write-Host "  Details nicht ladbar - uebersprungen." -ForegroundColor Red
        $failedServers += $targetServer
        continue
    }

    # -- Inventory laden --
    $inventoryAll = $null
    if ($detail.'InventoryDetails@odata.navigationLink') {
        $invUrl = "$baseUrl$($detail.'InventoryDetails@odata.navigationLink')"
        $inventoryResponse = Invoke-OmeApi -Uri $invUrl -Headers $headers
        if ($inventoryResponse -and $inventoryResponse.value) {
            $inventoryAll = $inventoryResponse.value
        }
    }

    # -- Inventory-Bloecke --
    $cpuInfo       = Get-InventoryBlock -InventoryDetails $inventoryAll -InventoryType "serverProcessors"
    $memInfo       = Get-InventoryBlock -InventoryDetails $inventoryAll -InventoryType "serverMemoryDevices"
    $psuInfo       = Get-InventoryBlock -InventoryDetails $inventoryAll -InventoryType "serverPowerSupplies"
    $cardInfo      = Get-InventoryBlock -InventoryDetails $inventoryAll -InventoryType "serverDeviceCards"
    $nicInfo       = Get-InventoryBlock -InventoryDetails $inventoryAll -InventoryType "serverNetworkInterfaces"
    $raidInfo      = Get-InventoryBlock -InventoryDetails $inventoryAll -InventoryType "serverRaidControllers"
    $diskInfo      = Get-InventoryBlock -InventoryDetails $inventoryAll -InventoryType "serverArrayDisks"
    $enclosureInfo = Get-InventoryBlock -InventoryDetails $inventoryAll -InventoryType "serverStorageEnclosures"
    $fcInfo        = Get-InventoryBlock -InventoryDetails $inventoryAll -InventoryType "serverFcCards"
    $osInfo        = Get-InventoryBlock -InventoryDetails $inventoryAll -InventoryType "serverOperatingSystems"
    $swInfo        = Get-InventoryBlock -InventoryDetails $inventoryAll -InventoryType "deviceSoftware"
    $fruInfo       = Get-InventoryBlock -InventoryDetails $inventoryAll -InventoryType "deviceFru"
    $licInfo       = Get-InventoryBlock -InventoryDetails $inventoryAll -InventoryType "deviceLicense"
    $locInfo       = Get-InventoryBlock -InventoryDetails $inventoryAll -InventoryType "deviceLocation"
    $mgmtInv       = Get-InventoryBlock -InventoryDetails $inventoryAll -InventoryType "deviceManagement"
    $capInfo       = Get-InventoryBlock -InventoryDetails $inventoryAll -InventoryType "deviceCapabilities"
    $subsysInfo    = Get-InventoryBlock -InventoryDetails $inventoryAll -InventoryType "subsystemRollupStatus"

    # ----------------------------------------------------------
    #  TAB: OVERVIEW
    # ----------------------------------------------------------

    $mgmtAddress = $null; $mgmtType = $null
    if ($detail.DeviceManagement -and $detail.DeviceManagement.Count -gt 0) {
        $mgmtAddress = $detail.DeviceManagement[0].NetworkAddress
        $mgmtType    = $detail.DeviceManagement[0].ManagementType
    }

    $expressServiceCode = Get-ExpressServiceCode $detail.DeviceServiceTag
    $systemUpTime       = $detail.DeviceSpecificData.systemUpTime

    $processorSummary = $null
    if ($cpuInfo -and $cpuInfo.Count -gt 0) {
        $processorSummary = "$($cpuInfo.Count) Processors $($cpuInfo[0].ModelName)"
    }

    $osName = $null; $osVersion = $null; $osHost = $null
    if ($osInfo -and $osInfo.Count -gt 0) {
        $osName    = $osInfo[0].OsName
        $osVersion = $osInfo[0].OsVersion
        $osHost    = $osInfo[0].Hostname
    }

    $locDatacenter = $null; $locRoom = $null; $locAisle = $null
    $locRack = $null; $locRackSlot = $null
    if ($locInfo -and $locInfo.Count -gt 0) {
        $loc           = $locInfo[0]
        $locDatacenter = $loc.Datacenter
        $locRoom       = $loc.Room
        $locAisle      = $loc.Aisle
        $locRack       = $loc.Rack
        $locRackSlot   = $loc.RackSlot
    }

    $chassisName       = $detail.ChassisName
    $chassisServiceTag = $detail.ChassisServiceTag
    $slotName          = $detail.SlotConfiguration.SlotName
    $slotNumber        = $detail.SlotConfiguration.SlotNumber

    $subsysDetails = $null
    if ($subsysInfo) {
        $subsysDetails = Join-MultiValue -Values ($subsysInfo | ForEach-Object {
            "$($_.SubSystem)=$(Convert-RollupStatus $_.Status)"
        })
    }

    # ----------------------------------------------------------
    #  TAB: HARDWARE - Device Card Information
    # ----------------------------------------------------------

    $cardCount   = 0
    $cardModels  = $null
    $cardDetails = $null
    if ($cardInfo) {
        $cardCount = $cardInfo.Count
        $cardModels = Get-UniqueValues -Items $cardInfo -Property "Description"
        $cardDetails = Join-MultiValue -Values ($cardInfo | ForEach-Object {
            "Description=$($_.Description); Manufacturer=$($_.Manufacturer); SlotLength=$($_.SlotLength); FQDD=$($_.Fqdd); SlotType=$($_.SlotType); BusWidth=$($_.DatabusWidth)"
        })
    }

    # ----------------------------------------------------------
    #  TAB: HARDWARE - Processor
    # ----------------------------------------------------------

    $cpuTotalSockets     = $detail.DeviceSpecificData.cpuSockets
    $cpuPopulatedSockets = 0
    $cpuTotalCores       = 0
    $cpuModels           = $null
    $cpuDetails          = $null
    if ($cpuInfo) {
        $cpuPopulatedSockets = $cpuInfo.Count
        if (-not $cpuTotalSockets) { $cpuTotalSockets = $cpuPopulatedSockets }
        $cpuTotalCores = ($cpuInfo | Measure-Object -Property NumberOfCores -Sum -ErrorAction SilentlyContinue).Sum
        $cpuModels = Get-UniqueValues -Items $cpuInfo -Property "ModelName"
        $cpuDetails = Join-MultiValue -Values ($cpuInfo | ForEach-Object {
            "Status=$($_.Status); Family=$($_.Family); MaxSpeed=$($_.MaxSpeed)MT/s; CurrentSpeed=$($_.CurrentSpeed)MT/s; TotalCores=$($_.NumberOfCores); EnabledCores=$($_.NumberOfEnabledCores); BrandName=$($_.BrandName); ModelName=$($_.ModelName); InstanceID=$($_.InstanceId); ProcessorType=CPU"
        })
    }

    # ----------------------------------------------------------
    #  TAB: HARDWARE - NIC Information + Summary
    # ----------------------------------------------------------

    $nicDeviceCount = 0
    $nicPortCount   = 0
    $nicModels      = $null
    $nicDetails     = $null

    if ($nicInfo) {
        $nicDeviceCount = $nicInfo.Count
        $nicModels = Get-UniqueValues -Items $nicInfo -Property "ProductName"

        $nicEntries = @()
        foreach ($nic in $nicInfo) {
            if ($nic.Ports) {
                foreach ($port in $nic.Ports) {
                    $nicPortCount++
                    if ($port.Partitions) {
                        foreach ($part in $port.Partitions) {
                            $nicEntries += "NicId=$($nic.NicId); ProductName=$($nic.ProductName); LinkStatus=$($port.LinkStatus); FQDD=$($part.Fqdd); Mode=$($part.NicMode); CurrentMAC=$($part.CurrentMacAddress); PermanentMAC=$($part.PermanentMacAddress); iSCSI=$($part.IscsiMacAddress); VirtualiSCSI=$($part.VirtualIscsiMacAddress); FipMAC=$($part.FipMacAddress); WWPN=$($part.Wwpn); WWN=$($part.Wwn); VirtualWWPN=$($part.VirtualWwpn); VirtualWWN=$($part.VirtualWwn); BandwidthMin=$($part.MinBandwidth)"
                        }
                    }
                    else {
                        $nicEntries += "NicId=$($nic.NicId); ProductName=$($nic.ProductName); LinkStatus=$($port.LinkStatus); LinkSpeed=$($port.LinkSpeed)Mbps; Vendor=$($nic.Vendor)"
                    }
                }
            }
        }
        $nicDetails = Join-MultiValue -Values $nicEntries
    }

    # ----------------------------------------------------------
    #  TAB: HARDWARE - FC Cards (Fibre Channel) + Summary
    # ----------------------------------------------------------

    $fcCardCount = 0
    $fcPortCount = 0
    $fcModels    = $null
    $fcDetails   = $null

    if ($fcInfo) {
        $fcCardCount = $fcInfo.Count
        $fcModels = Get-UniqueValues -Items $fcInfo -Property "DeviceName"

        $fcEntries = @()
        foreach ($fc in $fcInfo) {
            $fcBase = "DeviceName=$($fc.DeviceName); FQDD=$($fc.Fqdd); FW=$($fc.FirmwareVersion); Driver=$($fc.DriverVersion); Ports=$($fc.NumberOfPorts); Vendor=$($fc.VendorName)"

            # FC-Ports zaehlen
            if ($fc.NumberOfPorts) {
                $fcPortCount += [int]$fc.NumberOfPorts
            }

            if ($fc.Ports) {
                foreach ($port in $fc.Ports) {
                    if ($port.Partitions) {
                        foreach ($part in $port.Partitions) {
                            $fcEntries += "$fcBase; PortFQDD=$($part.Fqdd); WWPN=$($part.Wwpn); WWN=$($part.Wwn); VirtualWWPN=$($part.VirtualWwpn); VirtualWWN=$($part.VirtualWwn); MAC=$($part.CurrentMacAddress)"
                        }
                    }
                    else {
                        $fcEntries += "$fcBase; PortId=$($port.PortId); PortNumber=$($port.PortNumber)"
                    }
                }
            }
            else {
                $fcEntries += $fcBase
            }
        }
        $fcDetails = Join-MultiValue -Values $fcEntries
    }

    # ----------------------------------------------------------
    #  TAB: HARDWARE - Power Supply Information + Summary
    # ----------------------------------------------------------

    $psuCount   = 0
    $psuModels  = $null
    $psuDetails = $null
    if ($psuInfo) {
        $psuCount  = $psuInfo.Count
        $psuModels = Get-UniqueValues -Items $psuInfo -Property "Model"
        $psuDetails = Join-MultiValue -Values ($psuInfo | ForEach-Object {
            "Name=$($_.Name); Status=$($_.Status); OutputWatts=$($_.OutputWatts)W; InputVoltage=$($_.InputVoltage)V; FW=$($_.FirmwareVersion); Manufacturer=$($_.Manufacturer); Model=$($_.Model); SN=$($_.SerialNumber); Location=$($_.Location)"
        })
    }

    # ----------------------------------------------------------
    #  TAB: HARDWARE - Array Disk + SSD/HDD Summary
    # ----------------------------------------------------------

    $diskTotalCount = 0
    $ssdCount       = 0
    $hddCount       = 0
    $otherDiskCount = 0
    $ssdTotalGB     = 0
    $hddTotalGB     = 0
    $ssdModels      = $null
    $hddModels      = $null
    $diskDetails    = $null

    if ($diskInfo) {
        $diskTotalCount = $diskInfo.Count

        # SSDs
        $ssds = @($diskInfo | Where-Object { $_.MediaType -match "Solid State|SSD" })
        $ssdCount = $ssds.Count
        if ($ssdCount -gt 0) {
            $ssdTotalGB = [math]::Round(($ssds | ForEach-Object {
                try { [double]$_.Size } catch { 0 }
            } | Measure-Object -Sum).Sum / 1024, 2)
            $ssdModels = ($ssds | ForEach-Object {
                "$($_.VendorName) $($_.ModelNumber)".Trim()
            } | Where-Object { $_ -ne "" } | Select-Object -Unique) -join " | "
        }

        # HDDs
        $hdds = @($diskInfo | Where-Object { $_.MediaType -match "Hard Disk|HDD" })
        $hddCount = $hdds.Count
        if ($hddCount -gt 0) {
            $hddTotalGB = [math]::Round(($hdds | ForEach-Object {
                try { [double]$_.Size } catch { 0 }
            } | Measure-Object -Sum).Sum / 1024, 2)
            $hddModels = ($hdds | ForEach-Object {
                "$($_.VendorName) $($_.ModelNumber)".Trim()
            } | Where-Object { $_ -ne "" } | Select-Object -Unique) -join " | "
        }

        # Andere (falls weder SSD noch HDD)
        $otherDiskCount = $diskTotalCount - $ssdCount - $hddCount

        $diskDetails = Join-MultiValue -Values ($diskInfo | ForEach-Object {
            "Status=$($_.StatusString); DiskNumber=$($_.DiskNumber); VendorName=$($_.VendorName); Model=$($_.ModelNumber); SN=$($_.SerialNumber); Revision=$($_.Revision); Channel=$($_.Channel); SizeGB=$(Convert-MemoryMBToGB $_.Size); FreeSpaceGB=$($_.FreeSpace); UsedSpaceGB=$($_.UsedSpace); BusType=$($_.BusType); Slot=$($_.Slot); MediaType=$($_.MediaType); SecurityState=$($_.SecurityState)"
        })
    }

    # ----------------------------------------------------------
    #  TAB: HARDWARE - Storage Controller + Summary
    # ----------------------------------------------------------

    $raidCount   = 0
    $raidModels  = $null
    $raidDetails = $null
    if ($raidInfo) {
        $raidCount  = $raidInfo.Count
        $raidModels = Get-UniqueValues -Items $raidInfo -Property "Name"
        $raidDetails = Join-MultiValue -Values ($raidInfo | ForEach-Object {
            "Name=$($_.Name); FQDD=$($_.Fqdd); FW=$($_.FirmwareVersion); Driver=$($_.DriverVersion); CacheMB=$($_.CacheSizeInMb); RollupStatus=$($_.RollupStatus); SecurityStatus=$($_.SecurityStatus); PciSlot=$($_.PciSlot); DeviceDescription=$($_.DeviceDescription)"
        })
    }

    # ----------------------------------------------------------
    #  TAB: HARDWARE - Memory Information + Summary
    # ----------------------------------------------------------

    $memTotalDIMMs  = 0
    $memTotalGB     = 0
    $memModels      = $null
    $memDetails     = $null

    if ($memInfo) {
        $memTotalDIMMs = $memInfo.Count
        $memTotalGB = [math]::Round(($memInfo | ForEach-Object {
            try { [double]$_.Size } catch { 0 }
        } | Measure-Object -Sum).Sum / 1024, 2)

        # Unique Memory-Typen: Hersteller + Groesse + Typ
        $memModels = ($memInfo | ForEach-Object {
            $sizeGB = Convert-MemoryMBToGB $_.Size
            "$($_.Manufacturer) ${sizeGB}GB $($_.TypeDetails)".Trim()
        } | Where-Object { $_ -ne "" } | Select-Object -Unique) -join " | "

        $memDetails = Join-MultiValue -Values ($memInfo | ForEach-Object {
            "Status=$($_.Status); Name=$($_.Name); BankName=$($_.BankName); Rank=$($_.Rank); SizeGB=$(Convert-MemoryMBToGB $_.Size); SpeedMTs=$($_.Speed); CurrentSpeedMTs=$($_.CurrentOperatingSpeed); Manufacturer=$($_.Manufacturer); ManufactureDate=$(Convert-DateTimeDisplay $_.ManufactureDate); PN=$($_.PartNumber); SN=$($_.SerialNumber); TypeDetails=$($_.TypeDetails)"
        })
    }

    # ----------------------------------------------------------
    #  TAB: HARDWARE - Storage Enclosure
    # ----------------------------------------------------------

    $enclosureCount   = 0
    $enclosureDetails = $null
    if ($enclosureInfo) {
        $enclosureCount = $enclosureInfo.Count
        $enclosureDetails = Join-MultiValue -Values ($enclosureInfo | ForEach-Object {
            "Name=$($_.Name); Status=$($_.StatusString); SlotCount=$($_.SlotCount); FW=$($_.FirmwareVersion); ServiceTag=$($_.ServiceTag); AssetTag=$($_.AssetTag); Channel=$($_.Channel)"
        })
    }

    # ----------------------------------------------------------
    #  TAB: HARDWARE - Licenses
    # ----------------------------------------------------------

    $hwLicDetails = $null
    if ($licInfo) {
        $hwLicDetails = Join-MultiValue -Values ($licInfo | ForEach-Object {
            "Status=$(Convert-LicenseStatus $_.LicenseStatus); Description=$($_.LicenseDescription); Type=$($_.LicenseType); EntitlementId=$($_.EntitlementId); Bound=$($_.LicenseBound); Eval=$($_.Eval); SoldDate=$(Convert-DateDisplay $_.SoldDate); ExpirationDate=$(Convert-DateDisplay $_.ExpirationDate); AssignedDate=$(Convert-DateDisplay $_.AssignedDate)"
        })
    }

    # ----------------------------------------------------------
    #  TAB: HARDWARE - FRU
    # ----------------------------------------------------------

    $fruDetails = $null
    if ($fruInfo) {
        $fruDetails = Join-MultiValue -Values ($fruInfo | ForEach-Object {
            "Name=$($_.Name); Manufacturer=$($_.Manufacturer); PN=$($_.PartNumber); SN=$($_.SerialNumber); Revision=$($_.Revision)"
        })
    }

    # ----------------------------------------------------------
    #  TAB: HARDWARE - Device Management Info
    # ----------------------------------------------------------

    $mgmtDetails = $null
    if ($mgmtInv) {
        $mgmtDetails = Join-MultiValue -Values ($mgmtInv | ForEach-Object {
            "IP=$($_.IpAddress); MAC=$($_.MacAddress); Type=$($_.ManagementType); DNS=$($_.DnsName); InstrumentationName=$($_.InstrumentationName); Profile=$($_.ManagementProfile)"
        })
    }

    # ----------------------------------------------------------
    #  TAB: HARDWARE - Installed Software
    # ----------------------------------------------------------

    $installedSwDetails = $null
    if ($swInfo) {
        $appSoftware = $swInfo | Where-Object { $_.SoftwareType -eq "APPLICATION" -or $_.SoftwareType -eq "DRIVER" }
        if ($appSoftware) {
            $installedSwDetails = Join-MultiValue -Values ($appSoftware | ForEach-Object {
                "Description=$($_.DeviceDescription); Version=$($_.Version); Type=$($_.SoftwareType); Status=$($_.Status); InstanceId=$($_.InstanceId)"
            })
        }
    }

    # ----------------------------------------------------------
    #  TAB: FIRMWARE / DRIVERS
    # ----------------------------------------------------------

    $fwDetails = $null
    if ($swInfo) {
        $fwDetails = Join-MultiValue -Values ($swInfo | ForEach-Object {
            "Component=$($_.DeviceDescription); Version=$($_.Version); Type=$($_.SoftwareType); Status=$($_.Status); Installed=$(Convert-DateTimeDisplay $_.InstallationDate); ComponentId=$($_.ComponentId); InstanceId=$($_.InstanceId); VendorId=$($_.VendorId); SubVendorId=$($_.SubVendorId); SubDeviceId=$($_.SubDeviceId)"
        })
    }

    # ----------------------------------------------------------
    #  TAB: WARRANTY
    # ----------------------------------------------------------

    $deviceWarranties = @($allWarranties | Where-Object { $_.DeviceId -eq $deviceId })

    $warrantySystemShipDate       = $null
    $warrantyInitialState         = $null
    $warrantyInitialServiceLevel  = $null
    $warrantyInitialStartDate     = $null
    $warrantyInitialEndDate       = $null
    $warrantyInitialDaysRemain    = $null
    $warrantyExtendedState        = $null
    $warrantyExtendedServiceLevel = $null
    $warrantyExtendedStartDate    = $null
    $warrantyExtendedEndDate      = $null
    $warrantyExtendedDaysRemain   = $null
    $warrantyActiveEndDate        = $null
    $warrantyActiveType           = $null
    $warrantyAllDetails           = $null

    if ($deviceWarranties -and $deviceWarranties.Count -gt 0) {

        # System Ship Date
        $allStartDates = $deviceWarranties | ForEach-Object {
            try { [datetime]$_.StartDate } catch { $null }
        } | Where-Object { $_ -ne $null } | Sort-Object

        if ($allStartDates -and @($allStartDates).Count -gt 0) {
            $warrantySystemShipDate = ($allStartDates | Select-Object -First 1).ToString("dd.MM.yyyy")
        }

        # INITIAL
        $initialW = $deviceWarranties | Where-Object { $_.WarrantyState -eq "INITIAL" } | Select-Object -First 1
        if (-not $initialW) {
            $initialW = $deviceWarranties | Where-Object {
                $_.ServiceLevelDescription -notmatch "Extended|Extend|ProSupport Plus|ProSupport Flex|ProSupport with"
            } | Select-Object -First 1
        }
        if ($initialW) {
            $warrantyInitialServiceLevel = $initialW.ServiceLevelDescription
            $warrantyInitialStartDate    = Convert-DateDisplay $initialW.StartDate
            $warrantyInitialEndDate      = Convert-DateDisplay $initialW.EndDate
            try {
                $endDt = [datetime]$initialW.EndDate
                $warrantyInitialDaysRemain = [math]::Max(0, ($endDt - (Get-Date)).Days)
                $warrantyInitialState = if ($endDt -ge (Get-Date)) { "Active" } else { "Expired" }
            } catch {
                $warrantyInitialState = "Unknown"; $warrantyInitialDaysRemain = 0
            }
        }

        # EXTENDED
        $extendedW = $deviceWarranties | Where-Object { $_.WarrantyState -eq "EXTENDED" } |
            Sort-Object { try { [datetime]$_.EndDate } catch { [datetime]::MinValue } } -Descending |
            Select-Object -First 1
        if (-not $extendedW) {
            $extendedW = $deviceWarranties | Where-Object {
                $_.ServiceLevelDescription -match "Extended|Extend|ProSupport Plus|ProSupport Flex|ProSupport with"
            } | Sort-Object { try { [datetime]$_.EndDate } catch { [datetime]::MinValue } } -Descending |
                Select-Object -First 1
        }
        if ($extendedW) {
            $warrantyExtendedServiceLevel = $extendedW.ServiceLevelDescription
            $warrantyExtendedStartDate    = Convert-DateDisplay $extendedW.StartDate
            $warrantyExtendedEndDate      = Convert-DateDisplay $extendedW.EndDate
            try {
                $endDt = [datetime]$extendedW.EndDate
                $warrantyExtendedDaysRemain = [math]::Max(0, ($endDt - (Get-Date)).Days)
                $warrantyExtendedState = if ($endDt -ge (Get-Date)) { "Active" } else { "Expired" }
            } catch {
                $warrantyExtendedState = "Unknown"; $warrantyExtendedDaysRemain = 0
            }
        }

        # Aktive Warranty
        if ($extendedW) {
            $warrantyActiveEndDate = $warrantyExtendedEndDate
            $warrantyActiveType    = "EXTENDED"
        } else {
            $warrantyActiveEndDate = $warrantyInitialEndDate
            $warrantyActiveType    = "INITIAL"
        }

        # Alle Details
        $warrantyAllDetails = Join-MultiValue -Values ($deviceWarranties | ForEach-Object {
            $wState = $_.WarrantyState; if (-not $wState) { $wState = "N/A" }
            $dRemain = 0
            try { $endDt = [datetime]$_.EndDate; $dRemain = [math]::Max(0, ($endDt - (Get-Date)).Days) } catch {}
            "State=$wState; ServiceLevel=$($_.ServiceLevelDescription); Start=$(Convert-DateDisplay $_.StartDate); End=$(Convert-DateDisplay $_.EndDate); DaysRemaining=$dRemain"
        })
    }

    # ----------------------------------------------------------
    #  EXPORT-OBJEKT FUER DIESEN SERVER
    # ----------------------------------------------------------

    $serverExport = [PSCustomObject][ordered]@{

        # -- TAB: OVERVIEW --
        OV_DNSName                  = $detail.DeviceName
        OV_Model                    = $detail.Model
        OV_Identifier               = $detail.Identifier
        OV_ServiceTag               = $detail.DeviceServiceTag
        OV_AssetTag                 = $detail.AssetTag
        OV_ExpressServiceCode       = $expressServiceCode
        OV_ManagementIP             = $mgmtAddress
        OV_ManagementType           = $mgmtType
        OV_SystemUpTime             = $systemUpTime
        OV_PowerState               = Convert-PowerState $detail.PowerState
        OV_ConnectionState          = Convert-ConnectionState $detail.ConnectionState
        OV_TotalSystemMemoryGB      = Convert-MemoryMBToGB $detail.DeviceSpecificData.totalMemory
        OV_PopulatedDIMMSlots       = $detail.DeviceSpecificData.populatedDIMMSlots
        OV_TotalDIMMSlots           = $detail.DeviceSpecificData.maxDIMMSlots
        OV_ProcessorSummary         = $processorSummary
        OV_OSName                   = $osName
        OV_OSVersion                = $osVersion
        OV_OSHostname               = $osHost
        OV_DataCenter               = $locDatacenter
        OV_Room                     = $locRoom
        OV_Aisle                    = $locAisle
        OV_Rack                     = $locRack
        OV_RackSlot                 = $locRackSlot
        OV_ChassisName              = $chassisName
        OV_ChassisServiceTag        = $chassisServiceTag
        OV_SlotName                 = $slotName
        OV_Slot                     = $slotNumber
        OV_ServerSubsystems         = $subsysDetails
        OV_LastInventoryTime        = Convert-DateTimeDisplay $detail.LastInventoryTime
        OV_LastStatusTime           = Convert-DateTimeDisplay $detail.LastStatusTime

        # -- TAB: HARDWARE - Device Cards --
        HW_DeviceCardCount          = $cardCount
        HW_DeviceCardModels         = $cardModels
        HW_DeviceCardDetails        = $cardDetails

        # -- TAB: HARDWARE - Processor --
        HW_TotalSockets             = $cpuTotalSockets
        HW_PopulatedSockets         = $cpuPopulatedSockets
        HW_TotalCores               = $cpuTotalCores
        HW_ProcessorModels          = $cpuModels
        HW_ProcessorDetails         = $cpuDetails

        # -- TAB: HARDWARE - NIC Summary --
        HW_NicDeviceCount           = $nicDeviceCount
        HW_NicPortCount             = $nicPortCount
        HW_NicModels                = $nicModels
        HW_NicDetails               = $nicDetails

        # -- TAB: HARDWARE - FC Cards Summary --
        HW_FcCardCount              = $fcCardCount
        HW_FcPortCount              = $fcPortCount
        HW_FcModels                 = $fcModels
        HW_FcCardDetails            = $fcDetails

        # -- TAB: HARDWARE - Power Supply Summary --
        HW_PSUCount                 = $psuCount
        HW_PSUModels                = $psuModels
        HW_PowerSupplyDetails       = $psuDetails

        # -- TAB: HARDWARE - Array Disk Summary --
        HW_ArrayDiskTotal           = $diskTotalCount
        HW_SSDCount                 = $ssdCount
        HW_SSDTotalGB               = $ssdTotalGB
        HW_SSDModels                = $ssdModels
        HW_HDDCount                 = $hddCount
        HW_HDDTotalGB               = $hddTotalGB
        HW_HDDModels                = $hddModels
        HW_OtherDiskCount           = $otherDiskCount
        HW_ArrayDiskDetails         = $diskDetails

        # -- TAB: HARDWARE - Storage Controller Summary --
        HW_StorageControllerCount   = $raidCount
        HW_StorageControllerModels  = $raidModels
        HW_StorageControllerDetails = $raidDetails

        # -- TAB: HARDWARE - Memory Summary --
        HW_MemoryTotalDIMMs         = $memTotalDIMMs
        HW_MemoryTotalGB            = $memTotalGB
        HW_MemoryModels             = $memModels
        HW_MemoryDetails            = $memDetails

        # -- TAB: HARDWARE - Storage Enclosure --
        HW_StorageEnclosureCount    = $enclosureCount
        HW_StorageEnclosureDetails  = $enclosureDetails

        # -- TAB: HARDWARE - Licenses --
        HW_LicenseDetails           = $hwLicDetails

        # -- TAB: HARDWARE - FRU --
        HW_FruDetails               = $fruDetails

        # -- TAB: HARDWARE - Device Mgmt --
        HW_DeviceMgmtDetails        = $mgmtDetails

        # -- TAB: HARDWARE - Installed Software --
        HW_InstalledSoftwareDetails = $installedSwDetails

        # -- TAB: FIRMWARE/DRIVERS --
        FW_FirmwareDriverDetails    = $fwDetails

        # -- TAB: WARRANTY --
        WR_SystemShipDate           = $warrantySystemShipDate
        WR_InitialState             = $warrantyInitialState
        WR_InitialServiceLevel      = $warrantyInitialServiceLevel
        WR_InitialStartDate         = $warrantyInitialStartDate
        WR_InitialEndDate           = $warrantyInitialEndDate
        WR_InitialDaysRemaining     = $warrantyInitialDaysRemain
        WR_ExtendedState            = $warrantyExtendedState
        WR_ExtendedServiceLevel     = $warrantyExtendedServiceLevel
        WR_ExtendedStartDate        = $warrantyExtendedStartDate
        WR_ExtendedEndDate          = $warrantyExtendedEndDate
        WR_ExtendedDaysRemaining    = $warrantyExtendedDaysRemain
        WR_ActiveWarrantyType       = $warrantyActiveType
        WR_ActiveWarrantyEndDate    = $warrantyActiveEndDate
        WR_AllWarrantyDetails       = $warrantyAllDetails

        # -- TAB: LICENSING --
        LIC_Details                 = $hwLicDetails
    }

    $allExports += $serverExport
    Write-Host "  OK" -ForegroundColor Green
}

# +--------------------------------------------------------------+
# ¦  CSV schreiben                                              ¦
# +--------------------------------------------------------------+

if ($allExports.Count -gt 0) {
    $allExports | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8 -Delimiter ";"
}

Write-Host ""
Write-Host "=============================================="
Write-Host "  EXPORT ABGESCHLOSSEN" -ForegroundColor Green
Write-Host "  Datei:    $csvPath"
Write-Host "  Server:   $($allExports.Count) / $serverCount erfolgreich"
Write-Host "=============================================="

if ($failedServers.Count -gt 0) {
    Write-Host ""
    Write-Host "  FEHLGESCHLAGEN ($($failedServers.Count)):" -ForegroundColor Red
    foreach ($fs in $failedServers) {
        Write-Host "    - $fs" -ForegroundColor Red
    }
}

Write-Host ""
Write-Host "Dateigroesse: $([math]::Round((Get-Item $csvPath).Length / 1KB, 1)) KB"
Write-Host ""

# +--------------------------------------------------------------+
# ¦  Session beenden (Logout)                                   ¦
# +--------------------------------------------------------------+
try {
    $sessionId = ($loginResponse.Content | ConvertFrom-Json).Id
    if ($sessionId) {
        Invoke-OmeApi -Method "Delete" -Uri "$baseUrl/api/SessionService/Sessions('$sessionId')" -Headers $headers | Out-Null
        Write-Host "Session abgemeldet." -ForegroundColor Green
    }
}
catch {
    Write-Host "Hinweis: Session-Logout nicht moeglich (wird automatisch ablaufen)."
}
