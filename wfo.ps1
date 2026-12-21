<#
.SYNOPSIS
    WFO - counts the days you work from the office. No admin rights needed.

.DESCRIPTION
    Decides "in the office" from the laptop's own network state:
      * connected to an office Wi-Fi SSID         (config.json: officeWifiSsids), or
      * a PHYSICAL adapter (dock / Wi-Fi) is on the corporate domain network
        (config.json: officeNetworkNames, category DomainAuthenticated).
    From home the domain network only appears through the VPN, which is a
    virtual adapter, so it does not count.

    Off-site work (travel, customer sites, suppliers) can't be detected from the network; mark it
    on the calendar, paste it from a spreadsheet, or let Outlook suggest it. It counts like office.
    Give it a type (Travel, Customer site, Supplier, Conference, Training, Other; config.json
    offsiteTypes) as the start of the note, and each month shows how many days of each.

    Outlook: the calendar page reads classic Outlook (read-only, only while it is open). Full-day
    "Out of office" events are offered as leave; "Working elsewhere" events, and Out of office ones
    about travel or customers, of 4+ hours, as off-site work. You save them.

    Files (all in this folder):
      config.json            office networks, target %, your state, Outlook on/off
      holidays.json          public holidays for every state and territory
      data\office-days.csv   one row per office day (written by 'check' and 'backfill')
      data\overrides.csv     your manual corrections (written by 'mark' and the calendar)
      data\outlook-leave.csv which leave days came from Outlook, and suggestions you turned down
      data\report.html       read-only calendar (written by 'report -Html')

.EXAMPLE
    .\wfo.cmd                              # (or double-click) clickable calendar: mark leave etc.
    .\wfo.cmd report                       # this month, in the console
    .\wfo.cmd report 2026-11               # another month
    .\wfo.cmd report -Html                 # calendar view in the browser
    .\wfo.cmd mark 2026-12-24 Leave "Annual leave"
    .\wfo.cmd mark 2026-12-11 Offsite "Customer site"   # travel / customer / supplier: counts like office
    .\wfo.cmd mark 2026-12-11 Clear        # remove a correction
    .\wfo.cmd state                        # which state's public holidays are used
    .\wfo.cmd state NSW                    # change it (ACT, NSW, NT, QLD, SA, TAS, VIC, WA)
    .\wfo.cmd outlook                      # leave found in classic Outlook (changes nothing)
    .\wfo.cmd outlook off                  # stop the calendar reading Outlook (on: start again)
    .\wfo.cmd status                       # what the detector sees right now
    .\wfo.cmd backfill                     # recover past days from Windows event logs
    .\wfo.cmd install                      # set up: state, history, automatic checks, Start menu
    .\wfo.cmd uninstall                    # remove the automatic checks and the Start menu entry
    .\wfo.cmd share                        # WFO-share.zip for colleagues, without your data
#>
[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [ValidateSet('calendar', 'check', 'status', 'report', 'mark', 'backfill', 'state', 'outlook', 'install', 'uninstall', 'share', 'help')]
    [string]$Action = 'report',

    [Parameter(Position = 1)]
    [string]$Date,

    [Parameter(Position = 2)]
    [string]$Status,

    [Parameter(Position = 3)]
    [string]$Note = '',

    [string]$Month,

    [switch]$Html,

    [switch]$NoOpen
)

$ErrorActionPreference = 'Stop'

$Root          = $PSScriptRoot
$DataDir       = Join-Path $Root 'data'
$ConfigPath    = Join-Path $Root 'config.json'
$DaysPath      = Join-Path $DataDir 'office-days.csv'
$OverridesPath = Join-Path $DataDir 'overrides.csv'
$LastCheckPath = Join-Path $DataDir 'last-check.txt'
$MetaPath      = Join-Path $DataDir 'meta.json'
$ReportPath    = Join-Path $DataDir 'report.html'
$HolidaysPath  = Join-Path $Root 'holidays.json'
$OutlookPath   = Join-Path $DataDir 'outlook-leave.csv'
$StateCodes    = 'ACT', 'NSW', 'NT', 'QLD', 'SA', 'TAS', 'VIC', 'WA'
$StartMenuLink = Join-Path ([Environment]::GetFolderPath('Programs')) 'WFO Calendar.lnk'
$TaskName      = 'WFO Office Day Logger'
$Inv           = [System.Globalization.CultureInfo]::InvariantCulture

$DayColumns      = 'Date', 'FirstSeen', 'LastSeen', 'Source', 'Detail'
$OverrideColumns = 'Date', 'Status', 'Note'
# Status: Added (a leave day that is in Outlook too) or Ignored (a suggestion you turned down).
$OutlookColumns  = 'Date', 'Status', 'Subject'

# Off-site work types, shown as buttons on the calendar (config.json offsiteTypes replaces this list).
# A day's type is the note's first words ("Customer site - Telstra"), else the first type whose words
# appear in the note. The words also make an Out of office event in Outlook count as work, not leave.
$DefaultOffsiteTypes = [ordered]@{
    'Travel'        = @('travel', 'flight', 'airport')
    'Customer site' = @('customer', 'client', 'site visit', 'onsite', 'on-site', 'on site')
    'Supplier'      = @('supplier', 'vendor')
    'Conference'    = @('conference', 'summit', 'expo', 'trade show', 'seminar')
    'Training'      = @('training', 'course')
    'Other'         = @()
}

# Adapters matching this are never taken as "physically in the office" (VPNs, virtual NICs).
$VirtualAdapterPattern = 'VPN|Virtual|Fortinet|SonicWall|Citrix|TAP-|Tunnel|AnyConnect|GlobalProtect|PANGP|Zscaler|WireGuard|Hyper-V|VMware|VirtualBox|Loopback|Miniport|Bluetooth|Wi-Fi Direct'

# ------------------------------------------------------------------ helpers

function ConvertTo-Key([datetime]$d) { $d.ToString('yyyy-MM-dd', $Inv) }

function ConvertFrom-Key([string]$s) {
    $d = [datetime]::MinValue
    if (-not [datetime]::TryParseExact($s, 'yyyy-MM-dd', $Inv, [System.Globalization.DateTimeStyles]::None, [ref]$d)) {
        throw "'$s' is not a valid date - use yyyy-MM-dd, e.g. 2026-12-24"
    }
    $d
}

function Initialize-DataDir {
    if (-not (Test-Path $DataDir)) { New-Item -ItemType Directory -Path $DataDir | Out-Null }
}

function Read-HolidayFile {
    if (-not (Test-Path $HolidaysPath)) { throw "holidays.json not found next to wfo.ps1 ($HolidaysPath)" }
    Get-Content -Path $HolidaysPath -Raw -Encoding UTF8 | ConvertFrom-Json
}

# State code -> full name, in display order, from holidays.json.
function Get-StateNames($hf) {
    $names = [ordered]@{}
    foreach ($code in $StateCodes) { if ($hf.states.$code) { $names[$code] = [string]$hf.states.$code.name } }
    $names
}

# A case-insensitive pattern that finds any of the words at the start of a word; '' for none.
function Get-WordPattern($words) {
    $w = @($words | Where-Object { $_ })
    if (-not $w.Count) { return '' }
    '(?i)\b(' + (($w | ForEach-Object { [regex]::Escape([string]$_) -replace '\\ ', '\s+' }) -join '|') + ')'
}

# The off-site work type of a note: the type it starts with ("Customer site - Telstra"), else the
# first type whose words are in it ("Flight to Sydney" is Travel), else ''.
function Get-OffsiteType([string]$note, $cfg) {
    $n = ([string]$note).Trim()
    if (-not $n) { return '' }
    foreach ($t in $cfg.OffsiteTypes) { if ($n -match ('(?i)^' + [regex]::Escape($t.Name) + '\s*($|[-:,(\u2013])')) { return $t.Name } }
    foreach ($t in $cfg.OffsiteTypes) { if ($t.Pattern -and $n -match $t.Pattern) { return $t.Name } }
    ''
}

function Get-Config {
    if (-not (Test-Path $ConfigPath)) { throw "config.json not found next to wfo.ps1 ($ConfigPath)" }
    $c = Get-Content -Path $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
    $hf = Read-HolidayFile
    $names = Get-StateNames $hf
    # Older configs called the state holidayRegion.
    $state = ([string]$(if ($c.state) { $c.state } else { $c.holidayRegion })).Trim().ToUpperInvariant()
    if (-not $names.Contains($state)) { $state = '' }

    # Official dates from holidays.json; years it doesn't list are worked out from the state's rules.
    $holidays = @{}; $estimated = @{}; $listed = @()
    if ($state) {
        foreach ($p in $hf.states.$state.holidays.PSObject.Properties) { $holidays[$p.Name] = [string]$p.Value }
        $listed = @($holidays.Keys | ForEach-Object { [int]$_.Substring(0, 4) } | Sort-Object -Unique)
        $y0 = (Get-Date).Year
        for ($y = $y0 - 3; $y -le $y0 + 2; $y++) {
            if ($listed -notcontains $y) {
                $rule = Get-RuleHolidays $state $y
                foreach ($k in $rule.Keys) { $holidays[$k] = $rule[$k] }
            }
        }
        foreach ($k in @($holidays.Keys)) { if ($holidays[$k] -match '\(estimated\)') { $estimated[$k] = $true } }
    }

    $pct = 50
    if ($c.targetPercent) { $pct = [double]$c.targetPercent }

    # Off-site work types and their words. A word matches at the start of a word ("travel" also finds "travelling").
    $types = @()
    $src = $(if ($null -ne $c.offsiteTypes) { $c.offsiteTypes.PSObject.Properties | ForEach-Object { @{ Name = $_.Name; Words = $_.Value } } } else { $DefaultOffsiteTypes.Keys | ForEach-Object { @{ Name = $_; Words = $DefaultOffsiteTypes[$_] } } })
    foreach ($t in @($src)) {
        $name = ([string]$t.Name).Trim()
        if (-not $name -or @($types | Where-Object { $_.Name -eq $name }).Count) { continue }
        $words = @(@($t.Words) | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ })
        $types += [pscustomobject]@{ Name = $name; Words = $words; Pattern = (Get-WordPattern $words) }
    }
    # Older configs list extra Outlook words as offsiteKeywords; they still count, without a type.
    $offKeys = @(@($types | ForEach-Object { $_.Words }) + @($c.offsiteKeywords | ForEach-Object { ([string]$_).Trim() }) | Where-Object { $_ } | Select-Object -Unique)
    $offPattern = Get-WordPattern $offKeys
    $offHours = 4.0
    if ($null -ne $c.offsiteMinHours) { $offHours = [double]$c.offsiteMinHours }
    [pscustomobject]@{
        OfficeWifi        = @($c.officeWifiSsids | Where-Object { $_ })
        OfficeNetworks    = @($c.officeNetworkNames | Where-Object { $_ })
        TargetPercent     = $pct
        State             = $state
        StateName         = $(if ($state) { $names[$state] } else { '' })
        StateNote         = $(if ($state) { [string]$hf.states.$state.note } else { '' })
        StateNames        = $names
        Holidays          = $holidays
        EstimatedHolidays = $estimated
        ListedYears       = $listed
        # On unless config.json says "outlookLeave": false.
        OutlookLeave      = ($null -eq $c.outlookLeave -or [bool]$c.outlookLeave)
        OffsiteTypes      = $types
        OffsiteKeywords   = $offKeys
        OffsitePattern    = $offPattern
        OffsiteMinHours   = $offHours
    }
}

# Turns the calendar's Outlook leave check on or off in config.json, leaving the rest as it is.
function Set-OutlookFlag([bool]$on) {
    $v = $(if ($on) { 'true' } else { 'false' })
    $text = [System.IO.File]::ReadAllText($ConfigPath)
    if ($text -match '"outlookLeave"\s*:\s*(true|false)') { $text = [regex]::Replace($text, '"outlookLeave"\s*:\s*(true|false)', '"outlookLeave": ' + $v) }
    else { $text = [regex]::Replace($text, '^\s*\{', "{`r`n  `"outlookLeave`": $v,") }
    [System.IO.File]::WriteAllText($ConfigPath, $text, (New-Object System.Text.UTF8Encoding $false))
}

# Sets the state in config.json, leaving the rest of the file as it is.
function Set-State([string]$code) {
    $code = ([string]$code).Trim().ToUpperInvariant()
    $names = Get-StateNames (Read-HolidayFile)
    if (-not $names.Contains($code)) { throw ("'{0}' is not a state or territory - use one of: {1}" -f $code, ($names.Keys -join ', ')) }
    $text = [System.IO.File]::ReadAllText($ConfigPath)
    $pair = '"state": "' + $code + '"'
    if ($text -match '"state"\s*:\s*"[^"]*"') { $text = [regex]::Replace($text, '"state"\s*:\s*"[^"]*"', $pair) }
    elseif ($text -match '"holidayRegion"\s*:\s*"[^"]*"') { $text = [regex]::Replace($text, '"holidayRegion"\s*:\s*"[^"]*"', $pair) }
    else { $text = [regex]::Replace($text, '^\s*\{', "{`r`n  $pair,") }
    [System.IO.File]::WriteAllText($ConfigPath, $text, (New-Object System.Text.UTF8Encoding $false))
    $names[$code]
}

# 'wfo.cmd state' shows the state; 'wfo.cmd state NSW' changes it.
function Invoke-State {
    if ($Date) {
        $name = Set-State $Date
        Write-Host "Public holidays are now counted for $name."
        return
    }
    $cfg = Get-Config
    if ($cfg.State) { Write-Host ('State: {0} ({1})' -f $cfg.StateName, $cfg.State) } else { Write-Host 'No state chosen yet, so public holidays are not counted.' -ForegroundColor Yellow }
    Write-Host ''
    foreach ($k in $cfg.StateNames.Keys) { Write-Host ('  {0,-4} {1}' -f $k, $cfg.StateNames[$k]) }
    Write-Host ''
    Write-Host 'Change it with, for example: .\wfo.cmd state NSW'
}

# A likely state from the Windows time zone, or '' when the zone covers several (AUS Eastern: NSW, VIC, ACT).
function Get-StateHint {
    switch ((Get-TimeZone).Id) {
        'W. Australia Standard Time'   { 'WA' }
        'AUS Central Standard Time'    { 'NT' }
        'Cen. Australia Standard Time' { 'SA' }
        'E. Australia Standard Time'   { 'QLD' }
        'Tasmania Standard Time'       { 'TAS' }
        default                        { '' }
    }
}

# --------------------------------------------------------- holiday rules
# For years holidays.json doesn't list. The rules match the official 2026-2027 lists; days that are
# announced each year (AFL Grand Final Friday, WA King's Birthday, show days) are marked (estimated).

function Get-NthWeekday([int]$y, [int]$m, [System.DayOfWeek]$dow, [int]$n) {
    $d = New-Object DateTime ($y, $m, 1)
    while ($d.DayOfWeek -ne $dow) { $d = $d.AddDays(1) }
    $d.AddDays(7 * ($n - 1))
}

function Get-LastWeekday([int]$y, [int]$m, [System.DayOfWeek]$dow) {
    $d = (New-Object DateTime ($y, $m, 1)).AddMonths(1).AddDays(-1)
    while ($d.DayOfWeek -ne $dow) { $d = $d.AddDays(-1) }
    $d
}

# Easter Sunday (Gregorian calendar, anonymous algorithm).
function Get-EasterSunday([int]$y) {
    $a = $y % 19; $b = [int][math]::Floor($y / 100); $c = $y % 100
    $d = [int][math]::Floor($b / 4); $e = $b % 4; $f = [int][math]::Floor(($b + 8) / 25)
    $g = [int][math]::Floor(($b - $f + 1) / 3); $h = (19 * $a + $b - $d - $g + 15) % 30
    $i = [int][math]::Floor($c / 4); $k = $c % 4; $l = (32 + 2 * $e + 2 * $i - $h - $k) % 7
    $m = [int][math]::Floor(($a + 11 * $h + 22 * $l) / 451)
    $n = $h + $l - 7 * $m + 114
    New-Object DateTime ($y, [int][math]::Floor($n / 31), (($n % 31) + 1))
}

function Get-RuleHolidays([string]$state, [int]$y) {
    $h = [ordered]@{}
    $add = { param([datetime]$d, [string]$name) $k = ConvertTo-Key $d; if (-not $h.Contains($k)) { $h[$k] = $name } }
    $mon = [System.DayOfWeek]::Monday
    $isWeekend = { param([datetime]$d) $d.DayOfWeek -eq 'Saturday' -or $d.DayOfWeek -eq 'Sunday' }
    $nextMon = { param([datetime]$d) $d.AddDays($(if ($d.DayOfWeek -eq 'Saturday') { 2 } else { 1 })) }
    $tas = ($state -eq 'TAS')

    # New Year's Day and Australia Day: a weekend date moves to (or adds) the Monday.
    $nyd = New-Object DateTime ($y, 1, 1)
    if (& $isWeekend $nyd) { if (-not $tas) { & $add $nyd "New Year's Day" }; & $add (& $nextMon $nyd) "New Year's Day (additional day)" } else { & $add $nyd "New Year's Day" }
    $aus = New-Object DateTime ($y, 1, 26)
    if (& $isWeekend $aus) { & $add (& $nextMon $aus) 'Australia Day' } else { & $add $aus 'Australia Day' }

    # Easter: no Easter Saturday in TAS or WA, no Easter Sunday in TAS.
    $easter = Get-EasterSunday $y
    & $add $easter.AddDays(-2) 'Good Friday'
    if ($state -notin 'TAS', 'WA') { & $add $easter.AddDays(-1) 'Easter Saturday' }
    if (-not $tas) { & $add $easter 'Easter Sunday' }
    & $add $easter.AddDays(1) 'Easter Monday'

    # Anzac Day: some states add the Monday when it falls on a weekend.
    $anzac = New-Object DateTime ($y, 4, 25)
    $subSat = $state -in 'ACT', 'NSW', 'WA'
    $subSun = $state -in 'ACT', 'NSW', 'NT', 'QLD', 'WA'
    if ($anzac.DayOfWeek -eq 'Sunday' -and $state -in 'NT', 'QLD') { & $add $anzac.AddDays(1) 'Anzac Day' }
    else {
        & $add $anzac 'Anzac Day'
        if (($anzac.DayOfWeek -eq 'Saturday' -and $subSat) -or ($anzac.DayOfWeek -eq 'Sunday' -and $subSun)) { & $add (& $nextMon $anzac) 'Anzac Day (additional day)' }
    }

    switch ($state) {
        'ACT' {
            & $add (Get-NthWeekday $y 3 $mon 2) 'Canberra Day'
            $rec = New-Object DateTime ($y, 5, 27); while ($rec.DayOfWeek -ne $mon) { $rec = $rec.AddDays(1) }
            & $add $rec 'Reconciliation Day'
            & $add (Get-NthWeekday $y 6 $mon 2) "King's Birthday"
            & $add (Get-NthWeekday $y 10 $mon 1) 'Labour Day'
        }
        'NSW' {
            & $add (Get-NthWeekday $y 6 $mon 2) "King's Birthday"
            & $add (Get-NthWeekday $y 10 $mon 1) 'Labour Day'
        }
        'NT' {
            & $add (Get-NthWeekday $y 5 $mon 1) 'May Day'
            & $add (Get-NthWeekday $y 6 $mon 2) "King's Birthday"
            & $add (Get-NthWeekday $y 8 $mon 1) 'Picnic Day'
        }
        'QLD' {
            & $add (Get-NthWeekday $y 5 $mon 1) 'Labour Day'
            # Royal Queensland Show day: the Wednesday from 10 to 16 August.
            $ekka = New-Object DateTime ($y, 8, 10); while ($ekka.DayOfWeek -ne 'Wednesday') { $ekka = $ekka.AddDays(1) }
            & $add $ekka 'Royal Queensland Show (Brisbane area) (estimated)'
            & $add (Get-NthWeekday $y 10 $mon 1) "King's Birthday"
        }
        'SA' {
            & $add (Get-NthWeekday $y 3 $mon 2) 'Adelaide Cup Day'
            & $add (Get-NthWeekday $y 6 $mon 2) "King's Birthday"
            & $add (Get-NthWeekday $y 10 $mon 1) 'Labour Day'
        }
        'TAS' {
            & $add (Get-NthWeekday $y 2 $mon 2) 'Royal Hobart Regatta'
            & $add (Get-NthWeekday $y 3 $mon 2) 'Eight Hours Day'
            & $add (Get-NthWeekday $y 6 $mon 2) "King's Birthday"
            # Royal Hobart Show day: the Thursday before the fourth Saturday in October.
            & $add (Get-NthWeekday $y 10 ([System.DayOfWeek]::Saturday) 4).AddDays(-2) 'Royal Hobart Show (estimated)'
        }
        'VIC' {
            & $add (Get-NthWeekday $y 3 $mon 2) 'Labour Day'
            & $add (Get-NthWeekday $y 6 $mon 2) "King's Birthday"
            # The Grand Final is usually the last Saturday in September.
            & $add (Get-LastWeekday $y 9 ([System.DayOfWeek]::Saturday)).AddDays(-1) 'Friday before the AFL Grand Final (estimated)'
            & $add (Get-NthWeekday $y 11 ([System.DayOfWeek]::Tuesday) 1) 'Melbourne Cup'
        }
        'WA' {
            & $add (Get-NthWeekday $y 3 $mon 1) 'Labour Day'
            & $add (Get-NthWeekday $y 6 $mon 1) 'Western Australia Day'
            & $add (Get-LastWeekday $y 9 $mon) "King's Birthday (estimated)"
        }
    }

    # Christmas and Boxing Day (Proclamation Day in SA), with the extra weekday when either falls on a weekend.
    $box = $(if ($state -eq 'SA') { 'Proclamation Day' } else { 'Boxing Day' })
    $xmas = New-Object DateTime ($y, 12, 25)
    & $add $xmas 'Christmas Day'
    switch ($xmas.DayOfWeek) {
        'Friday'   { if (-not $tas) { & $add $xmas.AddDays(1) $box }; & $add $xmas.AddDays(3) $(if ($tas) { $box } else { "$box (additional day)" }) }
        'Saturday' { if (-not $tas) { & $add $xmas.AddDays(1) $box }; & $add $xmas.AddDays(2) 'Christmas Day (additional day)'; & $add $xmas.AddDays(3) $(if ($tas) { $box } else { "$box (additional day)" }) }
        'Sunday'   { & $add $xmas.AddDays(1) $box; & $add $xmas.AddDays(2) 'Christmas Day (additional day)' }
        default    { & $add $xmas.AddDays(1) $box }
    }
    $h
}

function Read-CsvMap([string]$path) {
    $map = @{}
    if (Test-Path $path) {
        foreach ($r in @(Import-Csv -Path $path)) { if ($r.Date) { $map[$r.Date] = $r } }
    }
    return $map
}

function Save-CsvMap([hashtable]$map, [string]$path, [string[]]$columns) {
    Initialize-DataDir
    $rows = @($map.Keys | Sort-Object | ForEach-Object { $map[$_] | Select-Object -Property $columns })
    if ($rows.Count -eq 0) {
        Set-Content -Path $path -Value ('"' + ($columns -join '","') + '"') -Encoding UTF8
    } else {
        $rows | Export-Csv -Path $path -NoTypeInformation -Encoding UTF8
    }
}

function Read-Meta {
    if (Test-Path $MetaPath) { return (Get-Content -Path $MetaPath -Raw -Encoding UTF8 | ConvertFrom-Json) }
    return $null
}

function Merge-Detail([string]$a, [string]$b) {
    $parts = @(($a -split ';\s*') + ($b -split ';\s*') | Where-Object { $_ } | Select-Object -Unique)
    $parts -join '; '
}

function Test-PhysicalAdapter($adapter) {
    [bool]($adapter -and $adapter.HardwareInterface -and ($adapter.InterfaceDescription -notmatch $VirtualAdapterPattern))
}

function Get-EventFields($e) {
    $x = [xml]$e.ToXml()
    $d = @{}
    foreach ($n in $x.Event.EventData.Data) { $d[[string]$n.Name] = [string]$n.'#text' }
    $d
}

# ---------------------------------------------------------------- detection

function Test-WirelessAdapter($adapter) {
    [bool]($adapter -and ([string]$adapter.PhysicalMediaType -match '802\.11|Wireless|WWAN' -or $adapter.InterfaceDescription -match 'Wi-?Fi|Wireless|WLAN|Mobile Broadband'))
}

# SSIDs the Wi-Fi adapter is connected to right now.
function Get-ConnectedSsids {
    $ssids = @()
    try {
        $out = & netsh.exe wlan show interfaces 2>$null
        foreach ($line in $out) { if ($line -match '^\s*SSID\s*:\s*(.+?)\s*$') { $ssids += $Matches[1] } }
    } catch { }
    # Fallback that needs no location permission: the latest Wi-Fi connect/disconnect event.
    try {
        $wifiUp = @(Get-NetAdapter -Physical -ErrorAction SilentlyContinue | Where-Object { $_.Status -eq 'Up' -and (Test-WirelessAdapter $_) }).Count -gt 0
        if ($wifiUp) {
            $e = Get-WinEvent -FilterHashtable @{ LogName = 'Microsoft-Windows-WLAN-AutoConfig/Operational'; Id = 8001, 8003 } -MaxEvents 1 -ErrorAction Stop
            if ($e.Id -eq 8001) { $f = Get-EventFields $e; if ($f['SSID']) { $ssids += $f['SSID'] } }
        }
    } catch { }
    @($ssids | Select-Object -Unique)
}

# Office means:
#   * Wi-Fi:  connected to an office SSID (config officeWifiSsids). Any other SSID never
#             counts, even with the VPN up or the domain reachable through it.
#   * Wired:  a physical wired adapter (dock / LAN cable) is on the corporate domain network.
#   * VPN / virtual adapters never count.
function Test-InOffice($cfg) {
    $evidence = @()
    $networks = @()
    foreach ($p in @(Get-NetConnectionProfile -ErrorAction SilentlyContinue)) {
        $ad = Get-NetAdapter -InterfaceIndex $p.InterfaceIndex -ErrorAction SilentlyContinue
        $physical = Test-PhysicalAdapter $ad
        $wireless = $physical -and (Test-WirelessAdapter $ad)
        $wired = $physical -and -not $wireless
        $networks += [pscustomobject]@{
            Adapter  = $p.InterfaceAlias
            Device   = $(if ($ad) { $ad.InterfaceDescription } else { '' })
            Type     = $(if ($wired) { 'Wired' } elseif ($wireless) { 'Wi-Fi' } else { 'VPN/virtual' })
            Network  = $p.Name
            Category = [string]$p.NetworkCategory
        }
        $nameOk = ($cfg.OfficeNetworks.Count -eq 0) -or ($cfg.OfficeNetworks -contains $p.Name)
        if ($wired -and $nameOk -and [string]$p.NetworkCategory -eq 'DomainAuthenticated') {
            $evidence += ('lan:{0}={1}' -f $p.InterfaceAlias, $p.Name)
        }
        foreach ($s in $cfg.OfficeWifi) {
            # Windows names Wi-Fi profiles after the SSID, sometimes with a " 2" style suffix.
            if ($wireless -and $p.Name -match ('^' + [regex]::Escape($s) + '( \d+)?$')) { $evidence += "wifi:$s" }
        }
    }
    foreach ($s in Get-ConnectedSsids) {
        if ($cfg.OfficeWifi -contains $s) { $evidence += "wifi:$s" }
    }
    $evidence = @($evidence | Select-Object -Unique)
    [pscustomobject]@{
        InOffice = ($evidence.Count -gt 0)
        Evidence = ($evidence -join '; ')
        Networks = $networks
    }
}

function Invoke-Check {
    $cfg = Get-Config
    $r = Test-InOffice $cfg
    $now = Get-Date
    Initialize-DataDir
    $line = '{0}  inOffice={1}  {2}' -f $now.ToString('yyyy-MM-dd HH:mm:ss', $Inv), $r.InOffice, $r.Evidence
    Set-Content -Path $LastCheckPath -Value $line -Encoding UTF8
    if ($r.InOffice) {
        $days = Read-CsvMap $DaysPath
        $key = ConvertTo-Key $now
        $t = $now.ToString('HH:mm', $Inv)
        if ($days.ContainsKey($key)) {
            $row = $days[$key]
            if (-not $row.FirstSeen -or $t -lt $row.FirstSeen) { $row.FirstSeen = $t }
            if (-not $row.LastSeen -or $t -gt $row.LastSeen) { $row.LastSeen = $t }
            $row.Source = 'live'
            $row.Detail = Merge-Detail $row.Detail $r.Evidence
        } else {
            $days[$key] = [pscustomobject]@{ Date = $key; FirstSeen = $t; LastSeen = $t; Source = 'live'; Detail = $r.Evidence }
        }
        Save-CsvMap $days $DaysPath $DayColumns
    }
    $line
}

function Show-Status {
    $cfg = Get-Config
    $r = Test-InOffice $cfg
    Write-Host ''
    if ($r.InOffice) {
        Write-Host '  Right now: IN THE OFFICE' -ForegroundColor Green
        Write-Host ('  Because:   ' + $r.Evidence)
    } else {
        Write-Host '  Right now: not in the office' -ForegroundColor Yellow
    }
    Write-Host ''
    Write-Host '  Connected networks:'
    if ($r.Networks.Count -eq 0) { Write-Host '    (none)' }
    $r.Networks | Format-Table Adapter, Device, Type, Network, Category -AutoSize | Out-String -Width 200 | Write-Host
    $ssids = @(Get-ConnectedSsids)
    Write-Host ('  Wi-Fi SSID: {0}   (office SSIDs: {1})' -f $(if ($ssids.Count) { $ssids -join ', ' } else { 'not connected' }), ($cfg.OfficeWifi -join ', '))
    Write-Host ''
    if (Test-Path $LastCheckPath) {
        Write-Host ('  Last automatic check: ' + (Get-Content $LastCheckPath -Raw).Trim())
    }
    $task = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
    if ($task) {
        $info = Get-ScheduledTaskInfo -TaskName $TaskName
        Write-Host ('  Scheduled task: {0}, last run {1}, result {2}' -f $task.State, $info.LastRunTime, $info.LastTaskResult)
    } else {
        Write-Host "  Scheduled task: not installed (run '.\wfo.cmd install')"
    }
    Write-Host ''
}

# ----------------------------------------------------------------- backfill

function Add-Evidence([hashtable]$store, [datetime]$time, [string]$tag) {
    $key = ConvertTo-Key $time
    if (-not $store.ContainsKey($key)) {
        $store[$key] = @{ First = $time; Last = $time; Tags = (New-Object System.Collections.Generic.List[string]) }
    }
    $e = $store[$key]
    if ($time -lt $e.First) { $e.First = $time }
    if ($time -gt $e.Last) { $e.Last = $time }
    if (-not $e.Tags.Contains($tag)) { $e.Tags.Add($tag) }
}

function Get-OldestEventTime([string]$log) {
    try { (Get-WinEvent -LogName $log -Oldest -MaxEvents 1 -ErrorAction Stop).TimeCreated } catch { $null }
}

function Invoke-Backfill {
    $cfg = Get-Config
    $store = @{}
    Write-Host 'Reading Windows event logs (read-only)...'

    # 1. Office Wi-Fi SSIDs - DHCP client log keeps months of history.
    $dhcpLog = 'Microsoft-Windows-Dhcp-Client/Admin'
    try {
        foreach ($e in @(Get-WinEvent -FilterHashtable @{ LogName = $dhcpLog; Id = 50065, 50066, 50067 } -ErrorAction Stop)) {
            $msg = $e.Message
            foreach ($s in $cfg.OfficeWifi) {
                if ($msg -match ('\)\s*' + [regex]::Escape($s) + '\s*\(')) { Add-Evidence $store $e.TimeCreated "wifi:$s" }
            }
        }
    } catch { Write-Host "  (could not read $dhcpLog)" }

    # 2. Office Wi-Fi SSIDs - WLAN AutoConfig "connected" events.
    $wlanLog = 'Microsoft-Windows-WLAN-AutoConfig/Operational'
    try {
        foreach ($e in @(Get-WinEvent -FilterHashtable @{ LogName = $wlanLog; Id = 8001 } -ErrorAction Stop)) {
            $f = Get-EventFields $e
            if ($cfg.OfficeWifi -contains $f['SSID']) { Add-Evidence $store $e.TimeCreated ('wifi:' + $f['SSID']) }
        }
    } catch { Write-Host "  (could not read $wlanLog)" }

    # 3. Wired dock / LAN - a physical wired adapter got IPv4 connectivity.
    #    Assumes you only plug into wired ethernet at the office; correct exceptions with 'mark'.
    $wired = @{}
    foreach ($a in @(Get-NetAdapter -IncludeHidden -ErrorAction SilentlyContinue)) {
        if ((Test-PhysicalAdapter $a) -and -not (Test-WirelessAdapter $a)) {
            $wired[$a.InterfaceGuid.ToString().ToLower()] = $a.Name
        }
    }
    $ncsiLog = 'Microsoft-Windows-NCSI/Operational'
    if ($wired.Count -gt 0) {
        try {
            foreach ($e in @(Get-WinEvent -FilterHashtable @{ LogName = $ncsiLog; Id = 4042 } -ErrorAction Stop)) {
                $f = Get-EventFields $e
                $guid = ([string]$f['InterfaceGuid']).ToLower()
                if ($wired.ContainsKey($guid) -and $f['Family'] -eq '0' -and [int]$f['Capability'] -ge 1) {
                    Add-Evidence $store $e.TimeCreated ('wired:' + $wired[$guid])
                }
            }
        } catch { Write-Host "  (could not read $ncsiLog)" }
    }

    # Merge into office-days.csv. Live rows are kept as they are.
    $days = Read-CsvMap $DaysPath
    $added = 0; $updated = 0
    foreach ($key in $store.Keys) {
        $e = $store[$key]
        $detail = ($e.Tags | Sort-Object) -join '; '
        $first = $e.First.ToString('HH:mm', $Inv)
        $last = $e.Last.ToString('HH:mm', $Inv)
        if (-not $days.ContainsKey($key)) {
            $days[$key] = [pscustomobject]@{ Date = $key; FirstSeen = $first; LastSeen = $last; Source = 'backfill'; Detail = $detail }
            $added++
        } elseif ($days[$key].Source -eq 'backfill') {
            $days[$key].FirstSeen = $first; $days[$key].LastSeen = $last; $days[$key].Detail = $detail
            $updated++
        }
    }
    Save-CsvMap $days $DaysPath $DayColumns

    $wifiFrom = @((Get-OldestEventTime $dhcpLog), (Get-OldestEventTime $wlanLog)) | Where-Object { $_ } | Sort-Object | Select-Object -First 1
    $wiredFrom = Get-OldestEventTime $ncsiLog
    $meta = [ordered]@{
        backfilledAt     = (Get-Date).ToString('yyyy-MM-dd HH:mm', $Inv)
        wifiHistoryFrom  = $(if ($wifiFrom) { ConvertTo-Key $wifiFrom } else { $null })
        wiredHistoryFrom = $(if ($wiredFrom) { ConvertTo-Key $wiredFrom } else { $null })
    }
    $meta | ConvertTo-Json | Set-Content -Path $MetaPath -Encoding UTF8

    Write-Host ('  Office Wi-Fi history from: {0}' -f $meta.wifiHistoryFrom)
    Write-Host ('  Wired dock history from:   {0}' -f $meta.wiredHistoryFrom)
    Write-Host ('  {0} office days added, {1} refreshed. Run ".\wfo.cmd report" to see them.' -f $added, $updated)
}

# ------------------------------------------------------------------ marking

function Invoke-Mark {
    if (-not $Date -or -not $Status) {
        throw "Usage: .\wfo.cmd mark <yyyy-MM-dd|today|yesterday> <Office|Offsite|Remote|Leave|Holiday|Clear> [note]   (Offsite = travel, customer site or supplier; Holiday = office closed)"
    }
    $d = switch ($Date.ToLower()) {
        'today'     { (Get-Date).Date }
        'yesterday' { (Get-Date).Date.AddDays(-1) }
        default     { ConvertFrom-Key $Date }
    }
    $key = ConvertTo-Key $d
    $valid = 'Office', 'Offsite', 'Remote', 'Leave', 'Holiday', 'Clear'
    $st = $valid | Where-Object { $_ -eq $Status } | Select-Object -First 1
    if (-not $st) { throw "Status must be one of: $($valid -join ', ')" }

    $ovr = Read-CsvMap $OverridesPath
    if ($st -eq 'Clear') {
        $ovr.Remove($key)
        Write-Host "Cleared correction for $key"
    } else {
        $ovr[$key] = [pscustomobject]@{ Date = $key; Status = $st; Note = $Note }
        Write-Host ("Marked {0} ({1}) as {2}{3}" -f $key, $d.ToString('ddd', $Inv), $st, $(if ($Note) { " - $Note" } else { '' }))
    }
    Save-CsvMap $ovr $OverridesPath $OverrideColumns
}

# ------------------------------------------------------------------ leave from Outlook
# Reads your calendar in classic Outlook (the desktop app) through its own programming interface:
# read-only, and only while Outlook is open (it is never started from here). The new Outlook has
# no such interface, so it can't be read. Two kinds of day are offered:
#   Leave:          events shown as "Out of office" that cover the full day (all-day leave, a block of days).
#   Off-site work:  events shown as "Working elsewhere", or "Out of office" ones about work away from the
#                   office (config.json offsiteKeywords: travel, customer, supplier...), adding up to at
#                   least offsiteMinHours (4) that day. Off-site work counts like a day in the office.

# Out of office or Working elsewhere events overlapping [from, to), as plain objects.
function Read-OutlookEvents([datetime]$from, [datetime]$to) {
    $r = [pscustomobject]@{ Status = 'ok'; Message = ''; Events = @() }
    if (-not (Test-Path 'Registry::HKEY_CLASSES_ROOT\Outlook.Application')) {
        $r.Status = 'no-classic'
        $r.Message = 'Classic Outlook isn''t installed on this laptop, and the new Outlook can''t be read. Mark the days yourself by clicking them.'
        return $r
    }
    if (-not (Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue)) {
        if (Get-Process -Name olk -ErrorAction SilentlyContinue) {
            $r.Status = 'new-outlook'
            $r.Message = 'You''re using the new Outlook, which can''t be read. Open classic Outlook instead and check again, or mark the days yourself.'
        } else {
            $r.Status = 'not-running'
            $r.Message = 'Classic Outlook isn''t open. Open it, then check again.'
        }
        return $r
    }
    $ol = $null
    try {
        $ol = New-Object -ComObject Outlook.Application
        $items = $ol.GetNamespace('MAPI').GetDefaultFolder(9).Items     # 9 = your calendar
        $items.IncludeRecurrences = $true
        $items.Sort('[Start]')
        # Outlook reads dates in this filter in the format of your Windows region settings.
        $cul = [System.Globalization.CultureInfo]::CurrentCulture
        $filter = "[Start] < '" + $to.ToString('g', $cul) + "' AND [End] > '" + $from.ToString('g', $cul) + "' AND ([BusyStatus] = 3 OR [BusyStatus] = 4)"   # 3 Out of office, 4 Working elsewhere
        $found = $items.Restrict($filter)
        $list = New-Object System.Collections.ArrayList
        $it = $found.GetFirst()
        while ($null -ne $it) {
            [void]$list.Add([pscustomobject]@{
                Start = [datetime]$it.Start; End = [datetime]$it.End; BusyStatus = [int]$it.BusyStatus
                MeetingStatus = [int]$it.MeetingStatus; ResponseStatus = [int]$it.ResponseStatus; Subject = [string]$it.Subject
            })
            $it = $found.GetNext()
        }
        $r.Events = $list.ToArray()
    } catch {
        $r.Status = 'error'
        $r.Message = 'Couldn''t read Outlook: ' + $_.Exception.Message
    } finally {
        if ($ol) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ol) }
    }
    $r
}

# Weekday date (yyyy-MM-dd) -> { Status = Leave or Offsite; Subject } for the days in [from, to).
function ConvertTo-OutlookDays($events, [datetime]$from, [datetime]$to, $cfg) {
    # A subject about leave stays leave even if it mentions travel ("Annual leave - travelling").
    $leaveWords = '(?i)\b(leave|holidays?|vacation|annual|sick|carer|personal|p/?l|a/?l|day off|rdo)\b'
    $leave = @{}; $work = @{}
    foreach ($ev in @($events)) {
        # Leave out cancelled meetings (MeetingStatus 5, 7) and invitations you declined (ResponseStatus 4).
        if ((5, 7) -contains [int]$ev.MeetingStatus -or [int]$ev.ResponseStatus -eq 4) { continue }
        $s = [datetime]$ev.Start; $e = [datetime]$ev.End
        $subject = ([string]$ev.Subject).Trim()
        if ($subject.Length -gt 80) { $subject = $subject.Substring(0, 80) }
        $isWork = ($ev.BusyStatus -eq 4) -or ($ev.BusyStatus -eq 3 -and $cfg.OffsitePattern -and $subject -match $cfg.OffsitePattern -and $subject -notmatch $leaveWords)
        if (-not $subject) { $subject = $(if ($isWork) { 'Working elsewhere' } else { 'Out of office' }) }
        for ($d = $s.Date; $d -lt $e; $d = $d.AddDays(1)) {
            if ($d -lt $from -or $d -ge $to) { continue }
            if ($d.DayOfWeek -eq 'Saturday' -or $d.DayOfWeek -eq 'Sunday') { continue }
            $k = ConvertTo-Key $d
            if ($isWork) {
                # Hours of this day the event covers; a day's events add up.
                $a = $(if ($s -gt $d) { $s } else { $d }); $b = $(if ($e -lt $d.AddDays(1)) { $e } else { $d.AddDays(1) })
                $h = ($b - $a).TotalHours
                if (-not $work.ContainsKey($k)) { $work[$k] = @{ Hours = 0.0; Longest = 0.0; Subject = $subject } }
                $work[$k].Hours += $h
                if ($h -gt $work[$k].Longest) { $work[$k].Longest = $h; $work[$k].Subject = $subject }
            } elseif ($ev.BusyStatus -eq 3 -and $s -le $d -and $e -ge $d.AddDays(1)) {
                if (-not $leave.ContainsKey($k)) { $leave[$k] = $subject }       # out of office the whole day
            }
        }
    }
    $days = @{}
    foreach ($k in $leave.Keys) { $days[$k] = [pscustomobject]@{ Status = 'Leave'; Subject = $leave[$k] } }
    foreach ($k in $work.Keys) {
        # A full day of leave wins over work on the same day.
        if ($work[$k].Hours -ge $cfg.OffsiteMinHours -and -not $days.ContainsKey($k)) {
            $days[$k] = [pscustomobject]@{ Status = 'Offsite'; Subject = $work[$k].Subject }
        }
    }
    $days
}

function Get-OutlookDays([datetime]$from, [datetime]$to, $cfg) {
    $ev = Read-OutlookEvents $from $to
    [pscustomobject]@{
        Status = $ev.Status; Message = $ev.Message
        Days = $(if ($ev.Status -eq 'ok') { ConvertTo-OutlookDays $ev.Events $from $to $cfg } else { @{} })
    }
}

# Compares Outlook with your saved days. Add: days to suggest (leave or off-site work). Remove:
# days that came from Outlook but are no longer there. Days you marked yourself always win. With
# -Remember it notes which of your saved days are in Outlook too, so a cancellation can be spotted.
function Get-OutlookSuggestions($cfg, [hashtable]$ovr, [datetime]$from, [datetime]$to, [switch]$Remember) {
    $ol = Get-OutlookDays $from $to $cfg
    $res = [pscustomobject]@{ Status = $ol.Status; Message = $ol.Message; Days = $ol.Days; Found = $ol.Days.Count; Add = @(); Remove = @() }
    if ($ol.Status -ne 'ok') { return $res }
    $track = Read-CsvMap $OutlookPath
    $dirty = $false
    foreach ($k in @($ol.Days.Keys | Sort-Object)) {
        if ($cfg.Holidays.ContainsKey($k)) { continue }                  # a public holiday already
        $day = $ol.Days[$k]; $o = $ovr[$k]; $t = $track[$k]
        if ($o) {
            $same = $(if ($day.Status -eq 'Leave') { $o.Status -eq 'Leave' -or $o.Status -eq 'Holiday' } else { $o.Status -eq 'Offsite' })
            if ($same -and -not ($t -and $t.Status -eq 'Added')) {
                $track[$k] = [pscustomobject]@{ Date = $k; Status = 'Added'; Subject = $day.Subject }; $dirty = $true
            }
            continue
        }
        if ($t) { continue }        # you turned it down, or saved it and later set it back yourself
        $res.Add += [pscustomobject]@{ date = $k; note = $day.Subject; status = $day.Status }
    }
    foreach ($k in @($track.Keys | Sort-Object)) {
        $t = $track[$k]
        if ($ol.Days.ContainsKey($k)) { continue }
        $d = ConvertFrom-Key $k
        if ($d -lt $from -or $d -ge $to) { continue }                   # outside what was read
        $o = $ovr[$k]
        if ($t.Status -eq 'Added' -and $o -and ('Leave', 'Holiday', 'Offsite') -contains $o.Status) {
            $res.Remove += [pscustomobject]@{ date = $k; note = [string]$o.Note }
        } else {
            $track.Remove($k); $dirty = $true                           # nothing left to remember
        }
    }
    if ($dirty -and $Remember) { Save-CsvMap $track $OutlookPath $OutlookColumns }
    $res
}

# You turned down Outlook's suggestion for these days ({date, note} each): a new leave day isn't
# offered again, and a day no longer leave in Outlook is left as you have it.
function Set-OutlookRejected($items) {
    $list = @($items | Where-Object { $_ -and $_.date })
    if ($list.Count -eq 0) { return 0 }
    $track = Read-CsvMap $OutlookPath
    foreach ($i in $list) {
        $k = ConvertTo-Key (ConvertFrom-Key ([string]$i.date))
        if ($track[$k] -and $track[$k].Status -eq 'Added') { $track.Remove($k) }
        else { $track[$k] = [pscustomobject]@{ Date = $k; Status = 'Ignored'; Subject = ([string]$i.note) } }
    }
    Save-CsvMap $track $OutlookPath $OutlookColumns
    $list.Count
}

# The span the calendar page shows: the oldest month with data up to three months ahead.
function Get-AppSpan {
    $today = (Get-Date).Date
    $months = @(Get-ReportMonths (Read-CsvMap $DaysPath) (Read-CsvMap $OverridesPath) (Read-Meta) $today)
    [pscustomobject]@{
        From = ($months | Sort-Object | Select-Object -First 1)
        To   = (New-Object DateTime ($today.Year, $today.Month, 1)).AddMonths(4)
    }
}

# 'wfo.cmd outlook' lists what Outlook has (changes nothing); 'outlook on' / 'outlook off' switch the check.
function Invoke-Outlook {
    if ($Date) {
        $v = $Date.ToLowerInvariant()
        if ($v -ne 'on' -and $v -ne 'off') { throw 'Use: .\wfo.cmd outlook (see what it finds), .\wfo.cmd outlook on, or .\wfo.cmd outlook off' }
        Set-OutlookFlag ($v -eq 'on')
        Write-Host $(if ($v -eq 'on') { 'The calendar now checks classic Outlook for leave and off-site work each time it opens.' } else { 'The calendar no longer reads Outlook. Turn it back on with: .\wfo.cmd outlook on' })
        return
    }
    $cfg = Get-Config
    $ovr = Read-CsvMap $OverridesPath
    $span = Get-AppSpan
    Write-Host ''
    Write-Host ('  Leave and off-site work in classic Outlook, {0} to {1}' -f $span.From.ToString('MMM yyyy', $Inv), $span.To.AddDays(-1).ToString('MMM yyyy', $Inv))
    Write-Host '  Leave: full-day Out of office events. Off-site work: Working elsewhere, or Out of office about' -ForegroundColor DarkGray
    Write-Host ('  travel, customers, suppliers, conferences or training, {0}+ hours a day. Nothing is changed here.' -f $cfg.OffsiteMinHours) -ForegroundColor DarkGray
    if (-not $cfg.OutlookLeave) { Write-Host '  The calendar page is not checking Outlook. Turn it on with: .\wfo.cmd outlook on' -ForegroundColor Yellow }
    $r = Get-OutlookSuggestions $cfg $ovr $span.From $span.To
    Write-Host ''
    if ($r.Status -ne 'ok') { Write-Host ('  ' + $r.Message.Replace('check again', 'run this again')) -ForegroundColor Yellow; Write-Host ''; return }
    $track = Read-CsvMap $OutlookPath
    $new = @{}; foreach ($a in $r.Add) { $new[$a.date] = $true }
    $names = @{ Leave = 'leave'; Holiday = 'office closed'; Office = 'in office'; Offsite = 'off-site work'; Remote = 'not in office' }
    foreach ($k in @($r.Days.Keys | Sort-Object)) {
        $day = $r.Days[$k]; $o = $ovr[$k]; $t = $track[$k]
        if ($new[$k]) { $what = 'NEW - open the calendar to add it'; $color = 'Green' }
        elseif ($cfg.Holidays[$k]) { $what = 'public holiday already'; $color = 'DarkGray' }
        elseif ($o) { $what = 'marked as ' + $names[[string]$o.Status]; $color = 'Gray' }
        elseif ($t -and $t.Status -eq 'Ignored') { $what = 'you turned this down'; $color = 'DarkGray' }
        else { $what = 'you set it back to Automatic'; $color = 'DarkGray' }
        $kindTxt = 'leave'
        if ($day.Status -eq 'Offsite') { $ty = Get-OffsiteType $day.Subject $cfg; $kindTxt = 'off-site' + $(if ($ty) { ' (' + $ty + ')' } else { '' }) }
        Write-Host ('  {0}  {1,-24} {2,-30} {3}' -f (ConvertFrom-Key $k).ToString('ddd dd MMM yyyy', $Inv), $kindTxt, $day.Subject, $what) -ForegroundColor $color
    }
    foreach ($x in $r.Remove) {
        Write-Host ('  {0}  {1,-24} {2,-30} {3}' -f (ConvertFrom-Key $x.date).ToString('ddd dd MMM yyyy', $Inv), '', $x.note, 'NO LONGER in Outlook - open the calendar to remove it') -ForegroundColor Yellow
    }
    Write-Host ''
    $hol = @($r.Days.Keys | Where-Object { $cfg.Holidays.ContainsKey($_) }).Count
    $os = @($r.Days.Values | Where-Object { $_.Status -eq 'Offsite' }).Count
    Write-Host ('  {0} weekday{1} found ({2} leave, {3} off-site work){4}; {5} new, {6} no longer in Outlook.' -f $r.Found, $(if ($r.Found -ne 1) { 's' }), ($r.Found - $os), $os, $(if ($hol) { ", $hol already public holidays" } else { '' }), @($r.Add).Count, @($r.Remove).Count)
    Write-Host ''
}

# ------------------------------------------------------------------ report

function Get-MonthStats($cfg, [hashtable]$days, [hashtable]$ovr, [datetime]$monthStart, [datetime]$today, $meta) {
    $n = [datetime]::DaysInMonth($monthStart.Year, $monthStart.Month)
    $cells = @()
    $weekdays = 0; $holidays = 0; $leave = 0; $office = 0; $offsite = 0; $remaining = 0
    $typeCount = @{}
    for ($i = 1; $i -le $n; $i++) {
        $d = New-Object DateTime ($monthStart.Year, $monthStart.Month, $i)
        $key = ConvertTo-Key $d
        $weekend = ($d.DayOfWeek -eq 'Saturday' -or $d.DayOfWeek -eq 'Sunday')
        $o = $ovr[$key]
        $det = $days[$key]
        $hol = $cfg.Holidays[$key]
        $detected = [bool]$det
        $label = ''

        if ($o -and $o.Status -eq 'Holiday')   { $kind = 'holiday'; $label = $(if ($o.Note) { $o.Note } else { 'Office closed' }) }
        elseif ($o -and $o.Status -eq 'Leave') { $kind = 'leave';   $label = $(if ($o.Note) { $o.Note } else { 'Leave' }) }
        elseif ($hol)                          { $kind = 'holiday'; $label = $hol }
        elseif ($weekend)                      { $kind = 'weekend' }
        elseif ($o -and $o.Status -eq 'Remote') { $kind = 'remote'; $label = $(if ($o.Note) { $o.Note } else { 'Marked remote' }) }
        elseif ($o -and $o.Status -eq 'Office') { $kind = 'office'; $label = $(if ($o.Note) { $o.Note } else { 'Marked office' }) }
        elseif ($o -and $o.Status -eq 'Offsite') { $kind = 'offsite'; $label = $(if ($o.Note) { $o.Note } else { 'Off-site work' }) }
        elseif ($detected)                     { $kind = 'office';  $label = ('{0}-{1}  {2}' -f $det.FirstSeen, $det.LastSeen, $det.Detail) }
        elseif ($d -gt $today)                 { $kind = 'future' }
        elseif ($d -eq $today)                 { $kind = 'today' }
        else                                   { $kind = 'remote' }

        if (-not $weekend) {
            $weekdays++
            if ($kind -eq 'holiday') { $holidays++ }
            if ($kind -eq 'leave') { $leave++ }
        }
        # Off-site work (travel, customer sites, suppliers) counts exactly like a day in the office.
        if ($kind -eq 'office' -or $kind -eq 'offsite') { $office++ }
        if ($kind -eq 'offsite') {
            $offsite++
            $t = Get-OffsiteType $o.Note $cfg
            if (-not $t) { $t = 'Other' }
            $typeCount[$t] = 1 + [int]$typeCount[$t]
        }
        if ($kind -eq 'future' -or $kind -eq 'today') { $remaining++ }

        # What the day would be without your corrections (the calendar previews 'Automatic' with it).
        if ($hol) { $auto = 'holiday' } elseif ($weekend) { $auto = 'weekend' } elseif ($detected) { $auto = 'office' } elseif ($d -gt $today) { $auto = 'future' } elseif ($d -eq $today) { $auto = 'today' } else { $auto = 'remote' }

        $cells += [pscustomobject]@{
            Date = $d; Day = $i; Kind = $kind; Label = $label
            IsToday = ($d -eq $today); WeekendOffice = ($weekend -and $detected)
            IsWeekend = $weekend; IsPublicHoliday = [bool]$hol; AutoKind = $auto
            OvStatus = $(if ($o) { [string]$o.Status } else { '' }); OvNote = $(if ($o) { [string]$o.Note } else { '' })
        }
    }
    $working = $weekdays - $holidays - $leave
    $required = [int][math]::Ceiling($working * $cfg.TargetPercent / 100.0)
    $needed = [math]::Max(0, $required - $office)
    $pct = $(if ($working -gt 0) { $office / $working } else { 0 })

    if ($office -ge $required)       { $result = 'met';     $text = 'Target met' }
    elseif ($needed -le $remaining)  { $result = 'pending'; $text = ('Need {0} more office day{1} in the {2} working day{3} left' -f $needed, $(if ($needed -ne 1) { 's' }), $remaining, $(if ($remaining -ne 1) { 's' })) }
    else                             { $result = 'short';   $text = ('Short by {0} day{1}' -f ($needed - $remaining), $(if (($needed - $remaining) -ne 1) { 's' })) }

    # History recovered by 'backfill' only reaches back as far as Windows kept its logs.
    $caveat = ''
    if ($meta -and $meta.wifiHistoryFrom -and (ConvertFrom-Key $meta.wifiHistoryFrom) -gt $monthStart) {
        $caveat = 'Partial: no laptop history before ' + (ConvertFrom-Key $meta.wifiHistoryFrom).ToString('d MMM yyyy', $Inv)
    } elseif ($meta -and $meta.wiredHistoryFrom -and (ConvertFrom-Key $meta.wiredHistoryFrom) -gt $monthStart) {
        $caveat = 'Before ' + (ConvertFrom-Key $meta.wiredHistoryFrom).ToString('d MMM yyyy', $Inv) + ' only office Wi-Fi days are known; wired-only days may be missing'
    }

    # Public holidays that are announced each year and not yet known (e.g. AFL Grand Final Friday).
    $est = @($cells | Where-Object { -not $_.IsWeekend -and $cfg.EstimatedHolidays.ContainsKey((ConvertTo-Key $_.Date)) } |
        ForEach-Object { '{0} ({1})' -f $_.Date.ToString('ddd d MMM', $Inv), ($cfg.Holidays[(ConvertTo-Key $_.Date)] -replace '\s*\(estimated\)', '') })
    $holidayNote = $(if ($est.Count) { 'Estimated public holiday: ' + ($est -join ', ') + ' - check once it is announced' } else { '' })

    # "8 in the office + 3 off-site work: 2 Customer site, 1 Travel" (most days first, then config order;
    # untyped days are Other, always last).
    $splitText = ''
    if ($offsite) {
        $names = @(@($cfg.OffsiteTypes | ForEach-Object { $_.Name }) + 'Other' | Select-Object -Unique)
        $order = @($names | Where-Object { $typeCount[$_] } | Sort-Object { $_ -eq 'Other' }, { - $typeCount[$_] }, { [array]::IndexOf($names, $_) })
        $byType = @($order | ForEach-Object { '{0} {1}' -f $typeCount[$_], $_ })
        $splitText = '{0} in the office + {1} off-site work' -f ($office - $offsite), $offsite
        if (-not ($byType.Count -eq 1 -and $typeCount['Other'])) { $splitText += ': ' + ($byType -join ', ') }
    }

    [pscustomobject]@{
        MonthStart = $monthStart; Cells = $cells
        Weekdays = $weekdays; Holidays = $holidays; Leave = $leave; Working = $working
        Office = $office; Offsite = $offsite; SplitText = $splitText; Required = $required; Needed = $needed; Remaining = $remaining
        Pct = $pct; Result = $result; ResultText = $text; Caveat = $caveat; HolidayNote = $holidayNote
    }
}

function Get-ReportMonths([hashtable]$days, [hashtable]$ovr, $meta, [datetime]$today) {
    $keys = @($days.Keys) + @($ovr.Keys)
    if ($meta -and $meta.wifiHistoryFrom) { $keys += $meta.wifiHistoryFrom }
    $cur = New-Object DateTime ($today.Year, $today.Month, 1)
    $first = $cur
    foreach ($k in $keys) {
        $d = ConvertFrom-Key $k
        $m = New-Object DateTime ($d.Year, $d.Month, 1)
        if ($m -lt $first) { $first = $m }
    }
    $months = @()
    for ($m = $cur; $m -ge $first; $m = $m.AddMonths(-1)) { $months += $m }
    $months
}

function Write-ConsoleMonth($s) {
    $title = $s.MonthStart.ToString('MMMM yyyy', $Inv)
    Write-Host ''
    Write-Host ("  $title") -ForegroundColor White
    Write-Host ('  ' + ('-' * 60))
    Write-Host ('  Working days   {0,3}   ({1} weekdays - {2} public holiday(s) - {3} leave)' -f $s.Working, $s.Weekdays, $s.Holidays, $s.Leave)
    $barLen = 30
    $fill = [int][math]::Round([math]::Min(1.0, [double]$s.Pct) * $barLen)
    $mark = [int][math]::Round($barLen * $cfg.TargetPercent / 100.0)
    $bar = ''
    for ($i = 0; $i -lt $barLen; $i++) { if ($i -eq $mark) { $bar += '|' } elseif ($i -lt $fill) { $bar += '#' } else { $bar += '.' } }
    Write-Host ('  Office days    {0,3}   {1,4:0}%  [{2}]' -f $s.Office, ($s.Pct * 100), $bar)
    if ($s.Offsite) { Write-Host ('                       (' + $s.SplitText + ')') -ForegroundColor DarkCyan }
    Write-Host ('  Target         {0,3}   ({1}% of {2})' -f $s.Required, $cfg.TargetPercent, $s.Working)
    $color = switch ($s.Result) { 'met' { 'Green' } 'pending' { 'Yellow' } default { 'Red' } }
    Write-Host ('  Status         ' + $s.ResultText) -ForegroundColor $color
    if ($s.Caveat) { Write-Host ('  Note           ' + $s.Caveat) -ForegroundColor DarkGray }
    if ($s.HolidayNote) { Write-Host ('  Note           ' + $s.HolidayNote) -ForegroundColor DarkGray }
    Write-Host ''
    Write-Host '   Mon Tue Wed Thu Fri Sat Sun'
    $lead = ([int]$s.Cells[0].Date.DayOfWeek + 6) % 7
    Write-Host -NoNewline ('   ' + ('    ' * $lead))
    $col = $lead
    foreach ($c in $s.Cells) {
        $fg = 'Gray'; $bg = $null
        switch ($c.Kind) {
            'office'  { $fg = 'Black'; $bg = 'Green' }
            'offsite' { $fg = 'Black'; $bg = 'DarkCyan' }
            'remote'  { $fg = 'Gray' }
            'holiday' { $fg = 'Magenta' }
            'leave'   { $fg = 'Black'; $bg = 'Yellow' }
            'weekend' { $fg = 'DarkGray'; if ($c.WeekendOffice) { $fg = 'Green' } }
            'future'  { $fg = 'White' }
            'today'   { $fg = 'Black'; $bg = 'Cyan' }
        }
        $txt = '{0,3}' -f $c.Day
        if ($bg) { Write-Host -NoNewline $txt -ForegroundColor $fg -BackgroundColor $bg } else { Write-Host -NoNewline $txt -ForegroundColor $fg }
        Write-Host -NoNewline ' '
        $col++
        if ($col -eq 7) { Write-Host ''; Write-Host -NoNewline '   '; $col = 0 }
    }
    Write-Host ''
    Write-Host -NoNewline '   '
    Write-Host -NoNewline ' office ' -ForegroundColor Black -BackgroundColor Green; Write-Host -NoNewline ' '
    Write-Host -NoNewline ' off-site ' -ForegroundColor Black -BackgroundColor DarkCyan; Write-Host -NoNewline ' '
    Write-Host -NoNewline 'remote ' -ForegroundColor Gray
    Write-Host -NoNewline 'holiday ' -ForegroundColor Magenta
    Write-Host -NoNewline ' leave ' -ForegroundColor Black -BackgroundColor Yellow; Write-Host -NoNewline ' '
    Write-Host -NoNewline ' today ' -ForegroundColor Black -BackgroundColor Cyan; Write-Host -NoNewline ' '
    Write-Host 'upcoming' -ForegroundColor White
    $officeDates = @($s.Cells | Where-Object { $_.Kind -eq 'office' } | ForEach-Object { $_.Date.ToString('ddd d', $Inv) })
    if ($officeDates.Count) { Write-Host ('   Office dates: ' + ($officeDates -join ', ')) }
    $offsiteDates = @($s.Cells | Where-Object { $_.Kind -eq 'offsite' } | ForEach-Object { '{0} ({1})' -f $_.Date.ToString('ddd d', $Inv), $_.Label })
    if ($offsiteDates.Count) { Write-Host ('   Off-site:     ' + ($offsiteDates -join ', ')) -ForegroundColor DarkCyan }
    $special = @($s.Cells | Where-Object { $_.Kind -eq 'holiday' -or $_.Kind -eq 'leave' } | Where-Object { $_.Date.DayOfWeek -ne 'Saturday' -and $_.Date.DayOfWeek -ne 'Sunday' } | ForEach-Object { '{0} ({1})' -f $_.Date.ToString('ddd d', $Inv), $_.Label })
    if ($special.Count) { Write-Host ('   Not counted:  ' + ($special -join ', ')) -ForegroundColor DarkGray }
}

function HtmlEnc([string]$s) { [System.Net.WebUtility]::HtmlEncode($s) }

# Builds the calendar page. With a token it is the clickable version served by 'calendar'.
function Get-CalendarHtml($cfg, $allStats, [datetime]$today, [string]$token = '') {
    $interactive = [bool]$token
    $curMonth = New-Object DateTime ($today.Year, $today.Month, 1)
    $sb = New-Object System.Text.StringBuilder
    $css = @'
:root{--bg:#f5f6f8;--card:#fff;--ink:#1c2230;--muted:#687083;--line:#e3e6eb;--office:#13804a;--officebg:#d5f2e2;--offsite:#0a6b8a;--offsitebg:#d4eef6;--remote:#eef0f3;--hol:#ebe5fb;--holink:#5a3db0;--leave:#fcefd2;--leaveink:#875700;--target:#c93b3b;--warn:#a86400;--sel:#2563eb}
@media (prefers-color-scheme:dark){:root{--bg:#121418;--card:#1b1e24;--ink:#e6e8ed;--muted:#9aa1ae;--line:#2b2f37;--office:#4bcb88;--officebg:#173b2a;--offsite:#5cc8e8;--offsitebg:#12384a;--remote:#23262d;--hol:#2a2343;--holink:#b8a5f6;--leave:#3a2d12;--leaveink:#efc36a;--target:#f07070;--warn:#e7ad4a;--sel:#60a5fa}}
*{box-sizing:border-box}
body{margin:0;padding:28px 32px 48px;background:var(--bg);color:var(--ink);font:14px/1.45 "Segoe UI",system-ui,sans-serif}
header{display:flex;flex-wrap:wrap;align-items:baseline;gap:6px 18px;margin-bottom:18px}
h1{font-size:20px;margin:0;font-weight:600}
.sub{color:var(--muted)}
.legend{display:flex;flex-wrap:wrap;gap:14px;margin:0 0 20px;color:var(--muted);font-size:12px}
.legend span{display:inline-flex;align-items:center;gap:6px}
.legend i{width:14px;height:14px;border-radius:4px;display:inline-block}
.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(290px,1fr));gap:16px}
.card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:16px 16px 14px}
.card.current{border-color:var(--ink)}
.card h2{font-size:15px;margin:0 0 8px;font-weight:600;display:flex;justify-content:space-between}
.card h2 small{font-weight:400;color:var(--muted);font-size:12px}
.big{font-size:30px;font-weight:600;line-height:1.1;font-variant-numeric:tabular-nums}
.big span{font-size:14px;font-weight:400;color:var(--muted)}
.bar{position:relative;height:8px;background:var(--remote);border-radius:4px;margin:10px 0 6px}
.bar i{display:block;height:100%;background:var(--office);border-radius:4px}
.bar b{position:absolute;top:-4px;bottom:-4px;width:2px;background:var(--target);border-radius:1px}
.res{font-size:13px;font-weight:600}
.res.met{color:var(--office)} .res.pending{color:var(--warn)} .res.short{color:var(--target)}
.cav{font-size:12px;color:var(--muted);margin-top:4px}
.st select{font:inherit;color:var(--ink);background:var(--card);border:1px solid var(--line);border-radius:6px;padding:2px 6px;margin-left:2px;cursor:pointer}
.st select:hover{border-color:var(--muted)}
.setup{margin:0 0 16px;padding:10px 14px;border-radius:8px;background:var(--leave);color:var(--leaveink);font-size:13px}
.holinfo{margin:8px 0 0;color:var(--muted);font-size:12px;line-height:1.5}
.cal{display:grid;grid-template-columns:repeat(7,1fr);gap:4px;margin-top:12px}
.cal .h{font-size:11px;color:var(--muted);text-align:center;padding-bottom:2px}
.d{aspect-ratio:1/1;border-radius:6px;display:flex;align-items:center;justify-content:center;font-size:12px;font-variant-numeric:tabular-nums;cursor:default}
.d.office{background:var(--officebg);color:var(--office);font-weight:600}
.d.offsite{background:var(--offsitebg);color:var(--offsite);font-weight:600}
.split{font-size:12px;color:var(--offsite);margin-top:2px}
.d.remote{background:var(--remote);color:var(--muted)}
.d.holiday{background:var(--hol);color:var(--holink)}
.d.leave{background:var(--leave);color:var(--leaveink)}
.d.weekend{color:var(--muted);opacity:.45}
.d.weekend.wo{opacity:1;color:var(--office)}
.d.future{border:1px dashed var(--line);color:var(--muted)}
.d.today{border:2px solid var(--ink)}
footer{margin-top:24px;color:var(--muted);font-size:12px}
.disc{margin:12px 0 0;padding:10px 12px;border:1px solid var(--line);border-radius:8px;background:var(--card);color:var(--muted);font-size:12px;line-height:1.5}
.disc strong{color:var(--ink);font-weight:600}
.disc b{display:inline-block;margin-right:8px;padding:1px 7px;border-radius:4px;background:var(--leave);color:var(--leaveink);font-size:10px;font-weight:700;letter-spacing:.05em;text-transform:uppercase;vertical-align:1px}
.pick{padding-bottom:110px}
.pick .cal{user-select:none;-webkit-user-select:none}
.pick .d[data-date]{cursor:pointer}
.pick .d[data-date]:hover{box-shadow:inset 0 0 0 2px var(--muted)}
.pick .d.sel,.pick .d.sel:hover{box-shadow:inset 0 0 0 3px var(--sel)}
#act{position:fixed;left:16px;right:16px;bottom:20px;margin:0 auto;width:fit-content;display:flex;flex-direction:column;gap:8px;max-width:calc(100vw - 32px);padding:10px 12px;background:var(--card);border:1px solid var(--line);border-radius:12px;box-shadow:0 10px 30px rgba(0,0,0,.18)}
#act[hidden]{display:none}
#act .row{display:flex;flex-wrap:wrap;align-items:center;gap:8px}
#act .row[hidden]{display:none}
#pick:not([hidden])~#save{border-top:1px solid var(--line);padding-top:8px}
#act button[aria-pressed="true"]{border-color:var(--sel);box-shadow:0 0 0 1px var(--sel)}
#save .hint{color:var(--muted);font-size:12px;margin-right:auto}
#act button.pri{background:var(--sel);border-color:var(--sel);color:#fff;font-weight:600;padding:6px 16px}
#act button:disabled{opacity:.6;cursor:default}
.pick .d.pend{outline:2px dashed var(--sel);outline-offset:-2px}
#act b{font-weight:600;margin-right:4px}
#act button{font:inherit;font-size:13px;padding:6px 11px;border-radius:8px;border:1px solid var(--line);background:var(--bg);color:var(--ink);cursor:pointer}
#act button:hover{border-color:var(--muted)}
#act button.lv{background:var(--leave);color:var(--leaveink)}
#act button.hd{background:var(--hol);color:var(--holink)}
#act button.of{background:var(--officebg);color:var(--office)}
#act button.os{background:var(--offsitebg);color:var(--offsite)}
#act .lab{color:var(--muted);font-size:12px;margin-right:2px}
#act button.ty{font-size:12px;padding:3px 10px;border-radius:999px}
#act button.ty[aria-pressed="true"]{background:var(--offsitebg);color:var(--offsite);border-color:var(--offsite);box-shadow:none;font-weight:600}
#act button.x{border:none;background:none;color:var(--muted);font-size:18px;line-height:1;padding:2px 6px}
#act input{font:inherit;font-size:13px;padding:6px 9px;border-radius:8px;border:1px solid var(--line);background:var(--bg);color:var(--ink);width:320px;max-width:calc(100vw - 140px)}
#act input:focus{outline:none;border-color:var(--sel)}
#msg{position:fixed;top:16px;left:16px;right:16px;margin:0 auto;width:fit-content;padding:8px 14px;border-radius:8px;background:var(--ink);color:var(--bg);font-size:13px;opacity:0;transition:opacity .2s;pointer-events:none}
#msg.on{opacity:1}
.olk{display:flex;flex-wrap:wrap;align-items:center;gap:6px 10px;margin:0 0 16px;padding:8px 12px;border:1px solid var(--line);border-radius:8px;background:var(--card);font-size:13px}
.olk[hidden]{display:none}
.olk.found{background:var(--leave);color:var(--leaveink);border-color:transparent}
.olk #olkmsg{font-weight:600}
.olk .rule{color:var(--muted);font-size:12px;margin-left:auto}
.olk.found .rule{color:inherit;opacity:.85}
.olk button{font:inherit;font-size:12px;padding:3px 10px;border-radius:6px;border:1px solid var(--line);background:var(--bg);color:var(--ink);cursor:pointer}
.olk button:hover{border-color:var(--muted)}
.olk button.lnk{border:none;background:none;color:inherit;padding:3px 2px;text-decoration:underline;opacity:.8}
.olk [hidden]{display:none}
.legend .tool{margin-left:auto;font:inherit;font-size:12px;padding:3px 10px;border-radius:6px;border:1px solid var(--line);background:var(--card);color:var(--ink);cursor:pointer}
.legend .tool:hover{border-color:var(--muted)}
#paste{position:fixed;inset:0;z-index:6;display:flex;align-items:flex-start;justify-content:center;padding:8vh 16px;background:rgba(0,0,0,.35)}
#paste[hidden]{display:none}
#paste .box{width:560px;max-width:100%;background:var(--card);border:1px solid var(--line);border-radius:12px;padding:16px 18px;box-shadow:0 10px 30px rgba(0,0,0,.25)}
#paste h3{margin:0 0 6px;font-size:15px}
#paste p{margin:0 0 10px;color:var(--muted);font-size:12px;line-height:1.5}
#paste textarea{width:100%;height:150px;font:12px/1.4 Consolas,monospace;padding:8px;border-radius:8px;border:1px solid var(--line);background:var(--bg);color:var(--ink);resize:vertical}
#paste textarea:focus{outline:none;border-color:var(--sel)}
#paste .row{display:flex;flex-wrap:wrap;align-items:center;gap:8px;margin-top:10px}
#paste select,#paste button{font:inherit;font-size:13px;padding:5px 10px;border-radius:8px;border:1px solid var(--line);background:var(--bg);color:var(--ink);cursor:pointer}
#paste button.pri{background:var(--sel);border-color:var(--sel);color:#fff;font-weight:600}
#paste label#pastetyl[hidden]{display:none}
#paste .row.end{justify-content:flex-end}
#paste #pastemsg{color:var(--target);font-size:12px;margin-top:8px}
#paste #pastemsg:empty{display:none}
#closed{position:fixed;top:0;left:0;right:0;z-index:5;padding:10px 16px;background:#b42318;color:#fff;font-size:13px;text-align:center}
#closed[hidden]{display:none}
'@
    # Tab icon: a green calendar with a white tick (an SVG built into the page, so no extra file).
    $icon = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32">' +
        '<rect x="2" y="5" width="28" height="25" rx="6" fill="#13804a"/>' +
        '<rect x="8.5" y="1.5" width="4" height="8" rx="2" fill="#13804a" stroke="#fff" stroke-width="1.5"/>' +
        '<rect x="19.5" y="1.5" width="4" height="8" rx="2" fill="#13804a" stroke="#fff" stroke-width="1.5"/>' +
        '<path d="M9.5 18.5l4.5 4.5 8.5-9" fill="none" stroke="#fff" stroke-width="3.4" stroke-linecap="round" stroke-linejoin="round"/></svg>'
    $iconLink = '<link rel="icon" type="image/svg+xml" href="data:image/svg+xml,' + [uri]::EscapeDataString($icon) + '">'
    [void]$sb.Append('<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Work from office tracker</title>' + $iconLink + '<style>')
    [void]$sb.Append($css)
    [void]$sb.Append('</style></head><body' + $(if ($interactive) { ' class="pick"' } else { '' }) + '>')
    $tail = $(if ($interactive) { ' &middot; click a day to change it' } else { ' &middot; generated ' + (Get-Date).ToString('d MMM yyyy HH:mm', $Inv) })
    if ($interactive) {
        $opts = $(if (-not $cfg.State) { '<option value="" selected disabled>Choose your state</option>' } else { '' })
        foreach ($k in $cfg.StateNames.Keys) { $opts += '<option value="' + $k + '"' + $(if ($k -eq $cfg.State) { ' selected' } else { '' }) + '>' + (HtmlEnc $cfg.StateNames[$k]) + '</option>' }
        $stateHtml = '<label class="st">Public holidays: <select id="state" title="The state or territory you work in">' + $opts + '</select></label>'
    } else {
        $stateHtml = $(if ($cfg.State) { (HtmlEnc $cfg.StateName) + ' public holidays' } else { 'no state chosen, so public holidays are not counted' })
    }
    [void]$sb.Append('<header><h1>Work from office</h1><span class="sub">Target ' + $cfg.TargetPercent + '% of working days each month &middot; ' + $stateHtml + $tail + '</span></header>')
    if (-not $cfg.State) {
        $how = $(if ($interactive) { 'Choose the state or territory you work in at the top of the page' } else { 'Choose the state or territory you work in: <code>wfo.cmd state NSW</code> (or ACT, NT, QLD, SA, TAS, VIC, WA)' })
        [void]$sb.Append('<div class="setup">' + $how + ', so its public holidays are left out of the count.</div>')
    }
    [void]$sb.Append('<div class="legend"><span><i style="background:var(--officebg);border:1px solid var(--office)"></i>Office</span><span title="Travel, customer sites, suppliers: counted like a day in the office"><i style="background:var(--offsitebg);border:1px solid var(--offsite)"></i>Off-site work</span><span><i style="background:var(--remote)"></i>Not in office</span><span><i style="background:var(--hol)"></i>Public holiday</span><span><i style="background:var(--leave)"></i>Leave</span><span><i style="border:1px dashed var(--muted)"></i>Upcoming</span><span><i style="border:2px solid var(--ink)"></i>Today</span><span><i style="background:var(--target);width:3px"></i>Target</span>' + $(if ($interactive) { '<button id="pastebtn" class="tool" title="Mark many days at once from dates copied out of Excel">Paste from spreadsheet</button>' } else { '' }) + '</div>')
    if ($interactive) {
        # Leave from Outlook: what was found, and what is read. Filled in by the page's script.
        [void]$sb.Append('<div id="olk" class="olk" hidden><span id="olkmsg"></span><button id="olkign" hidden title="Leave these days as they are; Outlook won&#39;t suggest them again">Ignore these</button><button id="olkre" hidden>Check again</button><span id="olkrule" class="rule" title="Working elsewhere events, and Out of office events about travel, customers or suppliers, of half a day or more, are offered as off-site work instead">Reads <b>classic Outlook</b> only. Leave: <b>full-day</b> events shown as <b>Out of office</b>. Off-site work: <b>Working elsewhere</b>, or travel and customer events, half a day or more.</span><button id="olktog" class="lnk"></button></div>')
    }
    [void]$sb.Append('<div class="grid">')
    $first = $true
    foreach ($s in $allStats) {
        $isCur = ($s.MonthStart -eq $curMonth)
        $cls = 'card'; if ($isCur) { $cls += ' current' }
        [void]$sb.Append('<section class="' + $cls + '"' + $(if ($isCur) { ' id="cur"' } else { '' }) + '>')
        [void]$sb.Append('<h2>' + $s.MonthStart.ToString('MMMM yyyy', $Inv) + '<small>' + $s.Working + ' working days</small></h2>')
        [void]$sb.Append('<div class="big">' + $s.Office + ' <span>of ' + $s.Required + ' office days needed &middot; ' + ('{0:0}' -f ($s.Pct * 100)) + '%</span></div>')
        if ($s.Offsite) { [void]$sb.Append('<div class="split">' + (HtmlEnc $s.SplitText) + '</div>') }
        $fillPct = [math]::Min(100.0, [double]$s.Pct * 100)
        [void]$sb.Append('<div class="bar"><i style="width:' + ('{0:0.#}' -f $fillPct).Replace(',', '.') + '%"></i><b style="left:' + $cfg.TargetPercent + '%"></b></div>')
        [void]$sb.Append('<div class="res ' + $s.Result + '">' + (HtmlEnc $s.ResultText) + '</div>')
        if ($s.Caveat) { [void]$sb.Append('<div class="cav">' + (HtmlEnc $s.Caveat) + '</div>') }
        if ($s.HolidayNote) { [void]$sb.Append('<div class="cav">' + (HtmlEnc $s.HolidayNote) + '</div>') }
        [void]$sb.Append('<div class="cal">')
        foreach ($h in 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun') { [void]$sb.Append('<div class="h">' + $h + '</div>') }
        $lead = ([int]$s.Cells[0].Date.DayOfWeek + 6) % 7
        for ($i = 0; $i -lt $lead; $i++) { [void]$sb.Append('<div></div>') }
        foreach ($c in $s.Cells) {
            $k = $c.Kind
            $classes = 'd ' + $(if ($k -eq 'today') { 'future today' } else { $k })
            if ($c.IsToday -and $k -ne 'today') { $classes += ' today' }
            if ($c.WeekendOffice) { $classes += ' wo' }
            $kindText = switch ($k) { 'office' { 'Office' } 'offsite' { 'Off-site work - counted like office' } 'remote' { 'Not in office' } 'holiday' { 'Not counted' } 'leave' { 'Leave - not counted' } 'weekend' { 'Weekend' } 'future' { 'Upcoming' } 'today' { 'Today - not detected in office yet' } }
            if ($k -eq 'weekend' -and $c.WeekendOffice) { $kindText = 'Weekend - in office, not counted' }
            $tip = $c.Date.ToString('ddd d MMM', $Inv) + ' - ' + $kindText
            if ($c.Label) { $tip += ' - ' + $c.Label }
            # Clickable days: weekdays that are not public holidays (the only days that change the count).
            $attr = ''
            if ($interactive -and -not $c.IsWeekend -and -not $c.IsPublicHoliday) {
                $autoCls = $(if ($c.AutoKind -eq 'today') { 'future' } else { $c.AutoKind })
                $attr = ' data-date="' + (ConvertTo-Key $c.Date) + '" data-auto="' + $autoCls + '" data-ov="' + $c.OvStatus + '" data-note="' + (HtmlEnc $c.OvNote) + '"'
                if ($c.IsToday) { $attr += ' data-today="1"' }
            }
            [void]$sb.Append('<div class="' + $classes + '"' + $attr + ' title="' + (HtmlEnc $tip) + '">' + $c.Day + '</div>')
        }
        [void]$sb.Append('</div></section>')
    }
    [void]$sb.Append('</div>')
    # Where the public holidays come from, and what isn't included for this state.
    $holInfo = ''
    if ($cfg.State) {
        $years = ''
        if ($cfg.ListedYears.Count) {
            $y1 = $cfg.ListedYears[0]; $y2 = $cfg.ListedYears[-1]
            $years = ' (' + $(if ($y1 -eq $y2) { "$y1" } else { "$y1&ndash;$y2" }) + ')'
        }
        $holInfo = '<p class="holinfo">Public holidays for ' + (HtmlEnc $cfg.StateName) + ': statewide and capital-city days from the official list' + $years + '; other years are worked out from the state&#39;s rules. ' + (HtmlEnc $cfg.StateNote) + ' If a local holiday applies to you, mark it as Office closed.</p>'
    }
    $disclaimer = $holInfo + '<p class="disc"><b>Beta</b>For personal use only. This is a self-use beta that estimates office days from this laptop&#39;s network connections. It is <strong>not an official count</strong> of attendance, and your company&#39;s own records always take precedence.</p>'
    if (-not $interactive) {
        [void]$sb.Append('<footer>Detected from this laptop&#39;s network connections. Hover a day for details. Double-click <code>wfo.cmd</code> to open the clickable version and mark leave.</footer>')
        [void]$sb.Append($disclaimer)
    } else {
        [void]$sb.Append('<footer>Click a day to select it, Shift+click another day to select the weekdays in between, then choose what it was and, if you like, add a note. Your changes show with a dashed outline until you press Save. Office days are detected from this laptop&#39;s network connections; hover a day for details.</footer>')
        [void]$sb.Append('<p class="holinfo">Off-site work (travel, customer sites, suppliers) counts exactly like a day in the office. Pick a type for it if you like (' + (HtmlEnc (($cfg.OffsiteTypes | ForEach-Object { $_.Name }) -join ', ')) + '): each month then shows how many days of each type. Outlook: each time this page opens, it reads your calendar in classic Outlook while Outlook is open (read-only; the new Outlook can&#39;t be read). <b>Leave</b> is an event shown as Out of office that lasts the whole day, such as an all-day &quot;Annual leave&quot;. <b>Off-site work</b> is an event shown as Working elsewhere, or an Out of office event whose subject mentions ' + (HtmlEnc (($cfg.OffsiteKeywords | Select-Object -First 5) -join ', ')) + ' and similar, covering at least ' + $cfg.OffsiteMinHours + ' hours of the day. Events shown as Busy or Free, and invitations you declined, are skipped. What it finds shows as dashed days for you to check and save; click a day to change it instead. If an event is cancelled in Outlook, the day is offered back as Automatic. Keeping a spreadsheet? Use <b>Paste from spreadsheet</b> at the top.</p>')
        [void]$sb.Append($disclaimer)
        [void]$sb.Append('<div id="act" hidden>')
        [void]$sb.Append('<div id="pick" class="row" hidden><b id="cnt"></b><button data-s="Leave" class="lv">Leave</button><button data-s="Holiday" class="hd" title="Shutdown, local public holiday or another day the whole office has off">Office closed</button><button data-s="Office" class="of">In office</button><button data-s="Offsite" class="os" title="Travel, customer site, supplier: counted like a day in the office">Off-site work</button><button data-s="Remote">Not in office</button><button data-s="Clear" title="Remove your change and go back to what the laptop detected">Automatic</button><button id="x" class="x" title="Close (Esc)">&times;</button></div>')
        # Off-site work types: one click puts the type at the start of the note, for the month's breakdown.
        $typeBtns = ($cfg.OffsiteTypes | ForEach-Object { '<button class="ty" data-t="' + (HtmlEnc $_.Name) + '">' + (HtmlEnc $_.Name) + '</button>' }) -join ''
        [void]$sb.Append('<div id="typerow" class="row" hidden title="Optional. The type goes at the start of the note and is counted in each month&#39;s breakdown."><span class="lab">Type</span>' + $typeBtns + '</div>')
        [void]$sb.Append('<div id="noterow" class="row" hidden><input id="note" maxlength="80" autocomplete="off"><button id="done" title="Close this picker (Enter). Your change stays dashed until you press Save.">Done</button></div>')
        [void]$sb.Append('<div id="save" class="row" hidden><b id="pcnt"></b><span class="hint" id="hint">Dashed days are not saved yet</span><button id="discard">Discard</button><button id="saveb" class="pri" title="Save (Ctrl+S)">Save</button></div>')
        [void]$sb.Append('</div><div id="paste" hidden><div class="box" role="dialog" aria-labelledby="pasteh"><h3 id="pasteh">Paste days from a spreadsheet</h3>')
        [void]$sb.Append('<p>Copy the rows from Excel and paste them below, one day or trip per row. The first column is the date, for example 15/12/2026. If the second column is also a date, the row is a trip and every weekday up to that date is included. Any other columns become the note. For off-site work, choose a Type to put on every row, or leave it to the note: one that mentions travel, a customer, a conference and so on is sorted by itself. Rows without a date, such as headings, are skipped. The days show dashed on the calendar until you press Save.</p>')
        [void]$sb.Append('<textarea id="pastetxt" spellcheck="false" placeholder="15/12/2026&#9;Customer site - Telstra&#10;17/12/2026&#9;19/12/2026&#9;Travel - Perth"></textarea>')
        [void]$sb.Append('<div id="pastemsg"></div><div class="row"><label>Mark them as <select id="pastest"><option value="Offsite">Off-site work</option><option value="Office">In office</option><option value="Leave">Leave</option><option value="Holiday">Office closed</option></select></label>' + '<label id="pastetyl">Type <select id="pastety"><option value="">From the note</option>' + (($cfg.OffsiteTypes | ForEach-Object { '<option value="' + (HtmlEnc $_.Name) + '">' + (HtmlEnc $_.Name) + '</option>' }) -join '') + '</select></label></div><div class="row end">' + '<button id="pastecancel">Cancel</button><button id="pastego" class="pri">Show on calendar</button></div></div></div>')
        [void]$sb.Append('<div id="msg"></div><div id="closed" hidden>The calendar helper has closed, so changes can&#39;t be saved. Open <b>WFO Calendar</b> from the Start menu again.</div>')
        $js = @'
(function(){
var K='__TOKEN__';
// This page's own id, so the helper can tell this page apart from one being reloaded or closed.
var P=Math.random().toString(36).slice(2,10)+Date.now().toString(36);
function api(path){return path+'?k='+K+'&p='+P;}
var closedBar=document.getElementById('closed');
function setClosed(c){closedBar.hidden=!c;}
var KINDS=['office','offsite','remote','holiday','leave','weekend','future','today'];
var KIND_OF={Leave:'leave',Holiday:'holiday',Office:'office',Offsite:'offsite',Remote:'remote'};
var EXAMPLE={Leave:'Annual leave',Holiday:'Christmas shutdown',Office:'Came in for a workshop',Offsite:'Customer site - Telstra',Remote:'Only popped in briefly'};
var LABEL={Leave:'Leave',Holiday:'Office closed',Office:'In office',Offsite:'Off-site work',Remote:'Not in office',Clear:'Automatic'};
// Off-site work types (config.json offsiteTypes). A note's type is the type it starts with
// ("Customer site - Telstra"), else the first type whose words are in it, as the helper counts it.
var TYPES=__TYPES__;
function reEsc(s){return s.replace(/[.*+?^${}()|[\]\\]/g,'\\$&');}
TYPES.forEach(function(t){
  t.pre=new RegExp('^'+reEsc(t.n)+'\\s*($|[-:,(\\u2013])','i');
  t.re=t.w.length?new RegExp('\\b('+t.w.map(function(x){return reEsc(x).replace(/ /g,'\\s+');}).join('|')+')','i'):null;
});
function splitType(note){
  var s=String(note||'').trim();
  for(var i=0;i<TYPES.length;i++){
    var m=TYPES[i].pre.exec(s);
    if(m){var rest=s.slice(m[0].length).replace(/^[\s\-:,\u2013]+/,''); return {t:TYPES[i].n,x:(m[1]==='('?'(':'')+rest};}
  }
  return {t:'',x:s};
}
function typeOf(note){
  var sp=splitType(note); if(sp.t){return sp.t;}
  for(var i=0;i<TYPES.length;i++){if(TYPES[i].re&&TYPES[i].re.test(note||'')){return TYPES[i].n;}}
  return '';
}
function joinType(t,x){return (t?(x?t+' - '+x:t):x).slice(0,80);}
var sel=new Set(), last=null, pend=new Map(), saving=false;
// The status picked for the selected days, each day's starting note, whether those differ, and whether the note was typed in.
var chosen=null, base={}, mixed=false, noteDirty=false;
// For Off-site work the note box holds the details; each day's type is kept apart (baseT) until a
// type button sets one for all the selected days (ptype: undefined = keep each day's own, '' = none).
var baseT={}, ptype;
var cells=[].slice.call(document.querySelectorAll('.d[data-date]'));
var byDate={};
cells.forEach(function(c){byDate[c.dataset.date]=c; c.dataset.orig=c.className; c.dataset.tip=c.title;});
var act=document.getElementById('act'), pick=document.getElementById('pick'), save=document.getElementById('save');
var cnt=document.getElementById('cnt'), pcnt=document.getElementById('pcnt'), note=document.getElementById('note');
var saveb=document.getElementById('saveb'), msg=document.getElementById('msg'), hint=document.getElementById('hint');
// Leave from classic Outlook. Its suggestions are staged like your own changes (src add/remove)
// and saved only with Save. olSug: the days Outlook made a suggestion for.
var OLK=__OLK__, olSug=new Map(), olkState='', olkText='', olkInit=0;
var olk=document.getElementById('olk'), olkMsg=document.getElementById('olkmsg'), olkIgn=document.getElementById('olkign');
var olkRe=document.getElementById('olkre'), olkRule=document.getElementById('olkrule'), olkTog=document.getElementById('olktog');
// Staged Outlook suggestions nobody has touched yet, and staged changes of your own.
function olPend(){var a=[]; pend.forEach(function(v,d){if(v.src){a.push({date:d,note:v.src==='add'?v.note:''});}}); return a;}
function userPend(){var n=0; pend.forEach(function(v){if(!v.src){n++;}}); return n;}
function olkRender(){
  olk.hidden=false;
  // Untouched suggestions: leave days and off-site days to add, and days no longer in Outlook.
  var lv=0, os=0, gone=0;
  pend.forEach(function(v){ if(v.src==='add'){ if(v.s==='Offsite'){os++;} else {lv++;} } else if(v.src==='remove'){gone++;} });
  var any=lv+os+gone>0;
  olk.classList.toggle('found',OLK&&olkState==='ok'&&any);
  olkIgn.hidden=!(OLK&&any);
  olkRe.hidden=!(OLK&&(olkState==='not-running'||olkState==='new-outlook'||olkState==='error'));
  olkRule.hidden=!OLK;
  olkTog.textContent=OLK?'Turn off':'Turn on';
  if(!OLK){olkMsg.textContent='Reading Outlook is off.'; return;}
  if(olkState==='checking'){olkMsg.textContent='Checking Outlook...';}
  else if(olkState==='ok'){
    if(any){
      var parts=[];
      if(lv){parts.push(plural(lv,'leave day'));}
      if(os){parts.push(plural(os,'off-site work day'));}
      var txt='Outlook: '+parts.join(' and ')+(parts.length?' to add':'');
      if(gone){txt+=(parts.length?', ':'')+plural(gone,'day')+' no longer there';}
      olkMsg.textContent=txt+'. They are dashed: press Save to accept, or click a day to change it.';
    } else {olkMsg.textContent=olkInit?'Outlook: nothing left to review.':'Outlook: nothing new.';}
  }
  else {olkMsg.textContent=olkText;}
}
function checkOutlook(){
  olkState='checking'; olkRender();
  fetch(api('/api/outlook')).then(function(r){if(!r.ok){return r.text().then(function(t){throw new Error(t||('HTTP '+r.status));});} return r.json();})
  .then(function(j){
    olkState=j.status; olkText=j.message||'';
    var n=0;
    (j.add||[]).forEach(function(x){if(byDate[x.date]&&!pend.has(x.date)){pend.set(x.date,{s:x.status==='Offsite'?'Offsite':'Leave',note:x.note,src:'add'}); olSug.set(x.date,x.note); n++;}});
    (j.remove||[]).forEach(function(x){if(byDate[x.date]&&!pend.has(x.date)){pend.set(x.date,{s:'Clear',note:'',src:'remove'}); olSug.set(x.date,''); n++;}});
    olkInit+=n;
    paint();
    if(n){toast('Outlook: '+plural(n,'day')+' to review (dashed)');}
  })
  .catch(function(err){
    olkState='error';
    olkText=(err&&err.message&&err.message.indexOf('fetch')<0&&err.message!=='Forbidden')?'Could not check Outlook: '+err.message:'Could not check Outlook: the calendar helper has closed.';
    olkRender();
  });
}
olkRe.onclick=checkOutlook;
// Leave the suggested days as they are; Outlook won't suggest them again.
olkIgn.onclick=function(){
  var items=olPend(); if(!items.length){return;}
  fetch(api('/api/outlook/ignore'),{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({items:items})})
  .then(function(r){
    if(!r.ok){throw new Error('HTTP '+r.status);}
    items.forEach(function(x){pend.delete(x.date); olSug.delete(x.date);});
    paint(); toast("Ignored. Outlook won't suggest "+(items.length===1?'that day':'those days')+' again.');
  })
  .catch(function(){setClosed(true);});
};
olkTog.onclick=function(){
  if(userPend()){toast('Save or discard your changes first.'); return;}
  fetch(api('/api/outlook/setting'),{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({on:!OLK})})
  .then(function(r){
    if(!r.ok){throw new Error('HTTP '+r.status);}
    saving=true; sessionStorage.setItem('wfoScroll',String(window.scrollY));
    sessionStorage.setItem('wfoToast',OLK?'Reading Outlook is off':'Reading Outlook is on'); location.reload();
  })
  .catch(function(){setClosed(true);});
};
var noterow=document.getElementById('noterow'), statusBtns=[].slice.call(pick.querySelectorAll('button[data-s]'));
var typerow=document.getElementById('typerow'), typeBtns=[].slice.call(typerow.querySelectorAll('button[data-t]'));
// The note a selected day will have once saved.
function effNote(d){var p=pend.get(d); return p?(p.note||''):(byDate[d].dataset.note||'');}
function fmt(d){return new Date(d+'T00:00:00').toLocaleDateString('en-AU',{weekday:'short',day:'numeric',month:'short'});}
function plural(n,w){return n+' '+w+(n===1?'':'s');}
function toast(t,ms){msg.textContent=t;msg.classList.add('on');clearTimeout(toast.h);toast.h=setTimeout(function(){msg.classList.remove('on');},ms||3000);}
// Show a day as saved, or as its unsaved preview (dashed).
function show(c){
  var p=pend.get(c.dataset.date);
  c.className=c.dataset.orig; c.title=c.dataset.tip;
  if(p){
    KINDS.forEach(function(k){c.classList.remove(k);});
    c.classList.add(p.s==='Clear'?c.dataset.auto:KIND_OF[p.s]);
    if(c.dataset.today){c.classList.add('today');}
    c.classList.add('pend');
    var why=p.src==='add'?(p.s==='Offsite'?'off-site work in Outlook, ':'leave in Outlook, '):p.src==='remove'?'no longer in Outlook, ':'';
    c.title=fmt(c.dataset.date)+' - '+why+'not saved yet: '+LABEL[p.s]+(p.note?' - '+p.note:'')+(p.reject?" (Outlook won't suggest this day again)":'');
  }
  if(sel.has(c.dataset.date)){c.classList.add('sel');}
}
function paint(){
  cells.forEach(show);
  var a=Array.from(sel).sort();
  pick.hidden=a.length===0;
  if(a.length===1){cnt.textContent=fmt(a[0]);}
  else if(a.length>1){cnt.textContent=a.length+' days, '+fmt(a[0])+' '+String.fromCharCode(8211)+' '+fmt(a[a.length-1]);}
  statusBtns.forEach(function(b){b.setAttribute('aria-pressed',String(!pick.hidden&&b.dataset.s===chosen));});
  // The note box appears once a status is picked (Automatic has nothing to note).
  noterow.hidden=pick.hidden||!chosen||chosen==='Clear';
  typerow.hidden=noterow.hidden||chosen!=='Offsite';
  if(!noterow.hidden){
    if(chosen==='Offsite'){note.placeholder=mixed?'These days have different details - type to replace them':'Details (optional), e.g. Telstra, Docklands';}
    else {note.placeholder=mixed?'These days have different notes - type to replace them':'Add a note for '+LABEL[chosen]+' (optional), e.g. '+EXAMPLE[chosen];}
  }
  if(!typerow.hidden){
    // A type is lit when every selected day has it.
    var ts=Array.from(sel).map(function(d){return typeOf(effNote(d));});
    typeBtns.forEach(function(b){b.setAttribute('aria-pressed',String(ts.every(function(t){return t===b.dataset.t;})));});
  }
  save.hidden=pend.size===0;
  pcnt.textContent=plural(pend.size,'unsaved change');
  var o=olPend().length;
  hint.textContent='Dashed days are not saved yet'+(o?' ('+o+' from Outlook)':'');
  act.hidden=pick.hidden&&save.hidden;
  olkRender();
}
cells.forEach(function(c){c.addEventListener('click',function(e){
  var d=c.dataset.date;
  // After a status was picked, the next click starts a new selection; the last change stays staged.
  if(chosen){sel.clear(); resetPick();}
  if(e.shiftKey&&last){
    var lo=last<d?last:d, hi=last<d?d:last;
    cells.forEach(function(x){var v=x.dataset.date; if(v>=lo&&v<=hi){sel.add(v);}});
  } else if(sel.has(d)){sel.delete(d);} else {sel.add(d);}
  last=d; paint();
});});
// The note a day has now for status s: its unsaved one, else its saved one when the status is the same.
function curNote(d,s){var p=pend.get(d), c=byDate[d]; if(p&&p.s===s){return p.note;} return c.dataset.ov===s?(c.dataset.note||''):'';}
// Stage the picked status and the note for every selected day. Save writes everything at once.
function apply(){
  var n=note.value.trim();
  Array.from(sel).forEach(function(d){
    // Keeping a day as it is, where Outlook suggested a change, is saved too, so Outlook stops suggesting it.
    var c=byDate[d], old=c.dataset.note||'', ol=olSug.has(d);
    if(chosen==='Clear'){ if(c.dataset.ov){pend.set(d,{s:'Clear',note:''});} else if(ol){pend.set(d,{s:'Clear',note:'',reject:1});} else {pend.delete(d);} return; }
    // A blank box over days with different notes keeps each day's own note.
    var nn=(n===''&&mixed)?base[d]:n;
    if(chosen==='Offsite'){nn=joinType(ptype===undefined?(baseT[d]||''):ptype,nn);}
    if(c.dataset.ov===chosen&&nn===old){ if(ol){pend.set(d,{s:chosen,note:nn,reject:1});} else {pend.delete(d);} }
    else {pend.set(d,{s:chosen,note:nn});}
  });
}
function choose(s){
  var y=window.scrollY;
  if(!noteDirty){
    var ds=Array.from(sel); base={}; baseT={};
    ds.forEach(function(d){
      var n0=curNote(d,s);
      if(s==='Offsite'){var sp=splitType(n0); baseT[d]=sp.t; base[d]=sp.x;} else {base[d]=n0;}
    });
    mixed=ds.some(function(d){return base[d]!==base[ds[0]];});
    note.value=mixed?'':base[ds[0]];
  }
  chosen=s; apply();
  if(s==='Clear'){closePick();} else {paint(); note.focus({preventScroll:true});}
  window.scrollTo(0,y);
}
statusBtns.forEach(function(b){b.onclick=function(){choose(b.dataset.s);};});
// A type button sets that type for every selected day; clicking the lit one again takes it off.
typeBtns.forEach(function(b){b.onclick=function(){
  var t=b.dataset.t, ds=Array.from(sel);
  var on=ds.every(function(d){return splitType(effNote(d)).t===t;});
  ptype=on?'':t;
  var y=window.scrollY; apply(); paint(); note.focus({preventScroll:true}); window.scrollTo(0,y);
};});
// Typing a note updates the staged change straight away.
note.addEventListener('input',function(){if(chosen&&chosen!=='Clear'){noteDirty=true; apply(); paint();}});
note.addEventListener('keydown',function(e){if(e.key==='Enter'){e.preventDefault(); closePick();}});
// Buttons in the bar don't take focus, so hiding the bar can't make the page jump.
[].forEach.call(act.querySelectorAll('button'),function(b){b.addEventListener('mousedown',function(e){e.preventDefault();});});
function resetPick(){chosen=null; base={}; baseT={}; ptype=undefined; mixed=false; noteDirty=false; note.value='';}
function closePick(){var y=window.scrollY; sel.clear(); last=null; resetPick(); note.blur(); paint(); window.scrollTo(0,y);}
document.getElementById('x').onclick=closePick;
document.getElementById('done').onclick=closePick;
document.getElementById('discard').onclick=function(){pend.clear();olSug.clear();closePick();toast('Changes discarded');};
function doSave(){
  if(!pend.size){return;}
  // A turned-down suggestion is saved with the Outlook subject, so you can tell later what it was.
  var changes=[]; pend.forEach(function(v,d){changes.push({date:d,status:v.s,note:(v.reject&&v.s==='Clear')?(olSug.get(d)||''):v.note,outlook:v.reject?'reject':''});});
  saveb.disabled=true;
  fetch(api('/api/save'),{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({changes:changes})})
  .then(function(r){if(!r.ok){return r.text().then(function(t){throw new Error(t||('HTTP '+r.status));});} return r.json();})
  .then(function(j){
    var t='Saved '+plural(j.changed,'change');
    if(j.skipped){t+=' ('+plural(j.skipped,'public holiday')+' left as is)';}
    saving=true;
    sessionStorage.setItem('wfoScroll',String(window.scrollY));
    sessionStorage.setItem('wfoToast',t);
    location.reload();
  })
  .catch(function(err){
    saveb.disabled=false;
    if(err&&err.message&&err.message.indexOf('fetch')<0&&err.message!=='Forbidden'){toast('Could not save: '+err.message);}
    else {setClosed(true); toast('Not saved - the calendar helper has closed.');}
  });
}
saveb.onclick=doSave;
// Picking a state saves it straight away and redraws the page with that state's public holidays.
var stateSel=document.getElementById('state'); stateSel.dataset.cur=stateSel.value;
stateSel.addEventListener('change',function(){
  var prev=stateSel.dataset.cur;
  if(userPend()){stateSel.value=prev; toast('Save or discard your changes first, then change the state.'); return;}
  fetch(api('/api/state'),{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({state:stateSel.value})})
  .then(function(r){if(!r.ok){return r.text().then(function(t){throw new Error(t||('HTTP '+r.status));});} return r.json();})
  .then(function(j){saving=true; sessionStorage.setItem('wfoScroll',String(window.scrollY)); sessionStorage.setItem('wfoToast','Public holidays are now for '+j.name); location.reload();})
  .catch(function(err){
    stateSel.value=prev;
    if(err&&err.message&&err.message.indexOf('fetch')<0&&err.message!=='Forbidden'){toast('Could not change the state: '+err.message);} else {setClosed(true);}
  });
});
// Paste from a spreadsheet: dates copied out of Excel become staged changes, saved with Save.
var pasteBox=document.getElementById('paste'), pasteTxt=document.getElementById('pastetxt');
var pasteSt=document.getElementById('pastest'), pasteMsg=document.getElementById('pastemsg');
// The type choice is for off-site work only: it goes on rows whose note doesn't start with a type.
var pasteTy=document.getElementById('pastety'), pasteTyl=document.getElementById('pastetyl');
function pasteTypeShow(){pasteTyl.hidden=pasteSt.value!=='Offsite';}
pasteSt.addEventListener('change',pasteTypeShow); pasteTypeShow();
var shownMonths={}; cells.forEach(function(c){shownMonths[c.dataset.date.slice(0,7)]=1;});
var MON={jan:1,feb:2,mar:3,apr:4,may:5,jun:6,jul:7,aug:8,sep:9,oct:10,nov:11,dec:12};
function pad2(n){return (n<10?'0':'')+n;}
function mkDate(y,m,d){if(y<100){y+=2000;} var t=new Date(y,m-1,d); return (t.getFullYear()===y&&t.getMonth()===m-1&&t.getDate()===d)?t:null;}
function keyOf(t){return t.getFullYear()+'-'+pad2(t.getMonth()+1)+'-'+pad2(t.getDate());}
// Reads 15/12/2026, 15-12-26, 15.12.2026, 2026-12-15, 15 Dec 2026, Tue 15/12/2026, or an Excel date number (day first, as in Australia).
function parseDay(s){
  s=String(s||'').trim().replace(/^"|"$/g,'').replace(/^[A-Za-z]{3,9}\.?,?\s+(?=\d)/,'');
  var m;
  if((m=/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[\sT]|$)/.exec(s))){return mkDate(+m[1],+m[2],+m[3]);}
  if((m=/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4}|\d{2})(?:\s|$)/.exec(s))){return mkDate(+m[3],+m[2],+m[1]);}
  if((m=/^(\d{1,2})(?:st|nd|rd|th)?[\s\-]+([A-Za-z]{3,9})\.?[\s\-,]+(\d{4}|\d{2})(?:\s|$)/.exec(s))){var mo=MON[m[2].slice(0,3).toLowerCase()]; return mo?mkDate(+m[3],mo,+m[1]):null;}
  if((m=/^(\d{5})(?:\.\d+)?$/.exec(s))){var n=+m[1]; if(n>40000&&n<60000){var u=new Date(Date.UTC(1899,11,30)+n*86400000); return mkDate(u.getUTCFullYear(),u.getUTCMonth()+1,u.getUTCDate());}}
  return null;
}
// One day or trip per row: date, optional end date, then note columns. Weekdays within a year of today only.
function readPaste(text){
  var now=new Date(), lo=new Date(now.getFullYear()-1,now.getMonth(),now.getDate()), hi=new Date(now.getFullYear()+1,now.getMonth(),now.getDate());
  var r={days:{},rows:0,bad:0,far:0};
  text.split(/\r?\n/).forEach(function(line){
    if(!line.trim()){return;}
    var cols=line.indexOf('\t')>=0?line.split('\t'):line.split(/[,;]/);
    var a=parseDay(cols[0]); if(!a){r.bad++; return;}
    var b=cols.length>1?parseDay(cols[1]):null;
    if(b&&(b<a||(b-a)>62*86400000)){b=null;}
    var note=cols.slice(b?2:1).map(function(x){return x.trim().replace(/^"|"$/g,'');}).filter(function(x){return x;}).join(' - ').slice(0,80);
    r.rows++;
    for(var t=new Date(a.getTime()); t<=(b||a); t.setDate(t.getDate()+1)){
      var k=keyOf(t), wd=t.getDay();
      if(wd===0||wd===6){continue;}
      if(t<lo||t>hi){r.far++; continue;}
      if(shownMonths[k.slice(0,7)]&&!byDate[k]){continue;}   // a public holiday
      r.days[k]=note;
    }
  });
  return r;
}
function closePaste(){pasteBox.hidden=true;}
document.getElementById('pastebtn').onclick=function(){pasteMsg.textContent=''; pasteBox.hidden=false; pasteTxt.focus();};
document.getElementById('pastecancel').onclick=closePaste;
pasteBox.addEventListener('click',function(e){if(e.target===pasteBox){closePaste();}});
document.getElementById('pastego').onclick=function(){
  var s=pasteSt.value, r=readPaste(pasteTxt.value), keys=Object.keys(r.days).sort();
  if(!keys.length){
    pasteMsg.textContent=r.far?'Those dates are more than a year from today, so nothing was marked.':r.rows?'Those rows have no weekdays to mark (weekends and public holidays are skipped).':'No dates found. Paste rows that start with a date, e.g. 15/12/2026.';
    return;
  }
  var off=0, same=0, pt=(s==='Offsite')?pasteTy.value:'';
  keys.forEach(function(k){
    var c=byDate[k], note=r.days[k];
    if(c&&!note&&c.dataset.ov===s){note=c.dataset.note||'';}
    if(pt&&!splitType(note).t){note=joinType(pt,note);}
    if(c&&c.dataset.ov===s&&(c.dataset.note||'')===note){pend.delete(k); same++; return;}
    if(!c){off++;}
    pend.set(k,{s:s,note:note}); olSug.delete(k);
  });
  closePaste(); closePick();
  var t=plural(keys.length-same,'day')+' marked as '+LABEL[s]+' (dashed): check them, then press Save.';
  var extra=[];
  if(same){extra.push(same+' already were');}
  if(off){extra.push(off+' in months not on this page, saved too');}
  if(r.bad){extra.push(plural(r.bad,'row')+' without a date skipped');}
  if(r.far){extra.push(r.far+' more than a year away skipped');}
  if(extra.length){t+=' ('+extra.join('; ')+')';}
  toast(t,8000);
  var first=keys.filter(function(k){return byDate[k];})[0]; if(first){byDate[first].scrollIntoView({block:'center'});}
};
document.addEventListener('keydown',function(e){
  if(e.key==='Escape'){if(!pasteBox.hidden){closePaste();} else {closePick();}}
  if((e.ctrlKey||e.metaKey)&&(e.key==='s'||e.key==='S')){e.preventDefault();doSave();}
});
// Untouched Outlook suggestions don't count here: they are offered again next time.
window.addEventListener('beforeunload',function(e){if(userPend()&&!saving){e.preventDefault();e.returnValue='';}});
var y=sessionStorage.getItem('wfoScroll'), t=sessionStorage.getItem('wfoToast');
sessionStorage.removeItem('wfoScroll'); sessionStorage.removeItem('wfoToast');
if(y!==null){window.scrollTo(0,+y);} else {var cur=document.getElementById('cur'); if(cur){cur.scrollIntoView({block:'nearest'});}}
if(t){toast(t);}
if(OLK){checkOutlook();} else {olkRender();}
// Check in now, every 15 seconds, and whenever the tab comes back into view.
function ping(){fetch(api('/api/ping'),{method:'POST'}).then(function(r){setClosed(!r.ok);}).catch(function(){setClosed(true);});}
ping();
setInterval(ping,15000);
document.addEventListener('visibilitychange',function(){if(!document.hidden){ping();}});
window.addEventListener('pagehide',function(){navigator.sendBeacon(api('/api/quit'));});
// Back/Forward can bring this page back from the browser's cache after it said goodbye.
window.addEventListener('pageshow',function(e){if(e.persisted){ping();}});
})();
'@
        $typesJson = ConvertTo-Json -Compress -Depth 3 -InputObject @($cfg.OffsiteTypes | ForEach-Object { [pscustomobject]@{ n = $_.Name; w = @($_.Words) } })
        [void]$sb.Append('<script>' + $js.Replace('__TOKEN__', $token).Replace('__OLK__', $(if ($cfg.OutlookLeave) { 'true' } else { 'false' })).Replace('__TYPES__', $typesJson) + '</script>')
    }
    [void]$sb.Append('</body></html>')
    $sb.ToString()
}

function Write-HtmlReport($cfg, $allStats, [datetime]$today) {
    Initialize-DataDir
    [System.IO.File]::WriteAllText($ReportPath, (Get-CalendarHtml $cfg $allStats $today), (New-Object System.Text.UTF8Encoding $false))
    $ReportPath
}

# --------------------------------------------------------- clickable calendar
# A small web server bound to 127.0.0.1 only (unreachable from the network), run as
# your own user. It serves the calendar, saves clicks to data\overrides.csv, and stops
# by itself about 10 seconds after the last calendar tab is closed (or once no open tab
# has checked in for 10 minutes).

# Applies the changes staged in the calendar ({date, status, note} each) in one write.
# Any invalid entry aborts the whole save, so a batch is all-or-nothing.
function Save-Changes($changes) {
    $valid = 'Office', 'Offsite', 'Remote', 'Leave', 'Holiday', 'Clear'
    $cfg = Get-Config
    $ovr = Read-CsvMap $OverridesPath
    $changed = 0; $skipped = 0; $rejects = @()
    foreach ($ch in @($changes)) {
        $st = $valid | Where-Object { $_ -eq [string]$ch.status } | Select-Object -First 1
        if (-not $st) { throw "Unknown status '$($ch.status)'" }
        $key = ConvertTo-Key (ConvertFrom-Key ([string]$ch.date))
        $note = ([string]$ch.note).Trim()
        if ($note.Length -gt 80) { $note = $note.Substring(0, 80) }
        # You kept the day as it was instead of taking Outlook's suggestion for it.
        $reject = ([string]$ch.outlook -eq 'reject')
        if ($reject) { $rejects += [pscustomobject]@{ date = $key; note = $note } }
        if ($st -eq 'Clear') {
            if ($ovr.ContainsKey($key)) { $ovr.Remove($key); $changed++ } elseif ($reject) { $changed++ }
            continue
        }
        # Public holidays are already left out of the count; keep their name.
        if ($cfg.Holidays.ContainsKey($key)) { $skipped++; continue }
        $ovr[$key] = [pscustomobject]@{ Date = $key; Status = $st; Note = $note }
        $changed++
    }
    Save-CsvMap $ovr $OverridesPath $OverrideColumns
    [void](Set-OutlookRejected $rejects)
    [pscustomobject]@{ Changed = $changed; Skipped = $skipped }
}

# The calendar page asks for this after it has loaded, so the page never waits for Outlook.
function Get-AppOutlook {
    $cfg = Get-Config
    if (-not $cfg.OutlookLeave) { return [pscustomobject]@{ Status = 'off'; Message = ''; Found = 0; Add = @(); Remove = @() } }
    $span = Get-AppSpan
    Get-OutlookSuggestions $cfg (Read-CsvMap $OverridesPath) $span.From $span.To -Remember
}

function Get-AppPage([string]$token) {
    $cfg = Get-Config
    $days = Read-CsvMap $DaysPath
    $ovr = Read-CsvMap $OverridesPath
    $meta = Read-Meta
    $today = (Get-Date).Date
    $cur = New-Object DateTime ($today.Year, $today.Month, 1)
    # Three months ahead for planning leave, then this month and the history.
    $months = @($cur.AddMonths(3), $cur.AddMonths(2), $cur.AddMonths(1)) + @(Get-ReportMonths $days $ovr $meta $today)
    $stats = @($months | ForEach-Object { Get-MonthStats $cfg $days $ovr $_ $today $meta })
    Get-CalendarHtml $cfg $stats $today $token
}

function Send-AppResponse($ctx, [int]$code, [string]$type, [string]$body) {
    $res = $ctx.Response
    $res.StatusCode = $code
    $res.Headers['Cache-Control'] = 'no-store'
    if ($body) {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($body)
        $res.ContentType = $type
        $res.ContentLength64 = $bytes.Length
        $res.OutputStream.Write($bytes, 0, $bytes.Length)
    }
    $res.Close()
}

# data\calendar.log: what the calendar helper did, for troubleshooting. Reset when it passes 256 KB.
$AppLogPath = Join-Path $DataDir 'calendar.log'
function Write-AppLog([string]$msg) {
    try {
        Initialize-DataDir
        Add-Content -Path $AppLogPath -Value ('{0}  [{1}] {2}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss.fff', $Inv), $script:AppPort, $msg) -Encoding UTF8
    } catch { }
}

# Handles one request and says what it was: page, ping, save, quit, refused, ignored or error.
function Invoke-AppRequest($ctx, [string]$token, [string]$origin) {
    $req = $ctx.Request
    try {
        $path = $req.Url.AbsolutePath
        if ($path -eq '/favicon.ico') { Send-AppResponse $ctx 404 '' ''; return 'ignored' }
        # Only our own page may talk to us: it carries a random key, and browsers send Origin on POSTs.
        $reqOrigin = $req.Headers['Origin']
        if ($req.QueryString['k'] -ne $token -or ($reqOrigin -and $reqOrigin -ne $origin)) {
            Write-AppLog ('refused {0} {1}' -f $req.HttpMethod, $path)
            Send-AppResponse $ctx 403 'text/plain; charset=utf-8' 'Forbidden'
            return 'refused'
        }
        if ($req.HttpMethod -eq 'GET' -and $path -eq '/') {
            Send-AppResponse $ctx 200 'text/html; charset=utf-8' (Get-AppPage $token)
            return 'page'
        }
        if ($req.HttpMethod -eq 'POST' -and $path -eq '/api/save') {
            $reader = New-Object System.IO.StreamReader ($req.InputStream, [System.Text.Encoding]::UTF8)
            $body = $reader.ReadToEnd() | ConvertFrom-Json
            $r = Save-Changes $body.changes
            Write-Host ('{0}  saved {1} change(s)' -f (Get-Date).ToString('HH:mm:ss', $Inv), $r.Changed)
            Write-AppLog ('saved {0} change(s)' -f $r.Changed)
            Send-AppResponse $ctx 200 'application/json' ('{"ok":true,"changed":' + $r.Changed + ',"skipped":' + $r.Skipped + '}')
            return 'save'
        }
        if ($req.HttpMethod -eq 'POST' -and $path -eq '/api/state') {
            $reader = New-Object System.IO.StreamReader ($req.InputStream, [System.Text.Encoding]::UTF8)
            $body = $reader.ReadToEnd() | ConvertFrom-Json
            $name = Set-State ([string]$body.state)
            Write-Host ('{0}  public holidays now for {1}' -f (Get-Date).ToString('HH:mm:ss', $Inv), $name)
            Write-AppLog ('state set to {0}' -f $body.state)
            Send-AppResponse $ctx 200 'application/json' ('{"ok":true,"name":' + (ConvertTo-Json $name) + '}')
            return 'save'
        }
        if ($req.HttpMethod -eq 'GET' -and $path -eq '/api/outlook') {
            $r = Get-AppOutlook
            Write-AppLog ('outlook: {0}, {1} full day(s) off found, {2} to add, {3} to remove{4}' -f $r.Status, $r.Found, @($r.Add).Count, @($r.Remove).Count, $(if ($r.Message) { ' - ' + $r.Message } else { '' }))
            $json = [pscustomobject]@{ status = $r.Status; message = $r.Message; found = $r.Found; add = @($r.Add); remove = @($r.Remove) } | ConvertTo-Json -Compress -Depth 4
            Send-AppResponse $ctx 200 'application/json' $json
            return 'ping'
        }
        if ($req.HttpMethod -eq 'POST' -and $path -eq '/api/outlook/ignore') {
            $reader = New-Object System.IO.StreamReader ($req.InputStream, [System.Text.Encoding]::UTF8)
            $body = $reader.ReadToEnd() | ConvertFrom-Json
            $n = Set-OutlookRejected $body.items
            Write-AppLog ('outlook: {0} suggestion(s) turned down' -f $n)
            Send-AppResponse $ctx 200 'application/json' ('{"ok":true,"count":' + $n + '}')
            return 'save'
        }
        if ($req.HttpMethod -eq 'POST' -and $path -eq '/api/outlook/setting') {
            $reader = New-Object System.IO.StreamReader ($req.InputStream, [System.Text.Encoding]::UTF8)
            $body = $reader.ReadToEnd() | ConvertFrom-Json
            Set-OutlookFlag ([bool]$body.on)
            Write-AppLog ('outlook check turned {0}' -f $(if ($body.on) { 'on' } else { 'off' }))
            Send-AppResponse $ctx 200 'application/json' '{"ok":true}'
            return 'save'
        }
        if ($req.HttpMethod -eq 'POST' -and $path -eq '/api/ping') { Send-AppResponse $ctx 204 '' ''; return 'ping' }
        if ($req.HttpMethod -eq 'POST' -and $path -eq '/api/quit') { Send-AppResponse $ctx 204 '' ''; return 'quit' }
        Send-AppResponse $ctx 404 'text/plain; charset=utf-8' 'Not found'
        return 'ignored'
    } catch {
        Write-AppLog ('error on {0}: {1}' -f $req.Url.AbsolutePath, $_.Exception.Message)
        try { Send-AppResponse $ctx 500 'text/plain; charset=utf-8' $_.Exception.Message } catch { }
        return 'error'
    }
}

function Start-CalendarApp {
    $probe = New-Object System.Net.Sockets.TcpListener ([System.Net.IPAddress]::Loopback, 0)
    $probe.Start(); $port = $probe.LocalEndpoint.Port; $probe.Stop()
    $script:AppPort = $port
    $origin = "http://127.0.0.1:$port"
    $token = [guid]::NewGuid().ToString('N')
    $listener = New-Object System.Net.HttpListener
    $listener.Prefixes.Add("$origin/")
    try {
        $listener.Start()
    } catch {
        Write-Host ("Could not start the clickable calendar ({0}). Opening the read-only one instead." -f $_.Exception.Message) -ForegroundColor Yellow
        $script:Html = $true
        Show-Report
        return
    }
    try { $Host.UI.RawUI.WindowTitle = 'WFO calendar - closes by itself' } catch { }
    Write-Host "WFO calendar is open in your browser ($origin)."
    Write-Host 'This window closes by itself shortly after you close the calendar tab.'
    if ($NoOpen) { Write-Host "URL: $origin/?k=$token" } else { Start-Process "$origin/?k=$token" }

    if ((Test-Path $AppLogPath) -and (Get-Item $AppLogPath).Length -gt 256KB) { Remove-Item $AppLogPath -ErrorAction SilentlyContinue }
    Write-AppLog "started on $origin"

    # Every calendar page has its own id and checks in every 15 seconds. The helper stops when no
    # page is open any more. A reload can deliver the old page's "closing" note after the new page
    # has loaded, so a note only ever removes the page that sent it.
    $pages = @{}                  # page id -> last check-in
    $lastActivity = Get-Date
    $everOpened = $false
    try {
        while ($true) {
            $ar = $listener.BeginGetContext($null, $null)
            while (-not $ar.AsyncWaitHandle.WaitOne(1000)) {
                $now = Get-Date
                foreach ($id in @($pages.Keys)) {
                    # Silent for 10 minutes: the tab was closed without saying so, or the browser froze it.
                    if (($now - $pages[$id]).TotalMinutes -gt 10) { $pages.Remove($id); Write-AppLog "page $id stopped checking in" }
                }
                if ($pages.Count -eq 0) {
                    # Give the browser 2 minutes to open the first page, then 10 seconds after the last one closes.
                    $grace = $(if ($everOpened) { 10 } else { 120 })
                    if (($now - $lastActivity).TotalSeconds -gt $grace) { Write-AppLog 'stopping: no calendar page is open'; return }
                }
            }
            $ctx = $listener.EndGetContext($ar)
            $pageId = [string]$ctx.Request.QueryString['p']
            $kind = Invoke-AppRequest $ctx $token $origin
            if ($kind -eq 'refused' -or $kind -eq 'ignored') { continue }
            $lastActivity = Get-Date
            if ($pageId -match '^[a-z0-9]{6,40}$') {
                if ($kind -eq 'quit') {
                    if ($pages.ContainsKey($pageId)) { $pages.Remove($pageId); Write-AppLog "page $pageId closed" }
                } elseif ($kind -eq 'ping' -or $kind -eq 'save') {
                    if (-not $pages.ContainsKey($pageId)) { Write-AppLog "page $pageId opened" }
                    $pages[$pageId] = Get-Date
                    $everOpened = $true
                }
            }
        }
    } finally {
        $listener.Close()
    }
}

function Show-Report {
    $script:cfg = Get-Config
    $days = Read-CsvMap $DaysPath
    $ovr = Read-CsvMap $OverridesPath
    $meta = Read-Meta
    $today = (Get-Date).Date

    $sel = $Month
    if (-not $sel -and $Date) { $sel = $Date }
    if ($sel) {
        $selStart = [datetime]::MinValue
        if (-not [datetime]::TryParseExact($sel, 'yyyy-MM', $Inv, [System.Globalization.DateTimeStyles]::None, [ref]$selStart)) {
            throw "'$sel' is not a valid month - use yyyy-MM, e.g. 2026-11"
        }
    } else { $selStart = New-Object DateTime ($today.Year, $today.Month, 1) }

    $months = @(Get-ReportMonths $days $ovr $meta $today)
    if ($months -notcontains $selStart) { $months = @($selStart) + $months }
    $allStats = @($months | ForEach-Object { Get-MonthStats $cfg $days $ovr $_ $today $meta })

    $selStats = $allStats | Where-Object { $_.MonthStart -eq $selStart } | Select-Object -First 1
    Write-Host ''
    if ($cfg.State) { Write-Host ('  Public holidays: ' + $cfg.StateName) -ForegroundColor DarkGray }
    else { Write-Host "  No state chosen, so public holidays are not counted. Choose yours with: .\wfo.cmd state NSW (or ACT, NT, QLD, SA, TAS, VIC, WA)" -ForegroundColor Yellow }
    Write-ConsoleMonth $selStats

    if ($allStats.Count -gt 1) {
        Write-Host ''
        Write-Host '  All months'
        Write-Host '  Month      Office  Working  Pct   Target  Status'
        foreach ($s in $allStats) {
            $line = '  {0}  {1,6}  {2,7}  {3,3:0}%  {4,6}  {5}' -f $s.MonthStart.ToString('yyyy-MM', $Inv), $s.Office, $s.Working, ($s.Pct * 100), $s.Required, $s.ResultText
            if ($s.Caveat) { $line += '  (partial data)' }
            $color = switch ($s.Result) { 'met' { 'Green' } 'pending' { 'Yellow' } default { 'Red' } }
            Write-Host $line -ForegroundColor $color
        }
    }
    if (-not (Test-Path $DaysPath)) {
        Write-Host ''
        Write-Host "  No data yet. Run '.\wfo.cmd backfill' to recover past days, and '.\wfo.cmd install' to log new ones." -ForegroundColor Yellow
    }
    if ($Html) {
        $path = Write-HtmlReport $cfg $allStats $today
        Write-Host ''
        Write-Host "  Calendar written to $path"
        if (-not $NoOpen) { Start-Process $path }
    }
    Write-Host ''
}

# ------------------------------------------------------------- setup

# 'wfo.cmd install' (or install.cmd): everything a new laptop needs, as your own user. Safe to run again.
function Install-Wfo {
    Write-Host 'Setting up the work-from-office tracker (no admin rights needed).'
    Write-Host ''
    $cfg = Get-Config
    if ($Date) {
        Write-Host ('Public holidays: ' + (Set-State $Date))
    } elseif ($cfg.State) {
        Write-Host ('Public holidays: {0} (you can change it on the calendar page)' -f $cfg.StateName)
    } else {
        try { Write-Host ('Public holidays: ' + (Read-StateChoice $cfg)) }
        catch { Write-Host 'No state chosen. Choose it later at the top of the calendar page.' -ForegroundColor Yellow }
    }
    Write-Host ''
    # First time on this laptop: recover past office days from the Windows logs.
    if (-not (Test-Path $DaysPath)) { Invoke-Backfill; Write-Host '' }
    Register-LoggerTask
    New-StartMenuShortcut
    Write-Host "Added 'WFO Calendar' to the Start menu."
    Write-Host ''
    Write-Host 'All set. Open WFO Calendar from the Start menu to see your office days and mark leave.' -ForegroundColor Green
}

function Read-StateChoice($cfg) {
    $hint = Get-StateHint
    Write-Host 'Which state or territory do you work in? Its public holidays are left out of the count.'
    foreach ($k in $cfg.StateNames.Keys) { Write-Host ('  {0,-4} {1}' -f $k, $cfg.StateNames[$k]) }
    while ($true) {
        $ans = ([string](Read-Host $(if ($hint) { "State [press Enter for $hint]" } else { 'State, e.g. NSW' }))).Trim()
        if (-not $ans -and $hint) { $ans = $hint }
        if ($cfg.StateNames.Contains($ans.ToUpperInvariant())) { return (Set-State $ans) }
        Write-Host ('Please type one of: ' + ($cfg.StateNames.Keys -join ', ')) -ForegroundColor Yellow
    }
}

function New-StartMenuShortcut {
    $lnk = (New-Object -ComObject WScript.Shell).CreateShortcut($StartMenuLink)
    $lnk.TargetPath = Join-Path $PSHOME 'powershell.exe'
    $lnk.Arguments = '-NoProfile -ExecutionPolicy Bypass -File "' + (Join-Path $Root 'wfo.ps1') + '" calendar'
    $lnk.WorkingDirectory = $Root
    $lnk.WindowStyle = 7        # minimised: the window only runs the calendar's helper
    $lnk.IconLocation = (Join-Path $env:SystemRoot 'System32\imageres.dll') + ',273'
    $lnk.Description = 'Work-from-office calendar: see your office days and mark leave'
    $lnk.Save()
}

function Uninstall-Wfo {
    Uninstall-Task
    if (Test-Path $StartMenuLink) { Remove-Item $StartMenuLink; Write-Host "Removed 'WFO Calendar' from the Start menu." }
}

# 'wfo.cmd share': WFO-share.zip for colleagues - the tracker without your data, office days, leave or state.
function New-SharePackage {
    $zip = Join-Path $Root 'WFO-share.zip'
    $tmp = Join-Path ([System.IO.Path]::GetTempPath()) ('wfo-share-' + [guid]::NewGuid().ToString('N'))
    $dst = Join-Path $tmp 'WFO'
    New-Item -ItemType Directory -Path $dst -Force | Out-Null
    try {
        foreach ($f in 'wfo.ps1', 'wfo.cmd', 'install.cmd', 'holidays.json', 'README.md') {
            $src = Join-Path $Root $f
            if (-not (Test-Path $src)) { throw "$f is missing from $Root" }
            Copy-Item -Path $src -Destination $dst
        }
        # Same office networks and target as yours; install asks for the state.
        $c = Get-Content -Path $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
        [System.IO.File]::WriteAllText((Join-Path $dst 'config.json'), (Get-ConfigText $c ''), (New-Object System.Text.UTF8Encoding $false))
        if (Test-Path $zip) { Remove-Item $zip }
        Compress-Archive -Path $dst -DestinationPath $zip
    } finally {
        Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
    }
    Write-Host "Created $zip"
    Write-Host '  It has the tracker only: none of your office days, leave or settings.'
    Write-Host '  Colleagues unzip it to a folder they keep (e.g. Documents\WFO) and double-click install.cmd.'
}

# config.json text with the given state, keeping the office networks and target from $c.
function Get-ConfigText($c, [string]$state) {
    $q = { param($v) '"' + ([string]$v).Replace('\', '\\').Replace('"', '\"') + '"' }
    $list = { param($a) (@($a | Where-Object { $_ }) | ForEach-Object { '    ' + (& $q $_) }) -join ",`r`n" }
    $pct = $(if ($c.targetPercent) { $c.targetPercent } else { 50 })
    $notes = 'state: ACT, NSW, NT, QLD, SA, TAS, VIC or WA - its public holidays come from holidays.json. Change it on the calendar page or with: wfo.cmd state NSW. officeWifiSsids: add the Wi-Fi name of another office here if it is different. outlookLeave: true to read classic Outlook - full-day Out of office events are offered as leave; Working elsewhere events, and Out of office events whose subject has one of the offsiteTypes words, are offered as off-site work (counted like office days) when they cover at least offsiteMinHours of the day. offsiteTypes: the off-site work types shown as buttons on the calendar, each with the words that sort notes and Outlook events into it; add, rename or remove types as you like.'
    # Off-site types: the config's own, else the defaults. Older configs' offsiteKeywords that no type has are kept.
    $types = [ordered]@{}
    if ($null -ne $c.offsiteTypes) { foreach ($p in $c.offsiteTypes.PSObject.Properties) { $types[$p.Name] = @($p.Value) } }
    else { foreach ($k in $DefaultOffsiteTypes.Keys) { $types[$k] = $DefaultOffsiteTypes[$k] } }
    $typeWords = @($types.Values | ForEach-Object { $_ })
    $extra = @($c.offsiteKeywords | Where-Object { $_ -and $typeWords -notcontains $_ })
    $typeLines = @($types.Keys | ForEach-Object { '    ' + (& $q $_) + ': [' + ((@($types[$_]) | Where-Object { $_ } | ForEach-Object { & $q $_ }) -join ', ') + ']' }) -join ",`r`n"
    $hours = $(if ($null -ne $c.offsiteMinHours) { $c.offsiteMinHours } else { 4 })
    $lines = @(
        '{',
        ('  "targetPercent": {0},' -f $pct), '',
        '  "officeWifiSsids": [', (& $list $c.officeWifiSsids), '  ],', '',
        '  "officeNetworkNames": [', (& $list $c.officeNetworkNames), '  ],', '',
        ('  "state": ' + (& $q $state) + ','), '',
        '  "outlookLeave": true,', '',
        '  "offsiteTypes": {', $typeLines, '  },', ''
    )
    if ($extra.Count) { $lines += @('  "offsiteKeywords": [', (& $list $extra), '  ],', '') }
    $lines += @(
        ('  "offsiteMinHours": {0},' -f $hours), '',
        ('  "notes": ' + (& $q $notes)),
        '}'
    )
    ($lines -join "`r`n") + "`r`n"
}

# The background check: a scheduled task under your own account (no admin rights).
function Register-LoggerTask {
    $user = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
    $scriptPath = Join-Path $Root 'wfo.ps1'
    $conhost = Join-Path $env:SystemRoot 'System32\conhost.exe'
    $arguments = '--headless powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "' + $scriptPath + '" check'
    $start = (Get-Date).Date.AddHours(7).ToString('yyyy-MM-ddTHH:mm:ss', $Inv)
    $esc = { param($s) [System.Security.SecurityElement]::Escape($s) }
    $u = & $esc $user

    $query = '<QueryList><Query Id="0" Path="Microsoft-Windows-NetworkProfile/Operational"><Select Path="Microsoft-Windows-NetworkProfile/Operational">*[System[(EventID=10000)]]</Select></Query></QueryList>'
    $eventTrigger = '<EventTrigger><Enabled>true</Enabled><Subscription>' + (& $esc $query) + '</Subscription><Delay>PT1M</Delay></EventTrigger>'

    $template = @'
<?xml version="1.0" encoding="UTF-16"?>
<Task version="1.4" xmlns="http://schemas.microsoft.com/windows/2004/02/mit/task">
  <RegistrationInfo>
    <Author>{USER}</Author>
    <Description>Logs the days this laptop is on the office network, for the work-from-office count. Read-only: looks at network connections and writes to {DATA}.</Description>
  </RegistrationInfo>
  <Triggers>
    <LogonTrigger><Enabled>true</Enabled><UserId>{USER}</UserId><Delay>PT2M</Delay></LogonTrigger>
    <SessionStateChangeTrigger><Enabled>true</Enabled><StateChange>SessionUnlock</StateChange><UserId>{USER}</UserId><Delay>PT1M</Delay></SessionStateChangeTrigger>
    {EVENT}
    <CalendarTrigger>
      <StartBoundary>{START}</StartBoundary>
      <Enabled>true</Enabled>
      <ScheduleByDay><DaysInterval>1</DaysInterval></ScheduleByDay>
      <Repetition><Interval>PT30M</Interval><Duration>PT12H</Duration><StopAtDurationEnd>false</StopAtDurationEnd></Repetition>
    </CalendarTrigger>
  </Triggers>
  <Principals>
    <Principal id="Author"><UserId>{USER}</UserId><LogonType>InteractiveToken</LogonType><RunLevel>LeastPrivilege</RunLevel></Principal>
  </Principals>
  <Settings>
    <MultipleInstancesPolicy>IgnoreNew</MultipleInstancesPolicy>
    <DisallowStartIfOnBatteries>false</DisallowStartIfOnBatteries>
    <StopIfGoingOnBatteries>false</StopIfGoingOnBatteries>
    <StartWhenAvailable>true</StartWhenAvailable>
    <RunOnlyIfNetworkAvailable>false</RunOnlyIfNetworkAvailable>
    <IdleSettings><StopOnIdleEnd>false</StopOnIdleEnd><RestartOnIdle>false</RestartOnIdle></IdleSettings>
    <AllowStartOnDemand>true</AllowStartOnDemand>
    <Enabled>true</Enabled>
    <Hidden>false</Hidden>
    <ExecutionTimeLimit>PT5M</ExecutionTimeLimit>
  </Settings>
  <Actions Context="Author">
    <Exec><Command>{CMD}</Command><Arguments>{ARGS}</Arguments></Exec>
  </Actions>
</Task>
'@
    $base = $template.Replace('{USER}', $u).Replace('{DATA}', (& $esc $DataDir)).Replace('{START}', $start).Replace('{CMD}', (& $esc $conhost)).Replace('{ARGS}', (& $esc $arguments))

    $withEvent = $true
    try {
        Register-ScheduledTask -TaskName $TaskName -Xml ($base.Replace('{EVENT}', $eventTrigger)) -Force | Out-Null
    } catch {
        $withEvent = $false
        Register-ScheduledTask -TaskName $TaskName -Xml ($base.Replace('{EVENT}', '')) -Force | Out-Null
    }
    Write-Host "Installed the background check '$TaskName' for $user."
    Write-Host ('  It runs at logon, on unlock, every 30 min from 07:00 to 19:00' + $(if ($withEvent) { ', and whenever a network connects.' } else { '.' }))
    Start-ScheduledTask -TaskName $TaskName
}

function Uninstall-Task {
    if (Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue) {
        Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
        Write-Host "Removed scheduled task '$TaskName'. Your data in $DataDir is kept."
    } else {
        Write-Host "Scheduled task '$TaskName' is not installed."
    }
}

# ------------------------------------------------------------------- main

try {
    switch ($Action) {
        'calendar'  { Start-CalendarApp }
        'check'     { Invoke-Check }
        'status'    { Show-Status }
        'report'    { Show-Report }
        'mark'      { Invoke-Mark }
        'backfill'  { Invoke-Backfill }
        'state'     { Invoke-State }
        'outlook'   { Invoke-Outlook }
        'install'   { Install-Wfo }
        'uninstall' { Uninstall-Wfo }
        'share'     { New-SharePackage }
        'help'      { Get-Help $PSCommandPath -Detailed }
    }
} catch {
    Write-Host ('ERROR: ' + $_.Exception.Message) -ForegroundColor Red
    if ($Action -eq 'check') {
        Initialize-DataDir
        Set-Content -Path $LastCheckPath -Value ('{0}  ERROR  {1}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss', $Inv), $_.Exception.Message) -Encoding UTF8
    }
    exit 1
}
