# calendar-list.ps1 - List calendar entries for a time range
param(
    [string]$From = "",
    [string]$To = "",
    [int]$Days = 0
)

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Import-Module "$scriptDir\OutlookHelper.psm1" -Force

$outlook = Get-OutlookInstance
$namespace = $outlook.GetNamespace("MAPI")
$calendar = $namespace.GetDefaultFolder(9)  # olFolderCalendar

# Determine date range
if ($From) {
    $startDate = [DateTime]::Parse($From)
} else {
    $startDate = [DateTime]::Today
}

if ($To) {
    $endDate = [DateTime]::Parse($To)
} elseif ($Days -gt 0) {
    $endDate = $startDate.AddDays($Days)
} else {
    $endDate = $startDate.AddDays(1)
}

# Use IncludeRecurrences for proper recurring event handling
$items = $calendar.Items
$items.Sort("Start")
$items.IncludeRecurrences = $true

$filter = "[Start] >= '$($startDate.ToString("MM/dd/yyyy"))' AND [Start] < '$($endDate.ToString("MM/dd/yyyy 23:59"))"
$filteredItems = $items.Restrict($filter)

$results = @()
foreach ($item in $filteredItems) {
    try {
        $results += Format-CalendarItem -Item $item
    }
    catch { continue }
}

# Sort by start time
$results = $results | Sort-Object { [DateTime]::Parse($_.Start) }

[ordered]@{
    From    = $startDate.ToString("yyyy-MM-dd")
    To      = $endDate.ToString("yyyy-MM-dd")
    Count   = $results.Count
    Entries = $results
} | ConvertTo-Json -Depth 5
