# calendar-search.ps1 - Search calendar entries
param(
    [string]$Subject = "",
    [string]$Attendee = "",
    [string]$Location = "",
    [string]$From = "",
    [string]$To = "",
    [int]$Count = 50
)

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Import-Module "$scriptDir\OutlookHelper.psm1" -Force

$outlook = Get-OutlookInstance
$namespace = $outlook.GetNamespace("MAPI")
$calendar = $namespace.GetDefaultFolder(9)

$items = $calendar.Items
$items.Sort("Start")
$items.IncludeRecurrences = $true

# Apply date range filter first if specified
if ($From -or $To) {
    $startDate = if ($From) { [DateTime]::Parse($From) } else { [DateTime]::Today.AddYears(-1) }
    $endDate = if ($To) { [DateTime]::Parse($To) } else { [DateTime]::Today.AddYears(1) }
    $filter = "[Start] >= '$($startDate.ToString("MM/dd/yyyy"))' AND [Start] < '$($endDate.ToString("MM/dd/yyyy 23:59"))"
    $items = $items.Restrict($filter)
}

$results = @()
$found = 0

foreach ($item in $items) {
    if ($found -ge $Count) { break }
    
    try {
        $match = $true
        
        if ($Subject -and $item.Subject -notlike "*$Subject*") { $match = $false }
        if ($Location -and $item.Location -notlike "*$Location*") { $match = $false }
        if ($Attendee) {
            $hasAttendee = $false
            foreach ($recip in $item.Recipients) {
                if ($recip.Name -like "*$Attendee*" -or $recip.Address -like "*$Attendee*") {
                    $hasAttendee = $true
                    break
                }
            }
            if (-not $hasAttendee) { $match = $false }
        }
        
        if ($match) {
            $results += Format-CalendarItem -Item $item
            $found++
        }
    }
    catch { continue }
}

[ordered]@{
    Query = [ordered]@{
        Subject  = $Subject
        Attendee = $Attendee
        Location = $Location
        From     = $From
        To       = $To
    }
    Count   = $results.Count
    Results = $results
} | ConvertTo-Json -Depth 5
