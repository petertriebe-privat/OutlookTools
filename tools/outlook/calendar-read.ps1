# calendar-read.ps1 - Read a specific calendar entry by EntryID
param(
    [Parameter(Mandatory)][string]$EntryID
)

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Import-Module "$scriptDir\OutlookHelper.psm1" -Force

$outlook = Get-OutlookInstance
$namespace = $outlook.GetNamespace("MAPI")

try {
    $item = $namespace.GetItemFromID($EntryID)
    if ($item.Class -ne 26) {  # olAppointment = 26
        Write-Error "Das Item ist kein Kalendereintrag (Class: $($item.Class))"
        exit 1
    }
    $result = Format-CalendarItem -Item $item -IncludeBody
    $result | ConvertTo-Json -Depth 5
}
catch {
    [ordered]@{
        Error   = "Kalendereintrag nicht gefunden"
        Details = $_.Exception.Message
    } | ConvertTo-Json
    exit 1
}
