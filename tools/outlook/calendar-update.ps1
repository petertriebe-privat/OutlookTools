# calendar-update.ps1 - Update an existing calendar entry
param(
    [Parameter(Mandatory)][string]$EntryID,
    [string]$Subject = "",
    [string]$Start = "",
    [string]$End = "",
    [int]$Duration = -1,
    [string]$Location = "",
    [string]$Body = "",
    [int]$Reminder = -1
)

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Import-Module "$scriptDir\OutlookHelper.psm1" -Force

$outlook = Get-OutlookInstance
$namespace = $outlook.GetNamespace("MAPI")

try {
    $appt = $namespace.GetItemFromID($EntryID)
    if ($appt.Class -ne 26) {
        Write-Error "Das Item ist kein Kalendereintrag"
        exit 1
    }

    $changes = @()
    
    if ($Subject)        { $appt.Subject = $Subject; $changes += "Subject" }
    if ($Start)          { $appt.Start = [DateTime]::Parse($Start); $changes += "Start" }
    if ($End)            { $appt.End = [DateTime]::Parse($End); $changes += "End" }
    if ($Duration -ge 0) { $appt.Duration = $Duration; $changes += "Duration" }
    if ($Location)       { $appt.Location = $Location; $changes += "Location" }
    if ($Body)           { $appt.Body = $Body; $changes += "Body" }
    if ($Reminder -ge 0) { 
        $appt.ReminderSet = $true
        $appt.ReminderMinutesBeforeStart = $Reminder
        $changes += "Reminder"
    }

    $appt.Save()

    $result = Format-CalendarItem -Item $appt
    $result.Status = "Updated"
    $result.ChangedFields = $changes
    $result | ConvertTo-Json -Depth 5
}
catch {
    [ordered]@{
        Error   = "Kalendereintrag konnte nicht aktualisiert werden"
        Details = $_.Exception.Message
    } | ConvertTo-Json
    exit 1
}
