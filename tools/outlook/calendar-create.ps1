# calendar-create.ps1 - Create a new calendar entry
param(
    [Parameter(Mandatory)][string]$Subject,
    [Parameter(Mandatory)][string]$Start,
    [string]$End = "",
    [int]$Duration = 30,
    [string]$Location = "",
    [string]$Body = "",
    [string]$Attendees = "",
    [int]$Reminder = 15,
    [switch]$AllDay
)

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Import-Module "$scriptDir\OutlookHelper.psm1" -Force

$outlook = Get-OutlookInstance

# Create appointment item (olAppointmentItem = 1)
$appt = $outlook.CreateItem(1)
$appt.Subject = $Subject
$appt.Start = [DateTime]::Parse($Start)

if ($AllDay) {
    $appt.AllDayEvent = $true
} elseif ($End) {
    $appt.End = [DateTime]::Parse($End)
} else {
    $appt.Duration = $Duration
}

if ($Location) { $appt.Location = $Location }
if ($Body) { $appt.Body = $Body }
if ($Reminder -ge 0) {
    $appt.ReminderSet = $true
    $appt.ReminderMinutesBeforeStart = $Reminder
}

if ($Attendees) {
    # Add attendees and make it a meeting
    $addresses = $Attendees -split ";"
    foreach ($addr in $addresses) {
        $addr = $addr.Trim()
        if ($addr) {
            $appt.Recipients.Add($addr) | Out-Null
        }
    }
    $appt.MeetingStatus = 1  # olMeeting
}

$appt.Save()

$result = Format-CalendarItem -Item $appt
$result.Status = "Created"
$result | ConvertTo-Json -Depth 5
