# mail-search.ps1 - Search emails by various criteria
param(
    [string]$Sender = "",
    [string]$Subject = "",
    [string]$Body = "",
    [string]$Folder = "Inbox",
    [string]$Since = "",
    [int]$Count = 50,
    [switch]$Unread
)

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Import-Module "$scriptDir\OutlookHelper.psm1" -Force

$outlook = Get-OutlookInstance
$folderName = $Folder
$folderObj = Get-MailFolder -Outlook $outlook -FolderPath $folderName

if (-not $folderObj) {
    [ordered]@{ Error = "Ordner '$Folder' nicht gefunden" } | ConvertTo-Json
    exit 1
}

# Start with all items or only unread (fast native filter)
if ($Unread) {
    $items = $folderObj.Items.Restrict("[UnRead] = True")
}
else {
    $items = $folderObj.Items
}
$items.Sort("ReceivedTime", $true)

$results = @()
$found = 0
$total = $items.Count

for ($i = 1; $i -le $total; $i++) {
    if ($found -ge $Count) { break }

    $item = $items.Item($i)
    if ($item.Class -ne 43) { continue }

    $match = $true
    if ($Sender -and $item.SenderEmailAddress -notlike "*$Sender*" -and $item.SenderName -notlike "*$Sender*") { $match = $false }
    if ($Subject -and $item.Subject -notlike "*$Subject*") { $match = $false }
    if ($Body -and $item.Body -notlike "*$Body*") { $match = $false }
    if ($Since) {
        $sinceDate = [DateTime]::Parse($Since)
        if ($item.ReceivedTime -lt $sinceDate) { $match = $false }
    }

    if ($match) {
        $results += Format-MailItem -Item $item
        $found++
    }
}

[ordered]@{
    Query   = [ordered]@{
        Sender  = $Sender
        Subject = $Subject
        Body    = $Body
        Folder  = $folderName
        Since   = $Since
        Unread  = [bool]$Unread
    }
    Count   = $results.Count
    Results = $results
} | ConvertTo-Json -Depth 5
