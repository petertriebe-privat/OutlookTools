# mail-list.ps1 - List emails from a folder with paging and optional unread filter
param(
    [string]$Folder = "Inbox",
    [int]$Count = 20,
    [int]$Skip = 0,
    [string]$SortBy = "ReceivedTime",
    [switch]$Ascending,
    [switch]$Unread,
    [switch]$Compact
)

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Import-Module "$scriptDir\OutlookHelper.psm1" -Force

$outlook = Get-OutlookInstance
$folderObj = Get-MailFolder -Outlook $outlook -FolderPath $Folder

if (-not $folderObj) {
    [ordered]@{ Error = "Ordner '$Folder' nicht gefunden" } | ConvertTo-Json
    exit 1
}

# Apply unread filter via Restrict (fast native filtering) or use all items
if ($Unread) {
    $items = $folderObj.Items.Restrict("[UnRead] = True")
}
else {
    $items = $folderObj.Items
}

$total = $items.Count
if ($total -eq 0) {
    [ordered]@{
        Folder  = $Folder
        Total   = 0
        Showing = "0"
        Results = @()
    } | ConvertTo-Json -Depth 3
    exit 0
}

$items.Sort($SortBy, -not [bool]$Ascending)

# Paging
$startIndex = $Skip + 1          # COM collections are 1-based
$endIndex = [Math]::Min($Skip + $Count, $total)

$results = @()
for ($i = $startIndex; $i -le $endIndex; $i++) {
    $item = $items.Item($i)
    if ($item.Class -ne 43) { continue }

    if ($Compact) {
        # Compact mode: only essential fields, no EntryID (fast)
        $results += [ordered]@{
            Nr      = $i
            Subject = $item.Subject
            Sender  = $item.SenderName
            Date    = $item.ReceivedTime.ToString("yyyy-MM-dd HH:mm")
        }
    }
    else {
        # Full mode: all fields via Format-MailItem (includes EntryID)
        $results += Format-MailItem -Item $item
    }
}

[ordered]@{
    Folder     = $Folder
    Total      = $total
    Showing    = "$startIndex - $endIndex"
    Page       = [Math]::Floor($Skip / $Count) + 1
    TotalPages = [Math]::Ceiling($total / $Count)
    Unread     = [bool]$Unread
    Results    = $results
} | ConvertTo-Json -Depth 5
