# mail-list-senders.ps1 - List unique senders from a folder, grouped by count
param(
    [string]$Folder = "Inbox",
    [switch]$Unread
)

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Import-Module "$scriptDir\OutlookHelper.psm1" -Force

$outlook = Get-OutlookInstance
$folderObj = Get-MailFolder -Outlook $outlook -FolderPath $Folder

if (-not $folderObj) {
    [ordered]@{ Error = "Ordner '$Folder' nicht gefunden" } | ConvertTo-Json
    exit 1
}

if ($Unread) {
    $items = $folderObj.Items.Restrict("[UnRead] = True")
}
else {
    $items = $folderObj.Items
}

$total = $items.Count

$senders = @{}
for ($i = 1; $i -le $total; $i++) {
    $item = $items.Item($i)
    if ($item.Class -ne 43) { continue }

    $key = $item.SenderName
    if (-not $senders.ContainsKey($key)) {
        $senders[$key] = [ordered]@{
            Sender  = $key
            Email   = $item.SenderEmailAddress
            Count   = 0
            Example = ""
        }
    }
    $senders[$key].Count++
    if ($senders[$key].Example -eq "") {
        $senders[$key].Example = $item.Subject
    }
}

$results = @($senders.Values | Sort-Object { $_.Count } -Descending)

[ordered]@{
    Folder        = $Folder
    TotalMails    = $total
    UniqueSenders = $results.Count
    Senders       = $results
} | ConvertTo-Json -Depth 3
