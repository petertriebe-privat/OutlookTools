# calendar-delete.ps1 - Delete a calendar entry
param(
    [Parameter(Mandatory)][string]$EntryID
)

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Import-Module "$scriptDir\OutlookHelper.psm1" -Force

$outlook = Get-OutlookInstance
$namespace = $outlook.GetNamespace("MAPI")

try {
    $item = $namespace.GetItemFromID($EntryID)
    if ($item.Class -ne 26) {
        Write-Error "Das Item ist kein Kalendereintrag"
        exit 1
    }
    
    $subject = $item.Subject
    $start = $item.Start.ToString("yyyy-MM-dd HH:mm")
    
    $item.Delete()
    
    [ordered]@{
        Status  = "Deleted"
        Subject = $subject
        Start   = $start
    } | ConvertTo-Json
}
catch {
    [ordered]@{
        Error   = "Kalendereintrag konnte nicht geloescht werden"
        Details = $_.Exception.Message
    } | ConvertTo-Json
    exit 1
}
