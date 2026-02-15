# mail-delete.ps1 - Delete an email (move to trash or permanent)
param(
    [Parameter(Mandatory)][string]$EntryID,
    [switch]$Permanent
)

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Import-Module "$scriptDir\OutlookHelper.psm1" -Force

$outlook = Get-OutlookInstance
$namespace = $outlook.GetNamespace("MAPI")

try {
    $item = $namespace.GetItemFromID($EntryID)
    $subject = $item.Subject
    
    if ($Permanent) {
        # Permanently delete (no recovery possible)
        $item.Delete()
        $result = [ordered]@{
            Status  = "PermanentlyDeleted"
            Subject = $subject
        }
    } else {
        # Move to Deleted Items
        $deletedFolder = $namespace.GetDefaultFolder(3)  # olFolderDeletedItems
        $item.Move($deletedFolder) | Out-Null
        $result = [ordered]@{
            Status  = "MovedToTrash"
            Subject = $subject
        }
    }

    $result | ConvertTo-Json
}
catch {
    [ordered]@{
        Error   = "Mail konnte nicht geloescht werden"
        Details = $_.Exception.Message
    } | ConvertTo-Json
    exit 1
}
