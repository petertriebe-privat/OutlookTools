# mail-folders.ps1 - List available mail folders
param(
    [string]$Root = "",
    [int]$MaxDepth = 3
)

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Import-Module "$scriptDir\OutlookHelper.psm1" -Force

$outlook = Get-OutlookInstance
$namespace = $outlook.GetNamespace("MAPI")

function Get-FolderTree {
    param(
        [object]$Folder,
        [int]$CurrentDepth = 0,
        [int]$MaxDepth = 3,
        [string]$Path = ""
    )

    $currentPath = if ($Path) { "$Path/$($Folder.Name)" } else { $Folder.Name }

    $result = [ordered]@{
        Name       = $Folder.Name
        Path       = $currentPath
        ItemCount  = $Folder.Items.Count
        UnreadCount = try { $Folder.UnReadItemCount } catch { 0 }
    }

    if ($CurrentDepth -lt $MaxDepth -and $Folder.Folders.Count -gt 0) {
        $subfolders = @()
        foreach ($sub in $Folder.Folders) {
            $subfolders += Get-FolderTree -Folder $sub -CurrentDepth ($CurrentDepth + 1) -MaxDepth $MaxDepth -Path $currentPath
        }
        $result.Subfolders = $subfolders
    }

    return $result
}

$results = @()

if ($Root) {
    $folder = Get-MailFolder -Outlook $outlook -FolderPath $Root
    $results += Get-FolderTree -Folder $folder -MaxDepth $MaxDepth
}
else {
    foreach ($store in $namespace.Stores) {
        try {
            $rootFolder = $store.GetRootFolder()
            $storeResult = [ordered]@{
                Store = $store.DisplayName
                Folders = @()
            }
            foreach ($folder in $rootFolder.Folders) {
                $storeResult.Folders += Get-FolderTree -Folder $folder -MaxDepth $MaxDepth
            }
            $results += $storeResult
        }
        catch { continue }
    }
}

$results | ConvertTo-Json -Depth 10
