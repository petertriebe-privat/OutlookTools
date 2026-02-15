# mail-move.ps1 - Move email(s) to a target folder
param(
    [string]$EntryID = "",
    [string[]]$EntryIDs = @(),
    [Parameter(Mandatory)][string]$TargetFolder
)

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Import-Module "$scriptDir\OutlookHelper.psm1" -Force

$outlook = Get-OutlookInstance
$namespace = $outlook.GetNamespace("MAPI")

# Get target folder
$target = Get-MailFolder -Outlook $outlook -FolderPath $TargetFolder

# Collect IDs to process
$idsToProcess = @()
if ($EntryID) { $idsToProcess += $EntryID }
if ($EntryIDs.Count -gt 0) { $idsToProcess += $EntryIDs }

if ($idsToProcess.Count -eq 0) {
    [ordered]@{ Error = "EntryID oder EntryIDs muss angegeben werden" } | ConvertTo-Json
    exit 1
}

$results = @()
foreach ($id in $idsToProcess) {
    try {
        $item = $namespace.GetItemFromID($id)
        $subject = $item.Subject
        $item.Move($target) | Out-Null
        $results += [ordered]@{
            Status  = "Moved"
            Subject = $subject
            Target  = $TargetFolder
        }
    }
    catch {
        $results += [ordered]@{
            Status  = "Error"
            EntryID = $id
            Details = $_.Exception.Message
        }
    }
}

$results | ConvertTo-Json -Depth 3
