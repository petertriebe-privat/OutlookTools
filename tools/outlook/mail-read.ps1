# mail-read.ps1 - Read a specific email by EntryID
param(
    [Parameter(Mandatory)][string]$EntryID
)

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Import-Module "$scriptDir\OutlookHelper.psm1" -Force

$outlook = Get-OutlookInstance
$namespace = $outlook.GetNamespace("MAPI")

try {
    $item = $namespace.GetItemFromID($EntryID)
    if ($item.Class -ne 43) {
        Write-Error "Das Item ist keine E-Mail (Class: $($item.Class))"
        exit 1
    }
    $result = Format-MailItem -Item $item -IncludeBody
    $result | ConvertTo-Json -Depth 5
}
catch {
    [ordered]@{
        Error = "Mail nicht gefunden"
        Details = $_.Exception.Message
    } | ConvertTo-Json
    exit 1
}
