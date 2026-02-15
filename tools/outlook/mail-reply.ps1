# mail-reply.ps1 - Reply, ReplyAll, or Forward an email
param(
    [Parameter(Mandatory)][string]$EntryID,
    [Parameter(Mandatory)][string]$Body,
    [ValidateSet("Reply", "ReplyAll", "Forward")]
    [string]$Mode = "Reply",
    [string]$ForwardTo = "",
    [switch]$DraftOnly
)

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Import-Module "$scriptDir\OutlookHelper.psm1" -Force

$outlook = Get-OutlookInstance
$namespace = $outlook.GetNamespace("MAPI")

try {
    $originalMail = $namespace.GetItemFromID($EntryID)
}
catch {
    [ordered]@{ Error = "Original-Mail nicht gefunden"; Details = $_.Exception.Message } | ConvertTo-Json
    exit 1
}

switch ($Mode) {
    "Reply"    { $response = $originalMail.Reply() }
    "ReplyAll" { $response = $originalMail.ReplyAll() }
    "Forward"  { 
        $response = $originalMail.Forward()
        if ($ForwardTo) {
            $response.To = $ForwardTo
        } else {
            Write-Error "ForwardTo ist erforderlich bei Mode=Forward"
            exit 1
        }
    }
}

# Prepend new body before the quoted original
$response.Body = $Body + "`n`n" + $response.Body

if ($DraftOnly) {
    $response.Save()
    $result = [ordered]@{
        Status    = "Draft"
        Mode      = $Mode
        Subject   = $response.Subject
        To        = $response.To
        EntryID   = $response.EntryID
    }
} else {
    $response.Send()
    $result = [ordered]@{
        Status    = "Sent"
        Mode      = $Mode
        Subject   = $response.Subject
        To        = $response.To
    }
}

$result | ConvertTo-Json
