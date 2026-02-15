# mail-send.ps1 - Send or draft an email
param(
    [Parameter(Mandatory)][string]$To,
    [Parameter(Mandatory)][string]$Subject,
    [Parameter(Mandatory)][string]$Body,
    [string]$CC = "",
    [string]$BCC = "",
    [string]$BodyFormat = "Text",
    [string[]]$Attachments = @(),
    [switch]$DraftOnly
)

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Import-Module "$scriptDir\OutlookHelper.psm1" -Force

$outlook = Get-OutlookInstance

# Create new mail item (olMailItem = 0)
$mail = $outlook.CreateItem(0)
$mail.To = $To
$mail.Subject = $Subject

if ($CC) { $mail.CC = $CC }
if ($BCC) { $mail.BCC = $BCC }

if ($BodyFormat -eq "HTML") {
    $mail.HTMLBody = $Body
} else {
    $mail.Body = $Body
}

foreach ($att in $Attachments) {
    if (Test-Path $att) {
        $mail.Attachments.Add($att) | Out-Null
    } else {
        Write-Warning "Attachment nicht gefunden: $att"
    }
}

if ($DraftOnly) {
    $mail.Save()
    $result = [ordered]@{
        Status  = "Draft"
        Subject = $Subject
        To      = $To
        EntryID = $mail.EntryID
    }
} else {
    $mail.Send()
    $result = [ordered]@{
        Status  = "Sent"
        Subject = $Subject
        To      = $To
    }
}

$result | ConvertTo-Json
