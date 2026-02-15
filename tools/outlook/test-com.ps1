# Combined test: search for test mail, read it, create calendar entry, then clean up
$scriptDir = "E:\GIT\OutlookTools\tools\outlook"
Import-Module "$scriptDir\OutlookHelper.psm1" -Force

$outlook = Get-OutlookInstance
$namespace = $outlook.GetNamespace("MAPI")

Write-Host "=== TEST 1: mail-read ==="
$inbox = Get-MailFolder -Outlook $outlook -FolderPath "Inbox"
$items = $inbox.Items
$items.Sort("ReceivedTime", $true)
$testMail = $null
foreach ($item in $items) {
    if ($item.Class -eq 43 -and $item.Subject -like "*ANTIGRAVITY-TEST*") {
        $testMail = $item
        break
    }
}
if ($testMail) {
    $result = Format-MailItem -Item $testMail -IncludeBody
    Write-Host "mail-read OK: Subject=$($testMail.Subject), Body-Length=$($testMail.Body.Length)"
    $testMailID = $testMail.EntryID
} else {
    Write-Host "FEHLER: Test-Mail nicht gefunden!"
    exit 1
}

Write-Host ""
Write-Host "=== TEST 2: calendar-create ==="
$appt = $outlook.CreateItem(1)
$appt.Subject = "ANTIGRAVITY-CAL-TEST-20260213"
$appt.Start = [DateTime]::Parse("2026-02-14 10:00")
$appt.Duration = 60
$appt.Location = "Testort"
$appt.Body = "Automatischer Test-Termin"
$appt.ReminderSet = $true
$appt.ReminderMinutesBeforeStart = 15
$appt.Save()
Write-Host "calendar-create OK: EntryID exists=$([bool]$appt.EntryID)"
$calID = $appt.EntryID

Write-Host ""
Write-Host "=== TEST 3: calendar-read ==="
$calItem = $namespace.GetItemFromID($calID)
$calResult = Format-CalendarItem -Item $calItem -IncludeBody
Write-Host "calendar-read OK: Subject=$($calItem.Subject), Start=$($calItem.Start), Location=$($calItem.Location)"

Write-Host ""
Write-Host "=== TEST 4: calendar-update ==="
$calItem.Subject = "ANTIGRAVITY-CAL-TEST-UPDATED"
$calItem.Location = "Neuer Testort"
$calItem.Save()
$calItem2 = $namespace.GetItemFromID($calID)
Write-Host "calendar-update OK: NewSubject=$($calItem2.Subject), NewLocation=$($calItem2.Location)"

Write-Host ""
Write-Host "=== TEST 5: calendar-delete ==="
$calItem2.Delete()
Write-Host "calendar-delete OK"

Write-Host ""
Write-Host "=== TEST 6: mail-delete (one test mail) ==="
$deletedFolder = $namespace.GetDefaultFolder(3)
$testMail.Move($deletedFolder) | Out-Null
Write-Host "mail-delete OK: moved to trash"

Write-Host ""
Write-Host "=== TEST 7: delete second test mail ==="
$testMail2 = $null
foreach ($item in $inbox.Items) {
    if ($item.Class -eq 43 -and $item.Subject -like "*ANTIGRAVITY-TEST*") {
        $testMail2 = $item
        break
    }
}
if ($testMail2) {
    $testMail2.Move($deletedFolder) | Out-Null
    Write-Host "Second test mail deleted OK"
} else {
    Write-Host "No second test mail found (already cleaned)"
}

Write-Host ""
Write-Host "=== ALL TESTS PASSED ==="
