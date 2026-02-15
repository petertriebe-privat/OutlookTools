# OutlookHelper.psm1 - Shared helper module for Outlook COM automation

function Get-OutlookInstance {
    <#
    .SYNOPSIS
        Connects to the running Outlook instance via COM.
    .OUTPUTS
        Outlook.Application COM object
    #>
    try {
        $outlook = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Outlook.Application")
        return $outlook
    }
    catch {
        try {
            $outlook = New-Object -ComObject Outlook.Application
            return $outlook
        }
        catch {
            Write-Error "Outlook ist nicht verfuegbar. Bitte Outlook starten."
            exit 1
        }
    }
}

function Get-MailFolder {
    <#
    .SYNOPSIS
        Gets a mail folder by name or path.
    .PARAMETER Outlook
        Outlook.Application COM object
    .PARAMETER FolderPath
        Folder path like "Inbox", "Inbox/Projekte", "Sent Items", etc.
    #>
    param(
        [Parameter(Mandatory)][object]$Outlook,
        [Parameter(Mandatory)][string]$FolderPath
    )

    $namespace = $Outlook.GetNamespace("MAPI")

    # Map common folder names to OlDefaultFolders enum values
    $defaultFolders = @{
        "Inbox"         = 6   # olFolderInbox
        "Posteingang"   = 6
        "Sent Items"    = 5   # olFolderSentMail
        "Gesendete Elemente" = 5
        "Drafts"        = 16  # olFolderDrafts
        "Entwuerfe"     = 16
        "Deleted Items" = 3   # olFolderDeletedItems
        "Geloeschte Elemente" = 3
        "Outbox"        = 4   # olFolderOutbox
        "Postausgang"   = 4
        "Calendar"      = 9   # olFolderCalendar
        "Kalender"      = 9
        "Junk Email"    = 23  # olFolderJunk
        "Junk-E-Mail"   = 23
    }

    # Check if it's a path with subfolders
    $parts = $FolderPath -split "[/\\]"
    $rootName = $parts[0]

    # Get root folder
    if ($defaultFolders.ContainsKey($rootName)) {
        $folder = $namespace.GetDefaultFolder($defaultFolders[$rootName])
    }
    else {
        # Try to find by name in all stores
        $folder = $null
        foreach ($store in $namespace.Stores) {
            try {
                $rootFolder = $store.GetRootFolder()
                foreach ($f in $rootFolder.Folders) {
                    if ($f.Name -eq $rootName) {
                        $folder = $f
                        break
                    }
                }
                if ($folder) { break }
            }
            catch { continue }
        }
        if (-not $folder) {
            Write-Error "Ordner '$rootName' nicht gefunden."
            exit 1
        }
    }

    # Navigate subfolders
    for ($i = 1; $i -lt $parts.Count; $i++) {
        $subName = $parts[$i]
        $found = $false
        foreach ($sub in $folder.Folders) {
            if ($sub.Name -eq $subName) {
                $folder = $sub
                $found = $true
                break
            }
        }
        if (-not $found) {
            Write-Error "Unterordner '$subName' nicht gefunden in '$($folder.Name)'."
            exit 1
        }
    }

    return $folder
}

function Format-MailItem {
    <#
    .SYNOPSIS
        Converts an Outlook MailItem to a hashtable for JSON output.
    .PARAMETER Item
        Outlook MailItem COM object
    .PARAMETER IncludeBody
        Whether to include the email body (default: false)
    #>
    param(
        [Parameter(Mandatory)][object]$Item,
        [switch]$IncludeBody
    )

    $result = [ordered]@{
        EntryID   = $Item.EntryID
        Subject   = $Item.Subject
        Sender    = $Item.SenderEmailAddress
        SenderName = $Item.SenderName
        To        = $Item.To
        CC        = $Item.CC
        Date      = $Item.ReceivedTime.ToString("yyyy-MM-dd HH:mm:ss")
        IsRead    = [bool]$Item.UnRead -eq $false
    }

    if ($IncludeBody) {
        $result.Body = $Item.Body
        $result.BodyFormat = if ($Item.BodyFormat -eq 2) { "HTML" } else { "Text" }
        
        # Attachments
        $attachments = @()
        foreach ($att in $Item.Attachments) {
            $attachments += @{
                FileName = $att.FileName
                Size     = $att.Size
            }
        }
        $result.Attachments = $attachments
    }

    return $result
}

function Format-CalendarItem {
    <#
    .SYNOPSIS
        Converts an Outlook AppointmentItem to a hashtable for JSON output.
    .PARAMETER Item
        Outlook AppointmentItem COM object
    .PARAMETER IncludeBody
        Whether to include the body (default: false)
    #>
    param(
        [Parameter(Mandatory)][object]$Item,
        [switch]$IncludeBody
    )

    $result = [ordered]@{
        EntryID    = $Item.EntryID
        Subject    = $Item.Subject
        Start      = $Item.Start.ToString("yyyy-MM-dd HH:mm")
        End        = $Item.End.ToString("yyyy-MM-dd HH:mm")
        Duration   = $Item.Duration
        Location   = $Item.Location
        AllDay     = [bool]$Item.AllDayEvent
        IsRecurring = [bool]$Item.IsRecurring
        Organizer  = $Item.Organizer
    }

    if ($IncludeBody) {
        $result.Body = $Item.Body
        
        # Attendees
        $attendees = @()
        foreach ($recip in $Item.Recipients) {
            $attendees += @{
                Name    = $recip.Name
                Address = $recip.Address
                Type    = switch ($recip.Type) {
                    1 { "Required" }
                    2 { "Optional" }
                    3 { "Resource" }
                    default { "Unknown" }
                }
            }
        }
        $result.Attendees = $attendees
        $result.ReminderMinutes = $Item.ReminderMinutesBeforeStart
        $result.Sensitivity = switch ($Item.Sensitivity) {
            0 { "Normal" }
            1 { "Personal" }
            2 { "Private" }
            3 { "Confidential" }
            default { "Normal" }
        }
    }

    return $result
}

Export-ModuleMember -Function Get-OutlookInstance, Get-MailFolder, Format-MailItem, Format-CalendarItem
