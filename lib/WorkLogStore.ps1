# lib/WorkLogStore.ps1
# Crash-safe atomic auto-save, weekly Markdown storage, rolling snapshots,
# Notepad++ raw-paste importer, token-free ticket cache, and pending AI drafts.

$script:UnlinkedTicketLabel = "Unlinked (Let AI Match)"
$script:InternalTicketLabel = "Internal / Admin (No Ticket)"

function Initialize-LocalDataPaths {
    param([string]$BaseDir)

    $DataRoot     = Join-Path $BaseDir "local_data"
    $WorkLogsDir  = Join-Path $DataRoot "worklogs"
    $SnapshotsDir = Join-Path $WorkLogsDir ".snapshots"
    $AiCacheDir   = Join-Path $DataRoot "ai_cache"

    foreach ($Dir in @($DataRoot, $WorkLogsDir, $SnapshotsDir, $AiCacheDir)) {
        if (-not (Test-Path -LiteralPath $Dir)) {
            New-Item -ItemType Directory -Path $Dir -Force | Out-Null
        }
    }

    return [PSCustomObject]@{
        BaseDir           = $BaseDir
        DataRoot          = $DataRoot
        WorkLogsDir       = $WorkLogsDir
        SnapshotsDir      = $SnapshotsDir
        AiCacheDir        = $AiCacheDir
        ConfigPath        = Join-Path $DataRoot "config.json"
        ConfigExamplePath = Join-Path $BaseDir "config.example.json"
        TicketCachePath   = Join-Path $DataRoot "ticket_cache.json"
        LlamaLogPath      = Join-Path $DataRoot "llama_server.log"
    }
}

function Get-WeekInfoFromDate {
    param([datetime]$Date = [datetime]::Today)

    $DayDate = $Date.Date
    $Offset = if ($DayDate.DayOfWeek -eq [System.DayOfWeek]::Sunday) { 6 } else { [int]$DayDate.DayOfWeek - 1 }
    $Monday = $DayDate.AddDays(-$Offset).Date

    # Exact ISO 8601 week calculation (works identically in PS 5.1 and PS 7+)
    $Thursday = $Monday.AddDays(3)
    $IsoYear  = $Thursday.Year
    $IsoWeek  = [int]([math]::Floor(($Thursday.DayOfYear - 1) / 7) + 1)
    $WeekKey  = "{0:D4}-W{1:D2}" -f $IsoYear, $IsoWeek

    $DayNames = @("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")
    $DayDates = [ordered]@{}
    for ($i = 0; $i -lt 7; $i++) {
        $DayDates[$DayNames[$i]] = $Monday.AddDays($i)
    }

    return [PSCustomObject]@{
        Monday   = $Monday
        Sunday   = $Monday.AddDays(6)
        WeekKey  = $WeekKey
        DayNames = $DayNames
        DayDates = $DayDates
    }
}

function Get-WorkLogFilePath {
    param(
        [PSCustomObject]$Paths,
        [string]$WeekKey
    )
    return (Join-Path $Paths.WorkLogsDir "$WeekKey.md")
}

function Get-Sha256Hex {
    param([string]$Text)
    $Sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $Bytes = [System.Text.Encoding]::UTF8.GetBytes($Text)
        $Hash  = $Sha.ComputeHash($Bytes)
        return ([System.BitConverter]::ToString($Hash).Replace("-", "").ToLowerInvariant())
    } finally {
        $Sha.Dispose()
    }
}

function ConvertTo-NormalizedHHmm {
    param([string]$InputText)

    if ([string]::IsNullOrWhiteSpace($InputText)) { return "" }
    $Trimmed = $InputText.Trim()

    if ($Trimmed -match '^(\d{1,2}):(\d{2})$') {
        $H = [int]$Matches[1]; $M = [int]$Matches[2]
        if ($H -ge 0 -and $H -le 23 -and $M -ge 0 -and $M -le 59) {
            return ("{0:D2}:{1:D2}" -f $H, $M)
        }
        return $null
    }

    if ($Trimmed -match '^(\d{3,4})$') {
        $Digits = $Matches[1].PadLeft(4, '0')
        $H = [int]$Digits.Substring(0, 2)
        $M = [int]$Digits.Substring(2, 2)
        if ($H -ge 0 -and $H -le 23 -and $M -ge 0 -and $M -le 59) {
            return ("{0:D2}:{1:D2}" -f $H, $M)
        }
        return $null
    }

    return $null
}

function Parse-TicketSelectorText {
    param([string]$Text)

    $Trimmed = if ($null -eq $Text) { "" } else { $Text.Trim() }

    if ([string]::IsNullOrWhiteSpace($Trimmed) -or $Trimmed -match '^(?i)unlinked' -or $Trimmed -eq $script:UnlinkedTicketLabel) {
        return [PSCustomObject]@{
            Kind     = "Unlinked"
            TicketID = $null
            Label    = $script:UnlinkedTicketLabel
        }
    }

    if ($Trimmed -match '#(-?\d+)') {
        return [PSCustomObject]@{
            Kind     = "Ticket"
            TicketID = [int]$Matches[1]
            Label    = $Trimmed
        }
    }

    if ($Trimmed -match '^(-?\d+)\s*[\|\-]') {
        return [PSCustomObject]@{
            Kind     = "Ticket"
            TicketID = [int]$Matches[1]
            Label    = $Trimmed
        }
    }

    if ($Trimmed -match '^(?i)internal' -or $Trimmed -eq $script:InternalTicketLabel) {
        return [PSCustomObject]@{
            Kind     = "Internal"
            TicketID = $null
            Label    = $script:InternalTicketLabel
        }
    }

    return [PSCustomObject]@{
        Kind     = "Unlinked"
        TicketID = $null
        Label    = $Trimmed
    }
}

function New-WorkLogBlock {
    param(
        [string]$TicketText = "",
        [string]$StartTime  = "",
        [string]$Notes      = "",
        [string]$EndTime    = ""
    )

    if ([string]::IsNullOrWhiteSpace($TicketText)) {
        $TicketText = $script:UnlinkedTicketLabel
    }

    return [PSCustomObject]@{
        Id         = [guid]::NewGuid().ToString("N")
        TicketText = $TicketText
        StartTime  = $StartTime
        Notes      = if ($null -eq $Notes) { "" } else { $Notes }
        EndTime    = $EndTime
    }
}

function Write-FileAtomic {
    param(
        [string]$Path,
        [string]$Content
    )

    $ParentDir = Split-Path -Parent $Path
    if (-not (Test-Path -LiteralPath $ParentDir)) {
        New-Item -ItemType Directory -Path $ParentDir -Force | Out-Null
    }

    $TmpPath = "$Path.tmp"
    $BakPath = "$Path.bak"
    $Utf8NoBom = New-Object System.Text.UTF8Encoding($false)

    $Fs = $null
    $Sw = $null
    try {
        $Fs = New-Object System.IO.FileStream($TmpPath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
        $Sw = New-Object System.IO.StreamWriter($Fs, $Utf8NoBom)
        $Sw.Write($Content)
        $Sw.Flush()
        $Fs.Flush($true)
    } finally {
        if ($null -ne $Sw) { $Sw.Dispose() }
        elseif ($null -ne $Fs) { $Fs.Dispose() }
    }

    if (Test-Path -LiteralPath $Path) {
        [System.IO.File]::Replace($TmpPath, $Path, $BakPath, $true)
    } else {
        [System.IO.File]::Move($TmpPath, $Path)
    }
}

function Restore-WorkLogIfNeeded {
    param([string]$FilePath)

    $NeedsRecovery = (-not (Test-Path -LiteralPath $FilePath)) -or ((Get-Item -LiteralPath $FilePath).Length -eq 0)
    if (-not $NeedsRecovery) { return $null }

    $Candidates = @(@("$FilePath.tmp", "$FilePath.bak") | Where-Object {
        (Test-Path -LiteralPath $_) -and ((Get-Item -LiteralPath $_).Length -gt 0)
    } | Sort-Object { (Get-Item -LiteralPath $_).LastWriteTimeUtc } -Descending)

    if ($Candidates.Count -gt 0) {
        $Source = $Candidates[0]
        Copy-Item -LiteralPath $Source -Destination $FilePath -Force
        return "Recovered work log from $(Split-Path -Leaf $Source)"
    }
    return $null
}

function ConvertTo-WeekWorkLogMarkdown {
    param(
        [PSCustomObject]$WeekInfo,
        [hashtable]$DaysBlocks
    )

    $Sb = New-Object System.Text.StringBuilder
    [void]$Sb.AppendLine("# Halo Work Log - $($WeekInfo.WeekKey)")
    [void]$Sb.AppendLine("")

    foreach ($Day in $WeekInfo.DayNames) {
        $DateStr = $WeekInfo.DayDates[$Day].ToString("yyyy-MM-dd")
        [void]$Sb.AppendLine("## $Day $DateStr")
        [void]$Sb.AppendLine("")

        $Blocks = $DaysBlocks[$Day]
        if ($null -ne $Blocks) {
            foreach ($Block in $Blocks) {
                $TicketClean = if ([string]::IsNullOrWhiteSpace($Block.TicketText)) { $script:UnlinkedTicketLabel } else { $Block.TicketText.Trim() }
                $StartClean  = if ($null -eq $Block.StartTime) { "" } else { $Block.StartTime.Trim() }
                $EndClean    = if ($null -eq $Block.EndTime) { "" } else { $Block.EndTime.Trim() }
                $NotesClean  = if ($null -eq $Block.Notes) { "" } else { $Block.Notes -replace "`r`n", "`n" }

                [void]$Sb.AppendLine("<!-- block -->")
                [void]$Sb.AppendLine("[$TicketClean]")
                [void]$Sb.AppendLine("Start: $StartClean")
                if (-not [string]::IsNullOrEmpty($NotesClean)) {
                    foreach ($NoteLine in ($NotesClean -split "`n")) {
                        [void]$Sb.AppendLine($NoteLine)
                    }
                }
                [void]$Sb.AppendLine("End: $EndClean")
                [void]$Sb.AppendLine("")
            }
        }
    }

    return $Sb.ToString()
}

function ConvertFrom-WeekWorkLogMarkdown {
    param(
        [string]$Markdown,
        [string[]]$DayNames = @("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")
    )

    $DaysBlocks = [ordered]@{}
    foreach ($Day in $DayNames) {
        $DaysBlocks[$Day] = New-Object System.Collections.Generic.List[object]
    }

    if ([string]::IsNullOrWhiteSpace($Markdown)) {
        return $DaysBlocks
    }

    $Normalized = $Markdown -replace "`r`n", "`n"
    $Lines = $Normalized -split "`n"

    $CurrentDay = $null
    $InBlock = $false
    $BlockLines = New-Object System.Collections.Generic.List[string]

    $FlushBlock = {
        param($DayKey, $RawLines)
        if ([string]::IsNullOrEmpty($DayKey) -or $RawLines.Count -eq 0) { return }

        # Trim trailing blank lines from block
        while ($RawLines.Count -gt 0 -and [string]::IsNullOrWhiteSpace($RawLines[$RawLines.Count - 1])) {
            $RawLines.RemoveAt($RawLines.Count - 1)
        }
        if ($RawLines.Count -eq 0) { return }

        $Idx = 0
        $TicketText = $script:UnlinkedTicketLabel
        if ($RawLines[$Idx] -match '^\s*\[(.+)\]\s*$') {
            $TicketText = $Matches[1].Trim()
            $Idx++
        }

        $StartTime = ""
        if ($Idx -lt $RawLines.Count) {
            if ($RawLines[$Idx] -match '^\s*Start:\s*(.*)$') {
                $StartTime = $Matches[1].Trim()
                $Idx++
            } elseif ($null -ne (ConvertTo-NormalizedHHmm -InputText $RawLines[$Idx])) {
                $StartTime = ConvertTo-NormalizedHHmm -InputText $RawLines[$Idx]
                $Idx++
            }
        }

        $EndIdx = $RawLines.Count - 1
        $EndTime = ""
        if ($EndIdx -ge $Idx) {
            if ($RawLines[$EndIdx] -match '^\s*End:\s*(.*)$') {
                $EndTime = $Matches[1].Trim()
                $EndIdx--
            } elseif ($EndIdx -gt $Idx -and $null -ne (ConvertTo-NormalizedHHmm -InputText $RawLines[$EndIdx])) {
                $EndTime = ConvertTo-NormalizedHHmm -InputText $RawLines[$EndIdx]
                $EndIdx--
            }
        }

        $NoteList = New-Object System.Collections.Generic.List[string]
        for ($k = $Idx; $k -le $EndIdx; $k++) {
            $NoteList.Add($RawLines[$k])
        }
        $NotesText = ($NoteList.ToArray() -join "`r`n")

        $DaysBlocks[$DayKey].Add((New-WorkLogBlock -TicketText $TicketText -StartTime $StartTime -Notes $NotesText -EndTime $EndTime))
    }

    foreach ($Line in $Lines) {
        if ($Line -match '^##\s+(Mon|Tue|Wed|Thu|Fri|Sat|Sun)\b') {
            if ($InBlock) {
                & $FlushBlock $CurrentDay $BlockLines
                $BlockLines.Clear()
                $InBlock = $false
            }
            $CurrentDay = $Matches[1]
            continue
        }

        if ($Line.Trim() -eq "<!-- block -->") {
            if ($InBlock) {
                & $FlushBlock $CurrentDay $BlockLines
                $BlockLines.Clear()
            }
            $InBlock = $true
            continue
        }

        if ($InBlock -and $null -ne $CurrentDay) {
            $BlockLines.Add($Line)
        }
    }

    if ($InBlock) {
        & $FlushBlock $CurrentDay $BlockLines
    }

    return $DaysBlocks
}

function Read-WeekWorkLog {
    param(
        [PSCustomObject]$Paths,
        [PSCustomObject]$WeekInfo
    )

    $FilePath = Get-WorkLogFilePath -Paths $Paths -WeekKey $WeekInfo.WeekKey
    $RecoveryMsg = Restore-WorkLogIfNeeded -FilePath $FilePath

    $Content = ""
    if (Test-Path -LiteralPath $FilePath) {
        $Content = [System.IO.File]::ReadAllText($FilePath, [System.Text.Encoding]::UTF8)
    }

    $DaysBlocks = ConvertFrom-WeekWorkLogMarkdown -Markdown $Content -DayNames $WeekInfo.DayNames

    return [PSCustomObject]@{
        FilePath        = $FilePath
        DaysBlocks      = $DaysBlocks
        RecoveryMessage = $RecoveryMsg
    }
}

function Save-WorkLogSnapshot {
    param(
        [PSCustomObject]$Paths,
        [string]$WeekKey,
        [string]$Content,
        [string]$Reason = "hourly",
        [int]$MaxSnapshots = 50
    )

    $WeekSnapDir = Join-Path $Paths.SnapshotsDir $WeekKey
    if (-not (Test-Path -LiteralPath $WeekSnapDir)) {
        New-Item -ItemType Directory -Path $WeekSnapDir -Force | Out-Null
    }

    $Existing = @(Get-ChildItem -LiteralPath $WeekSnapDir -Filter "*.md" -ErrorAction SilentlyContinue | Sort-Object LastWriteTimeUtc -Descending)

    if ($Reason -eq "hourly" -and $Existing.Count -gt 0) {
        $Latest = $Existing[0]
        $AgeMins = ([datetime]::UtcNow - $Latest.LastWriteTimeUtc).TotalMinutes
        if ($AgeMins -lt 60) { return }

        $LatestContent = [System.IO.File]::ReadAllText($Latest.FullName, [System.Text.Encoding]::UTF8)
        if ((Get-Sha256Hex -Text $LatestContent) -eq (Get-Sha256Hex -Text $Content)) {
            return
        }
    }

    $Stamp = [datetime]::Now.ToString("yyyy-MM-dd_HHmmss")
    $SafeReason = ($Reason -replace '[^a-zA-Z0-9\-_]', '')
    $SnapFile = Join-Path $WeekSnapDir "${Stamp}_${SafeReason}.md"
    Write-FileAtomic -Path $SnapFile -Content $Content

    # Clean up .bak created if any, and prune oldest beyond MaxSnapshots
    $AllSnaps = @(Get-ChildItem -LiteralPath $WeekSnapDir -Filter "*.md" -ErrorAction SilentlyContinue | Sort-Object LastWriteTimeUtc -Descending)
    if ($AllSnaps.Count -gt $MaxSnapshots) {
        for ($i = $MaxSnapshots; $i -lt $AllSnaps.Count; $i++) {
            Remove-Item -LiteralPath $AllSnaps[$i].FullName -Force -ErrorAction SilentlyContinue
        }
    }
}

function Save-WeekWorkLog {
    param(
        [PSCustomObject]$Paths,
        [PSCustomObject]$WeekInfo,
        [hashtable]$DaysBlocks,
        [string]$SnapshotReason = "hourly"
    )

    $FilePath = Get-WorkLogFilePath -Paths $Paths -WeekKey $WeekInfo.WeekKey
    $Markdown = ConvertTo-WeekWorkLogMarkdown -WeekInfo $WeekInfo -DaysBlocks $DaysBlocks

    Write-FileAtomic -Path $FilePath -Content $Markdown
    Save-WorkLogSnapshot -Paths $Paths -WeekKey $WeekInfo.WeekKey -Content $Markdown -Reason $SnapshotReason

    return [PSCustomObject]@{
        FilePath  = $FilePath
        SavedAt   = [datetime]::Now
        ByteCount = [System.Text.Encoding]::UTF8.GetByteCount($Markdown)
    }
}

function ConvertFrom-RawNotepadLog {
    param([string]$RawText)

    $Blocks = New-Object System.Collections.Generic.List[object]
    if ([string]::IsNullOrWhiteSpace($RawText)) { return $Blocks }

    $Normalized = $RawText -replace "`r`n", "`n"
    $Lines = $Normalized -split "`n"

    # Collect timestamp markers and the lines following each timestamp
    $Segments = New-Object System.Collections.Generic.List[object]
    $CurrentTime = $null
    $CurrentTag  = ""
    $CurrentLines = New-Object System.Collections.Generic.List[string]

    foreach ($Line in $Lines) {
        if ($Line -match '^\s*(?<time>(?:[01]?\d|2[0-3]):?[0-5]\d)\s*(?:\[(?<tag>[^\]]+)\])?\s*$') {
            $NormTime = ConvertTo-NormalizedHHmm -InputText $Matches['time']
            if ($null -ne $NormTime) {
                if ($null -ne $CurrentTime) {
                    $Segments.Add([PSCustomObject]@{
                        Time  = $CurrentTime
                        Tag   = $CurrentTag
                        Lines = @($CurrentLines.ToArray())
                    })
                    $CurrentLines.Clear()
                }
                $CurrentTime = $NormTime
                $CurrentTag  = if ($Matches['tag']) { $Matches['tag'].Trim() } else { "" }
                continue
            }
        }

        if ($null -ne $CurrentTime) {
            $CurrentLines.Add($Line)
        }
    }

    if ($null -ne $CurrentTime) {
        $Segments.Add([PSCustomObject]@{
            Time  = $CurrentTime
            Tag   = $CurrentTag
            Lines = @($CurrentLines.ToArray())
        })
    }

    for ($i = 0; $i -lt $Segments.Count; $i++) {
        $Seg = $Segments[$i]
        $Body = ($Seg.Lines -join "`r`n").Trim()

        # Trailing timestamp with empty body acts purely as EndTime for previous segment
        if ([string]::IsNullOrWhiteSpace($Body) -and [string]::IsNullOrWhiteSpace($Seg.Tag) -and $i -eq ($Segments.Count - 1)) {
            continue
        }

        # Skip pure break / lunch entries automatically
        if ($Seg.Tag -match '^(?i)break$' -or ($Body -match '^(?i)(break|lunch|lunch\s+break|coffee|coffee\s+break|dinner|afk|brb)\s*$' -and [string]::IsNullOrWhiteSpace($Seg.Tag))) {
            continue
        }

        $EndTime = if (($i + 1) -lt $Segments.Count) { $Segments[$i + 1].Time } else { "" }
        $TicketText = if (-not [string]::IsNullOrWhiteSpace($Seg.Tag)) { $Seg.Tag } else { $script:UnlinkedTicketLabel }

        if (-not [string]::IsNullOrWhiteSpace($Body) -or $TicketText -ne $script:UnlinkedTicketLabel) {
            $Blocks.Add((New-WorkLogBlock -TicketText $TicketText -StartTime $Seg.Time -Notes $Body -EndTime $EndTime))
        }
    }

    return $Blocks
}

function Format-TicketDisplayLabel {
    param(
        [int]$TicketID,
        [string]$ClientName,
        [string]$Project,
        [string]$TicketSummary
    )
    $Client  = if ([string]::IsNullOrWhiteSpace($ClientName)) { "Unassigned" } else { $ClientName.Trim() }
    $Summary = if ([string]::IsNullOrWhiteSpace($TicketSummary)) { "" } else { $TicketSummary.Trim() }
    $Proj    = if ([string]::IsNullOrWhiteSpace($Project) -or $Project.Trim() -eq "None") { "" } else { $Project.Trim() }

    if (-not [string]::IsNullOrEmpty($Proj)) {
        return "#$TicketID | $Client | $Proj | $Summary"
    }
    return "#$TicketID | $Client | $Summary"
}

function Save-TicketCache {
    param(
        [PSCustomObject]$Paths,
        [System.Collections.IEnumerable]$GridRows
    )

    $TicketList = New-Object System.Collections.Generic.List[object]
    foreach ($Row in $GridRows) {
        $Client = if ($Row.ClientName) { [string]$Row.ClientName } else { "Unassigned" }
        $Summary = if ($Row.TicketSummary) { [string]$Row.TicketSummary } else { "" }
        $Project = if ($Row.Project) { [string]$Row.Project } else { "None" }
        $Type    = if ($Row.TicketType) { [string]$Row.TicketType } else { "" }

        $Label = Format-TicketDisplayLabel -TicketID ([int]$Row.TicketID) -ClientName $Client -Project $Project -TicketSummary $Summary
        $TicketList.Add([PSCustomObject]@{
            TicketID      = [int]$Row.TicketID
            TicketType    = $Type
            ClientName    = $Client
            Project       = $Project
            TicketSummary = $Summary
            DisplayLabel  = $Label
        })
    }

    $CacheObj = [PSCustomObject]@{
        LastSyncedUtc = [datetime]::UtcNow.ToString("o")
        Tickets       = @($TicketList.ToArray())
    }

    $Json = $CacheObj | ConvertTo-Json -Depth 5
    Write-FileAtomic -Path $Paths.TicketCachePath -Content $Json
    return $CacheObj
}

function Get-TicketCache {
    param([PSCustomObject]$Paths)

    $BuildDefaultQuickTimeTickets = {
        $List = New-Object System.Collections.Generic.List[object]
        foreach ($QT in @(
            @{ ID = -101; Summary = "Admin" },
            @{ ID = -102; Summary = "Internal Meeting" }
        )) {
            $List.Add([PSCustomObject]@{
                TicketID      = $QT.ID
                TicketType    = "Quick Time"
                ClientName    = "00 - Internal (Quick Time)"
                Project       = "Timesheet"
                TicketSummary = $QT.Summary
                DisplayLabel  = (Format-TicketDisplayLabel -TicketID $QT.ID -ClientName "00 - Internal (Quick Time)" -Project "Timesheet" -TicketSummary $QT.Summary)
            })
        }
        return @($List.ToArray())
    }

    if (-not (Test-Path -LiteralPath $Paths.TicketCachePath)) {
        return [PSCustomObject]@{
            LastSyncedUtc = $null
            Tickets       = (& $BuildDefaultQuickTimeTickets)
        }
    }

    try {
        $Raw = [System.IO.File]::ReadAllText($Paths.TicketCachePath, [System.Text.Encoding]::UTF8)
        $Obj = $Raw | ConvertFrom-Json
        $Tickets = if ($null -ne $Obj.Tickets) { @($Obj.Tickets) } else { @() }
        $TicketList = New-Object System.Collections.Generic.List[object]
        $HasId = @{}
        foreach ($T in $Tickets) {
            $Tid = [int]$T.TicketID
            $HasId[$Tid] = $true
            $T.DisplayLabel = Format-TicketDisplayLabel -TicketID $Tid -ClientName ([string]$T.ClientName) -Project ([string]$T.Project) -TicketSummary ([string]$T.TicketSummary)
            $TicketList.Add($T)
        }
        # Ensure built-in Quick Time categories (-101 Admin, -102 Internal Meeting) are always available offline
        foreach ($QtObj in (& $BuildDefaultQuickTimeTickets)) {
            if (-not $HasId.ContainsKey([int]$QtObj.TicketID)) {
                $TicketList.Insert(0, $QtObj)
            }
        }
        return [PSCustomObject]@{
            LastSyncedUtc = $Obj.LastSyncedUtc
            Tickets       = @($TicketList.ToArray())
        }
    } catch {
        return [PSCustomObject]@{
            LastSyncedUtc = $null
            Tickets       = (& $BuildDefaultQuickTimeTickets)
        }
    }
}

function Get-PendingDraftPath {
    param([PSCustomObject]$Paths, [string]$WeekKey)
    return (Join-Path $Paths.AiCacheDir "${WeekKey}_pending_draft.json")
}

function Save-PendingAiDraft {
    param(
        [PSCustomObject]$Paths,
        [string]$WeekKey,
        [array]$Entries
    )

    $DraftObj = [PSCustomObject]@{
        WeekKey  = $WeekKey
        SavedUtc = [datetime]::UtcNow.ToString("o")
        Entries  = @($Entries)
    }
    $Path = Get-PendingDraftPath -Paths $Paths -WeekKey $WeekKey
    Write-FileAtomic -Path $Path -Content ($DraftObj | ConvertTo-Json -Depth 6)
    return $Path
}

function Get-PendingAiDraft {
    param(
        [PSCustomObject]$Paths,
        [string]$WeekKey
    )

    $Path = Get-PendingDraftPath -Paths $Paths -WeekKey $WeekKey
    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    try {
        $Raw = [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
        $Obj = $Raw | ConvertFrom-Json
        if ($null -eq $Obj -or $null -eq $Obj.Entries -or @($Obj.Entries).Count -eq 0) { return $null }
        return $Obj
    } catch {
        return $null
    }
}

function Clear-PendingAiDraft {
    param(
        [PSCustomObject]$Paths,
        [string]$WeekKey
    )
    $Path = Get-PendingDraftPath -Paths $Paths -WeekKey $WeekKey
    if (Test-Path -LiteralPath $Path) {
        Remove-Item -LiteralPath $Path -Force -ErrorAction SilentlyContinue
    }
}
