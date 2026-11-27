# lib/TimeAggregator.ps1
# Deterministic time calculation, sum-then-ceiling-0.25h rounding, and Smart Reconcile against HaloPSA.

function Get-MinutesSinceMidnight {
    param([string]$NormalizedHHmm)
    if ([string]::IsNullOrWhiteSpace($NormalizedHHmm)) { return $null }
    if ($NormalizedHHmm -match '^(\d{2}):(\d{2})$') {
        return ([int]$Matches[1] * 60 + [int]$Matches[2])
    }
    return $null
}

function Get-BlockDurationMinutes {
    param(
        [string]$StartTime,
        [string]$EndTime
    )

    $NormStart = ConvertTo-NormalizedHHmm -InputText $StartTime
    $NormEnd   = ConvertTo-NormalizedHHmm -InputText $EndTime

    if ($null -eq $NormStart -or $null -eq $NormEnd) {
        return -2  # Invalid time syntax
    }
    if ([string]::IsNullOrEmpty($NormStart) -or [string]::IsNullOrEmpty($NormEnd)) {
        return $null  # In progress / missing start or end
    }

    $StartMins = Get-MinutesSinceMidnight -NormalizedHHmm $NormStart
    $EndMins   = Get-MinutesSinceMidnight -NormalizedHHmm $NormEnd
    $Diff = $EndMins - $StartMins
    if ($Diff -le 0) {
        return -1  # End <= Start
    }
    return [int]$Diff
}

function ConvertTo-RoundedQuarterHours {
    param([int]$TotalMinutes)
    if ($TotalMinutes -le 0) { return [decimal]0 }
    return ([decimal]([math]::Ceiling([decimal]$TotalMinutes / [decimal]15) * [decimal]0.25))
}

function Format-DurationBadge {
    param(
        [string]$StartTime,
        [string]$EndTime
    )
    $Mins = Get-BlockDurationMinutes -StartTime $StartTime -EndTime $EndTime
    if ($null -eq $Mins) {
        if ([string]::IsNullOrWhiteSpace($StartTime)) { return "(no time)" }
        return "(in progress)"
    }
    if ($Mins -eq -2) { return "(invalid time)" }
    if ($Mins -eq -1) { return "(end <= start)" }

    $RawHrs = [math]::Round($Mins / 60.0, 2)
    $Rounded = ConvertTo-RoundedQuarterHours -TotalMinutes $Mins
    if ($RawHrs -ne [double]$Rounded) {
        return ("{0}m -> {1:N2}h" -f $Mins, [double]$Rounded)
    }
    return ("{0}m ({1:N2}h)" -f $Mins, [double]$Rounded)
}

function Get-DaySummaryMetrics {
    param([System.Collections.IEnumerable]$Blocks)

    $CompletedBlocks = 0
    $OpenBlocks      = 0
    $InvalidBlocks   = 0
    $UnlinkedCount   = 0
    $OverlapCount    = 0
    $TotalRawMinutes = 0
    $TicketMinutes   = [ordered]@{}
    $Intervals       = New-Object System.Collections.Generic.List[object]

    if ($null -ne $Blocks) {
        foreach ($Block in $Blocks) {
            $ParsedTicket = Parse-TicketSelectorText -Text $Block.TicketText
            $HasAnyContent = (-not [string]::IsNullOrWhiteSpace($Block.Notes)) -or ($ParsedTicket.Kind -ne "Unlinked")
            $Mins = Get-BlockDurationMinutes -StartTime $Block.StartTime -EndTime $Block.EndTime

            if (-not $HasAnyContent -and $null -eq $Mins) {
                continue
            }

            if ($ParsedTicket.Kind -eq "Unlinked") {
                $UnlinkedCount++
            }

            if ($null -eq $Mins) {
                $OpenBlocks++
            } elseif ($Mins -lt 0) {
                $InvalidBlocks++
            } else {
                $CompletedBlocks++
                $TotalRawMinutes += $Mins
                $NormStart = ConvertTo-NormalizedHHmm -InputText $Block.StartTime
                $NormEnd   = ConvertTo-NormalizedHHmm -InputText $Block.EndTime
                $Intervals.Add([PSCustomObject]@{
                    StartMins = (Get-MinutesSinceMidnight -NormalizedHHmm $NormStart)
                    EndMins   = (Get-MinutesSinceMidnight -NormalizedHHmm $NormEnd)
                })
                $GroupKey = if ($ParsedTicket.Kind -eq "Ticket") { "#$($ParsedTicket.TicketID)" } elseif ($ParsedTicket.Kind -eq "Internal") { "Internal" } else { "Unlinked" }
                if (-not $TicketMinutes.Contains($GroupKey)) { $TicketMinutes[$GroupKey] = 0 }
                $TicketMinutes[$GroupKey] += $Mins
            }
        }
    }

    if ($Intervals.Count -gt 1) {
        $SortedIntervals = @($Intervals.ToArray() | Sort-Object StartMins, EndMins)
        $PrevEnd = $SortedIntervals[0].EndMins
        for ($i = 1; $i -lt $SortedIntervals.Count; $i++) {
            if ($SortedIntervals[$i].StartMins -lt $PrevEnd) {
                $OverlapCount++
            }
            if ($SortedIntervals[$i].EndMins -gt $PrevEnd) {
                $PrevEnd = $SortedIntervals[$i].EndMins
            }
        }
    }

    $TotalRoundedHours = [decimal]0
    $BreakdownParts = New-Object System.Collections.Generic.List[string]
    foreach ($Key in $TicketMinutes.Keys) {
        $M = $TicketMinutes[$Key]
        $R = ConvertTo-RoundedQuarterHours -TotalMinutes $M
        $TotalRoundedHours += $R
        $BreakdownParts.Add(("{0}: {1}m ({2:N2}h)" -f $Key, $M, [double]$R))
    }

    return [PSCustomObject]@{
        CompletedBlocks   = $CompletedBlocks
        OpenBlocks        = $OpenBlocks
        InvalidBlocks     = $InvalidBlocks
        UnlinkedCount     = $UnlinkedCount
        OverlapCount      = $OverlapCount
        TotalRawMinutes   = $TotalRawMinutes
        TotalRoundedHours = $TotalRoundedHours
        BreakdownText     = ($BreakdownParts.ToArray() -join "  |  ")
    }
}

function Resolve-SmartReconcile {
    param(
        [decimal]$RoundedHours,
        [decimal]$ExistingHaloHours,
        [bool]$AddOnTop = $false
    )

    if ($AddOnTop -and $ExistingHaloHours -gt 0) {
        $Target = [math]::Round($ExistingHaloHours + $RoundedHours, 2)
        return [PSCustomObject]@{
            TargetHours     = [decimal]$Target
            DeltaHours      = [decimal]$RoundedHours
            ReconcileStatus = ("Add on top (+{0:N2}h)" -f [double]$RoundedHours)
            DefaultChecked  = $true
        }
    }

    if ($RoundedHours -gt $ExistingHaloHours) {
        $RawDelta = [math]::Round($RoundedHours - $ExistingHaloHours, 4)
        # Ensure added delta is always a valid 0.25h block (e.g. Existing 0.02h + Notes 0.50h -> +0.50h, WillSet 0.52h)
        $Delta = [decimal]([math]::Ceiling($RawDelta * [decimal]4) / [decimal]4)
        $Target = [math]::Round($ExistingHaloHours + $Delta, 2)
        $Status = if ($ExistingHaloHours -gt 0) {
            ("Top-up (+{0:N2}h)" -f [double]$Delta)
        } else {
            ("New (+{0:N2}h)" -f [double]$Delta)
        }
        return [PSCustomObject]@{
            TargetHours     = [decimal]$Target
            DeltaHours      = [decimal]$Delta
            ReconcileStatus = $Status
            DefaultChecked  = $true
        }
    }

    return [PSCustomObject]@{
        TargetHours     = [decimal]$ExistingHaloHours
        DeltaHours      = [decimal]0
        ReconcileStatus = "Already Logged"
        DefaultChecked  = $false
    }
}

function Build-WeeklyAggregation {
    param(
        [hashtable]$DaysBlocks,
        [PSCustomObject]$WeekInfo,
        [string[]]$DaysToInclude,
        [array]$TicketCatalog = @(),
        [array]$LoadedGridRows = @(),
        [array]$OriginalData = @()
    )

    if ($null -eq $DaysToInclude -or $DaysToInclude.Count -eq 0) {
        $DaysToInclude = $WeekInfo.DayNames
    }

    # Build quick lookup maps for loaded tickets & existing Halo hours
    $LoadedTicketMap = @{}
    foreach ($Row in $LoadedGridRows) {
        $LoadedTicketMap[[int]$Row.TicketID] = $Row
    }

    $CatalogMap = @{}
    foreach ($T in $TicketCatalog) {
        $CatalogMap[[int]$T.TicketID] = $T
    }

    $OriginalMap = @{}
    foreach ($Orig in $OriginalData) {
        $OriginalMap[[int]$Orig.TicketID] = $Orig
    }

    $LinkedGroupMap   = [ordered]@{}
    $UnlinkedBlocks   = New-Object System.Collections.Generic.List[object]
    $InternalGroupMap = [ordered]@{}
    $IncompleteBlocks = New-Object System.Collections.Generic.List[object]

    foreach ($Day in $DaysToInclude) {
        $Blocks = $DaysBlocks[$Day]
        if ($null -eq $Blocks) { continue }
        $DateStr = $WeekInfo.DayDates[$Day].ToString("yyyy-MM-dd")

        foreach ($Block in $Blocks) {
            $ParsedTicket = Parse-TicketSelectorText -Text $Block.TicketText
            $TrimmedNotes = if ($null -eq $Block.Notes) { "" } else { $Block.Notes.Trim() }
            $Mins = Get-BlockDurationMinutes -StartTime $Block.StartTime -EndTime $Block.EndTime

            # Skip completely empty placeholder blocks
            if ([string]::IsNullOrWhiteSpace($TrimmedNotes) -and $ParsedTicket.Kind -eq "Unlinked" -and $null -eq $Mins) {
                continue
            }

            if ($null -eq $Mins -or $Mins -lt 0) {
                $Reason = if ($null -eq $Mins) { "Missing start or end time" } elseif ($Mins -eq -2) { "Invalid time format ($($Block.StartTime) / $($Block.EndTime))" } else { "End time must be after start time ($($Block.StartTime) -> $($Block.EndTime))" }
                $IncompleteBlocks.Add([PSCustomObject]@{
                    BlockId    = $Block.Id
                    Day        = $Day
                    DateStr    = $DateStr
                    TicketText = $Block.TicketText
                    StartTime  = $Block.StartTime
                    EndTime    = $Block.EndTime
                    Notes      = $TrimmedNotes
                    Reason     = $Reason
                })
                continue
            }

            $NormStart = ConvertTo-NormalizedHHmm -InputText $Block.StartTime
            $NormEnd   = ConvertTo-NormalizedHHmm -InputText $Block.EndTime
            $SegmentText = "[$NormStart-$NormEnd] " + $(if ([string]::IsNullOrWhiteSpace($TrimmedNotes)) { "(No notes entered)" } else { $TrimmedNotes })

            if ($ParsedTicket.Kind -eq "Ticket") {
                $Tid = [int]$ParsedTicket.TicketID
                $Key = "$Day|$Tid"
                if (-not $LinkedGroupMap.Contains($Key)) {
                    $Label = if ($LoadedTicketMap.ContainsKey($Tid)) {
                        $R = $LoadedTicketMap[$Tid]
                        Format-TicketDisplayLabel -TicketID $Tid -ClientName ([string]$R.ClientName) -Project ([string]$R.Project) -TicketSummary ([string]$R.TicketSummary)
                    } elseif ($CatalogMap.ContainsKey($Tid)) {
                        $CatalogMap[$Tid].DisplayLabel
                    } else {
                        $ParsedTicket.Label
                    }

                    $ExistingHrs = [decimal]0
                    if ($OriginalMap.ContainsKey($Tid)) {
                        $Val = 0.0
                        if ([double]::TryParse([string]$OriginalMap[$Tid].$Day, [ref]$Val)) {
                            $ExistingHrs = [decimal]$Val
                        }
                    }

                    $LinkedGroupMap[$Key] = [PSCustomObject]@{
                        GroupKey          = $Key
                        Day               = $Day
                        DateStr           = $DateStr
                        TicketID          = $Tid
                        TicketLabel       = $Label
                        IsInLoadedGrid    = ($LoadedTicketMap.Count -eq 0 -or $LoadedTicketMap.ContainsKey($Tid))
                        GridIsLoaded      = ($LoadedTicketMap.Count -gt 0)
                        TotalMinutes      = 0
                        RoundedHours      = [decimal]0
                        ExistingHaloHours = $ExistingHrs
                        RawSegments       = (New-Object System.Collections.Generic.List[string])
                        RawNotesCombined  = ""
                        AiSummaryNote     = ""
                    }
                }
                $LinkedGroupMap[$Key].TotalMinutes += $Mins
                $LinkedGroupMap[$Key].RawSegments.Add($SegmentText)
            } elseif ($ParsedTicket.Kind -eq "Internal") {
                if (-not $InternalGroupMap.Contains($Day)) {
                    $InternalGroupMap[$Day] = [PSCustomObject]@{
                        Day              = $Day
                        DateStr          = $DateStr
                        TotalMinutes     = 0
                        RoundedHours     = [decimal]0
                        RawSegments      = (New-Object System.Collections.Generic.List[string])
                        RawNotesCombined = ""
                        AiSummaryNote    = ""
                    }
                }
                $InternalGroupMap[$Day].TotalMinutes += $Mins
                $InternalGroupMap[$Day].RawSegments.Add($SegmentText)
            } else {
                $UnlinkedBlocks.Add([PSCustomObject]@{
                    BlockId          = $Block.Id
                    Day              = $Day
                    DateStr          = $DateStr
                    StartTime        = $NormStart
                    EndTime          = $NormEnd
                    DurationMinutes  = $Mins
                    RoundedHours     = (ConvertTo-RoundedQuarterHours -TotalMinutes $Mins)
                    Notes            = $TrimmedNotes
                    RawTicketText    = $Block.TicketText
                    MatchedTicketID  = $null
                    Confidence       = "unmatched"
                    Category         = "ticket"
                    MatchReason      = ""
                    AiSummaryNote    = ""
                })
            }
        }
    }

    $LinkedGroups = New-Object System.Collections.Generic.List[object]
    foreach ($Key in $LinkedGroupMap.Keys) {
        $Grp = $LinkedGroupMap[$Key]
        $Grp.RoundedHours     = ConvertTo-RoundedQuarterHours -TotalMinutes $Grp.TotalMinutes
        $Grp.RawNotesCombined = ($Grp.RawSegments.ToArray() -join "`r`n`r`n")
        $LinkedGroups.Add($Grp)
    }

    $InternalGroups = New-Object System.Collections.Generic.List[object]
    foreach ($Day in $InternalGroupMap.Keys) {
        $Grp = $InternalGroupMap[$Day]
        $Grp.RoundedHours     = ConvertTo-RoundedQuarterHours -TotalMinutes $Grp.TotalMinutes
        $Grp.RawNotesCombined = ($Grp.RawSegments.ToArray() -join "`r`n`r`n")
        $InternalGroups.Add($Grp)
    }

    return [PSCustomObject]@{
        WeekKey          = $WeekInfo.WeekKey
        DaysIncluded     = $DaysToInclude
        GridIsLoaded     = ($LoadedTicketMap.Count -gt 0)
        LinkedGroups     = @($LinkedGroups.ToArray())
        UnlinkedBlocks   = @($UnlinkedBlocks.ToArray())
        InternalGroups   = @($InternalGroups.ToArray())
        IncompleteBlocks = @($IncompleteBlocks.ToArray())
    }
}
