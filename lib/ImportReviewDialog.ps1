# lib/ImportReviewDialog.ps1
# Human-in-the-loop WPF Review & Reconciliation modal for AI-summarized work notes.

function Show-MultiLineNoteEditor {
    param(
        [System.Windows.Window]$Owner,
        [string]$Title,
        [string]$HeaderText,
        [string]$InitialNote,
        [string]$RawExcerpt = "",
        [switch]$AllowClear
    )

    [xml]$NoteXAML = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Height="460" Width="620" WindowStartupLocation="CenterScreen" ResizeMode="CanResizeWithGrip">
    <Grid Margin="14">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="120"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <TextBlock Name="HeaderLabel" Grid.Row="0" FontWeight="Bold" FontSize="13" Margin="0,0,0,8" TextWrapping="Wrap"/>

        <DockPanel Grid.Row="1" Margin="0,0,0,10">
            <Label DockPanel.Dock="Top" Content="HaloPSA Time Entry Note:" FontWeight="Bold" Padding="0,0,0,4"/>
            <TextBox Name="NoteEditorBox" AcceptsReturn="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" FontFamily="Consolas" FontSize="12.5" Padding="6"/>
        </DockPanel>

        <Label Name="RawHeader" Grid.Row="2" Content="Source Raw Work Notes (read-only reference):" FontWeight="Bold" Foreground="#555" Padding="0,0,0,4"/>
        <TextBox Name="RawExcerptBox" Grid.Row="3" IsReadOnly="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" Background="#F4F4F4" Foreground="#333" FontFamily="Consolas" FontSize="11.5" Padding="6"/>

        <DockPanel Grid.Row="4" Margin="0,12,0,0" LastChildFill="False">
            <Button Name="ClearNoteBtn" DockPanel.Dock="Left" Content="Clear Note" Width="95" Height="30" Background="#DC3545" Foreground="White" FontWeight="Bold" Visibility="Collapsed"/>
            <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                <Button Name="SaveNoteBtn" Content="Save Note" Width="100" Height="30" Margin="0,0,10,0" Background="#28A745" Foreground="White" FontWeight="Bold" IsDefault="True"/>
                <Button Name="CancelNoteBtn" Content="Cancel" Width="85" Height="30" IsCancel="True"/>
            </StackPanel>
        </DockPanel>
    </Grid>
</Window>
"@

    $Reader = New-Object System.Xml.XmlNodeReader $NoteXAML
    $Dlg = [Windows.Markup.XamlReader]::Load($Reader)
    if ($null -ne $Owner -and $Owner.IsLoaded) { $Dlg.Owner = $Owner }
    $Dlg.Title = $Title

    $Dlg.FindName("HeaderLabel").Text = $HeaderText
    $NoteBox = $Dlg.FindName("NoteEditorBox")
    $NoteBox.Text = if ($null -eq $InitialNote) { "" } else { $InitialNote }

    $ClearNoteBtn = $Dlg.FindName("ClearNoteBtn")
    if ($AllowClear) {
        $ClearNoteBtn.Visibility = "Visible"
        $ClearNoteBtn.Add_Click({
            $NoteBox.Text = ""
            $Dlg.DialogResult = $true
        })
    }

    $RawBox = $Dlg.FindName("RawExcerptBox")
    $RawHdr = $Dlg.FindName("RawHeader")
    if ([string]::IsNullOrWhiteSpace($RawExcerpt)) {
        $RawHdr.Visibility = "Collapsed"
        $RawBox.Visibility = "Collapsed"
        $Dlg.Height = 320
    } else {
        $RawBox.Text = $RawExcerpt
    }

    $Dlg.FindName("SaveNoteBtn").Add_Click({ $Dlg.DialogResult = $true })
    $Dlg.Add_ContentRendered({ $NoteBox.Focus() | Out-Null; $NoteBox.CaretIndex = $NoteBox.Text.Length })

    if ($Dlg.ShowDialog() -eq $true) {
        return $NoteBox.Text
    }
    return $null
}

function Show-ImportReviewDialog {
    param(
        [System.Windows.Window]$Owner,
        [PSCustomObject]$Aggregation,
        [array]$TicketCatalog = @(),
        [array]$LoadedGridRows = @(),
        [array]$OriginalData = @(),
        [int]$CallsMade = 0,
        [int]$CacheHits = 0
    )

    $GridIsLoaded = ($LoadedGridRows.Count -gt 0)

    # Build ticket lookup & selector options (prefer loaded grid tickets when loaded, else cached catalog)
    $TicketChoices  = New-Object System.Collections.Generic.List[object]
    $AvailableIdSet = @{}
    $TicketLabelMap = @{}

    # Leading placeholder option avoids blank/empty-looking ComboBoxes and lets users clear a suggestion to skip
    $TicketChoices.Add([PSCustomObject]@{
        TicketID     = $null
        TicketKey    = ""
        DisplayLabel = "— Select ticket to map (or skip) —"
    })

    if ($GridIsLoaded) {
        foreach ($R in $LoadedGridRows) {
            $Tid = [int]$R.TicketID
            $AvailableIdSet[$Tid] = $true
            $Lbl = Format-TicketDisplayLabel -TicketID $Tid -ClientName ([string]$R.ClientName) -Project ([string]$R.Project) -TicketSummary ([string]$R.TicketSummary)
            $TicketLabelMap[$Tid] = $Lbl
            $TicketChoices.Add([PSCustomObject]@{ TicketID = $Tid; TicketKey = "$Tid"; DisplayLabel = $Lbl })
        }
    } else {
        foreach ($T in $TicketCatalog) {
            $Tid = [int]$T.TicketID
            $AvailableIdSet[$Tid] = $true
            $TicketLabelMap[$Tid] = $T.DisplayLabel
            $TicketChoices.Add([PSCustomObject]@{ TicketID = $Tid; TicketKey = "$Tid"; DisplayLabel = $T.DisplayLabel })
        }
    }

    $NotMappableChoices = @(
        [PSCustomObject]@{ TicketID = $null; TicketKey = ""; DisplayLabel = "(Fix time in Work Notes)" }
    )

    $NewRowChoices = {
        return @($TicketChoices.ToArray())
    }

    $OriginalMap = @{}
    foreach ($Orig in $OriginalData) {
        $OriginalMap[[int]$Orig.TicketID] = $Orig
    }

    $GetExistingHaloHours = {
        param([int]$Tid, [string]$DayKey)
        if ($OriginalMap.ContainsKey($Tid)) {
            $Val = 0.0
            if ([double]::TryParse([string]$OriginalMap[$Tid].$DayKey, [ref]$Val)) {
                return [decimal]$Val
            }
        }
        return [decimal]0
    }

    # Build initial Ready and Attention collections
    $ReadyItems     = New-Object System.Collections.ObjectModel.ObservableCollection[object]
    $AttentionItems = New-Object System.Collections.ObjectModel.ObservableCollection[object]
    $ReadyLookup    = @{}

    $AddOrMergeReady = {
        param(
            [string]$Day,
            [int]$TicketID,
            [string]$Source,
            [int]$Minutes,
            [string]$Note,
            [string]$RawExcerpt
        )

        $Key = "$Day|$TicketID"
        if ($ReadyLookup.ContainsKey($Key)) {
            $ExistingItem = $ReadyLookup[$Key]
            $ExistingItem.RawMinutes += $Minutes
            $ExistingItem.RawDisplay = "$($ExistingItem.RawMinutes)m"
            $ExistingItem.RoundedHours = [double](ConvertTo-RoundedQuarterHours -TotalMinutes $ExistingItem.RawMinutes)
            if (-not [string]::IsNullOrWhiteSpace($Note)) {
                if ([string]::IsNullOrWhiteSpace($ExistingItem.HaloNote)) {
                    $ExistingItem.HaloNote = $Note
                } else {
                    $ExistingItem.HaloNote = ($ExistingItem.HaloNote.TrimEnd() + "`n" + $Note.Trim())
                }
            }
            if (-not [string]::IsNullOrWhiteSpace($RawExcerpt)) {
                $ExistingItem.RawExcerpt = ($ExistingItem.RawExcerpt + "`n---`n" + $RawExcerpt)
            }
            if ($ExistingItem.Source -notmatch [regex]::Escape($Source)) {
                $ExistingItem.Source = "$($ExistingItem.Source) + $Source"
            }
            $Rec = Resolve-SmartReconcile -RoundedHours ([decimal]$ExistingItem.RoundedHours) -ExistingHaloHours ([decimal]$ExistingItem.InHaloHours) -AddOnTop ([bool]$ExistingItem.AddOnTop)
            $ExistingItem.WillSetHours    = [double]$Rec.TargetHours
            $ExistingItem.DeltaHours      = [double]$Rec.DeltaHours
            $ExistingItem.ReconcileStatus = $Rec.ReconcileStatus
            $ExistingItem.IsSelected      = [bool]$Rec.DefaultChecked
            return
        }

        $Rounded = ConvertTo-RoundedQuarterHours -TotalMinutes $Minutes
        $InHalo  = & $GetExistingHaloHours $TicketID $Day
        $Rec     = Resolve-SmartReconcile -RoundedHours $Rounded -ExistingHaloHours $InHalo -AddOnTop $false
        $Lbl     = if ($TicketLabelMap.ContainsKey($TicketID)) { $TicketLabelMap[$TicketID] } else { "#$TicketID" }

        $Row = [PSCustomObject]@{
            IsSelected      = [bool]$Rec.DefaultChecked
            Day             = $Day
            TicketID        = $TicketID
            TicketLabel     = $Lbl
            Source          = $Source
            RawMinutes      = $Minutes
            RawDisplay      = "${Minutes}m"
            RoundedHours    = [double]$Rounded
            InHaloHours     = [double]$InHalo
            AddOnTop        = $false
            CanAddOnTop     = ($InHalo -gt 0)
            WillSetHours    = [double]$Rec.TargetHours
            DeltaHours      = [double]$Rec.DeltaHours
            ReconcileStatus = $Rec.ReconcileStatus
            HaloNote        = if ($null -eq $Note) { "" } else { $Note.Trim() }
            RawExcerpt      = if ($null -eq $RawExcerpt) { "" } else { $RawExcerpt }
        }
        $ReadyLookup[$Key] = $Row
        $ReadyItems.Add($Row)
    }

    # 1. Process Linked Groups (explicitly linked by user in Work Notes)
    foreach ($Grp in $Aggregation.LinkedGroups) {
        if ($GridIsLoaded -and -not $AvailableIdSet.ContainsKey([int]$Grp.TicketID)) {
            $AttentionItems.Add([PSCustomObject]@{
                Day                 = $Grp.Day
                TimeWindow          = "$($Grp.TotalMinutes)m"
                Kind                = "Not in Grid (#$($Grp.TicketID))"
                RawMinutes          = $Grp.TotalMinutes
                RoundedHours        = [double]$Grp.RoundedHours
                Summary             = $Grp.AiSummaryNote
                Reason              = "Ticket #$($Grp.TicketID) is not in your loaded grid. Pick one of your loaded tickets to remap it, or leave skipped."
                RawExcerpt          = $Grp.RawNotesCombined
                CanMap              = $true
                SuggestedTicketID   = $null
                SuggestedConfidence = ""
                AssignTicketKey     = ""
                TicketChoices       = (& $NewRowChoices)
            })
        } else {
            & $AddOrMergeReady $Grp.Day ([int]$Grp.TicketID) "Linked" $Grp.TotalMinutes $Grp.AiSummaryNote $Grp.RawNotesCombined
        }
    }

    # 2. Process Unlinked Blocks — keep ALL AI matches in the bottom review table (pre-selected)
    #    so users can verify/adjust every individual block BEFORE merging into Ready to Apply.
    $HasMatchResolver = ($null -ne (Get-Command -Name "Resolve-UnlinkedAiMatch" -ErrorAction SilentlyContinue))
    $CategoryDisplayMap = @{
        "ticket"           = "Unmatched Ticket"
        "admin"            = "Unmatched (Admin)"
        "internal_meeting" = "Unmatched (Internal Meeting)"
        "peer_support"     = "Unmatched (Peer Support)"
        "training"         = "Unmatched (Training)"
        "break"            = "Break / Non-Work"
    }

    foreach ($Blk in $Aggregation.UnlinkedBlocks) {
        if ($HasMatchResolver) {
            $Resolved = Resolve-UnlinkedAiMatch `
                -MatchedTicketID $Blk.MatchedTicketID `
                -Confidence ([string]$Blk.Confidence) `
                -Category ([string]$Blk.Category) `
                -MatchReason ([string]$Blk.MatchReason) `
                -RawNotes ([string]$Blk.Notes) `
                -CatalogIdSet $AvailableIdSet
            $MatchedId  = $Resolved.MatchedTicketID
            $Confidence = $Resolved.Confidence
            $Category   = $Resolved.Category
            $ReasonBase = $Resolved.MatchReason
        } else {
            $MatchedId = $null
            if ($null -ne $Blk.MatchedTicketID -and "$($Blk.MatchedTicketID)" -match '^-?\d+$') {
                $MatchedId = [int]$Blk.MatchedTicketID
            }
            if ($null -ne $MatchedId -and -not $AvailableIdSet.ContainsKey($MatchedId) -and $MatchedId -gt 0 -and $AvailableIdSet.ContainsKey(-$MatchedId)) {
                $MatchedId = -$MatchedId
            }
            $Confidence = if ([string]::IsNullOrWhiteSpace($Blk.Confidence)) { "unmatched" } else { ([string]$Blk.Confidence).Trim().ToLowerInvariant() }
            $Category   = if ([string]::IsNullOrWhiteSpace($Blk.Category)) { "ticket" } else { ([string]$Blk.Category).Trim().ToLowerInvariant() }
            if ($null -ne $MatchedId -and $MatchedId -gt 0 -and $AvailableIdSet.ContainsKey($MatchedId) -and $Category -ne "break") {
                $Category = "ticket"
            }
            $ReasonBase = if ($null -eq $Blk.MatchReason) { "" } else { ([string]$Blk.MatchReason).Trim() }
        }

        $IsKnownTicket = ($null -ne $MatchedId -and $AvailableIdSet.ContainsKey($MatchedId))
        $SuggestedId   = $null
        $SuggestedConf = ""
        $SuggestedKey  = ""
        $ReasonText    = $ReasonBase

        if ($Category -eq "break") {
            $KindLbl = "Break / Non-Work"
            if ([string]::IsNullOrWhiteSpace($ReasonText)) {
                $ReasonText = "Detected as break / non-work time. Leave skipped, or pick a ticket to map."
            }
        } elseif ($null -ne $MatchedId -and -not $IsKnownTicket) {
            $KindLbl = if ($GridIsLoaded) { "Not in Grid (#$MatchedId)" } else { "Unknown Ticket (#$MatchedId)" }
            $Prefix  = if ($GridIsLoaded) {
                "AI matched #$MatchedId, which is not in your loaded timesheet grid. Pick a loaded ticket to remap or leave skipped."
            } else {
                "AI matched #$MatchedId, which is not in your cached ticket list. Pick a ticket to map or leave skipped."
            }
            $ReasonText = if ([string]::IsNullOrWhiteSpace($ReasonText)) { $Prefix } else { "$Prefix ($ReasonText)" }
        } elseif ($IsKnownTicket) {
            # Valid AI match (high / medium / low) -> pre-select ticket in dropdown for human review before merging
            $KindLbl       = "AI Match ($Confidence)"
            $SuggestedId   = $MatchedId
            $SuggestedConf = $Confidence
            $SuggestedKey  = "$MatchedId"
            if ([string]::IsNullOrWhiteSpace($ReasonText)) {
                $ReasonText = "AI suggested ticket #$MatchedId — verify or change dropdown, then click Move Mapped Rows -> Ready."
            }
        } else {
            $KindLbl = if ($CategoryDisplayMap.ContainsKey($Category)) { $CategoryDisplayMap[$Category] } else { "Unmatched ($Category)" }
            if ([string]::IsNullOrWhiteSpace($ReasonText)) {
                $ReasonText = "No confident ticket match. Select a ticket from the dropdown to map, or leave skipped."
            }
        }

        $AttentionItems.Add([PSCustomObject]@{
            Day                 = $Blk.Day
            TimeWindow          = "$($Blk.StartTime)-$($Blk.EndTime)"
            Kind                = $KindLbl
            RawMinutes          = $Blk.DurationMinutes
            RoundedHours        = [double]$Blk.RoundedHours
            Summary             = $Blk.AiSummaryNote
            Reason              = $ReasonText
            RawExcerpt          = "[$($Blk.StartTime)-$($Blk.EndTime)] $($Blk.Notes)"
            CanMap              = $true
            SuggestedTicketID   = $SuggestedId
            SuggestedConfidence = $SuggestedConf
            AssignTicketKey     = $SuggestedKey
            TicketChoices       = (& $NewRowChoices)
        })
    }

    # 3. Process Explicit Internal Groups (user selected "Internal / Admin (No Ticket)" in Work Notes)
    foreach ($IntGrp in $Aggregation.InternalGroups) {
        $AttentionItems.Add([PSCustomObject]@{
            Day                 = $IntGrp.Day
            TimeWindow          = "$($IntGrp.TotalMinutes)m"
            Kind                = "Internal / Admin"
            RawMinutes          = $IntGrp.TotalMinutes
            RoundedHours        = [double]$IntGrp.RoundedHours
            Summary             = $IntGrp.AiSummaryNote
            Reason              = "Marked as Internal / Admin in Work Notes. Map to a Quick Time / Halo ticket or leave skipped."
            RawExcerpt          = $IntGrp.RawNotesCombined
            CanMap              = $true
            SuggestedTicketID   = $null
            SuggestedConfidence = ""
            AssignTicketKey     = ""
            TicketChoices       = (& $NewRowChoices)
        })
    }

    # 4. Process Incomplete Blocks
    foreach ($Inc in $Aggregation.IncompleteBlocks) {
        $IncTime = if (-not [string]::IsNullOrWhiteSpace($Inc.StartTime) -or -not [string]::IsNullOrWhiteSpace($Inc.EndTime)) {
            "$($Inc.StartTime)-$($Inc.EndTime)"
        } else { "—" }
        $AttentionItems.Add([PSCustomObject]@{
            Day                 = $Inc.Day
            TimeWindow          = $IncTime
            Kind                = "Incomplete Time"
            RawMinutes          = 0
            RoundedHours        = 0
            Summary             = if ([string]::IsNullOrWhiteSpace($Inc.Notes)) { "(No notes)" } else { $Inc.Notes }
            Reason              = "$($Inc.Reason) — Fix Start/End time in Work Notes and re-run."
            RawExcerpt          = "[$($Inc.TicketText)] Start: $($Inc.StartTime) | End: $($Inc.EndTime)`n$($Inc.Notes)"
            CanMap              = $false
            SuggestedTicketID   = $null
            SuggestedConfidence = ""
            AssignTicketKey     = ""
            TicketChoices       = $NotMappableChoices
        })
    }

    $MapColumnHeader = if ($GridIsLoaded) { "Target Ticket (Loaded)" } else { "Target Ticket (Cached)" }

    [xml]$ReviewXAML = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="AI Work Notes Review &amp; Reconciliation"
        Height="780" Width="1380" WindowStartupLocation="CenterScreen"
        ResizeMode="CanResizeWithGrip">
    <Grid Margin="14">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="1.25*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="1.25*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <Border Grid.Row="0" Background="#1E1E1E" CornerRadius="4" Padding="14,10" Margin="0,0,0,10">
            <DockPanel LastChildFill="False">
                <StackPanel DockPanel.Dock="Left">
                    <TextBlock Name="TitleHeading" Text="AI Summary Review" Foreground="White" FontSize="16" FontWeight="Bold"/>
                    <TextBlock Name="SubHeading" Foreground="#B0B0B0" FontSize="12" Margin="0,2,0,0"/>
                </StackPanel>
                <Button Name="RerunAiBtn" DockPanel.Dock="Right" Content="Force Re-run AI (Bypass Cache)" Padding="10,5" Background="#495057" Foreground="White" FontWeight="Bold" VerticalAlignment="Center"/>
            </DockPanel>
        </Border>

        <Border Name="OfflineBanner" Grid.Row="1" Background="#FFF3CD" BorderBrush="#FFEEBA" BorderThickness="1" CornerRadius="4" Padding="10,6" Margin="0,0,0,10" Visibility="Collapsed">
            <TextBlock Foreground="#856404" TextWrapping="Wrap" FontSize="12" FontWeight="SemiBold"
                       Text="Timesheet Grid is not loaded yet (Offline mode). You can review and edit all summaries right now and save them as an Approved Pending Draft — then paste a fresh Halo Bearer Token, click Load Timesheet, and apply in 1 click."/>
        </Border>

        <DockPanel Grid.Row="2" Margin="0,0,0,10">
            <DockPanel DockPanel.Dock="Top" Margin="0,0,0,4" LastChildFill="False">
                <TextBlock DockPanel.Dock="Left" Text="READY TO APPLY — LINKED &amp; APPROVED (Hover any row to see raw source notes; double-click Note to edit)" FontWeight="Bold" Foreground="#155724" VerticalAlignment="Center"/>
                <Button Name="EditSelectedNoteBtn" DockPanel.Dock="Right" Content="Edit Selected Note..." Padding="8,3" Margin="8,0,0,0"/>
            </DockPanel>
            <DataGrid Name="ReadyGrid" AutoGenerateColumns="False" CanUserAddRows="False" CanUserDeleteRows="False" AlternatingRowBackground="#F8F9FA" HeadersVisibility="Column">
                <DataGrid.RowStyle>
                    <Style TargetType="DataGridRow">
                        <Setter Property="ToolTip" Value="{Binding RawExcerpt}"/>
                    </Style>
                </DataGrid.RowStyle>
                <DataGrid.Columns>
                    <DataGridCheckBoxColumn Header="Apply" Binding="{Binding IsSelected, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" Width="48"/>
                    <DataGridTextColumn Header="Day" Binding="{Binding Day}" IsReadOnly="True" Width="46"/>
                    <DataGridTextColumn Header="Ticket" Binding="{Binding TicketLabel}" IsReadOnly="True" Width="280"/>
                    <DataGridTextColumn Header="Source" Binding="{Binding Source}" IsReadOnly="True" Width="115"/>
                    <DataGridTextColumn Header="Raw" Binding="{Binding RawDisplay}" IsReadOnly="True" Width="55"/>
                    <DataGridTextColumn Header="Rounded" Binding="{Binding RoundedHours, StringFormat=N2}" IsReadOnly="True" Width="64"/>
                    <DataGridTextColumn Header="In Halo" Binding="{Binding InHaloHours, StringFormat=N2}" IsReadOnly="True" Width="58"/>
                    <DataGridTemplateColumn Header="Add On Top" Width="76">
                        <DataGridTemplateColumn.CellTemplate>
                            <DataTemplate>
                                <CheckBox IsChecked="{Binding AddOnTop, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" IsEnabled="{Binding CanAddOnTop}" HorizontalAlignment="Center" VerticalAlignment="Center" Tag="{Binding}"/>
                            </DataTemplate>
                        </DataGridTemplateColumn.CellTemplate>
                    </DataGridTemplateColumn>
                    <DataGridTextColumn Header="Will Set" Binding="{Binding WillSetHours, StringFormat=N2}" IsReadOnly="True" Width="62" FontWeight="Bold"/>
                    <DataGridTextColumn Header="Reconcile" Binding="{Binding ReconcileStatus}" IsReadOnly="True" Width="125"/>
                    <DataGridTextColumn Header="Halo Note (Editable)" Binding="{Binding HaloNote, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" Width="*">
                        <DataGridTextColumn.ElementStyle>
                            <Style TargetType="TextBlock">
                                <Setter Property="TextWrapping" Value="Wrap"/>
                                <Setter Property="Margin" Value="2"/>
                            </Style>
                        </DataGridTextColumn.ElementStyle>
                    </DataGridTextColumn>
                </DataGrid.Columns>
            </DataGrid>
        </DockPanel>

        <GridSplitter Grid.Row="3" Height="5" HorizontalAlignment="Stretch" Background="#DEE2E6" Margin="0,0,0,6"/>

        <DockPanel Grid.Row="4" Margin="0,0,0,10">
            <DockPanel DockPanel.Dock="Top" Margin="0,0,0,4" LastChildFill="False">
                <TextBlock Name="AttentionHeader" DockPanel.Dock="Left" Text="AI SUGGESTED MATCHES &amp; NEEDS ATTENTION" FontWeight="Bold" Foreground="#856404" VerticalAlignment="Center"/>
                <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                    <Button Name="PromoteSelectedBtn" Content="Move Mapped Rows -&gt; Ready" Padding="10,3" Margin="0,0,8,0" Background="#0078D7" Foreground="White" FontWeight="Bold"/>
                    <Button Name="CopyAttentionBtn" Content="Copy Summary" Padding="8,3"/>
                </StackPanel>
            </DockPanel>
            <DataGrid Name="AttentionGrid" AutoGenerateColumns="False" CanUserAddRows="False" CanUserDeleteRows="False" AlternatingRowBackground="#FFFBF0" HeadersVisibility="Column">
                <DataGrid.RowStyle>
                    <Style TargetType="DataGridRow">
                        <Setter Property="ToolTip" Value="{Binding RawExcerpt}"/>
                    </Style>
                </DataGrid.RowStyle>
                <DataGrid.Columns>
                    <DataGridTextColumn Header="Day" Binding="{Binding Day}" IsReadOnly="True" Width="44"/>
                    <DataGridTextColumn Header="Time" Binding="{Binding TimeWindow}" IsReadOnly="True" Width="82"/>
                    <DataGridTextColumn Header="Match / Status" Binding="{Binding Kind}" IsReadOnly="True" Width="148"/>
                    <DataGridTextColumn Header="Hours" Binding="{Binding RoundedHours, StringFormat=N2}" IsReadOnly="True" Width="52"/>
                    <DataGridTextColumn Header="Summary" Binding="{Binding Summary, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" Width="1.1*">
                        <DataGridTextColumn.ElementStyle>
                            <Style TargetType="TextBlock">
                                <Setter Property="TextWrapping" Value="Wrap"/>
                                <Setter Property="Margin" Value="2"/>
                            </Style>
                        </DataGridTextColumn.ElementStyle>
                    </DataGridTextColumn>
                    <DataGridTextColumn Header="AI Reason / Guidance" Binding="{Binding Reason}" IsReadOnly="True" Width="1.2*">
                        <DataGridTextColumn.ElementStyle>
                            <Style TargetType="TextBlock">
                                <Setter Property="TextWrapping" Value="Wrap"/>
                                <Setter Property="Margin" Value="2"/>
                            </Style>
                        </DataGridTextColumn.ElementStyle>
                    </DataGridTextColumn>
                    <DataGridTemplateColumn Header="$MapColumnHeader" Width="300">
                        <DataGridTemplateColumn.CellTemplate>
                            <DataTemplate>
                                <ComboBox ItemsSource="{Binding TicketChoices}"
                                          DisplayMemberPath="DisplayLabel"
                                          SelectedValuePath="TicketKey"
                                          SelectedValue="{Binding AssignTicketKey, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}"
                                          IsSynchronizedWithCurrentItem="False"
                                          IsEnabled="{Binding CanMap}"
                                          ToolTip="{Binding SelectedItem.DisplayLabel, RelativeSource={RelativeSource Self}}"
                                          VerticalAlignment="Center"
                                          Margin="2"/>
                            </DataTemplate>
                        </DataGridTemplateColumn.CellTemplate>
                    </DataGridTemplateColumn>
                </DataGrid.Columns>
            </DataGrid>
        </DockPanel>

        <DockPanel Grid.Row="5" LastChildFill="False">
            <TextBlock Name="FooterSummaryText" DockPanel.Dock="Left" VerticalAlignment="Center" FontWeight="Bold" Foreground="#333"/>
            <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                <Button Name="ApplyBtn" Content="Apply Selected to Timesheet Grid" MinWidth="220" Height="34" Padding="14,0" Margin="0,0,10,0" Background="#28A745" Foreground="White" FontWeight="Bold" FontSize="13"/>
                <Button Name="CancelBtn" Content="Cancel" Width="90" Height="34" IsCancel="True"/>
            </StackPanel>
        </DockPanel>
    </Grid>
</Window>
"@

    $Reader = New-Object System.Xml.XmlNodeReader $ReviewXAML
    $Dlg = [Windows.Markup.XamlReader]::Load($Reader)
    if ($null -ne $Owner -and $Owner.IsLoaded) { $Dlg.Owner = $Owner }

    $TitleHeading        = $Dlg.FindName("TitleHeading")
    $SubHeading          = $Dlg.FindName("SubHeading")
    $OfflineBanner       = $Dlg.FindName("OfflineBanner")
    $ReadyGrid           = $Dlg.FindName("ReadyGrid")
    $AttentionGrid       = $Dlg.FindName("AttentionGrid")
    $AttentionHeader     = $Dlg.FindName("AttentionHeader")
    $FooterSummaryText   = $Dlg.FindName("FooterSummaryText")
    $ApplyBtn            = $Dlg.FindName("ApplyBtn")
    $RerunAiBtn          = $Dlg.FindName("RerunAiBtn")
    $EditSelectedNoteBtn = $Dlg.FindName("EditSelectedNoteBtn")
    $PromoteSelectedBtn  = $Dlg.FindName("PromoteSelectedBtn")
    $CopyAttentionBtn    = $Dlg.FindName("CopyAttentionBtn")

    $TitleHeading.Text = "AI Work Notes Review — Week $($Aggregation.WeekKey) ($($Aggregation.DaysIncluded -join ', '))"
    $SubHeading.Text   = "Model calls: $CallsMade  |  Cache hits: $CacheHits  |  Rounding: sum per ticket/day then ceiling 0.25h"

    if (-not $GridIsLoaded) {
        $OfflineBanner.Visibility = "Visible"
        $ApplyBtn.Content = "Save Approved Pending Draft"
        $ApplyBtn.Background = "#0078D7"
    }

    $ReadyGrid.ItemsSource     = $ReadyItems
    $AttentionGrid.ItemsSource = $AttentionItems

    $RefreshFooter = {
        $SelCount = 0; $TotalSet = 0.0; $TotalDelta = 0.0
        foreach ($It in $ReadyItems) {
            if ($It.IsSelected) {
                $SelCount++
                $TotalSet += $It.WillSetHours
                $TotalDelta += $It.DeltaHours
            }
        }
        $MappedCount = 0
        foreach ($Att in $AttentionItems) {
            if ($Att.CanMap -and -not [string]::IsNullOrWhiteSpace([string]$Att.AssignTicketKey) -and ([string]$Att.AssignTicketKey) -match '^-?\d+$') {
                $MappedCount++
            }
        }
        $HeaderHint = if ($MappedCount -gt 0) { " — $MappedCount mapped, review & click Move" } else { "" }
        $AttentionHeader.Text = "AI SUGGESTED MATCHES & NEEDS ATTENTION ($($AttentionItems.Count))$HeaderHint"
        $PromoteSelectedBtn.Content = if ($MappedCount -gt 0) { "Move Mapped Rows -> Ready ($MappedCount)" } else { "Move Mapped Rows -> Ready" }
        $FooterSummaryText.Text = "Selected: $SelCount entries  |  Total hours: $([math]::Round($TotalSet, 2))h  (New delta: +$([math]::Round($TotalDelta, 2))h)"
    }
    &$RefreshFooter

    # Live-update the 'Move Mapped Rows -> Ready (N)' count whenever the user picks/clears a ticket in any Attention row ComboBox
    $AttentionGrid.AddHandler(
        [System.Windows.Controls.Primitives.Selector]::SelectionChangedEvent,
        [System.Windows.RoutedEventHandler]{
            param($s, $e)
            if ($e.OriginalSource -is [System.Windows.Controls.ComboBox]) {
                $Dlg.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Background, [Action]{
                    &$RefreshFooter
                }) | Out-Null
            }
        }
    )

    # Recompute Smart Reconcile on actual user clicks ONLY (ClickEvent never re-fires during Items.Refresh/binding)
    $UiState = @{ IsRefreshing = $false }
    $ReadyGrid.AddHandler(
        [System.Windows.Controls.Primitives.ButtonBase]::ClickEvent,
        [System.Windows.RoutedEventHandler]{
            param($s, $e)
            if ($UiState.IsRefreshing) { return }
            $Cb = $e.OriginalSource
            if ($Cb -is [System.Windows.Controls.CheckBox]) {
                if ($null -ne $Cb.Tag) {
                    $Item = $Cb.Tag
                    $IsAddOnTop = [bool]$Cb.IsChecked
                    $Item.AddOnTop = $IsAddOnTop
                    $Rec = Resolve-SmartReconcile -RoundedHours ([decimal]$Item.RoundedHours) -ExistingHaloHours ([decimal]$Item.InHaloHours) -AddOnTop $IsAddOnTop
                    $Item.WillSetHours    = [double]$Rec.TargetHours
                    $Item.DeltaHours      = [double]$Rec.DeltaHours
                    $Item.ReconcileStatus = $Rec.ReconcileStatus
                    $Item.IsSelected      = if ($IsAddOnTop) { $true } else { [bool]$Rec.DefaultChecked }

                    $Dlg.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Background, [Action]{
                        $UiState.IsRefreshing = $true
                        try {
                            $ReadyGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Cell, $true) | Out-Null
                            $ReadyGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Row, $true) | Out-Null
                            $ReadyGrid.Items.Refresh()
                        } catch {
                        } finally {
                            $UiState.IsRefreshing = $false
                            &$RefreshFooter
                        }
                    }) | Out-Null
                } else {
                    # 'Apply' checkbox toggled; defer footer recalculation until binding commits
                    $Dlg.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Background, [Action]{
                        &$RefreshFooter
                    }) | Out-Null
                }
            }
        }
    )

    $OpenEditNote = {
        $Sel = $ReadyGrid.SelectedItem
        if ($null -eq $Sel) { return }
        $Edited = Show-MultiLineNoteEditor `
            -Owner $Dlg `
            -Title "Edit Halo Note ($($Sel.Day) - #$($Sel.TicketID))" `
            -HeaderText "$($Sel.Day) — $($Sel.TicketLabel) ($($Sel.RoundedHours)h)" `
            -InitialNote $Sel.HaloNote `
            -RawExcerpt $Sel.RawExcerpt
        if ($null -ne $Edited) {
            $Sel.HaloNote = $Edited
            try { $ReadyGrid.Items.Refresh() } catch { }
        }
    }
    $EditSelectedNoteBtn.Add_Click($OpenEditNote)
    $ReadyGrid.Add_MouseDoubleClick($OpenEditNote)

    $PromoteSelectedBtn.Add_Click({
        $AttentionGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Cell, $true) | Out-Null
        $AttentionGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Row, $true) | Out-Null

        # Move ALL rows that have a target ticket chosen (avoids forcing row selection when user only clicked the ComboBox)
        $MappedRows = @($AttentionItems | Where-Object {
            $_.CanMap -and -not [string]::IsNullOrWhiteSpace([string]$_.AssignTicketKey) -and ([string]$_.AssignTicketKey) -match '^-?\d+$'
        })

        if ($MappedRows.Count -eq 0) {
            [System.Windows.MessageBox]::Show("Choose a target ticket in the '$MapColumnHeader' dropdown on one or more rows first.", "Select a Target Ticket", 0, 48) | Out-Null
            return
        }

        foreach ($RowToMove in $MappedRows) {
            $Tid = [int]$RowToMove.AssignTicketKey
            $MoveSrc = if ($null -ne $RowToMove.SuggestedTicketID -and [int]$RowToMove.SuggestedTicketID -eq $Tid) {
                if (-not [string]::IsNullOrWhiteSpace([string]$RowToMove.SuggestedConfidence)) {
                    "AI Match ($($RowToMove.SuggestedConfidence))"
                } else {
                    "AI Match"
                }
            } else {
                "Manual Map"
            }
            & $AddOrMergeReady $RowToMove.Day $Tid $MoveSrc ([int]$RowToMove.RawMinutes) ([string]$RowToMove.Summary) ([string]$RowToMove.RawExcerpt)
            $AttentionItems.Remove($RowToMove) | Out-Null
        }

        try { $ReadyGrid.Items.Refresh() } catch { }
        &$RefreshFooter
    })

    $CopyAttentionBtn.Add_Click({
        $AttentionGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Cell, $true) | Out-Null
        $AttentionGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Row, $true) | Out-Null
        $Sel = $AttentionGrid.SelectedItem
        if ($null -ne $Sel -and -not [string]::IsNullOrWhiteSpace($Sel.Summary)) {
            [System.Windows.Clipboard]::SetText("$($Sel.Day) ($($Sel.RoundedHours)h): $($Sel.Summary)")
            [System.Windows.MessageBox]::Show("Copied summary to clipboard.", "Copied", 0, 64) | Out-Null
        } else {
            [System.Windows.MessageBox]::Show("Select a row in the Needs Attention table first to copy its summary.", "No Row Selected", 0, 48) | Out-Null
        }
    })

    # Use a mutable hashtable so click-handler child scopes update the outer dialog state reliably
    $DialogState = @{ Action = "Cancel" }

    $RerunAiBtn.Add_Click({
        $DialogState.Action = "Rerun"
        $Dlg.DialogResult = $true
    })

    $ApplyBtn.Add_Click({
        $ReadyGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Cell, $true) | Out-Null
        $ReadyGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Row, $true) | Out-Null
        $AttentionGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Cell, $true) | Out-Null
        $AttentionGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Row, $true) | Out-Null

        $MappedRemaining = @($AttentionItems | Where-Object {
            $_.CanMap -and -not [string]::IsNullOrWhiteSpace([string]$_.AssignTicketKey) -and ([string]$_.AssignTicketKey) -match '^-?\d+$'
        }).Count

        if ($MappedRemaining -gt 0) {
            $WarnAns = [System.Windows.MessageBox]::Show(
                "You still have $MappedRemaining mapped / AI-suggested item(s) in 'AI Suggested Matches & Needs Attention' that have not been moved to Ready.`n`nClick Yes to continue WITHOUT those items, or No to go back and click 'Move Mapped Rows -> Ready ($MappedRemaining)'.",
                "Unmoved AI Suggestions / Mapped Rows",
                [System.Windows.MessageBoxButton]::YesNo,
                [System.Windows.MessageBoxImage]::Warning
            )
            if ($WarnAns -ne [System.Windows.MessageBoxResult]::Yes) {
                return
            }
        }

        $DialogState.Action = if ($GridIsLoaded) { "Apply" } else { "SaveDraft" }
        $Dlg.DialogResult = $true
    })

    $Shown = $Dlg.ShowDialog()
    if ($Shown -ne $true -or $DialogState.Action -eq "Cancel") {
        return [PSCustomObject]@{ Action = "Cancel"; Entries = @() }
    }

    if ($DialogState.Action -eq "Rerun") {
        return [PSCustomObject]@{ Action = "Rerun"; Entries = @() }
    }

    $SelectedEntries = @($ReadyItems | Where-Object { $_.IsSelected } | ForEach-Object {
        [PSCustomObject]@{
            Day          = $_.Day
            TicketID     = [int]$_.TicketID
            TicketLabel  = $_.TicketLabel
            RoundedHours = [double]$_.RoundedHours
            AddOnTop     = [bool]$_.AddOnTop
            WillSetHours = [double]$_.WillSetHours
            HaloNote     = $_.HaloNote
        }
    })

    return [PSCustomObject]@{
        Action  = $DialogState.Action
        Entries = $SelectedEntries
    }
}
