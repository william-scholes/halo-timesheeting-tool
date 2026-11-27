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
    $TicketChoices = New-Object System.Collections.Generic.List[object]
    $LoadedIdSet = @{}
    $TicketLabelMap = @{}
    if ($GridIsLoaded) {
        foreach ($R in $LoadedGridRows) {
            $Tid = [int]$R.TicketID
            $LoadedIdSet[$Tid] = $true
            $Lbl = Format-TicketDisplayLabel -TicketID $Tid -ClientName ([string]$R.ClientName) -Project ([string]$R.Project) -TicketSummary ([string]$R.TicketSummary)
            $TicketLabelMap[$Tid] = $Lbl
            $TicketChoices.Add([PSCustomObject]@{ TicketID = $Tid; DisplayLabel = $Lbl })
        }
    } else {
        foreach ($T in $TicketCatalog) {
            $Tid = [int]$T.TicketID
            $TicketLabelMap[$Tid] = $T.DisplayLabel
            $TicketChoices.Add([PSCustomObject]@{ TicketID = $Tid; DisplayLabel = $T.DisplayLabel })
        }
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

    # 1. Process Linked Groups
    foreach ($Grp in $Aggregation.LinkedGroups) {
        if ($GridIsLoaded -and -not $LoadedIdSet.ContainsKey([int]$Grp.TicketID)) {
            $AttentionItems.Add([PSCustomObject]@{
                Day              = $Grp.Day
                Kind             = "Not in Grid (#$($Grp.TicketID))"
                RawMinutes       = $Grp.TotalMinutes
                RoundedHours     = [double]$Grp.RoundedHours
                Summary          = $Grp.AiSummaryNote
                Reason           = "Ticket #$($Grp.TicketID) is not in your loaded grid. Pick one of your loaded tickets below to map it, or leave unassigned to skip."
                RawExcerpt       = $Grp.RawNotesCombined
                CanMap           = $true
                AssignTicketID   = $null
                TicketChoices    = @($TicketChoices.ToArray())
            })
        } else {
            & $AddOrMergeReady $Grp.Day ([int]$Grp.TicketID) "Linked" $Grp.TotalMinutes $Grp.AiSummaryNote $Grp.RawNotesCombined
        }
    }

    # 2. Process Unlinked Blocks (AI-matched vs Attention)
    foreach ($Blk in $Aggregation.UnlinkedBlocks) {
        $MatchedId = $null
        if ($null -ne $Blk.MatchedTicketID -and "$($Blk.MatchedTicketID)" -match '^-?\d+$') {
            $MatchedId = [int]$Blk.MatchedTicketID
        }

        $IsQuickTimeMatch = ($null -ne $MatchedId -and $MatchedId -lt 0 -and $Blk.Category -in @("ticket", "admin", "internal_meeting"))
        $IsHighOrMed = ($Blk.Confidence -in @("high", "medium")) -and ($null -ne $MatchedId) -and ($Blk.Category -eq "ticket" -or $IsQuickTimeMatch)
        $IsInGridOk  = (-not $GridIsLoaded) -or ($null -ne $MatchedId -and $LoadedIdSet.ContainsKey($MatchedId))

        if ($IsHighOrMed -and $IsInGridOk) {
            $Src = "AI Match ($($Blk.Confidence))"
            & $AddOrMergeReady $Blk.Day $MatchedId $Src $Blk.DurationMinutes $Blk.AiSummaryNote "[$($Blk.StartTime)-$($Blk.EndTime)] $($Blk.Notes)"
        } else {
            $KindLbl = if ($Blk.Category -ne "ticket") {
                "Internal ($($Blk.Category))"
            } elseif ($null -ne $MatchedId -and -not $IsInGridOk) {
                "AI Match Not in Grid (#$MatchedId)"
            } else {
                "Unmatched ($($Blk.Confidence))"
            }

            $AttentionItems.Add([PSCustomObject]@{
                Day            = $Blk.Day
                Kind           = $KindLbl
                RawMinutes     = $Blk.DurationMinutes
                RoundedHours   = [double]$Blk.RoundedHours
                Summary        = $Blk.AiSummaryNote
                Reason         = if (-not [string]::IsNullOrWhiteSpace($Blk.MatchReason)) { $Blk.MatchReason } else { "No confident ticket match." }
                RawExcerpt     = "[$($Blk.StartTime)-$($Blk.EndTime)] $($Blk.Notes)"
                CanMap         = ($Blk.Category -ne "break")
                AssignTicketID = $null
                TicketChoices  = @($TicketChoices.ToArray())
            })
        }
    }

    # 3. Process Explicit Internal Groups
    foreach ($IntGrp in $Aggregation.InternalGroups) {
        $AttentionItems.Add([PSCustomObject]@{
            Day            = $IntGrp.Day
            Kind           = "Internal / Admin"
            RawMinutes     = $IntGrp.TotalMinutes
            RoundedHours   = [double]$IntGrp.RoundedHours
            Summary        = $IntGrp.AiSummaryNote
            Reason         = "Marked as Internal / Admin (copy summary for Halo internal timesheet or map to a ticket)."
            RawExcerpt     = $IntGrp.RawNotesCombined
            CanMap         = $true
            AssignTicketID = $null
            TicketChoices  = @($TicketChoices.ToArray())
        })
    }

    # 4. Process Incomplete Blocks
    foreach ($Inc in $Aggregation.IncompleteBlocks) {
        $AttentionItems.Add([PSCustomObject]@{
            Day            = $Inc.Day
            Kind           = "Incomplete Time"
            RawMinutes     = 0
            RoundedHours   = 0
            Summary        = if ([string]::IsNullOrWhiteSpace($Inc.Notes)) { "(No notes)" } else { $Inc.Notes }
            Reason         = "$($Inc.Reason) — Fix Start/End time in Work Notes and re-run."
            RawExcerpt     = "[$($Inc.TicketText)] Start: $($Inc.StartTime) | End: $($Inc.EndTime)`n$($Inc.Notes)"
            CanMap         = $false
            AssignTicketID = $null
            TicketChoices  = @()
        })
    }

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
            <RowDefinition Height="2*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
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
                <TextBlock DockPanel.Dock="Left" Text="READY TO APPLY (Hover any row to see raw source notes; double-click Note to open multi-line editor)" FontWeight="Bold" Foreground="#155724" VerticalAlignment="Center"/>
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
                <TextBlock Name="AttentionHeader" DockPanel.Dock="Left" Text="NEEDS ATTENTION / INTERNAL &amp; UNMATCHED ITEMS" FontWeight="Bold" Foreground="#856404" VerticalAlignment="Center"/>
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
                    <DataGridTextColumn Header="Day" Binding="{Binding Day}" IsReadOnly="True" Width="46"/>
                    <DataGridTextColumn Header="Issue / Category" Binding="{Binding Kind}" IsReadOnly="True" Width="160"/>
                    <DataGridTextColumn Header="Hours" Binding="{Binding RoundedHours, StringFormat=N2}" IsReadOnly="True" Width="56"/>
                    <DataGridTextColumn Header="Summary" Binding="{Binding Summary, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" Width="*"/>
                    <DataGridTextColumn Header="Reason / Guidance" Binding="{Binding Reason}" IsReadOnly="True" Width="260"/>
                    <DataGridTemplateColumn Header="Map to Loaded Ticket" Width="280">
                        <DataGridTemplateColumn.CellTemplate>
                            <DataTemplate>
                                <ComboBox ItemsSource="{Binding TicketChoices}" DisplayMemberPath="DisplayLabel" SelectedValuePath="TicketID" SelectedValue="{Binding AssignTicketID, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" IsEnabled="{Binding CanMap}" Margin="2"/>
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
        $AttentionHeader.Text = "NEEDS ATTENTION / INTERNAL & UNMATCHED ITEMS ($($AttentionItems.Count))"
        $FooterSummaryText.Text = "Selected: $SelCount entries  |  Total hours: $([math]::Round($TotalSet, 2))h  (New delta: +$([math]::Round($TotalDelta, 2))h)"
    }
    &$RefreshFooter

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
            $_.CanMap -and $null -ne $_.AssignTicketID -and "$($_.AssignTicketID)" -match '^-?\d+$'
        })

        if ($MappedRows.Count -eq 0) {
            [System.Windows.MessageBox]::Show("Choose a target ticket in the 'Map to Loaded Ticket' dropdown on one or more rows first.", "Select a Target Ticket", 0, 48) | Out-Null
            return
        }

        foreach ($RowToMove in $MappedRows) {
            $Tid = [int]$RowToMove.AssignTicketID
            & $AddOrMergeReady $RowToMove.Day $Tid "Manual Map" ([int]$RowToMove.RawMinutes) ([string]$RowToMove.Summary) ([string]$RowToMove.RawExcerpt)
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
