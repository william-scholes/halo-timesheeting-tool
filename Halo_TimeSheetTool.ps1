Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName Microsoft.VisualBasic
Add-Type -AssemblyName System.Windows.Forms

# Force TLS 1.2 / TLS 1.3 for secure HaloPSA API communication
try {
    [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12 -bor [System.Net.SecurityProtocolType]::Tls13
} catch {
    [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12
}

# 0. Load Feature Modules
$ScriptDir = if (-not [string]::IsNullOrEmpty($PSScriptRoot)) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Path }
. (Join-Path $ScriptDir "lib\TokenHelper.ps1")
. (Join-Path $ScriptDir "lib\WorkLogStore.ps1")
. (Join-Path $ScriptDir "lib\TimeAggregator.ps1")
. (Join-Path $ScriptDir "lib\LlamaCppClient.ps1")
. (Join-Path $ScriptDir "lib\ImportReviewDialog.ps1")

# 1. Configuration & Local Data Initialization
$Global:DataPaths = Initialize-LocalDataPaths -BaseDir $ScriptDir
$Global:HaloUrl = ([string](Get-AiConfig -Paths $Global:DataPaths).halo_url).Trim().TrimEnd('/')
$Global:TicketCacheObj = Get-TicketCache -Paths $Global:DataPaths

$EnsureHaloUrlConfigured = {
    $Cfg = Get-AiConfig -Paths $Global:DataPaths
    $Url = ([string]$Cfg.halo_url).Trim().TrimEnd('/')
    $IsInvalid = ([string]::IsNullOrWhiteSpace($Url) -or ($Url -match 'your-company\.halopsa\.com') -or -not ($Url -match '^https?://'))
    if ($IsInvalid) {
        $Ans = [System.Windows.MessageBox]::Show(
            "HaloPSA Base URL (halo_url) is not configured yet in local_data\config.json.`n`nWould you like to open Settings to set it now?",
            "Configure HaloPSA URL",
            [System.Windows.MessageBoxButton]::YesNo,
            [System.Windows.MessageBoxImage]::Information
        )
        if ($Ans -eq [System.Windows.MessageBoxResult]::Yes) {
            if (Show-AiSettingsDialog -Owner $Window -Paths $Global:DataPaths) {
                $Cfg = Get-AiConfig -Paths $Global:DataPaths
                $Url = ([string]$Cfg.halo_url).Trim().TrimEnd('/')
            }
        }
    }
    if ([string]::IsNullOrWhiteSpace($Url) -or ($Url -match 'your-company\.halopsa\.com') -or -not ($Url -match '^https?://')) {
        return ""
    }
    $Global:HaloUrl = $Url
    return $Url
}

# Pre-build 15-minute time dropdown options (07:00 to 20:00)
$Global:TimeDropdownOptions = @()
for ($h = 7; $h -le 20; $h++) {
    foreach ($m in @(0, 15, 30, 45)) {
        if ($h -eq 20 -and $m -gt 0) { continue }
        $Global:TimeDropdownOptions += ("{0:D2}:{1:D2}" -f $h, $m)
    }
}

# 2. XAML Definition (2-Tab Integrated App: Work Notes default + Timesheet Grid)
[xml]$XAML = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="HaloPSA Weekly Timesheet &amp; Work Notes" Height="1000" Width="1800" WindowStartupLocation="CenterScreen">
    <Grid Margin="12">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
        </Grid.RowDefinitions>

        <!-- SHARED TOP BAR -->
        <Border Grid.Row="0" Background="#F8F9FA" BorderBrush="#DEE2E6" BorderThickness="1" CornerRadius="4" Padding="10,7" Margin="0,0,0,10">
            <DockPanel LastChildFill="False">
                <StackPanel DockPanel.Dock="Left" Orientation="Horizontal" VerticalAlignment="Center">
                    <Label Content="Bearer Token:" VerticalAlignment="Center" FontWeight="Bold" Padding="0,0,5,0"/>
                    <PasswordBox Name="TokenBox" Width="185" Height="26" VerticalContentAlignment="Center" Margin="0,0,8,0"/>
                    <Border Name="TokenStatusBadge" CornerRadius="10" Padding="9,3" Margin="0,0,14,0" Background="#E2E3E5" VerticalAlignment="Center">
                        <TextBlock Name="TokenStatusText" Text="Offline (No Token)" FontSize="11.5" FontWeight="SemiBold" Foreground="#495057"/>
                    </Border>

                    <Label Content="Select Week:" VerticalAlignment="Center" FontWeight="Bold" Padding="0,0,5,0"/>
                    <DatePicker Name="WeekPicker" Width="120" Margin="0,0,14,0" VerticalAlignment="Center"/>

                    <CheckBox Name="FetchExistingChk" Content="Fetch Existing Time" IsChecked="true" VerticalAlignment="Center" Margin="0,0,12,0" FontWeight="Bold" Foreground="#D66000"/>
                    <CheckBox Name="FetchAllTicketsChk" Content="Show All Tickets" VerticalAlignment="Center" Margin="0,0,12,0" FontWeight="Bold"/>

                    <Button Name="LoadBtn" Content="Load Timesheet" Width="120" Height="28" Background="#0078D7" Foreground="White" FontWeight="Bold"/>
                    <Button Name="HowItWorksBtn" Content="How It Works" Width="105" Height="28" Margin="8,0,0,0" Background="#17A2B8" Foreground="White" FontWeight="Bold"/>
                </StackPanel>

                <TextBlock Name="CacheFreshnessText" DockPanel.Dock="Right" VerticalAlignment="Center" FontSize="11.5" Foreground="#6C757D" Margin="10,0,0,0"/>
            </DockPanel>
        </Border>

        <!-- MAIN 2-TAB INTERFACE (Opens on Work Notes by default) -->
        <TabControl Name="MainTabs" Grid.Row="1" SelectedIndex="0">

            <!-- TAB 1: WORK NOTES (NOTEPAD++ DARK MODE + INLINE TICKET/TIME SELECTORS) -->
            <TabItem Name="WorkNotesTab">
                <TabItem.Header>
                    <TextBlock Text="  Work Notes (Auto-Save)  " FontWeight="Bold"/>
                </TabItem.Header>
                <Grid Background="#1E1E1E">
                    <Grid.RowDefinitions>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="*"/>
                        <RowDefinition Height="Auto"/>
                    </Grid.RowDefinitions>

                    <!-- DAY PILLS BAR -->
                    <Border Grid.Row="0" Background="#252526" BorderBrush="#333337" BorderThickness="0,0,0,1" Padding="10,8">
                        <DockPanel LastChildFill="False">
                            <StackPanel Name="DayButtonsPanel" DockPanel.Dock="Left" Orientation="Horizontal">
                                <Button Name="DayBtnMon" Tag="Mon" Content="Mon" MinWidth="98" Height="30" Margin="0,0,6,0" FontWeight="Bold"/>
                                <Button Name="DayBtnTue" Tag="Tue" Content="Tue" MinWidth="98" Height="30" Margin="0,0,6,0" FontWeight="Bold"/>
                                <Button Name="DayBtnWed" Tag="Wed" Content="Wed" MinWidth="98" Height="30" Margin="0,0,6,0" FontWeight="Bold"/>
                                <Button Name="DayBtnThu" Tag="Thu" Content="Thu" MinWidth="98" Height="30" Margin="0,0,6,0" FontWeight="Bold"/>
                                <Button Name="DayBtnFri" Tag="Fri" Content="Fri" MinWidth="98" Height="30" Margin="0,0,6,0" FontWeight="Bold"/>
                                <Button Name="DayBtnSat" Tag="Sat" Content="Sat" MinWidth="98" Height="30" Margin="0,0,6,0" FontWeight="Bold"/>
                                <Button Name="DayBtnSun" Tag="Sun" Content="Sun" MinWidth="98" Height="30" Margin="0,0,6,0" FontWeight="Bold"/>
                            </StackPanel>

                            <Border Name="AutoSaveBadge" DockPanel.Dock="Right" Background="#1E3A24" CornerRadius="10" Padding="10,4" VerticalAlignment="Center">
                                <TextBlock Name="AutoSaveStatusText" Text="Auto-save ready" Foreground="#7FE598" FontSize="11.5" FontWeight="SemiBold"/>
                            </Border>
                        </DockPanel>
                    </Border>

                    <!-- WORK NOTES TOOLBAR -->
                    <Border Grid.Row="1" Background="#2D2D30" BorderBrush="#3E3E42" BorderThickness="0,0,0,1" Padding="10,6">
                        <DockPanel LastChildFill="False">
                            <StackPanel DockPanel.Dock="Left" Orientation="Horizontal">
                                <Button Name="AddBlockBtn" Content="+ New Entry (Ctrl+Enter)" Padding="10,4" Margin="0,0,8,0" Background="#0E639C" Foreground="White" FontWeight="Bold"/>
                                <Button Name="PasteRawBtn" Content="Paste Raw Notepad++" Padding="10,4" Margin="0,0,8,0" Background="#3E3E42" Foreground="#E0E0E0" FontWeight="SemiBold"/>
                                <Button Name="ClearDayBtn" Content="Clear Day" Padding="10,4" Margin="0,0,8,0" Background="#5A1D1D" Foreground="#F8D7DA" FontWeight="SemiBold" ToolTip="Clear all note blocks for the currently selected day only (saves a backup snapshot first)"/>
                                <Button Name="OpenMdBtn" Content="Open .md File" Padding="10,4" Margin="0,0,8,0" Background="#3E3E42" Foreground="#E0E0E0" FontWeight="SemiBold"/>
                                <Button Name="SaveNowBtn" Content="Save Snapshot Now" Padding="10,4" Margin="0,0,8,0" Background="#3E3E42" Foreground="#E0E0E0" FontWeight="SemiBold"/>
                                <Button Name="AiSettingsBtn" Content="AI Settings (llama.cpp)" Padding="10,4" Background="#4B3B6B" Foreground="White" FontWeight="SemiBold"/>
                            </StackPanel>

                            <TextBlock Name="ActiveDayHeading" DockPanel.Dock="Right" VerticalAlignment="Center" Foreground="#9CDCFE" FontFamily="Consolas" FontSize="12.5" FontWeight="Bold"/>
                        </DockPanel>
                    </Border>

                    <!-- DARK NOTEPAD++ DOCUMENT CANVAS WITH INLINE SELECTORS -->
                    <ScrollViewer Name="NotesScrollViewer" Grid.Row="2" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Background="#1E1E1E" Padding="18,14">
                        <StackPanel>
                            <StackPanel Name="BlocksHostPanel"/>
                            <Button Name="CanvasAddFooterBtn" Content="+ Add next entry (Ctrl+Enter)" HorizontalAlignment="Left" Margin="8,6,0,28" Padding="10,5" Background="#252526" Foreground="#888888" BorderBrush="#3E3E42" FontFamily="Consolas" FontSize="12"/>
                        </StackPanel>
                    </ScrollViewer>

                    <!-- LIVE TOTALS & AI SUMMARIZE FOOTER -->
                    <Border Grid.Row="3" Background="#252526" BorderBrush="#3E3E42" BorderThickness="0,1,0,0" Padding="12,8">
                        <DockPanel LastChildFill="False">
                            <StackPanel DockPanel.Dock="Left" VerticalAlignment="Center">
                                <TextBlock Name="DayLiveMetricsText" Foreground="#D4D4D4" FontFamily="Consolas" FontSize="12" Text="No completed blocks yet for this day."/>
                                <TextBlock Name="WeekLiveMetricsText" Foreground="#9CDCFE" FontFamily="Consolas" FontSize="11.5" Margin="0,2,0,0" Text="Week total: 0.00h"/>
                            </StackPanel>

                            <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center">
                                <Button Name="SummarizeDayBtn" Content="Summarize Today (AI)" Padding="12,6" Margin="0,0,8,0" Background="#17A2B8" Foreground="White" FontWeight="Bold"/>
                                <Button Name="SummarizeWeekBtn" Content="Summarize Week &amp; Import (AI)" Padding="14,6" Background="#28A745" Foreground="White" FontWeight="Bold" FontSize="13"/>
                            </StackPanel>
                        </DockPanel>
                    </Border>
                </Grid>
            </TabItem>

            <!-- TAB 2: EXISTING HALOPSA TIMESHEET GRID (+ DAYNOTES & PENDING DRAFT BANNER) -->
            <TabItem Name="TimesheetTab">
                <TabItem.Header>
                    <TextBlock Text="  Timesheet Grid  " FontWeight="Bold"/>
                </TabItem.Header>
                <Grid Margin="6">
                    <Grid.RowDefinitions>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="*"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                    </Grid.RowDefinitions>

                    <!-- PENDING AI DRAFT BANNER -->
                    <Border Name="PendingDraftBanner" Grid.Row="0" Background="#D1ECF1" BorderBrush="#BEE5EB" BorderThickness="1" CornerRadius="4" Padding="10,6" Margin="0,0,0,8" Visibility="Collapsed">
                        <DockPanel LastChildFill="False">
                            <TextBlock Name="PendingDraftText" DockPanel.Dock="Left" VerticalAlignment="Center" Foreground="#0C5460" FontWeight="Bold" FontSize="12"/>
                            <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                                <Button Name="ApplyPendingDraftBtn" Content="Apply Pending Draft to Grid" Padding="10,3" Margin="0,0,8,0" Background="#0078D7" Foreground="White" FontWeight="Bold"/>
                                <Button Name="DiscardPendingDraftBtn" Content="Discard Draft" Padding="8,3"/>
                            </StackPanel>
                        </DockPanel>
                    </Border>

                    <DockPanel Grid.Row="1" Margin="0,0,0,8" LastChildFill="False">
                        <TextBlock Name="StatusText" DockPanel.Dock="Left" Text="Ready to load..." Foreground="Gray" FontWeight="Bold" VerticalAlignment="Center"/>
                        <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                            <Button Name="EditCellDayNoteBtn" Content="Edit Day Note (Selected Cell)" Padding="10,4" Margin="0,0,8,0" Background="#6C757D" Foreground="White" FontWeight="Bold"/>
                            <Button Name="GridSummarizeImportBtn" Content="Summarize &amp; Import from Work Notes (AI)" Padding="12,4" Background="#28A745" Foreground="White" FontWeight="Bold"/>
                        </StackPanel>
                    </DockPanel>

                    <DataGrid Name="TimesheetGrid" Grid.Row="2" AutoGenerateColumns="False" CanUserAddRows="False" CanUserDeleteRows="False" AlternatingRowBackground="#F0F0F0" HeadersVisibility="Column" HorizontalScrollBarVisibility="Auto">
                        <DataGrid.Columns>
                            <DataGridTextColumn Header="ID" Binding="{Binding TicketID}" IsReadOnly="True" Width="50">
                                <DataGridTextColumn.ElementStyle><Style TargetType="TextBlock"><Setter Property="VerticalAlignment" Value="Center"/></Style></DataGridTextColumn.ElementStyle>
                            </DataGridTextColumn>
                            <DataGridTextColumn Header="Type" Binding="{Binding TicketType}" IsReadOnly="True" Width="105">
                                <DataGridTextColumn.ElementStyle><Style TargetType="TextBlock"><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="ToolTip" Value="{Binding RelativeSource={RelativeSource Self}, Path=Text}"/><Setter Property="VerticalAlignment" Value="Center"/></Style></DataGridTextColumn.ElementStyle>
                            </DataGridTextColumn>
                            <DataGridTextColumn Header="Client Name" Binding="{Binding ClientName}" IsReadOnly="True" Width="*" MinWidth="100">
                                <DataGridTextColumn.ElementStyle><Style TargetType="TextBlock"><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="ToolTip" Value="{Binding RelativeSource={RelativeSource Self}, Path=Text}"/><Setter Property="VerticalAlignment" Value="Center"/></Style></DataGridTextColumn.ElementStyle>
                            </DataGridTextColumn>
                            <DataGridTextColumn Header="Project" Binding="{Binding Project}" IsReadOnly="True" Width="*" MinWidth="150">
                                <DataGridTextColumn.ElementStyle><Style TargetType="TextBlock"><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="ToolTip" Value="{Binding RelativeSource={RelativeSource Self}, Path=Text}"/><Setter Property="VerticalAlignment" Value="Center"/></Style></DataGridTextColumn.ElementStyle>
                            </DataGridTextColumn>
                            <DataGridTextColumn Header="Ticket Summary" Binding="{Binding TicketSummary}" IsReadOnly="True" Width="*" MinWidth="150">
                                <DataGridTextColumn.ElementStyle><Style TargetType="TextBlock"><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="ToolTip" Value="{Binding RelativeSource={RelativeSource Self}, Path=Text}"/><Setter Property="VerticalAlignment" Value="Center"/></Style></DataGridTextColumn.ElementStyle>
                            </DataGridTextColumn>
                            <DataGridCheckBoxColumn Header="Override" Binding="{Binding HasOverride}" Width="55">
                                <DataGridCheckBoxColumn.ElementStyle><Style TargetType="CheckBox"><Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="ToolTip" Value="Check this to get a popup at submit time letting you set a custom charge code, note, and entry time just for this ticket."/></Style></DataGridCheckBoxColumn.ElementStyle>
                            </DataGridCheckBoxColumn>
                            <DataGridTextColumn Header="Ticket Note" Binding="{Binding TicketNote}" Width="*" MinWidth="90">
                                <DataGridTextColumn.ElementStyle><Style TargetType="TextBlock"><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="ToolTip" Value="{Binding RelativeSource={RelativeSource Self}, Path=Text}"/><Setter Property="VerticalAlignment" Value="Center"/></Style></DataGridTextColumn.ElementStyle>
                            </DataGridTextColumn>
                            <DataGridTemplateColumn Header="Charge Code" Width="150">
                                <DataGridTemplateColumn.CellTemplate>
                                    <DataTemplate>
                                        <ComboBox ItemsSource="{Binding ChargeCodeOptions}" DisplayMemberPath="Name" SelectedValuePath="ID" SelectedValue="{Binding SelectedChargeCode, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" Margin="2"/>
                                    </DataTemplate>
                                </DataGridTemplateColumn.CellTemplate>
                            </DataGridTemplateColumn>

                            <DataGridTextColumn Header="Mon" Binding="{Binding Mon}" Width="48">
                                <DataGridTextColumn.CellStyle>
                                    <Style TargetType="DataGridCell">
                                        <Setter Property="ToolTip" Value="{Binding MonTip}"/>
                                        <Style.Triggers>
                                            <DataTrigger Binding="{Binding MonHasNote}" Value="True"><Setter Property="Background" Value="#D6EAF8"/><Setter Property="FontWeight" Value="Bold"/></DataTrigger>
                                            <DataTrigger Binding="{Binding MonHasTime}" Value="True"><Setter Property="Background" Value="#D4EDDA"/></DataTrigger>
                                            <MultiDataTrigger>
                                                <MultiDataTrigger.Conditions>
                                                    <Condition Binding="{Binding MonHasTime}" Value="True"/>
                                                    <Condition Binding="{Binding MonHasNote}" Value="True"/>
                                                </MultiDataTrigger.Conditions>
                                                <Setter Property="Background" Value="#B8E6D4"/><Setter Property="FontWeight" Value="Bold"/>
                                            </MultiDataTrigger>
                                        </Style.Triggers>
                                    </Style>
                                </DataGridTextColumn.CellStyle>
                                <DataGridTextColumn.ElementStyle><Style TargetType="TextBlock"><Setter Property="VerticalAlignment" Value="Center"/></Style></DataGridTextColumn.ElementStyle>
                            </DataGridTextColumn>
                            <DataGridTextColumn Header="Tue" Binding="{Binding Tue}" Width="48">
                                <DataGridTextColumn.CellStyle>
                                    <Style TargetType="DataGridCell">
                                        <Setter Property="ToolTip" Value="{Binding TueTip}"/>
                                        <Style.Triggers>
                                            <DataTrigger Binding="{Binding TueHasNote}" Value="True"><Setter Property="Background" Value="#D6EAF8"/><Setter Property="FontWeight" Value="Bold"/></DataTrigger>
                                            <DataTrigger Binding="{Binding TueHasTime}" Value="True"><Setter Property="Background" Value="#D4EDDA"/></DataTrigger>
                                            <MultiDataTrigger>
                                                <MultiDataTrigger.Conditions>
                                                    <Condition Binding="{Binding TueHasTime}" Value="True"/>
                                                    <Condition Binding="{Binding TueHasNote}" Value="True"/>
                                                </MultiDataTrigger.Conditions>
                                                <Setter Property="Background" Value="#B8E6D4"/><Setter Property="FontWeight" Value="Bold"/>
                                            </MultiDataTrigger>
                                        </Style.Triggers>
                                    </Style>
                                </DataGridTextColumn.CellStyle>
                                <DataGridTextColumn.ElementStyle><Style TargetType="TextBlock"><Setter Property="VerticalAlignment" Value="Center"/></Style></DataGridTextColumn.ElementStyle>
                            </DataGridTextColumn>
                            <DataGridTextColumn Header="Wed" Binding="{Binding Wed}" Width="48">
                                <DataGridTextColumn.CellStyle>
                                    <Style TargetType="DataGridCell">
                                        <Setter Property="ToolTip" Value="{Binding WedTip}"/>
                                        <Style.Triggers>
                                            <DataTrigger Binding="{Binding WedHasNote}" Value="True"><Setter Property="Background" Value="#D6EAF8"/><Setter Property="FontWeight" Value="Bold"/></DataTrigger>
                                            <DataTrigger Binding="{Binding WedHasTime}" Value="True"><Setter Property="Background" Value="#D4EDDA"/></DataTrigger>
                                            <MultiDataTrigger>
                                                <MultiDataTrigger.Conditions>
                                                    <Condition Binding="{Binding WedHasTime}" Value="True"/>
                                                    <Condition Binding="{Binding WedHasNote}" Value="True"/>
                                                </MultiDataTrigger.Conditions>
                                                <Setter Property="Background" Value="#B8E6D4"/><Setter Property="FontWeight" Value="Bold"/>
                                            </MultiDataTrigger>
                                        </Style.Triggers>
                                    </Style>
                                </DataGridTextColumn.CellStyle>
                                <DataGridTextColumn.ElementStyle><Style TargetType="TextBlock"><Setter Property="VerticalAlignment" Value="Center"/></Style></DataGridTextColumn.ElementStyle>
                            </DataGridTextColumn>
                            <DataGridTextColumn Header="Thu" Binding="{Binding Thu}" Width="48">
                                <DataGridTextColumn.CellStyle>
                                    <Style TargetType="DataGridCell">
                                        <Setter Property="ToolTip" Value="{Binding ThuTip}"/>
                                        <Style.Triggers>
                                            <DataTrigger Binding="{Binding ThuHasNote}" Value="True"><Setter Property="Background" Value="#D6EAF8"/><Setter Property="FontWeight" Value="Bold"/></DataTrigger>
                                            <DataTrigger Binding="{Binding ThuHasTime}" Value="True"><Setter Property="Background" Value="#D4EDDA"/></DataTrigger>
                                            <MultiDataTrigger>
                                                <MultiDataTrigger.Conditions>
                                                    <Condition Binding="{Binding ThuHasTime}" Value="True"/>
                                                    <Condition Binding="{Binding ThuHasNote}" Value="True"/>
                                                </MultiDataTrigger.Conditions>
                                                <Setter Property="Background" Value="#B8E6D4"/><Setter Property="FontWeight" Value="Bold"/>
                                            </MultiDataTrigger>
                                        </Style.Triggers>
                                    </Style>
                                </DataGridTextColumn.CellStyle>
                                <DataGridTextColumn.ElementStyle><Style TargetType="TextBlock"><Setter Property="VerticalAlignment" Value="Center"/></Style></DataGridTextColumn.ElementStyle>
                            </DataGridTextColumn>
                            <DataGridTextColumn Header="Fri" Binding="{Binding Fri}" Width="48">
                                <DataGridTextColumn.CellStyle>
                                    <Style TargetType="DataGridCell">
                                        <Setter Property="ToolTip" Value="{Binding FriTip}"/>
                                        <Style.Triggers>
                                            <DataTrigger Binding="{Binding FriHasNote}" Value="True"><Setter Property="Background" Value="#D6EAF8"/><Setter Property="FontWeight" Value="Bold"/></DataTrigger>
                                            <DataTrigger Binding="{Binding FriHasTime}" Value="True"><Setter Property="Background" Value="#D4EDDA"/></DataTrigger>
                                            <MultiDataTrigger>
                                                <MultiDataTrigger.Conditions>
                                                    <Condition Binding="{Binding FriHasTime}" Value="True"/>
                                                    <Condition Binding="{Binding FriHasNote}" Value="True"/>
                                                </MultiDataTrigger.Conditions>
                                                <Setter Property="Background" Value="#B8E6D4"/><Setter Property="FontWeight" Value="Bold"/>
                                            </MultiDataTrigger>
                                        </Style.Triggers>
                                    </Style>
                                </DataGridTextColumn.CellStyle>
                                <DataGridTextColumn.ElementStyle><Style TargetType="TextBlock"><Setter Property="VerticalAlignment" Value="Center"/></Style></DataGridTextColumn.ElementStyle>
                            </DataGridTextColumn>
                            <DataGridTextColumn Header="Sat" Binding="{Binding Sat}" Width="48">
                                <DataGridTextColumn.CellStyle>
                                    <Style TargetType="DataGridCell">
                                        <Setter Property="ToolTip" Value="{Binding SatTip}"/>
                                        <Style.Triggers>
                                            <DataTrigger Binding="{Binding SatHasNote}" Value="True"><Setter Property="Background" Value="#D6EAF8"/><Setter Property="FontWeight" Value="Bold"/></DataTrigger>
                                            <DataTrigger Binding="{Binding SatHasTime}" Value="True"><Setter Property="Background" Value="#E2E3E5"/></DataTrigger>
                                            <MultiDataTrigger>
                                                <MultiDataTrigger.Conditions>
                                                    <Condition Binding="{Binding SatHasTime}" Value="True"/>
                                                    <Condition Binding="{Binding SatHasNote}" Value="True"/>
                                                </MultiDataTrigger.Conditions>
                                                <Setter Property="Background" Value="#B8E6D4"/><Setter Property="FontWeight" Value="Bold"/>
                                            </MultiDataTrigger>
                                        </Style.Triggers>
                                    </Style>
                                </DataGridTextColumn.CellStyle>
                                <DataGridTextColumn.ElementStyle><Style TargetType="TextBlock"><Setter Property="VerticalAlignment" Value="Center"/></Style></DataGridTextColumn.ElementStyle>
                            </DataGridTextColumn>
                            <DataGridTextColumn Header="Sun" Binding="{Binding Sun}" Width="48">
                                <DataGridTextColumn.CellStyle>
                                    <Style TargetType="DataGridCell">
                                        <Setter Property="ToolTip" Value="{Binding SunTip}"/>
                                        <Style.Triggers>
                                            <DataTrigger Binding="{Binding SunHasNote}" Value="True"><Setter Property="Background" Value="#D6EAF8"/><Setter Property="FontWeight" Value="Bold"/></DataTrigger>
                                            <DataTrigger Binding="{Binding SunHasTime}" Value="True"><Setter Property="Background" Value="#E2E3E5"/></DataTrigger>
                                            <MultiDataTrigger>
                                                <MultiDataTrigger.Conditions>
                                                    <Condition Binding="{Binding SunHasTime}" Value="True"/>
                                                    <Condition Binding="{Binding SunHasNote}" Value="True"/>
                                                </MultiDataTrigger.Conditions>
                                                <Setter Property="Background" Value="#B8E6D4"/><Setter Property="FontWeight" Value="Bold"/>
                                            </MultiDataTrigger>
                                        </Style.Triggers>
                                    </Style>
                                </DataGridTextColumn.CellStyle>
                                <DataGridTextColumn.ElementStyle><Style TargetType="TextBlock"><Setter Property="VerticalAlignment" Value="Center"/></Style></DataGridTextColumn.ElementStyle>
                            </DataGridTextColumn>

                            <DataGridTextColumn Header="Row Total" Binding="{Binding Total}" IsReadOnly="True" Width="62" FontWeight="Bold">
                                <DataGridTextColumn.ElementStyle><Style TargetType="TextBlock"><Setter Property="VerticalAlignment" Value="Center"/></Style></DataGridTextColumn.ElementStyle>
                            </DataGridTextColumn>
                        </DataGrid.Columns>
                    </DataGrid>

                    <Border Grid.Row="3" Background="#343A40" CornerRadius="3" Margin="0,5,0,10" Padding="10,5">
                        <StackPanel Orientation="Horizontal">
                            <TextBlock Text="DAILY TOTALS:" Foreground="White" FontWeight="Bold" VerticalAlignment="Center" Width="150" Margin="0,0,20,0"/>
                            <TextBlock Text="Mon: " Foreground="White"/><TextBlock Name="TotMon" Text="0" Foreground="#28A745" FontWeight="Bold" Width="40" Margin="0,0,10,0"/>
                            <TextBlock Text="Tue: " Foreground="White"/><TextBlock Name="TotTue" Text="0" Foreground="#28A745" FontWeight="Bold" Width="40" Margin="0,0,10,0"/>
                            <TextBlock Text="Wed: " Foreground="White"/><TextBlock Name="TotWed" Text="0" Foreground="#28A745" FontWeight="Bold" Width="40" Margin="0,0,10,0"/>
                            <TextBlock Text="Thu: " Foreground="White"/><TextBlock Name="TotThu" Text="0" Foreground="#28A745" FontWeight="Bold" Width="40" Margin="0,0,10,0"/>
                            <TextBlock Text="Fri: " Foreground="White"/><TextBlock Name="TotFri" Text="0" Foreground="#28A745" FontWeight="Bold" Width="40" Margin="0,0,10,0"/>
                            <TextBlock Text="Sat: " Foreground="White"/><TextBlock Name="TotSat" Text="0" Foreground="#FFC107" FontWeight="Bold" Width="40" Margin="0,0,10,0"/>
                            <TextBlock Text="Sun: " Foreground="White"/><TextBlock Name="TotSun" Text="0" Foreground="#FFC107" FontWeight="Bold" Width="40" Margin="0,0,10,0"/>
                            <TextBlock Text="WEEK TOTAL: " Foreground="White" Margin="20,0,0,0"/><TextBlock Name="TotWeek" Text="0" Foreground="#17A2B8" FontWeight="Bold" FontSize="14" Width="50"/>
                        </StackPanel>
                    </Border>

                    <StackPanel Grid.Row="4" Orientation="Horizontal" Margin="0,5,0,0">
                        <Label Content="Default Note:" VerticalAlignment="Center" FontWeight="Bold"/>
                        <TextBox Name="NoteBox" Width="260" Margin="5,0,15,0" VerticalAlignment="Center" Text=""/>

                        <Label Content="Charge Code:" VerticalAlignment="Center" FontWeight="Bold"/>
                        <ComboBox Name="BulkChargeCodeCombo" Width="160" Margin="5,0,10,0" VerticalAlignment="Center" DisplayMemberPath="Name" SelectedValuePath="ID"/>
                        <Button Name="ApplyBulkChargeCodeBtn" Content="Apply to All Rows" Width="130" Padding="5" Background="#6C757D" Foreground="White" FontWeight="Bold"/>
                        <TextBlock Text="  (Blue bold day cells have custom per-day notes — hover to preview)" VerticalAlignment="Center" Foreground="#6C757D" FontSize="11.5"/>
                    </StackPanel>

                    <Button Name="SubmitBtn" Grid.Row="5" Content="Submit Time Entries" Height="40" Margin="0,12,0,0" Background="#28A745" Foreground="White" FontWeight="Bold" FontSize="14"/>
                </Grid>
            </TabItem>
        </TabControl>
    </Grid>
</Window>
"@

# 3. Read XAML and Bind UI Elements
$Reader = (New-Object System.Xml.XmlNodeReader $XAML)
$Window = [Windows.Markup.XamlReader]::Load($Reader)

$MainTabs               = $Window.FindName("MainTabs")
$TokenBox               = $Window.FindName("TokenBox")
$TokenStatusBadge       = $Window.FindName("TokenStatusBadge")
$TokenStatusText        = $Window.FindName("TokenStatusText")
$CacheFreshnessText     = $Window.FindName("CacheFreshnessText")
$WeekPicker             = $Window.FindName("WeekPicker")
$FetchExistingChk       = $Window.FindName("FetchExistingChk")
$FetchAllTicketsChk     = $Window.FindName("FetchAllTicketsChk")
$LoadBtn                = $Window.FindName("LoadBtn")
$HowItWorksBtn          = $Window.FindName("HowItWorksBtn")
$SubmitBtn              = $Window.FindName("SubmitBtn")
$TimesheetGrid          = $Window.FindName("TimesheetGrid")
$StatusText             = $Window.FindName("StatusText")
$NoteBox                = $Window.FindName("NoteBox")
$BulkChargeCodeCombo    = $Window.FindName("BulkChargeCodeCombo")
$ApplyBulkChargeCodeBtn = $Window.FindName("ApplyBulkChargeCodeBtn")
$PendingDraftBanner     = $Window.FindName("PendingDraftBanner")
$PendingDraftText       = $Window.FindName("PendingDraftText")
$ApplyPendingDraftBtn   = $Window.FindName("ApplyPendingDraftBtn")
$DiscardPendingDraftBtn = $Window.FindName("DiscardPendingDraftBtn")
$EditCellDayNoteBtn     = $Window.FindName("EditCellDayNoteBtn")
$GridSummarizeImportBtn = $Window.FindName("GridSummarizeImportBtn")

# Work Notes UI Elements
$DayButtons = @{
    Mon = $Window.FindName("DayBtnMon"); Tue = $Window.FindName("DayBtnTue"); Wed = $Window.FindName("DayBtnWed")
    Thu = $Window.FindName("DayBtnThu"); Fri = $Window.FindName("DayBtnFri"); Sat = $Window.FindName("DayBtnSat")
    Sun = $Window.FindName("DayBtnSun")
}
$AutoSaveBadge       = $Window.FindName("AutoSaveBadge")
$AutoSaveStatusText  = $Window.FindName("AutoSaveStatusText")
$AddBlockBtn         = $Window.FindName("AddBlockBtn")
$PasteRawBtn         = $Window.FindName("PasteRawBtn")
$ClearDayBtn         = $Window.FindName("ClearDayBtn")
$OpenMdBtn           = $Window.FindName("OpenMdBtn")
$SaveNowBtn          = $Window.FindName("SaveNowBtn")
$AiSettingsBtn       = $Window.FindName("AiSettingsBtn")
$ActiveDayHeading    = $Window.FindName("ActiveDayHeading")
$NotesScrollViewer   = $Window.FindName("NotesScrollViewer")
$BlocksHostPanel     = $Window.FindName("BlocksHostPanel")
$CanvasAddFooterBtn  = $Window.FindName("CanvasAddFooterBtn")
$DayLiveMetricsText  = $Window.FindName("DayLiveMetricsText")
$WeekLiveMetricsText = $Window.FindName("WeekLiveMetricsText")
$SummarizeDayBtn     = $Window.FindName("SummarizeDayBtn")
$SummarizeWeekBtn    = $Window.FindName("SummarizeWeekBtn")

# Footer Totals Elements
$TotMon = $Window.FindName("TotMon"); $TotTue = $Window.FindName("TotTue"); $TotWed = $Window.FindName("TotWed")
$TotThu = $Window.FindName("TotThu"); $TotFri = $Window.FindName("TotFri"); $TotSat = $Window.FindName("TotSat")
$TotSun = $Window.FindName("TotSun"); $TotWeek = $Window.FindName("TotWeek")

# Application State
$Global:OriginalData       = @()
$Global:LoadedDates        = @{}
$Global:LoadedGridWeekKey  = ""
$Global:CurrentWeekInfo    = Get-WeekInfoFromDate -Date ([datetime]::Today)
$Global:CurrentDaysBlocks  = $null
$Global:SelectedDayKey     = [datetime]::Today.ToString("ddd")
$Global:WorkLogDirty       = $false
$Global:SuppressWeekPick   = $true
$WeekPicker.SelectedDate   = [datetime]::Today
$Global:SuppressWeekPick   = $false

# ---------------------------------------------------------------------------
# HELPER FUNCTIONS: Token Status Badge, Cache Freshness, Row Tooltips & Totals
# ---------------------------------------------------------------------------
$BrushConv = New-Object System.Windows.Media.BrushConverter

$UpdateTokenStatusUI = {
    $Info = Get-JwtExpiryInfo -Token $TokenBox.Password
    $TokenStatusText.Text       = $Info.DisplayText
    $TokenStatusBadge.Background = $BrushConv.ConvertFromString($Info.BadgeBackground)
    $TokenStatusText.Foreground  = $BrushConv.ConvertFromString($Info.BadgeForeground)
}

$TokenBox.Add_PasswordChanged({
    $Clean = Get-NormalizedBearerToken -Token $TokenBox.Password
    if ($Clean -ne $TokenBox.Password) {
        $TokenBox.Password = $Clean
        return
    }
    &$UpdateTokenStatusUI
})

$UpdateCacheFreshnessUI = {
    $Count = if ($null -ne $Global:TicketCacheObj -and $null -ne $Global:TicketCacheObj.Tickets) { @($Global:TicketCacheObj.Tickets).Count } else { 0 }
    if ($Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($Global:TicketCacheObj.LastSyncedUtc)) {
        try {
            $LocalSync = ([datetime]::Parse($Global:TicketCacheObj.LastSyncedUtc)).ToLocalTime()
            $CacheFreshnessText.Text = "Tickets cached: $Count ($($LocalSync.ToString('ddd HH:mm')))"
        } catch {
            $CacheFreshnessText.Text = "Tickets cached: $Count"
        }
    } else {
        $CacheFreshnessText.Text = "No cached tickets yet (click Load Timesheet once to sync)"
    }
}

$UpdateRowDayTooltips = {
    param($Row)
    $Days = @("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")
    foreach ($D in $Days) {
        $NoteVal = if ($null -ne $Row.DayNotes -and $Row.DayNotes.ContainsKey($D)) { [string]$Row.DayNotes[$D] } else { "" }
        $HasNote = -not [string]::IsNullOrWhiteSpace($NoteVal)
        $Row."${D}HasNote" = $HasNote
        if ($HasNote) {
            $Row."${D}Tip" = "Per-Day Note ($D):`n$NoteVal"
        } elseif (-not [string]::IsNullOrWhiteSpace($Row.TicketNote)) {
            $Row."${D}Tip" = "Uses Ticket Note:`n$($Row.TicketNote)"
        } else {
            $Row."${D}Tip" = "Uses Default Note (click 'Edit Day Note' to add a $D note)"
        }
    }
}

$UpdateTotals = {
    $TMon = 0; $TTue = 0; $TWed = 0; $TThu = 0; $TFri = 0; $TSat = 0; $TSun = 0
    if ($null -ne $TimesheetGrid.ItemsSource) {
        foreach ($Row in $TimesheetGrid.ItemsSource) {
            $M = 0; [double]::TryParse($Row.Mon, [ref]$M) | Out-Null; $TMon += $M
            $T = 0; [double]::TryParse($Row.Tue, [ref]$T) | Out-Null; $TTue += $T
            $W = 0; [double]::TryParse($Row.Wed, [ref]$W) | Out-Null; $TWed += $W
            $Th= 0; [double]::TryParse($Row.Thu, [ref]$Th)| Out-Null; $TThu += $Th
            $F = 0; [double]::TryParse($Row.Fri, [ref]$F) | Out-Null; $TFri += $F
            $Sa= 0; [double]::TryParse($Row.Sat, [ref]$Sa)| Out-Null; $TSat += $Sa
            $Su= 0; [double]::TryParse($Row.Sun, [ref]$Su)| Out-Null; $TSun += $Su
            $Row.Total = [math]::Round($M + $T + $W + $Th + $F + $Sa + $Su, 2)
            & $UpdateRowDayTooltips $Row
        }
    }
    $TotMon.Text = [math]::Round($TMon, 2); $TotTue.Text = [math]::Round($TTue, 2); $TotWed.Text = [math]::Round($TWed, 2)
    $TotThu.Text = [math]::Round($TThu, 2); $TotFri.Text = [math]::Round($TFri, 2); $TotSat.Text = [math]::Round($TSat, 2); $TotSun.Text = [math]::Round($TSun, 2)
    $TotWeek.Text = [math]::Round($TMon + $TTue + $TWed + $TThu + $TFri + $TSat + $TSun, 2)
    try { $TimesheetGrid.Items.Refresh() } catch { }
}

$TestIsGridLoadedForCurrentWeek = {
    return ($null -ne $TimesheetGrid.ItemsSource -and $TimesheetGrid.ItemsSource.Count -gt 0 -and $Global:LoadedGridWeekKey -eq $Global:CurrentWeekInfo.WeekKey)
}

$GetUnsubmittedGridSummary = {
    $EntryCount = 0
    $TotalDelta = [decimal]0
    $DayTotals  = [ordered]@{ Mon=[decimal]0; Tue=[decimal]0; Wed=[decimal]0; Thu=[decimal]0; Fri=[decimal]0; Sat=[decimal]0; Sun=[decimal]0 }
    if ($null -ne $TimesheetGrid.ItemsSource -and $Global:OriginalData.Count -gt 0) {
        $OrigById = @{}
        foreach ($Orig in $Global:OriginalData) { $OrigById[[int]$Orig.TicketID] = $Orig }
        foreach ($Row in $TimesheetGrid.ItemsSource) {
            $Tid = [int]$Row.TicketID
            if (-not $OrigById.ContainsKey($Tid)) { continue }
            $OrigRow = $OrigById[$Tid]
            foreach ($D in @("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")) {
                $CurV = 0.0
                if ([double]::TryParse([string]$Row.$D, [ref]$CurV)) {
                    $Diff = [math]::Round([decimal]$CurV - [decimal]($OrigRow.$D), 4)
                    if ($Diff -gt 0) {
                        $EntryCount++
                        $TotalDelta += $Diff
                        $DayTotals[$D] += $Diff
                    }
                }
            }
        }
    }
    return [PSCustomObject]@{
        EntryCount      = $EntryCount
        TotalDeltaHours = [math]::Round([double]$TotalDelta, 2)
        DayTotals       = $DayTotals
    }
}

$GetEffectiveTicketCatalog = {
    if ($null -ne $TimesheetGrid.ItemsSource -and $TimesheetGrid.ItemsSource.Count -gt 0) {
        $Live = New-Object System.Collections.Generic.List[object]
        foreach ($Row in $TimesheetGrid.ItemsSource) {
            $Live.Add([PSCustomObject]@{
                TicketID      = [int]$Row.TicketID
                TicketType    = [string]$Row.TicketType
                ClientName    = [string]$Row.ClientName
                Project       = [string]$Row.Project
                TicketSummary = [string]$Row.TicketSummary
                DisplayLabel  = (Format-TicketDisplayLabel -TicketID ([int]$Row.TicketID) -ClientName ([string]$Row.ClientName) -Project ([string]$Row.Project) -TicketSummary ([string]$Row.TicketSummary))
            })
        }
        return @($Live.ToArray())
    }
    if ($null -ne $Global:TicketCacheObj -and $null -ne $Global:TicketCacheObj.Tickets) {
        return @($Global:TicketCacheObj.Tickets)
    }
    return @()
}

$GetTicketDropdownLabels = {
    $Catalog = &$GetEffectiveTicketCatalog
    $Ordered = New-Object System.Collections.Generic.List[string]
    $Seen    = @{}

    # 1. Special top options
    $Ordered.Add($script:UnlinkedTicketLabel); $Seen[$script:UnlinkedTicketLabel] = $true
    $Ordered.Add($script:InternalTicketLabel); $Seen[$script:InternalTicketLabel] = $true

    # 2. Recently used tickets this week float to the top
    if ($null -ne $Global:CurrentDaysBlocks) {
        foreach ($D in $Global:CurrentWeekInfo.DayNames) {
            foreach ($Blk in $Global:CurrentDaysBlocks[$D]) {
                $Lbl = if ($null -ne $Blk.TicketText) { $Blk.TicketText.Trim() } else { "" }
                if (-not [string]::IsNullOrWhiteSpace($Lbl) -and -not $Seen.ContainsKey($Lbl)) {
                    $Parsed = Parse-TicketSelectorText -Text $Lbl
                    if ($Parsed.Kind -eq "Ticket") {
                        $Ordered.Add($Lbl)
                        $Seen[$Lbl] = $true
                    }
                }
            }
        }
    }

    # 3. Full catalog alphabetically
    foreach ($T in $Catalog) {
        if (-not $Seen.ContainsKey($T.DisplayLabel)) {
            $Ordered.Add($T.DisplayLabel)
            $Seen[$T.DisplayLabel] = $true
        }
    }

    return @($Ordered.ToArray())
}

# ---------------------------------------------------------------------------
# AUTO-SAVE ENGINE (1.5s Debounce + 30s Hard Flush + Focus/Close/OS Shutdown)
# ---------------------------------------------------------------------------
$SetAutoSaveVisual = {
    param([string]$State, [string]$Text)
    $AutoSaveStatusText.Text = $Text
    switch ($State) {
        "saved" {
            $AutoSaveBadge.Background     = $BrushConv.ConvertFromString("#1E3A24")
            $AutoSaveStatusText.Foreground = $BrushConv.ConvertFromString("#7FE598")
        }
        "dirty" {
            $AutoSaveBadge.Background     = $BrushConv.ConvertFromString("#4A3B12")
            $AutoSaveStatusText.Foreground = $BrushConv.ConvertFromString("#FFD966")
        }
        "error" {
            $AutoSaveBadge.Background     = $BrushConv.ConvertFromString("#5A1D1D")
            $AutoSaveStatusText.Foreground = $BrushConv.ConvertFromString("#F48771")
        }
    }
}

$SaveWorkLogNow = {
    param([string]$SnapshotReason = "hourly", [bool]$Force = $false)
    if ($null -eq $Global:CurrentDaysBlocks -or $null -eq $Global:CurrentWeekInfo) { return }
    if (-not $Global:WorkLogDirty -and -not $Force) { return }

    try {
        $Res = Save-WeekWorkLog -Paths $Global:DataPaths -WeekInfo $Global:CurrentWeekInfo -DaysBlocks $Global:CurrentDaysBlocks -SnapshotReason $SnapshotReason
        $Global:WorkLogDirty = $false
        $Label = if ($SnapshotReason -ne "hourly") { "Saved + snapshot ($($Res.SavedAt.ToString('HH:mm:ss')))" } else { "Auto-saved $($Res.SavedAt.ToString('HH:mm:ss'))" }
        &$SetAutoSaveVisual "saved" $Label
    } catch {
        &$SetAutoSaveVisual "error" "Save error: $($_.Exception.Message)"
    }
}

$DebounceSaveTimer = New-Object System.Windows.Threading.DispatcherTimer
$DebounceSaveTimer.Interval = [TimeSpan]::FromMilliseconds(1500)
$DebounceSaveTimer.Add_Tick({
    $DebounceSaveTimer.Stop()
    &$SaveWorkLogNow "hourly" $false
})

$HardFlushTimer = New-Object System.Windows.Threading.DispatcherTimer
$HardFlushTimer.Interval = [TimeSpan]::FromSeconds(30)
$HardFlushTimer.Add_Tick({
    if ($Global:WorkLogDirty) {
        &$SaveWorkLogNow "hourly" $false
    }
})
$HardFlushTimer.Start()

$JwtCountdownTimer = New-Object System.Windows.Threading.DispatcherTimer
$JwtCountdownTimer.Interval = [TimeSpan]::FromSeconds(30)
$JwtCountdownTimer.Add_Tick({ &$UpdateTokenStatusUI })
$JwtCountdownTimer.Start()

$MarkWorkLogDirty = {
    $Global:WorkLogDirty = $true
    &$SetAutoSaveVisual "dirty" "Unsaved changes..."
    $DebounceSaveTimer.Stop()
    $DebounceSaveTimer.Start()
}

# ---------------------------------------------------------------------------
# WORK NOTES UI: LIVE METRICS, DAY TABS & INLINE NOTEPAD++ BLOCK RENDERER
# ---------------------------------------------------------------------------
$UpdateWorkNotesMetrics = {
    if ($null -eq $Global:CurrentDaysBlocks -or $null -eq $Global:CurrentWeekInfo) { return }

    $WeekTotalRounded = [decimal]0
    $WeekUnlinked     = 0
    $WeekOpen         = 0

    foreach ($D in $Global:CurrentWeekInfo.DayNames) {
        $M = Get-DaySummaryMetrics -Blocks $Global:CurrentDaysBlocks[$D]
        $WeekTotalRounded += $M.TotalRoundedHours
        $WeekUnlinked     += $M.UnlinkedCount
        $WeekOpen         += $M.OpenBlocks

        $Btn = $DayButtons[$D]
        $DateNum = $Global:CurrentWeekInfo.DayDates[$D].Day
        $HrsLabel = if ($M.TotalRoundedHours -gt 0) { " ({0:0.##}h)" -f [double]$M.TotalRoundedHours } else { "" }
        $Btn.Content = "$D $DateNum$HrsLabel"

        if ($D -eq $Global:SelectedDayKey) {
            $Btn.Background = $BrushConv.ConvertFromString("#0E639C")
            $Btn.Foreground = $BrushConv.ConvertFromString("#FFFFFF")
            $Btn.BorderBrush = $BrushConv.ConvertFromString("#3794FF")
        } else {
            $Btn.Background = $BrushConv.ConvertFromString("#333337")
            $Btn.Foreground = $BrushConv.ConvertFromString("#CCCCCC")
            $Btn.BorderBrush = $BrushConv.ConvertFromString("#45454A")
        }
    }

    $DayM = Get-DaySummaryMetrics -Blocks $Global:CurrentDaysBlocks[$Global:SelectedDayKey]
    $SelDate = $Global:CurrentWeekInfo.DayDates[$Global:SelectedDayKey]
    $ActiveDayHeading.Text = "$($Global:SelectedDayKey) $($SelDate.ToString('dd MMM yyyy'))  |  $($Global:CurrentWeekInfo.WeekKey)"

    $Breakdown = if (-not [string]::IsNullOrWhiteSpace($DayM.BreakdownText)) { "  —  $($DayM.BreakdownText)" } else { "" }
    $WarnParts = New-Object System.Collections.Generic.List[string]
    if ($DayM.InvalidBlocks -gt 0) { $WarnParts.Add("⚠ $($DayM.InvalidBlocks) invalid time(s)") }
    if ($DayM.OverlapCount -gt 0)  { $WarnParts.Add("⚠ $($DayM.OverlapCount) time overlap(s)") }
    if ($DayM.OpenBlocks -gt 0)    { $WarnParts.Add("$($DayM.OpenBlocks) in progress") }
    $WarnPart  = if ($WarnParts.Count -gt 0) { "  |  " + ($WarnParts.ToArray() -join " · ") } else { "" }
    $DayLiveMetricsText.Text  = "TODAY: $($DayM.CompletedBlocks) block(s) · $([math]::Round([double]$DayM.TotalRoundedHours, 2))h rounded$Breakdown$WarnPart"
    $WeekLiveMetricsText.Text = "WEEK $($Global:CurrentWeekInfo.WeekKey): $([math]::Round([double]$WeekTotalRounded, 2))h rounded  ·  $WeekUnlinked unlinked  ·  $WeekOpen open"
}

$GetBlockAccentBrush = {
    param([string]$TicketText)
    $Parsed = Parse-TicketSelectorText -Text $TicketText
    switch ($Parsed.Kind) {
        "Ticket"   { return $BrushConv.ConvertFromString("#007ACC") }
        "Internal" { return $BrushConv.ConvertFromString("#C586C0") }
        default    { return $BrushConv.ConvertFromString("#D7BA7D") }
    }
}

$CreateInlineBlockControl = $null
$RenderCurrentDayBlocks   = $null
$AddNewBlockToCurrentDay  = $null

$CreateInlineBlockControl = {
    param($Block, [int]$Index, [string[]]$TicketOptions)

    $OuterBorder = New-Object System.Windows.Controls.Border
    $OuterBorder.Background      = $BrushConv.ConvertFromString("#1E1E1E")
    $OuterBorder.BorderBrush     = (& $GetBlockAccentBrush $Block.TicketText)
    $OuterBorder.BorderThickness = New-Object System.Windows.Thickness(3, 0, 0, 0)
    $OuterBorder.Padding         = New-Object System.Windows.Thickness(12, 4, 8, 6)
    $OuterBorder.Margin          = New-Object System.Windows.Thickness(0, 0, 0, 16)

    $Stack = New-Object System.Windows.Controls.StackPanel
    $OuterBorder.Child = $Stack

    # --- LINE 1: [ticket selector] + reorder/delete buttons ---
    $Row1 = New-Object System.Windows.Controls.DockPanel
    $Row1.Margin = New-Object System.Windows.Thickness(0, 0, 0, 4)

    $ActionBtns = New-Object System.Windows.Controls.StackPanel
    $ActionBtns.Orientation = "Horizontal"
    [System.Windows.Controls.DockPanel]::SetDock($ActionBtns, [System.Windows.Controls.Dock]::Right)

    $UpBtn = New-Object System.Windows.Controls.Button
    $UpBtn.Content = "▲"; $UpBtn.Width = 24; $UpBtn.Height = 22; $UpBtn.Margin = New-Object System.Windows.Thickness(4, 0, 0, 0)
    $UpBtn.Background = $BrushConv.ConvertFromString("#2D2D30"); $UpBtn.Foreground = $BrushConv.ConvertFromString("#AAAAAA")
    $UpBtn.BorderThickness = New-Object System.Windows.Thickness(0); $UpBtn.ToolTip = "Move block up"

    $DownBtn = New-Object System.Windows.Controls.Button
    $DownBtn.Content = "▼"; $DownBtn.Width = 24; $DownBtn.Height = 22; $DownBtn.Margin = New-Object System.Windows.Thickness(2, 0, 0, 0)
    $DownBtn.Background = $BrushConv.ConvertFromString("#2D2D30"); $DownBtn.Foreground = $BrushConv.ConvertFromString("#AAAAAA")
    $DownBtn.BorderThickness = New-Object System.Windows.Thickness(0); $DownBtn.ToolTip = "Move block down"

    $DelBtn = New-Object System.Windows.Controls.Button
    $DelBtn.Content = "×"; $DelBtn.Width = 24; $DelBtn.Height = 22; $DelBtn.Margin = New-Object System.Windows.Thickness(4, 0, 0, 0)
    $DelBtn.Background = $BrushConv.ConvertFromString("#2D2D30"); $DelBtn.Foreground = $BrushConv.ConvertFromString("#F48771")
    $DelBtn.BorderThickness = New-Object System.Windows.Thickness(0); $DelBtn.FontWeight = "Bold"; $DelBtn.ToolTip = "Delete block"

    $ActionBtns.Children.Add($UpBtn)   | Out-Null
    $ActionBtns.Children.Add($DownBtn) | Out-Null
    $ActionBtns.Children.Add($DelBtn)  | Out-Null
    $Row1.Children.Add($ActionBtns)    | Out-Null

    $TicketCombo = New-Object System.Windows.Controls.ComboBox
    $TicketCombo.IsEditable = $true
    $TicketCombo.IsTextSearchEnabled = $false
    $TicketCombo.StaysOpenOnEdit = $true
    $TicketCombo.IsSynchronizedWithCurrentItem = $false
    $TicketCombo.MinWidth = 680
    $TicketCombo.MaxWidth = 1150
    $TicketCombo.HorizontalAlignment = "Left"
    $TicketCombo.Height = 26
    $TicketCombo.FontFamily = New-Object System.Windows.Media.FontFamily("Consolas")
    $TicketCombo.FontSize = 12.5
    $TicketCombo.ToolTip = "Select or type to filter cached Halo tickets (client, project, #ID, summary)"

    $TicketView = New-Object System.Windows.Data.ListCollectionView(,$TicketOptions)
    $TicketCombo.ItemsSource = $TicketView
    if ($TicketOptions -contains $Block.TicketText) {
        $TicketCombo.SelectedItem = $Block.TicketText
    } else {
        $TicketCombo.SelectedIndex = -1
    }
    $TicketCombo.Text = $Block.TicketText
    $Row1.Children.Add($TicketCombo) | Out-Null
    $Stack.Children.Add($Row1)       | Out-Null

    # --- LINE 2: [start time selector] + [Now] ---
    $Row2 = New-Object System.Windows.Controls.StackPanel
    $Row2.Orientation = "Horizontal"
    $Row2.Margin = New-Object System.Windows.Thickness(0, 0, 0, 4)

    $StartLbl = New-Object System.Windows.Controls.TextBlock
    $StartLbl.Text = "Start:"; $StartLbl.Width = 48; $StartLbl.VerticalAlignment = "Center"
    $StartLbl.Foreground = $BrushConv.ConvertFromString("#858585"); $StartLbl.FontFamily = New-Object System.Windows.Media.FontFamily("Consolas"); $StartLbl.FontSize = 12

    $StartCombo = New-Object System.Windows.Controls.ComboBox
    $StartCombo.IsEditable = $true; $StartCombo.Width = 84; $StartCombo.Height = 24
    $StartCombo.FontFamily = New-Object System.Windows.Media.FontFamily("Consolas"); $StartCombo.FontSize = 12.5
    $StartCombo.ItemsSource = $Global:TimeDropdownOptions
    $StartCombo.Text = $Block.StartTime

    $StartNowBtn = New-Object System.Windows.Controls.Button
    $StartNowBtn.Content = "Now"; $StartNowBtn.Margin = New-Object System.Windows.Thickness(6, 0, 0, 0); $StartNowBtn.Padding = New-Object System.Windows.Thickness(7, 1, 7, 1)
    $StartNowBtn.Height = 24; $StartNowBtn.Background = $BrushConv.ConvertFromString("#2D2D30"); $StartNowBtn.Foreground = $BrushConv.ConvertFromString("#9CDCFE")
    $StartNowBtn.BorderBrush = $BrushConv.ConvertFromString("#3E3E42"); $StartNowBtn.FontSize = 11

    $Row2.Children.Add($StartLbl)    | Out-Null
    $Row2.Children.Add($StartCombo)  | Out-Null
    $Row2.Children.Add($StartNowBtn) | Out-Null
    $Stack.Children.Add($Row2)       | Out-Null

    # --- LINE 3: <my notes> (borderless dark Notepad++ auto-growing TextBox) ---
    $NotesBox = New-Object System.Windows.Controls.TextBox
    $NotesBox.Text = $Block.Notes
    $NotesBox.AcceptsReturn = $true
    $NotesBox.AcceptsTab = $true
    $NotesBox.TextWrapping = "Wrap"
    $NotesBox.MinHeight = 52
    $NotesBox.Background = $BrushConv.ConvertFromString("#1E1E1E")
    $NotesBox.Foreground = $BrushConv.ConvertFromString("#D4D4D4")
    $NotesBox.CaretBrush = $BrushConv.ConvertFromString("#FFFFFF")
    $NotesBox.SelectionBrush = $BrushConv.ConvertFromString("#264F78")
    $NotesBox.BorderThickness = New-Object System.Windows.Thickness(0)
    $NotesBox.FontFamily = New-Object System.Windows.Media.FontFamily("Consolas")
    $NotesBox.FontSize = 13.5
    $NotesBox.Padding = New-Object System.Windows.Thickness(2, 6, 4, 6)
    $NotesBox.Margin  = New-Object System.Windows.Thickness(0, 2, 0, 2)
    $Stack.Children.Add($NotesBox) | Out-Null

    # --- LINE 4: [end time selector] + [Now] + live duration badge ---
    $Row4 = New-Object System.Windows.Controls.StackPanel
    $Row4.Orientation = "Horizontal"
    $Row4.Margin = New-Object System.Windows.Thickness(0, 2, 0, 0)

    $EndLbl = New-Object System.Windows.Controls.TextBlock
    $EndLbl.Text = "End:"; $EndLbl.Width = 48; $EndLbl.VerticalAlignment = "Center"
    $EndLbl.Foreground = $BrushConv.ConvertFromString("#858585"); $EndLbl.FontFamily = New-Object System.Windows.Media.FontFamily("Consolas"); $EndLbl.FontSize = 12

    $EndCombo = New-Object System.Windows.Controls.ComboBox
    $EndCombo.IsEditable = $true; $EndCombo.Width = 84; $EndCombo.Height = 24
    $EndCombo.FontFamily = New-Object System.Windows.Media.FontFamily("Consolas"); $EndCombo.FontSize = 12.5
    $EndCombo.ItemsSource = $Global:TimeDropdownOptions
    $EndCombo.Text = $Block.EndTime

    $EndNowBtn = New-Object System.Windows.Controls.Button
    $EndNowBtn.Content = "Now"; $EndNowBtn.Margin = New-Object System.Windows.Thickness(6, 0, 12, 0); $EndNowBtn.Padding = New-Object System.Windows.Thickness(7, 1, 7, 1)
    $EndNowBtn.Height = 24; $EndNowBtn.Background = $BrushConv.ConvertFromString("#2D2D30"); $EndNowBtn.Foreground = $BrushConv.ConvertFromString("#9CDCFE")
    $EndNowBtn.BorderBrush = $BrushConv.ConvertFromString("#3E3E42"); $EndNowBtn.FontSize = 11

    $DurBadge = New-Object System.Windows.Controls.TextBlock
    $DurBadge.VerticalAlignment = "Center"
    $DurBadge.FontFamily = New-Object System.Windows.Media.FontFamily("Consolas")
    $DurBadge.FontSize = 12

    $RefreshDurationBadge = {
        $Mins = Get-BlockDurationMinutes -StartTime $Block.StartTime -EndTime $Block.EndTime
        $DurBadge.Text = Format-DurationBadge -StartTime $Block.StartTime -EndTime $Block.EndTime
        if ($null -eq $Mins) {
            $DurBadge.Foreground = $BrushConv.ConvertFromString("#D7BA7D")
        } elseif ($Mins -lt 0) {
            $DurBadge.Foreground = $BrushConv.ConvertFromString("#F48771")
        } else {
            $DurBadge.Foreground = $BrushConv.ConvertFromString("#7FE598")
        }
    }
    &$RefreshDurationBadge

    $Row4.Children.Add($EndLbl)    | Out-Null
    $Row4.Children.Add($EndCombo)  | Out-Null
    $Row4.Children.Add($EndNowBtn) | Out-Null
    $Row4.Children.Add($DurBadge)  | Out-Null
    $Stack.Children.Add($Row4)     | Out-Null

    # --- EVENT WIRING (Closures bound to this block) ---
    $SyncTicketText = {
        $Block.TicketText = $TicketCombo.Text
        $OuterBorder.BorderBrush = (& $GetBlockAccentBrush $Block.TicketText)
        &$MarkWorkLogDirty
        &$UpdateWorkNotesMetrics
    }.GetNewClosure()

    $TicketCombo.Add_SelectionChanged({
        if ($null -ne $TicketCombo.SelectedItem) {
            $Block.TicketText = [string]$TicketCombo.SelectedItem
            $OuterBorder.BorderBrush = (& $GetBlockAccentBrush $Block.TicketText)
            &$MarkWorkLogDirty
            &$UpdateWorkNotesMetrics
        }
    }.GetNewClosure())

    $TicketCombo.Add_LostFocus({
        $SavedText = $TicketCombo.Text
        $TicketView.Filter = $null
        if ($TicketCombo.Text -ne $SavedText) {
            $TicketCombo.Text = $SavedText
        }
        & $SyncTicketText
    }.GetNewClosure())

    # Live contains-filtering when typing in the Ticket ComboBox
    $TicketCombo.Add_Loaded({
        $EditTb = $TicketCombo.Template.FindName("PART_EditableTextBox", $TicketCombo)
        if ($null -ne $EditTb) {
            $EditTb.Add_KeyUp({
                param($s, $e)
                if ($e.Key -in @([System.Windows.Input.Key]::Up, [System.Windows.Input.Key]::Down, [System.Windows.Input.Key]::Left, [System.Windows.Input.Key]::Right, [System.Windows.Input.Key]::Enter, [System.Windows.Input.Key]::Tab, [System.Windows.Input.Key]::Escape)) {
                    return
                }
                $Typed = $EditTb.Text
                $Caret = $EditTb.CaretIndex
                $Block.TicketText = $Typed
                $OuterBorder.BorderBrush = (& $GetBlockAccentBrush $Typed)
                &$MarkWorkLogDirty

                if ([string]::IsNullOrWhiteSpace($Typed) -or ($TicketOptions -contains $Typed)) {
                    $TicketView.Filter = $null
                } else {
                    $Pattern = $Typed
                    $TicketView.Filter = { param($Item) ([string]$Item).IndexOf($Pattern, [System.StringComparison]::OrdinalIgnoreCase) -ge 0 }.GetNewClosure()
                    if (-not $TicketView.IsEmpty) {
                        $TicketCombo.IsDropDownOpen = $true
                    }
                }
                if ($EditTb.Text -ne $Typed) { $EditTb.Text = $Typed }
                $EditTb.CaretIndex = [math]::Min($Caret, $EditTb.Text.Length)
                $EditTb.SelectionLength = 0
            }.GetNewClosure())
        }
    }.GetNewClosure())

    $SyncStartTime = {
        $Raw = $StartCombo.Text
        $Norm = ConvertTo-NormalizedHHmm -InputText $Raw
        if ($null -ne $Norm -and $Norm -ne "" -and $Norm -ne $Raw) {
            $StartCombo.Text = $Norm
            $Block.StartTime = $Norm
        } else {
            $Block.StartTime = $Raw.Trim()
        }
        &$RefreshDurationBadge
        &$MarkWorkLogDirty
        &$UpdateWorkNotesMetrics
    }.GetNewClosure()

    $StartCombo.Add_LostFocus($SyncStartTime)
    $StartCombo.Add_SelectionChanged({
        if ($null -ne $StartCombo.SelectedItem) {
            $Block.StartTime = [string]$StartCombo.SelectedItem
            &$RefreshDurationBadge
            &$MarkWorkLogDirty
            &$UpdateWorkNotesMetrics
        }
    }.GetNewClosure())

    $StartNowBtn.Add_Click({
        $NowStr = [datetime]::Now.ToString("HH:mm")
        $StartCombo.Text = $NowStr
        $Block.StartTime = $NowStr
        &$RefreshDurationBadge
        &$MarkWorkLogDirty
        &$UpdateWorkNotesMetrics
    }.GetNewClosure())

    $SyncEndTime = {
        $Raw = $EndCombo.Text
        $Norm = ConvertTo-NormalizedHHmm -InputText $Raw
        if ($null -ne $Norm -and $Norm -ne "" -and $Norm -ne $Raw) {
            $EndCombo.Text = $Norm
            $Block.EndTime = $Norm
        } else {
            $Block.EndTime = $Raw.Trim()
        }
        &$RefreshDurationBadge
        &$MarkWorkLogDirty
        &$UpdateWorkNotesMetrics
    }.GetNewClosure()

    $EndCombo.Add_LostFocus($SyncEndTime)
    $EndCombo.Add_SelectionChanged({
        if ($null -ne $EndCombo.SelectedItem) {
            $Block.EndTime = [string]$EndCombo.SelectedItem
            &$RefreshDurationBadge
            &$MarkWorkLogDirty
            &$UpdateWorkNotesMetrics
        }
    }.GetNewClosure())

    $EndNowBtn.Add_Click({
        $NowStr = [datetime]::Now.ToString("HH:mm")
        $EndCombo.Text = $NowStr
        $Block.EndTime = $NowStr
        &$RefreshDurationBadge
        &$MarkWorkLogDirty
        &$UpdateWorkNotesMetrics
    }.GetNewClosure())

    $NotesBox.Add_TextChanged({
        $Block.Notes = $NotesBox.Text
        &$MarkWorkLogDirty
    }.GetNewClosure())

    # Ctrl+Enter inside Notes: stamp End=Now if blank and add next block starting at Now
    $NotesBox.Add_PreviewKeyDown({
        param($s, $e)
        if ($e.Key -eq [System.Windows.Input.Key]::Return -and ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control)) {
            $e.Handled = $true
            $NowStr = [datetime]::Now.ToString("HH:mm")
            if ([string]::IsNullOrWhiteSpace($Block.EndTime)) {
                $Block.EndTime = $NowStr
                $EndCombo.Text = $NowStr
                &$RefreshDurationBadge
            }
            & $AddNewBlockToCurrentDay $NowStr
        }
    }.GetNewClosure())

    $UpBtn.Add_Click({
        $List = $Global:CurrentDaysBlocks[$Global:SelectedDayKey]
        $CurIdx = $List.IndexOf($Block)
        if ($CurIdx -gt 0) {
            $List.RemoveAt($CurIdx)
            $List.Insert($CurIdx - 1, $Block)
            &$MarkWorkLogDirty
            &$RenderCurrentDayBlocks
        }
    }.GetNewClosure())

    $DownBtn.Add_Click({
        $List = $Global:CurrentDaysBlocks[$Global:SelectedDayKey]
        $CurIdx = $List.IndexOf($Block)
        if ($CurIdx -ge 0 -and $CurIdx -lt ($List.Count - 1)) {
            $List.RemoveAt($CurIdx)
            $List.Insert($CurIdx + 1, $Block)
            &$MarkWorkLogDirty
            &$RenderCurrentDayBlocks
        }
    }.GetNewClosure())

    $DelBtn.Add_Click({
        $List = $Global:CurrentDaysBlocks[$Global:SelectedDayKey]
        if (-not [string]::IsNullOrWhiteSpace($Block.Notes)) {
            $Conf = [System.Windows.MessageBox]::Show("Delete this note block?`n`nTicket: $($Block.TicketText)`nTime: $($Block.StartTime) - $($Block.EndTime)", "Confirm Delete", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
            if ($Conf -ne [System.Windows.MessageBoxResult]::Yes) { return }
        }
        $List.Remove($Block) | Out-Null
        &$MarkWorkLogDirty
        &$RenderCurrentDayBlocks
    }.GetNewClosure())

    return [PSCustomObject]@{
        Control     = $OuterBorder
        NotesBox    = $NotesBox
        TicketCombo = $TicketCombo
    }
}

$RenderCurrentDayBlocks = {
    param([bool]$FocusLastNotes = $false)
    $BlocksHostPanel.Children.Clear()
    if ($null -eq $Global:CurrentDaysBlocks) { return }

    $DayList = $Global:CurrentDaysBlocks[$Global:SelectedDayKey]
    if ($DayList.Count -eq 0) {
        # Always show one fresh ready-to-type block for the day
        $DayList.Add((New-WorkLogBlock -StartTime ([datetime]::Now.ToString("HH:mm"))))
    }

    $TicketOptions = &$GetTicketDropdownLabels
    $LastCreated = $null
    for ($i = 0; $i -lt $DayList.Count; $i++) {
        $Created = & $CreateInlineBlockControl $DayList[$i] $i $TicketOptions
        $BlocksHostPanel.Children.Add($Created.Control) | Out-Null
        $LastCreated = $Created
    }

    &$UpdateWorkNotesMetrics

    if ($FocusLastNotes -and $null -ne $LastCreated) {
        $NotesScrollViewer.ScrollToEnd()
        $TargetBox = $LastCreated.NotesBox
        $Window.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Input, [Action]{
            $TargetBox.Focus() | Out-Null
        }.GetNewClosure()) | Out-Null
    }
}

$AddNewBlockToCurrentDay = {
    param([string]$StartTimeOverride = "")
    $NowStr = if (-not [string]::IsNullOrWhiteSpace($StartTimeOverride)) { $StartTimeOverride } else { [datetime]::Now.ToString("HH:mm") }
    $DayList = $Global:CurrentDaysBlocks[$Global:SelectedDayKey]

    # Auto-close previous block's EndTime if still open and has content
    if ($DayList.Count -gt 0) {
        $Prev = $DayList[$DayList.Count - 1]
        if ([string]::IsNullOrWhiteSpace($Prev.EndTime) -and (-not [string]::IsNullOrWhiteSpace($Prev.Notes) -or -not [string]::IsNullOrWhiteSpace($Prev.StartTime))) {
            $Prev.EndTime = $NowStr
        }
    }

    $DayList.Add((New-WorkLogBlock -StartTime $NowStr))
    &$MarkWorkLogDirty
    & $RenderCurrentDayBlocks $true
}

$RefreshPendingDraftBanner = {
    $Draft = Get-PendingAiDraft -Paths $Global:DataPaths -WeekKey $Global:CurrentWeekInfo.WeekKey
    if ($null -ne $Draft) {
        $Count = @($Draft.Entries).Count
        $PendingDraftText.Text = "Pending approved AI draft for $($Draft.WeekKey) ($Count entries ready to apply)."
        $PendingDraftBanner.Visibility = "Visible"
    } else {
        $PendingDraftBanner.Visibility = "Collapsed"
    }
}

$LoadWeekWorkLog = {
    param([datetime]$DateForWeek, [string]$PreferredDay = "")

    # Flush current week's changes before switching
    &$SaveWorkLogNow "hourly" $false

    $Global:CurrentWeekInfo = Get-WeekInfoFromDate -Date $DateForWeek
    $Loaded = Read-WeekWorkLog -Paths $Global:DataPaths -WeekInfo $Global:CurrentWeekInfo
    $Global:CurrentDaysBlocks = $Loaded.DaysBlocks
    $Global:WorkLogDirty = $false

    if (-not [string]::IsNullOrWhiteSpace($PreferredDay) -and $Global:CurrentWeekInfo.DayNames -contains $PreferredDay) {
        $Global:SelectedDayKey = $PreferredDay
    } elseif ([datetime]::Today -ge $Global:CurrentWeekInfo.Monday -and [datetime]::Today -le $Global:CurrentWeekInfo.Sunday) {
        $Global:SelectedDayKey = [datetime]::Today.ToString("ddd")
    } else {
        $Global:SelectedDayKey = "Mon"
    }

    if (-not [string]::IsNullOrWhiteSpace($Loaded.RecoveryMessage)) {
        &$SetAutoSaveVisual "dirty" $Loaded.RecoveryMessage
    } else {
        &$SetAutoSaveVisual "saved" "Loaded $($Global:CurrentWeekInfo.WeekKey).md"
    }

    & $RenderCurrentDayBlocks $false
    &$RefreshPendingDraftBanner
}

# Wire Day Pill clicks
foreach ($DKey in $DayButtons.Keys) {
    $Btn = $DayButtons[$DKey]
    $Btn.Add_Click({
        param($s, $e)
        &$SaveWorkLogNow "hourly" $false
        $Global:SelectedDayKey = [string]$s.Tag
        & $RenderCurrentDayBlocks $false
    })
}

$AddBlockBtn.Add_Click({ & $AddNewBlockToCurrentDay "" })
$CanvasAddFooterBtn.Add_Click({ & $AddNewBlockToCurrentDay "" })
$SaveNowBtn.Add_Click({ &$SaveWorkLogNow "manual" $true })
$AiSettingsBtn.Add_Click({
    if (Show-AiSettingsDialog -Owner $Window -Paths $Global:DataPaths) {
        $Global:HaloUrl = ([string](Get-AiConfig -Paths $Global:DataPaths).halo_url).Trim().TrimEnd('/')
    }
})

$ClearDayBtn.Add_Click({
    if ($null -eq $Global:CurrentDaysBlocks -or $null -eq $Global:CurrentWeekInfo) { return }
    $DayKey = $Global:SelectedDayKey
    $DayList = $Global:CurrentDaysBlocks[$DayKey]
    $DayDateStr = $Global:CurrentWeekInfo.DayDates[$DayKey].ToString("dd MMM yyyy")

    $HasContent = ($DayList.Count -gt 1) -or ($DayList.Count -eq 1 -and (-not [string]::IsNullOrWhiteSpace($DayList[0].Notes) -or -not [string]::IsNullOrWhiteSpace($DayList[0].EndTime) -or (Parse-TicketSelectorText -Text $DayList[0].TicketText).Kind -ne "Unlinked"))
    if (-not $HasContent) {
        $DayList.Clear()
        & $RenderCurrentDayBlocks $false
        return
    }

    $Confirm = [System.Windows.MessageBox]::Show(
        "Clear all $($DayList.Count) work note block(s) for $DayKey ($DayDateStr)?`n`nOther days in this week will NOT be affected. A safety backup snapshot will be saved first.",
        "Clear $DayKey Work Notes",
        [System.Windows.MessageBoxButton]::YesNo,
        [System.Windows.MessageBoxImage]::Warning
    )
    if ($Confirm -ne [System.Windows.MessageBoxResult]::Yes) { return }

    # Save a pre-clear snapshot before wiping the day
    &$SaveWorkLogNow "pre-clear" $true

    $DayList.Clear()
    $Global:WorkLogDirty = $true
    & $RenderCurrentDayBlocks $false
    &$SaveWorkLogNow "hourly" $true
    &$SetAutoSaveVisual "saved" "Cleared $DayKey (backup snapshot saved)"
})

$OpenMdBtn.Add_Click({
    &$SaveWorkLogNow "hourly" $true
    $Path = Get-WorkLogFilePath -Paths $Global:DataPaths -WeekKey $Global:CurrentWeekInfo.WeekKey
    if (Test-Path -LiteralPath $Path) {
        Start-Process -FilePath $Path
    }
})

$PasteRawBtn.Add_Click({
    [xml]$PasteXAML = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Paste Raw Notepad++ Work Notes" Height="460" Width="620" WindowStartupLocation="CenterScreen" ResizeMode="CanResizeWithGrip">
    <Grid Margin="14">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <TextBlock Grid.Row="0" TextWrapping="Wrap" Margin="0,0,0,8" FontSize="12" Foreground="#333"
                   Text="Paste your timestamp-separated notes (e.g. 1530 / notes / 1600 / break / 1630 / notes / 1730). Break blocks are skipped automatically and work blocks are added to the current day ready for ticket linking or AI matching."/>
        <TextBox Name="RawInputBox" Grid.Row="1" AcceptsReturn="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto"
                 Background="#1E1E1E" Foreground="#D4D4D4" CaretBrush="White" FontFamily="Consolas" FontSize="13" Padding="8"/>
        <StackPanel Grid.Row="2" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
            <Button Name="ImportRawOkBtn" Content="Convert &amp; Append Blocks" Width="175" Height="30" Margin="0,0,10,0" Background="#0078D7" Foreground="White" FontWeight="Bold"/>
            <Button Name="ImportRawCancelBtn" Content="Cancel" Width="85" Height="30" IsCancel="True"/>
        </StackPanel>
    </Grid>
</Window>
"@
    $PR = New-Object System.Xml.XmlNodeReader $PasteXAML
    $PDlg = [Windows.Markup.XamlReader]::Load($PR)
    $PDlg.Owner = $Window
    $RawBox = $PDlg.FindName("RawInputBox")
    $PDlg.FindName("ImportRawOkBtn").Add_Click({ $PDlg.DialogResult = $true })
    $PDlg.Add_ContentRendered({ $RawBox.Focus() | Out-Null })

    if ($PDlg.ShowDialog() -eq $true -and -not [string]::IsNullOrWhiteSpace($RawBox.Text)) {
        $ParsedBlocks = ConvertFrom-RawNotepadLog -RawText $RawBox.Text
        if ($ParsedBlocks.Count -eq 0) {
            [System.Windows.MessageBox]::Show("No timestamped work blocks were detected. Make sure timestamps (like 1530 or 15:30) are on their own lines.", "Nothing Imported", 0, 48) | Out-Null
            return
        }
        $DayList = $Global:CurrentDaysBlocks[$Global:SelectedDayKey]
        # Remove single empty default placeholder block if present (and not yet linked to a ticket)
        if ($DayList.Count -eq 1 -and [string]::IsNullOrWhiteSpace($DayList[0].Notes) -and [string]::IsNullOrWhiteSpace($DayList[0].EndTime) -and (Parse-TicketSelectorText -Text $DayList[0].TicketText).Kind -eq "Unlinked") {
            $DayList.Clear()
        }
        foreach ($B in $ParsedBlocks) { $DayList.Add($B) }
        &$MarkWorkLogDirty
        &$SaveWorkLogNow "hourly" $true
        & $RenderCurrentDayBlocks $false
        [System.Windows.MessageBox]::Show("Imported $($ParsedBlocks.Count) work block(s) into $($Global:SelectedDayKey).", "Raw Notes Imported", 0, 64) | Out-Null
    }
})

# WeekPicker change syncs Work Notes week
$WeekPicker.Add_SelectedDateChanged({
    if ($Global:SuppressWeekPick -or $null -eq $WeekPicker.SelectedDate) { return }
    $NewInfo = Get-WeekInfoFromDate -Date $WeekPicker.SelectedDate
    if ($NewInfo.WeekKey -ne $Global:CurrentWeekInfo.WeekKey) {
        & $LoadWeekWorkLog $WeekPicker.SelectedDate ""
    }
})

# Flush auto-save on tab switch, Alt+Tab deactivate, window close, and OS shutdown/logoff
$MainTabs.Add_SelectionChanged({
    &$SaveWorkLogNow "hourly" $false
    &$RefreshPendingDraftBanner
})
$Window.Add_Deactivated({ &$SaveWorkLogNow "hourly" $false })
$Window.Add_Closing({
    param($s, $e)
    &$SaveWorkLogNow "hourly" $false
    $PendingGrid = &$GetUnsubmittedGridSummary
    if ($PendingGrid.EntryCount -gt 0) {
        $CloseAns = [System.Windows.MessageBox]::Show(
            "You have $($PendingGrid.EntryCount) unsubmitted time entry/entries (+$($PendingGrid.TotalDeltaHours)h) in the Timesheet Grid that have NOT been posted to HaloPSA.`n`n(Your Work Notes are safely auto-saved.)`n`nClose anyway and discard unsubmitted grid entries?",
            "Unsubmitted Timesheet Entries",
            [System.Windows.MessageBoxButton]::YesNo,
            [System.Windows.MessageBoxImage]::Warning
        )
        if ($CloseAns -ne [System.Windows.MessageBoxResult]::Yes) {
            $e.Cancel = $true
        }
    }
})

$SessionEndingHandler = [Microsoft.Win32.SessionEndingEventHandler]{
    param($s, $e)
    try { &$SaveWorkLogNow "shutdown" $true } catch { }
}
[Microsoft.Win32.SystemEvents]::add_SessionEnding($SessionEndingHandler)
$Window.Add_Closed({
    try { [Microsoft.Win32.SystemEvents]::remove_SessionEnding($SessionEndingHandler) } catch { }
    try { $DebounceSaveTimer.Stop(); $HardFlushTimer.Stop(); $JwtCountdownTimer.Stop() } catch { }
})

# ---------------------------------------------------------------------------
# APPLY APPROVED AI ENTRIES TO TIMESHEET GRID
# ---------------------------------------------------------------------------
$ApplyEntriesToTimesheetGrid = {
    param([array]$Entries)

    if (-not (&$TestIsGridLoadedForCurrentWeek)) {
        $Msg = if ($null -ne $TimesheetGrid.ItemsSource -and $TimesheetGrid.ItemsSource.Count -gt 0) {
            "The Timesheet Grid is currently loaded for $($Global:LoadedGridWeekKey), but Work Notes is on $($Global:CurrentWeekInfo.WeekKey). Click Load Timesheet for $($Global:CurrentWeekInfo.WeekKey) first."
        } else {
            "Timesheet Grid is not loaded yet. Please paste a Bearer Token and click Load Timesheet first."
        }
        [System.Windows.MessageBox]::Show($Msg, "Grid Not Loaded for Current Week", 0, 48) | Out-Null
        return $false
    }

    $RowById = @{}
    foreach ($Row in $TimesheetGrid.ItemsSource) {
        $RowById[[int]$Row.TicketID] = $Row
    }

    $OrigById = @{}
    foreach ($Orig in $Global:OriginalData) {
        $OrigById[[int]$Orig.TicketID] = $Orig
    }

    $AppliedCount = 0
    $SkippedMissing = New-Object System.Collections.Generic.List[string]

    foreach ($Entry in $Entries) {
        $Tid = [int]$Entry.TicketID
        $Day = [string]$Entry.Day
        if (-not $RowById.ContainsKey($Tid)) {
            $SkippedMissing.Add("#$Tid ($Day)")
            continue
        }

        $Row = $RowById[$Tid]
        $ExistingHrs = [decimal]0
        if ($OrigById.ContainsKey($Tid)) {
            $V = 0.0
            if ([double]::TryParse([string]$OrigById[$Tid].$Day, [ref]$V)) { $ExistingHrs = [decimal]$V }
        }

        $Rec = Resolve-SmartReconcile -RoundedHours ([decimal]$Entry.RoundedHours) -ExistingHaloHours $ExistingHrs -AddOnTop ([bool]$Entry.AddOnTop)
        $Row.$Day = [double]$Rec.TargetHours

        if (-not [string]::IsNullOrWhiteSpace($Entry.HaloNote)) {
            $Row.DayNotes[$Day] = $Entry.HaloNote
            & $UpdateRowDayTooltips $Row
        }
        $AppliedCount++
    }

    &$UpdateTotals
    $MainTabs.SelectedIndex = 1

    if ($SkippedMissing.Count -gt 0) {
        $StatusText.Text = "Applied $AppliedCount AI entries to grid (Skipped $($SkippedMissing.Count) not in loaded grid: $($SkippedMissing -join ', '))."
        $StatusText.Foreground = "DarkOrange"
    } else {
        $StatusText.Text = "Applied $AppliedCount AI-summarized entries (hours + per-day notes) to grid. Review and click Submit Time Entries when ready."
        $StatusText.Foreground = "Green"
    }
    return $true
}

$ApplyPendingDraftBtn.Add_Click({
    $Draft = Get-PendingAiDraft -Paths $Global:DataPaths -WeekKey $Global:CurrentWeekInfo.WeekKey
    if ($null -eq $Draft) { &$RefreshPendingDraftBanner; return }
    if (& $ApplyEntriesToTimesheetGrid @($Draft.Entries)) {
        Clear-PendingAiDraft -Paths $Global:DataPaths -WeekKey $Global:CurrentWeekInfo.WeekKey
        &$RefreshPendingDraftBanner
    }
})

$DiscardPendingDraftBtn.Add_Click({
    Clear-PendingAiDraft -Paths $Global:DataPaths -WeekKey $Global:CurrentWeekInfo.WeekKey
    &$RefreshPendingDraftBanner
})

# ---------------------------------------------------------------------------
# AI SUMMARIZATION PIPELINE ORCHESTRATOR (LOCAL llama.cpp + REVIEW MODAL)
# ---------------------------------------------------------------------------
$RunAiSummarizationFlow = {
    param([string[]]$DaysToRun, [bool]$ForceRefresh = $false)

    # Flush and take a pre-AI snapshot first!
    &$SaveWorkLogNow "pre-ai" $true

    $Config = Get-AiConfig -Paths $Global:DataPaths
    $BaseUrl = "http://$($Config.host):$($Config.port)"
    $ExistingHealthy = ($Config.reuse_existing_server -and (Test-LlamaServerHealth -BaseUrl $BaseUrl -TimeoutSec 1) -eq "ok")
    if (-not $ExistingHealthy) {
        if ([string]::IsNullOrWhiteSpace($Config.llama_server_path) -or [string]::IsNullOrWhiteSpace($Config.model_path)) {
            $Ans = [System.Windows.MessageBox]::Show("llama-server.exe and/or your Gemma 4 E4B .gguf model path are not configured yet.`n`nWould you like to open AI Settings now?", "Configure Local AI", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Information)
            if ($Ans -eq [System.Windows.MessageBoxResult]::Yes) {
                if (-not (Show-AiSettingsDialog -Owner $Window -Paths $Global:DataPaths)) { return }
                $Config = Get-AiConfig -Paths $Global:DataPaths
            } else {
                return
            }
        }
    }

    $LoadedRows = if (&$TestIsGridLoadedForCurrentWeek) { @($TimesheetGrid.ItemsSource) } else { @() }
    $TicketCatalog = &$GetEffectiveTicketCatalog

    $Agg = Build-WeeklyAggregation `
        -DaysBlocks $Global:CurrentDaysBlocks `
        -WeekInfo $Global:CurrentWeekInfo `
        -DaysToInclude $DaysToRun `
        -TicketCatalog $TicketCatalog `
        -LoadedGridRows $LoadedRows `
        -OriginalData $Global:OriginalData

    $TotalItems = $Agg.LinkedGroups.Count + $Agg.UnlinkedBlocks.Count + $Agg.InternalGroups.Count
    if ($TotalItems -eq 0 -and $Agg.IncompleteBlocks.Count -eq 0) {
        [System.Windows.MessageBox]::Show("No completed work blocks were found for: $($DaysToRun -join ', ').`n`nMake sure each block has both a Start time and an End time.", "Nothing to Summarize", 0, 64) | Out-Null
        return
    }

    # Lightweight Progress Modal
    [xml]$ProgXAML = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Local AI Summarizer (llama.cpp)" Height="155" Width="500"
        WindowStartupLocation="CenterScreen" ResizeMode="NoResize" WindowStyle="ToolWindow">
    <Grid Margin="16">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
        </Grid.RowDefinitions>
        <TextBlock Grid.Row="0" Text="Summarizing work notes locally with Gemma 4 E4B..." FontWeight="Bold" FontSize="13" Margin="0,0,0,10"/>
        <ProgressBar Grid.Row="1" Height="16" IsIndeterminate="True" Margin="0,0,0,10"/>
        <TextBlock Name="ProgStatusText" Grid.Row="2" Text="Preparing request..." TextWrapping="Wrap" Foreground="#444" FontSize="12"/>
    </Grid>
</Window>
"@
    $ProgReader = New-Object System.Xml.XmlNodeReader $ProgXAML
    $ProgWin = [Windows.Markup.XamlReader]::Load($ProgReader)
    $ProgWin.Owner = $Window
    $ProgStatusText = $ProgWin.FindName("ProgStatusText")

    $AiResult = $null
    $AiError  = $null
    $ProgWin.Show()
    [System.Windows.Forms.Application]::DoEvents()

    try {
        $AiResult = Invoke-WeeklyAiSummarization `
            -Aggregation $Agg `
            -TicketCatalog $TicketCatalog `
            -Paths $Global:DataPaths `
            -Config $Config `
            -ForceRefresh $ForceRefresh `
            -StatusCallback {
                param($Msg)
                $ProgStatusText.Text = $Msg
                [System.Windows.Forms.Application]::DoEvents()
            }
    } catch {
        $AiError = $_.Exception.Message
    } finally {
        try { $ProgWin.Close() } catch { }
    }

    if ($null -ne $AiError) {
        [System.Windows.MessageBox]::Show("Local AI summarization failed:`n`n$AiError", "llama.cpp Error", 0, 16) | Out-Null
        return
    }

    $ReviewOutcome = Show-ImportReviewDialog `
        -Owner $Window `
        -Aggregation $AiResult.Aggregation `
        -TicketCatalog $TicketCatalog `
        -LoadedGridRows $LoadedRows `
        -OriginalData $Global:OriginalData `
        -CallsMade $AiResult.CallsMade `
        -CacheHits $AiResult.CacheHits

    if ($ReviewOutcome.Action -eq "Rerun") {
        & $RunAiSummarizationFlow $DaysToRun $true
        return
    }

    if ($ReviewOutcome.Action -eq "Apply") {
        if ($ReviewOutcome.Entries.Count -eq 0) {
            [System.Windows.MessageBox]::Show("No entries were checked to apply.", "Nothing Applied", 0, 64) | Out-Null
            return
        }
        & $ApplyEntriesToTimesheetGrid $ReviewOutcome.Entries | Out-Null
    } elseif ($ReviewOutcome.Action -eq "SaveDraft") {
        if ($ReviewOutcome.Entries.Count -eq 0) { return }
        Save-PendingAiDraft -Paths $Global:DataPaths -WeekKey $Global:CurrentWeekInfo.WeekKey -Entries $ReviewOutcome.Entries | Out-Null
        &$RefreshPendingDraftBanner
        $MainTabs.SelectedIndex = 1
        $StatusText.Text = "Saved approved pending draft ($($ReviewOutcome.Entries.Count) entries). Paste a fresh Bearer Token, click Load Timesheet, then click 'Apply Pending Draft to Grid'."
        $StatusText.Foreground = "#0056B3"
    }
}

$SummarizeDayBtn.Add_Click({ & $RunAiSummarizationFlow @($Global:SelectedDayKey) $false })
$SummarizeWeekBtn.Add_Click({ & $RunAiSummarizationFlow $Global:CurrentWeekInfo.DayNames $false })
$GridSummarizeImportBtn.Add_Click({ & $RunAiSummarizationFlow $Global:CurrentWeekInfo.DayNames $false })

# ---------------------------------------------------------------------------
# HELPER FUNCTION: Override Input Box (Custom Note + Custom Charge Code)
# ---------------------------------------------------------------------------
function Show-OverrideInputBox {
    param (
        [string]$Title = "Time Entry Override",
        [string]$PromptMessage,
        [string]$DefaultNote = "",
        [System.Collections.IEnumerable]$ChargeCodes,
        [string]$SelectedChargeCode = "",
        [int]$DefaultHour = 17,
        [int]$DefaultMinute = 0
    )

    [xml]$InputXAML = @"
    <Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
            xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
            Height="415" Width="480" WindowStartupLocation="CenterScreen"
            ResizeMode="NoResize">
        <Grid Margin="15">
            <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="*"/>
                <RowDefinition Height="Auto"/>
            </Grid.RowDefinitions>

            <TextBlock Name="PromptTextBlock" Grid.Row="0" Margin="0,0,0,12" TextWrapping="Wrap" FontWeight="Bold"/>

            <StackPanel Grid.Row="1" Orientation="Horizontal" Margin="0,0,0,12">
                <Label Content="Entry Time:" VerticalAlignment="Center" FontWeight="Bold" Width="100"/>
                <ComboBox Name="HourCombo" Width="70" VerticalAlignment="Center"/>
                <TextBlock Text=":" VerticalAlignment="Center" FontWeight="Bold" Margin="6,0,6,0"/>
                <ComboBox Name="MinuteCombo" Width="70" VerticalAlignment="Center"/>
                <TextBlock Text="(24h)" VerticalAlignment="Center" Foreground="Gray" Margin="10,0,0,0"/>
            </StackPanel>

            <StackPanel Grid.Row="2" Orientation="Horizontal" Margin="0,0,0,12">
                <Label Content="Charge Code:" VerticalAlignment="Center" FontWeight="Bold" Width="100"/>
                <ComboBox Name="PopupChargeCodeCombo" Width="330" VerticalAlignment="Center" DisplayMemberPath="Name" SelectedValuePath="ID"/>
            </StackPanel>

            <DockPanel Grid.Row="3" Margin="0,0,0,10">
                <Label Content="Custom Note:" DockPanel.Dock="Top" FontWeight="Bold" Margin="0,0,0,4"/>
                <TextBox Name="InputTextBox" AcceptsReturn="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto"/>
            </DockPanel>

            <StackPanel Grid.Row="4" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,10,0,0">
                <Button Name="OkButton" Content="OK" Width="80" Height="28" Margin="0,0,10,0" IsDefault="True" />
                <Button Name="CancelButton" Content="Cancel" Width="80" Height="28" IsCancel="True" />
            </StackPanel>
        </Grid>
    </Window>
"@
    $InputReader = (New-Object System.Xml.XmlNodeReader $InputXAML)
    $InputWindow = [Windows.Markup.XamlReader]::Load($InputReader)
    if ($null -ne $Window -and $Window.IsLoaded) { $InputWindow.Owner = $Window }
    $InputWindow.Title = $Title
    $InputWindow.FindName("PromptTextBlock").Text = $PromptMessage

    $HourCombo = $InputWindow.FindName("HourCombo")
    $HourCombo.ItemsSource = 0..23 | ForEach-Object { "{0:D2}" -f $_ }
    $HourCombo.SelectedItem = "{0:D2}" -f $DefaultHour

    $MinuteCombo = $InputWindow.FindName("MinuteCombo")
    $MinuteCombo.ItemsSource = @(0, 15, 30, 45) | ForEach-Object { "{0:D2}" -f $_ }
    $MinuteCombo.SelectedItem = "{0:D2}" -f $DefaultMinute
    if (-not $MinuteCombo.SelectedItem) { $MinuteCombo.SelectedIndex = 0 }

    $PopupCombo = $InputWindow.FindName("PopupChargeCodeCombo")
    $PopupCombo.ItemsSource = $ChargeCodes

    if (-not [string]::IsNullOrWhiteSpace($SelectedChargeCode) -and ($ChargeCodes | Where-Object { [string]$_.ID -eq [string]$SelectedChargeCode })) {
        $PopupCombo.SelectedValue = [string]$SelectedChargeCode
    } elseif ($null -ne $ChargeCodes -and $ChargeCodes.Count -gt 0) {
        $PopupCombo.SelectedIndex = 0
    }

    $InputTextBox = $InputWindow.FindName("InputTextBox")
    $InputTextBox.Text = $DefaultNote

    $OkBtn = $InputWindow.FindName("OkButton")
    $OkBtn.Add_Click({ $InputWindow.DialogResult = $true })

    $InputWindow.Add_ContentRendered({
        $InputTextBox.Focus() | Out-Null
        $InputTextBox.SelectAll()
    })

    $Result = $InputWindow.ShowDialog()

    if ($Result) {
        $ChosenChargeCode = if ($null -ne $PopupCombo.SelectedValue -and [string]$PopupCombo.SelectedValue -ne "") { [string]$PopupCombo.SelectedValue } else { $SelectedChargeCode }
        return @{
            Note       = $InputTextBox.Text
            ChargeCode = $ChosenChargeCode
            Hour       = [int]$HourCombo.SelectedItem
            Minute     = [int]$MinuteCombo.SelectedItem
        }
    } else {
        return $null
    }
}

# ---------------------------------------------------------------------------
# HELPER FUNCTION: How It Works & Help Dialog
# ---------------------------------------------------------------------------
function Show-HowItWorksWindow {
    [xml]$HelpXAML = @"
    <Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
            xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
            Title="HaloPSA Weekly Timesheet &amp; Work Notes - How It Works"
            Height="740" Width="850" WindowStartupLocation="CenterScreen"
            ResizeMode="CanResizeWithGrip">
        <Grid Margin="15">
            <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="*"/>
                <RowDefinition Height="Auto"/>
            </Grid.RowDefinitions>

            <Border Grid.Row="0" Background="#0078D7" CornerRadius="4" Padding="15,10" Margin="0,0,0,12">
                <StackPanel>
                    <TextBlock Text="HaloPSA Weekly Timesheet &amp; Work Notes" Foreground="White" FontSize="18" FontWeight="Bold"/>
                    <TextBlock Text="Crash-Safe Work Notes, Local llama.cpp AI Summarizer, Token Protection &amp; Halo Grid" Foreground="#E2E2E2" FontSize="12" Margin="0,3,0,0"/>
                </StackPanel>
            </Border>

            <ScrollViewer Grid.Row="1" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
                <StackPanel Margin="0,0,10,0">

                    <Border Background="#E8F4FD" BorderBrush="#B8DAFF" BorderThickness="1" CornerRadius="4" Padding="12" Margin="0,0,0,12">
                        <StackPanel>
                            <TextBlock Text="[1] Work Notes Tab &amp; 3-Layer Crash-Safe Auto-Save" FontSize="14" FontWeight="Bold" Foreground="#004085"/>
                            <TextBlock TextWrapping="Wrap" Margin="0,6,0,0" Foreground="#004085" FontSize="12">
                                - <Run FontWeight="Bold">Notepad++-Style Inline Blocks:</Run> Each entry has an inline searchable Ticket selector (showing <Run FontWeight="Bold">#ID | Client | Project | Summary</Run>, plus <Run FontWeight="Bold">#-101 Admin</Run> and <Run FontWeight="Bold">#-102 Internal Meeting</Run>), Start time selector, dark monospace notes canvas, and End time selector. Press <Run FontWeight="Bold">Ctrl+Enter</Run> inside any note to stamp End=Now and open the next block at Now.
                                <LineBreak/><LineBreak/>
                                - <Run FontWeight="Bold">Zero-Loss Auto-Save &amp; Clear Day:</Run> Saves atomically (write-to-temp + fsync + NTFS replace) 1.5s after typing pauses, every 30s while typing, on Alt+Tab, on close, and on Windows reboot/shutdown. Plain weekly Markdown files live in <Run FontWeight="Bold">local_data\worklogs\YYYY-Www.md</Run> with rolling hourly, pre-AI, and pre-clear snapshots (gitignored). Use <Run FontWeight="Bold">Clear Day</Run> to reset only the selected day before re-pasting raw notes.
                                <LineBreak/><LineBreak/>
                                - <Run FontWeight="Bold">Works Offline All Week:</Run> Load Timesheet once to cache your open tickets locally in <Run FontWeight="Bold">local_data\ticket_cache.json</Run> (token-free). Take notes all week without needing a live Halo token.
                            </TextBlock>
                        </StackPanel>
                    </Border>

                    <Border Background="#E8F8EE" BorderBrush="#C3E6CB" BorderThickness="1" CornerRadius="4" Padding="12" Margin="0,0,0,12">
                        <StackPanel>
                            <TextBlock Text="[2] Local AI Summarizer (llama.cpp / Gemma 4 E4B)" FontSize="14" FontWeight="Bold" Foreground="#155724"/>
                            <TextBlock TextWrapping="Wrap" Margin="0,6,0,0" Foreground="#155724" FontSize="12">
                                - <Run FontWeight="Bold">100% Local &amp; Private:</Run> Launches <Run FontWeight="Bold">llama-server.exe</Run> hidden on 127.0.0.1 with strict JSON Schema enforcement, summarizes each ticket/day into concise client-safe Halo notes (and matches any unlinked blocks against your cached tickets), then automatically stops the server to free RAM/VRAM.
                                <LineBreak/><LineBreak/>
                                - <Run FontWeight="Bold">Deterministic Time Math:</Run> PowerShell (not the AI) calculates all Start-&gt;End durations, flags overlapping blocks, sums all minutes per Ticket per Day first, and rounds UP to the nearest 0.25h block.
                                <LineBreak/><LineBreak/>
                                - <Run FontWeight="Bold">Human-in-the-Loop Review:</Run> Review, edit notes, toggle <Run FontWeight="Bold">Add On Top</Run> if you logged separate time in Halo, map unmatched items via <Run FontWeight="Bold">Move Mapped Rows -&gt; Ready</Run>, and confirm before applying hours and per-day notes to the Timesheet Grid.
                            </TextBlock>
                        </StackPanel>
                    </Border>

                    <Border Background="#F8F9FA" BorderBrush="#DEE2E6" BorderThickness="1" CornerRadius="4" Padding="12" Margin="0,0,0,12">
                        <StackPanel>
                            <TextBlock Text="[3] Bearer Token Management &amp; Expiry Protection" FontSize="14" FontWeight="Bold" Foreground="#333"/>
                            <TextBlock TextWrapping="Wrap" Margin="0,6,0,0" Foreground="#444" FontSize="12">
                                - <Run FontWeight="Bold">How to get your Bearer Token:</Run> Log into HaloPSA in your web browser, press F12 -&gt; Network tab, inspect any API request's 'Authorization' header, and paste the token (any leading 'Bearer ' prefix is stripped automatically).
                                <LineBreak/><LineBreak/>
                                - <Run FontWeight="Bold">Live JWT Countdown &amp; Resume:</Run> The top badge decodes token expiry purely in memory. If your token expires before Load/Submit or mid-batch (HTTP 401), you can paste a fresh token in place and resume without losing any work. Tokens are <Run FontWeight="Bold">never saved to disk</Run>.
                            </TextBlock>
                        </StackPanel>
                    </Border>

                    <Border Background="#FFF3CD" BorderBrush="#FFEEBA" BorderThickness="1" CornerRadius="4" Padding="12" Margin="0,0,0,12">
                        <StackPanel>
                            <TextBlock Text="[4] Per-Day Notes, Quick Time &amp; Override Precedence" FontSize="14" FontWeight="Bold" Foreground="#856404"/>
                            <TextBlock TextWrapping="Wrap" Margin="0,6,0,0" Foreground="#856404" FontSize="12">
                                - <Run FontWeight="Bold">Per-Day Notes:</Run> Day cells with a custom note display in bold light-blue (or teal when combined with existing Halo time). Hover to preview, or <Run FontWeight="Bold">right-click any Mon-Sun cell</Run> (or use 'Edit Day Note') to edit or clear that day's note.
                                <LineBreak/><LineBreak/>
                                - <Run FontWeight="Bold">Quick Time Rows (Admin &amp; Internal Meeting):</Run> Pinned rows <Run FontWeight="Bold">#-101 Admin</Run> and <Run FontWeight="Bold">#-102 Internal Meeting</Run> post directly as Halo Quick Time events (<Run FontWeight="Bold">POST /api/TimesheetEvent</Run>).
                                <LineBreak/><LineBreak/>
                                - <Run FontWeight="Bold">Note Resolution &amp; Confirmation:</Run> 1) Override Popup (if Override checked) -&gt; 2) Per-Day Note -&gt; 3) Ticket Note column -&gt; 4) Default Note box. Entries default to 17:00 unless Override is checked, and Submit shows a confirmation summary first.
                            </TextBlock>
                        </StackPanel>
                    </Border>

                    <Border Background="#F8D7DA" BorderBrush="#F5C6CB" BorderThickness="1" CornerRadius="4" Padding="12" Margin="0,0,0,5">
                        <StackPanel>
                            <TextBlock Text="[5] Tool Limitations &amp; Disclaimer" FontSize="14" FontWeight="Bold" Foreground="#721C24"/>
                            <TextBlock TextWrapping="Wrap" Margin="0,6,0,0" Foreground="#721C24" FontSize="12">
                                - <Run FontWeight="Bold">Adding Time Only (0.25h blocks):</Run> You can add time where entered hours exceed existing Halo hours; reductions/deletions must be done in HaloPSA directly.
                                <LineBreak/><LineBreak/>
                                - THIS TOOL IS PROVIDED 'AS IS' WITHOUT WARRANTY OF ANY KIND. Always review AI-summarized notes and hours before clicking Submit Time Entries.
                            </TextBlock>
                        </StackPanel>
                    </Border>
                </StackPanel>
            </ScrollViewer>

            <StackPanel Grid.Row="2" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
                <Button Name="CloseHelpBtn" Content="Close Guide" Width="100" Height="30" Background="#0078D7" Foreground="White" FontWeight="Bold"/>
            </StackPanel>
        </Grid>
    </Window>
"@
    $HelpReader = (New-Object System.Xml.XmlNodeReader $HelpXAML)
    $HelpWindow = [Windows.Markup.XamlReader]::Load($HelpReader)
    if ($null -ne $Window -and $Window.IsLoaded) { $HelpWindow.Owner = $Window }
    $HelpWindow.FindName("CloseHelpBtn").Add_Click({ $HelpWindow.Close() })
    $HelpWindow.ShowDialog() | Out-Null
}

$HowItWorksBtn.Add_Click({ Show-HowItWorksWindow })

$TimesheetGrid.Add_CellEditEnding({
    $Dispatcher = [System.Windows.Threading.Dispatcher]::CurrentDispatcher
    $Action = [Action]{ &$UpdateTotals }
    $Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::ContextIdle, $Action) | Out-Null
})

# Track last clicked day cell (WPF DataGrid can clear CurrentCell when focus moves to toolbar buttons)
$Global:LastSelectedGridRow = $null
$Global:LastSelectedGridDay = ""

$FindParentDataGridCell = {
    param($StartObj)
    $Cur = $StartObj
    while ($null -ne $Cur) {
        if ($Cur -is [System.Windows.Controls.DataGridCell]) { return $Cur }
        if ($Cur -is [System.Windows.Media.Visual] -or $Cur -is [System.Windows.Media.Media3D.Visual3D]) {
            $Cur = [System.Windows.Media.VisualTreeHelper]::GetParent($Cur)
        } elseif ($Cur -is [System.Windows.FrameworkContentElement]) {
            $Cur = $Cur.Parent
        } else {
            break
        }
    }
    return $null
}

$OpenDayNoteEditorForCell = {
    param($Row, [string]$DayCol)
    if ($null -eq $Row -or $DayCol -notin @("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")) { return }
    $CurNote = if ($null -ne $Row.DayNotes -and $Row.DayNotes.ContainsKey($DayCol)) { [string]$Row.DayNotes[$DayCol] } else { "" }
    $Edited = Show-MultiLineNoteEditor `
        -Owner $Window `
        -Title "Per-Day Note ($DayCol - #$($Row.TicketID))" `
        -HeaderText "$DayCol — #$($Row.TicketID) | $($Row.ClientName) | $($Row.TicketSummary)" `
        -InitialNote $CurNote `
        -AllowClear
    if ($null -ne $Edited) {
        $Row.DayNotes[$DayCol] = $Edited.Trim()
        & $UpdateRowDayTooltips $Row
        try { $TimesheetGrid.Items.Refresh() } catch { }
    }
}

$RecordSelectedDayCell = {
    param($Row, [string]$DayCol)
    if ($null -ne $Row -and $DayCol -in @("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")) {
        $Global:LastSelectedGridRow = $Row
        $Global:LastSelectedGridDay = $DayCol
        $EditCellDayNoteBtn.Content = "Edit Day Note ($DayCol - #$($Row.TicketID))"
    }
}

$TimesheetGrid.Add_PreviewMouseLeftButtonDown({
    param($s, $e)
    $Cell = & $FindParentDataGridCell $e.OriginalSource
    if ($null -ne $Cell -and $null -ne $Cell.Column -and $null -ne $Cell.DataContext) {
        & $RecordSelectedDayCell $Cell.DataContext ([string]$Cell.Column.Header)
    }
})

$TimesheetGrid.Add_CurrentCellChanged({
    $CellInfo = $TimesheetGrid.CurrentCell
    if ($null -ne $CellInfo -and $null -ne $CellInfo.Item -and $null -ne $CellInfo.Column) {
        & $RecordSelectedDayCell $CellInfo.Item ([string]$CellInfo.Column.Header)
    }
})

# Right-click any day cell (Mon-Sun) to edit its per-day note directly
$TimesheetGrid.Add_PreviewMouseRightButtonUp({
    param($s, $e)
    $Cell = & $FindParentDataGridCell $e.OriginalSource
    if ($null -ne $Cell -and $null -ne $Cell.Column -and $null -ne $Cell.DataContext) {
        $DayCol = [string]$Cell.Column.Header
        if ($DayCol -in @("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")) {
            $e.Handled = $true
            & $RecordSelectedDayCell $Cell.DataContext $DayCol
            & $OpenDayNoteEditorForCell $Cell.DataContext $DayCol
        }
    }
})

# Edit Per-Day Note for Selected Cell
$EditCellDayNoteBtn.Add_Click({
    $Row = $null
    $DayCol = ""

    $CellInfo = $TimesheetGrid.CurrentCell
    if ($null -ne $CellInfo -and $null -ne $CellInfo.Item -and $null -ne $CellInfo.Column) {
        $ColHdr = [string]$CellInfo.Column.Header
        if ($ColHdr -in @("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")) {
            $Row = $CellInfo.Item
            $DayCol = $ColHdr
        }
    }

    # Fall back to last clicked day cell if toolbar click cleared DataGrid.CurrentCell
    if ($null -eq $Row -and $null -ne $Global:LastSelectedGridRow -and $Global:LastSelectedGridDay -in @("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")) {
        $Row = $Global:LastSelectedGridRow
        $DayCol = $Global:LastSelectedGridDay
    }

    if ($null -eq $Row) {
        [System.Windows.MessageBox]::Show("Click (or right-click) a day cell (Mon-Sun) in the Timesheet Grid first.", "Select a Day Cell", 0, 64) | Out-Null
        return
    }

    & $OpenDayNoteEditorForCell $Row $DayCol
})

# ---------------------------------------------------------------------------
# 4. Load Data Button Event (with Pre-Flight JWT Check + Ticket Cache Export)
# ---------------------------------------------------------------------------
$LoadBtn.Add_Click({
    $PendingGrid = &$GetUnsubmittedGridSummary
    if ($PendingGrid.EntryCount -gt 0) {
        $ReloadAns = [System.Windows.MessageBox]::Show(
            "You have $($PendingGrid.EntryCount) unsubmitted time entry/entries (+$($PendingGrid.TotalDeltaHours)h) in the Timesheet Grid.`n`nReloading from HaloPSA will overwrite those unsubmitted edits. Continue?",
            "Discard Unsubmitted Grid Edits?",
            [System.Windows.MessageBoxButton]::YesNo,
            [System.Windows.MessageBoxImage]::Warning
        )
        if ($ReloadAns -ne [System.Windows.MessageBoxResult]::Yes) { return }
    }

    $HaloUrl = &$EnsureHaloUrlConfigured
    if ([string]::IsNullOrWhiteSpace($HaloUrl)) { return }

    if (-not (Test-EnsureFreshToken -Owner $Window -TokenBox $TokenBox -MinSecondsRemaining 60 -ActionLabel "load tickets from HaloPSA" -OnTokenUpdated $UpdateTokenStatusUI)) {
        return
    }

    $MainTabs.SelectedIndex = 1
    $StatusText.Text = "Loading tickets... Please wait."
    $StatusText.Foreground = "Blue"
    [System.Windows.Forms.Application]::DoEvents()

    $BearerToken = Get-NormalizedBearerToken -Token $TokenBox.Password
    $Headers = @{
        "Authorization" = "Bearer $BearerToken"
        "Content-Type"  = "application/json"
    }

    # LOAD AGENT DETAILS (to get AgentID & AgentName for filtering and Quick Time events; supports 401 refresh)
    $agentResp = $null
    for ($Attempt = 1; $Attempt -le 2; $Attempt++) {
        try {
            $agentUri = "$HaloUrl/api/Agent/me"
            $agentResp = Invoke-RestMethod -Uri $agentUri -Method Get -Headers $Headers
            break
        } catch {
            $IsUnauth = ($_.Exception.Response.StatusCode -eq 'Unauthorized' -or $_.Exception.Message -match "401")
            if ($IsUnauth -and $Attempt -eq 1) {
                $Fresh = Show-RefreshTokenDialog -Owner $Window -Title "Token Rejected by HaloPSA (401)" -Message "HaloPSA rejected your Bearer Token (401 Unauthorized). Paste a fresh token to retry loading." -ConfirmButtonText "Retry Load"
                if (-not [string]::IsNullOrWhiteSpace($Fresh)) {
                    $TokenBox.Password = $Fresh
                    &$UpdateTokenStatusUI
                    $Headers["Authorization"] = "Bearer $Fresh"
                    continue
                }
            }
            $ErrMsg = if ($_.ErrorDetails.Message) { $_.ErrorDetails.Message } else { $_.Exception.Message }
            $StatusText.Text = "Failed to retrieve agent details. $ErrMsg"
            $StatusText.Foreground = "Red"
            return
        }
    }

    $AgentID = $agentResp.id
    $Global:AgentID   = [int]$agentResp.id
    $Global:AgentName = if ($agentResp.name) { [string]$agentResp.name } else { "Agent" }
    $AgentChargeRate = $agentResp.chargerate
    $AgentChargeRateStr = if ($null -ne $AgentChargeRate) { [string]$AgentChargeRate } else { "" }

    # FETCH CHARGE CODES (Lookup ID 17)
    $ChargeCodeOptions = @()
    $DefaultChargeCodeID = $null
    try {
        $LookupUri = "$HaloUrl/api/lookup?lookupid=17"
        $LookupResp = Invoke-RestMethod -Uri $LookupUri -Method Get -Headers $Headers

        foreach ($Item in ($LookupResp | Where-Object { -not $_.inactive })) {
            $ChargeCodeOptions += [PSCustomObject]@{
                ID   = [string]$Item.id
                Name = $Item.name
            }
        }

        if ($ChargeCodeOptions.Count -gt 0) {
            $DefaultChargeCodeID = if (-not [string]::IsNullOrEmpty($AgentChargeRateStr) -and ($ChargeCodeOptions.ID -contains $AgentChargeRateStr)) {
                $AgentChargeRateStr
            } else {
                $ChargeCodeOptions[0].ID
            }
        }
    } catch {
        Write-Warning "Failed to load charge codes. $_"
    }

    $BulkChargeCodeCombo.ItemsSource = $ChargeCodeOptions
    if ($null -ne $DefaultChargeCodeID -and [string]$DefaultChargeCodeID -ne "") {
        $BulkChargeCodeCombo.SelectedValue = $DefaultChargeCodeID
    } elseif ($ChargeCodeOptions.Count -gt 0) {
        $BulkChargeCodeCombo.SelectedIndex = 0
    }

    $SelectedDate = $WeekPicker.SelectedDate
    $Offset = if ($SelectedDate.DayOfWeek -eq 'Sunday') { 6 } else { [int]$SelectedDate.DayOfWeek - 1 }
    $Monday = $SelectedDate.AddDays(-$Offset).Date
    $WeekEnd = $Monday.AddDays(7)

    $Global:LoadedDates = @{
        "Mon" = $Monday; "Tue" = $Monday.AddDays(1); "Wed" = $Monday.AddDays(2);
        "Thu" = $Monday.AddDays(3); "Fri" = $Monday.AddDays(4); "Sat" = $Monday.AddDays(5); "Sun" = $Monday.AddDays(6)
    }

    try {
        $Uri = "$HaloUrl/api/Tickets?pageinate=false&agent_id=$AgentID&open_only=true&columns_id=104"
        $Response = Invoke-RestMethod -Uri $Uri -Method Get -Headers $Headers

        $SupportedTicketTypeIds = @(20, 100, 3, 114)
        if ($FetchAllTicketsChk.IsChecked) {
            $Tickets = @($Response.tickets)
        } else {
            $Tickets = @($Response.tickets | Where-Object { $SupportedTicketTypeIds -contains [int]$_.tickettype_id })
        }

        # Deduplicate tickets by ID
        $SeenIds = @{}
        $Tickets = @($Tickets | Where-Object {
            if ($null -ne $_.id -and -not $SeenIds.ContainsKey($_.id)) {
                $SeenIds[$_.id] = $true
                $true
            } else {
                $false
            }
        })

        $GridDataList = New-Object System.Collections.Generic.List[object]
        $OrigDataList = New-Object System.Collections.Generic.List[object]
        $CurrentTicketNum = 1
        $ActionFetchErrors = 0
        $FailedActionTickets = New-Object System.Collections.Generic.List[string]

        foreach ($Ticket in $Tickets) {
            $MonHrs = 0; $TueHrs = 0; $WedHrs = 0; $ThuHrs = 0; $FriHrs = 0; $SatHrs = 0; $SunHrs = 0

            if ($FetchExistingChk.IsChecked) {
                $StatusText.Text = "Fetching existing time... ($CurrentTicketNum / $($Tickets.Count))"
                [System.Windows.Forms.Application]::DoEvents()

                try {
                    $ActionsUri = "$HaloUrl/api/Actions?ticket_id=$($Ticket.id)&agentonly=true&pageinate=false"
                    $ActionsResp = Invoke-RestMethod -Uri $ActionsUri -Method Get -Headers $Headers
                    $ActionsList = $ActionsResp.actions | Where-Object { $_.who_agentid -eq $AgentID }

                    foreach ($Act in $ActionsList) {
                        $ActDate = ([datetime]$Act.datetime).ToLocalTime()
                        if ($ActDate -ge $Monday -and $ActDate -lt $WeekEnd -and $Act.timetaken -gt 0) {
                            $Hours = [math]::Round($Act.timetaken, 2)
                            switch ($ActDate.DayOfWeek) {
                                'Monday'    { $MonHrs += $Hours }
                                'Tuesday'   { $TueHrs += $Hours }
                                'Wednesday' { $WedHrs += $Hours }
                                'Thursday'  { $ThuHrs += $Hours }
                                'Friday'    { $FriHrs += $Hours }
                                'Saturday'  { $SatHrs += $Hours }
                                'Sunday'    { $SunHrs += $Hours }
                            }
                        }
                    }
                } catch {
                    $ActionFetchErrors++
                    $FailedActionTickets.Add([string]$Ticket.id)
                    Write-Warning "Failed to fetch existing actions for Ticket $($Ticket.id): $_"
                }
            }
            $CurrentTicketNum++

            $TypeId = [int]$Ticket.tickettype_id
            $TicketTypeName = switch ($TypeId) {
                20      { "Project" }
                100     { "Consulting" }
                3       { "Service Request" }
                114     { "Evergreen" }
                default {
                    if (-not [string]::IsNullOrWhiteSpace($Ticket.tickettype_name)) { $Ticket.tickettype_name } else { "Type $TypeId" }
                }
            }

            $FormattedSummary = if ($TypeId -eq 20) {
                if ($Ticket.summary -match "^[^-]+-\s*\d+\s*-\s*(.+)$") {
                    $Matches[1].Trim()
                } elseif ($Ticket.summary -match "-\s+(\D.*)$") {
                    $Matches[1].Trim()
                } else {
                    $Ticket.summary
                }
            } elseif ($TypeId -eq 100 -and ($Ticket.summary -match "-\s+(\D.*)$")) {
                $Matches[1].Trim()
            } else {
                $Ticket.summary
            }

            $RowObj = [PSCustomObject]@{
                TicketID           = $Ticket.id
                TicketTypeID       = $TypeId
                TicketType         = $TicketTypeName
                QuickTimeCategory  = ""
                WorkflowID         = $Ticket.workflow_id
                WorkflowStep       = $Ticket.workflow_step
                ClientID           = $Ticket.client_id
                ContractID         = if ($null -ne $Ticket.contract_id) { $Ticket.contract_id } else { -1 }
                ClientName         = if ($Ticket.client_name) { $Ticket.client_name } else { "Unassigned" }
                Project            = if ($Ticket.parent_subject) { $Ticket.parent_subject -replace " - Parent Project", '' } else { "None" }
                TicketSummary      = $FormattedSummary
                HasOverride        = $false
                TicketNote         = ""
                DayNotes           = @{ Mon = ""; Tue = ""; Wed = ""; Thu = ""; Fri = ""; Sat = ""; Sun = "" }
                ChargeCodeOptions  = $ChargeCodeOptions
                SelectedChargeCode = $DefaultChargeCodeID
                Total              = 0
                Mon = $MonHrs; MonHasTime = ($MonHrs -gt 0); MonHasNote = $false; MonTip = ""
                Tue = $TueHrs; TueHasTime = ($TueHrs -gt 0); TueHasNote = $false; TueTip = ""
                Wed = $WedHrs; WedHasTime = ($WedHrs -gt 0); WedHasNote = $false; WedTip = ""
                Thu = $ThuHrs; ThuHasTime = ($ThuHrs -gt 0); ThuHasNote = $false; ThuTip = ""
                Fri = $FriHrs; FriHasTime = ($FriHrs -gt 0); FriHasNote = $false; FriTip = ""
                Sat = $SatHrs; SatHasTime = ($SatHrs -gt 0); SatHasNote = $false; SatTip = ""
                Sun = $SunHrs; SunHasTime = ($SunHrs -gt 0); SunHasNote = $false; SunTip = ""
            }
            & $UpdateRowDayTooltips $RowObj

            $OrigDataList.Add($RowObj.PSObject.Copy())
            $GridDataList.Add($RowObj)
        }

        # Inject pinned Quick Time rows (Admin & Internal Meeting -> POST /api/TimesheetEvent)
        $QuickTimeRows = @(
            @{ ID = -101; Summary = "Admin";            Category = "Timesheet>Admin" },
            @{ ID = -102; Summary = "Internal Meeting"; Category = "Timesheet>Internal Meeting" }
        )

        foreach ($QT in $QuickTimeRows) {
            $QtRow = [PSCustomObject]@{
                TicketID           = $QT.ID
                TicketTypeID       = 23
                TicketType         = "Quick Time"
                QuickTimeCategory  = $QT.Category
                WorkflowID         = 0
                WorkflowStep       = 0
                ClientID           = $null
                ContractID         = -1
                ClientName         = "00 - Internal (Quick Time)"
                Project            = "Timesheet"
                TicketSummary      = $QT.Summary
                HasOverride        = $false
                TicketNote         = ""
                DayNotes           = @{ Mon = ""; Tue = ""; Wed = ""; Thu = ""; Fri = ""; Sat = ""; Sun = "" }
                ChargeCodeOptions  = $ChargeCodeOptions
                SelectedChargeCode = $DefaultChargeCodeID
                Total              = 0
                Mon = 0; MonHasTime = $false; MonHasNote = $false; MonTip = ""
                Tue = 0; TueHasTime = $false; TueHasNote = $false; TueTip = ""
                Wed = 0; WedHasTime = $false; WedHasNote = $false; WedTip = ""
                Thu = 0; ThuHasTime = $false; ThuHasNote = $false; ThuTip = ""
                Fri = 0; FriHasTime = $false; FriHasNote = $false; FriTip = ""
                Sat = 0; SatHasTime = $false; SatHasNote = $false; SatTip = ""
                Sun = 0; SunHasTime = $false; SunHasNote = $false; SunTip = ""
            }
            & $UpdateRowDayTooltips $QtRow
            $OrigDataList.Add($QtRow.PSObject.Copy())
            $GridDataList.Add($QtRow)
        }

        $SortedGridData = @($GridDataList.ToArray() | Sort-Object ClientName, Project, TicketSummary)
        $Global:OriginalData = @($OrigDataList.ToArray())

        $TimesheetGrid.ItemsSource = [System.Collections.ObjectModel.ObservableCollection[System.Object]]::new($SortedGridData)
        $Global:LoadedGridWeekKey   = (Get-WeekInfoFromDate -Date $Monday).WeekKey
        $Global:LastSelectedGridRow = $null
        $Global:LastSelectedGridDay = ""
        $EditCellDayNoteBtn.Content = "Edit Day Note (Selected Cell)"

        # Save token-free ticket cache & refresh Work Notes inline dropdowns
        $Global:TicketCacheObj = Save-TicketCache -Paths $Global:DataPaths -GridRows $SortedGridData
        &$UpdateCacheFreshnessUI
        & $RenderCurrentDayBlocks $false
        &$UpdateTotals
        &$RefreshPendingDraftBanner

        if ($ActionFetchErrors -gt 0) {
            $StatusText.Text = "Loaded $($Tickets.Count) tickets + Quick Time rows for $($Monday.ToString('yyyy-MM-dd')) (Warning: failed to fetch existing time for $ActionFetchErrors ticket(s): $($FailedActionTickets -join ', '))."
            $StatusText.Foreground = "DarkOrange"
        } elseif ($Tickets.Count -eq 0) {
            $StatusText.Text = "Loaded Quick Time rows (0 assigned open tickets found) for $($Monday.ToString('yyyy-MM-dd'))."
            $StatusText.Foreground = "DarkOrange"
        } else {
            $StatusText.Text = "Loaded $($Tickets.Count) tickets + Quick Time rows for $($Monday.ToString('yyyy-MM-dd')) (offline Work Notes ticket cache updated)."
            $StatusText.Foreground = "Green"
        }

    } catch {
        $StatusText.Text = "API Error: $_"
        $StatusText.Foreground = "Red"
    }
})

# 4b. Bulk-Apply Charge Code Button Event
$ApplyBulkChargeCodeBtn.Add_Click({
    if ($null -eq $TimesheetGrid.ItemsSource -or $null -eq $BulkChargeCodeCombo.SelectedValue -or [string]$BulkChargeCodeCombo.SelectedValue -eq "") { return }

    $TimesheetGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Cell, $true) | Out-Null
    $TimesheetGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Row, $true) | Out-Null

    foreach ($Row in $TimesheetGrid.ItemsSource) {
        $Row.SelectedChargeCode = [string]$BulkChargeCodeCombo.SelectedValue
    }

    try { $TimesheetGrid.Items.Refresh() } catch { }
})

# ---------------------------------------------------------------------------
# 5. Submit Button Event (with Pre-Flight JWT Check, DayNotes, & 401 Resume)
# ---------------------------------------------------------------------------
$SubmitBtn.Add_Click({
    if ($null -eq $TimesheetGrid.ItemsSource -or $TimesheetGrid.ItemsSource.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Load the Timesheet Grid before submitting.", "Nothing Loaded", 0, 48) | Out-Null
        return
    }

    if (-not [string]::IsNullOrWhiteSpace($Global:LoadedGridWeekKey) -and $Global:LoadedGridWeekKey -ne $Global:CurrentWeekInfo.WeekKey) {
        [System.Windows.MessageBox]::Show(
            "Select Week is currently set to $($Global:CurrentWeekInfo.WeekKey), but the Timesheet Grid is loaded for $($Global:LoadedGridWeekKey).`n`nSwitch Select Week back to $($Global:LoadedGridWeekKey) or click Load Timesheet before submitting.",
            "Week Mismatch Guard",
            0,
            48
        ) | Out-Null
        return
    }

    $TimesheetGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Cell, $true) | Out-Null
    $TimesheetGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Row, $true) | Out-Null

    # Pre-submit validation & summary confirmation
    $PendingEntriesCount = 0
    $PendingQuickTimeCount = 0
    $PendingTotalHours = [decimal]0
    $HasAnyInvalidOrNegative = $false
    $PerDayHours = [ordered]@{ Mon=[decimal]0; Tue=[decimal]0; Wed=[decimal]0; Thu=[decimal]0; Fri=[decimal]0; Sat=[decimal]0; Sun=[decimal]0 }
    $OrigMapForConfirm = @{}
    foreach ($Orig in $Global:OriginalData) { $OrigMapForConfirm[[int]$Orig.TicketID] = $Orig }

    foreach ($Row in $TimesheetGrid.ItemsSource) {
        $Tid = [int]$Row.TicketID
        if (-not $OrigMapForConfirm.ContainsKey($Tid)) { continue }
        $OrigRow = $OrigMapForConfirm[$Tid]
        foreach ($D in @("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")) {
            $CurV = 0.0
            if (-not [double]::TryParse([string]$Row.$D, [ref]$CurV)) { $HasAnyInvalidOrNegative = $true; continue }
            $Diff = [math]::Round([decimal]$CurV - [decimal]($OrigRow.$D), 4)
            if ($Diff -lt 0) { $HasAnyInvalidOrNegative = $true; continue }
            if ($Diff -gt 0) {
                if (($Diff % [decimal]0.25) -ne 0) { $HasAnyInvalidOrNegative = $true; continue }
                $PendingEntriesCount++
                if (-not [string]::IsNullOrWhiteSpace($OrigRow.QuickTimeCategory)) { $PendingQuickTimeCount++ }
                $PendingTotalHours += $Diff
                $PerDayHours[$D] += $Diff
            }
        }
    }

    if ($PendingEntriesCount -eq 0 -and -not $HasAnyInvalidOrNegative) {
        [System.Windows.MessageBox]::Show("No new time changes (> 0h) to submit.", "Nothing to Submit", 0, 64) | Out-Null
        return
    }

    if ($PendingEntriesCount -gt 0) {
        $DayLines = New-Object System.Collections.Generic.List[string]
        foreach ($D in @("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")) {
            if ($PerDayHours[$D] -gt 0) {
                $DayLines.Add(("{0}: +{1:0.##}h" -f $D, [double]$PerDayHours[$D]))
            }
        }
        $QtNote = if ($PendingQuickTimeCount -gt 0) { "`n(Includes $PendingQuickTimeCount Quick Time Admin/Meeting event(s).)" } else { "" }
        $ConfirmSubmit = [System.Windows.MessageBox]::Show(
            "Submit $PendingEntriesCount new time entry/entries totaling +$([math]::Round([double]$PendingTotalHours, 2))h for week $($Global:LoadedGridWeekKey)?`n`n$($DayLines.ToArray() -join '  |  ')$QtNote`n`nProceed with posting to HaloPSA?",
            "Confirm Timesheet Submission",
            [System.Windows.MessageBoxButton]::YesNo,
            [System.Windows.MessageBoxImage]::Question
        )
        if ($ConfirmSubmit -ne [System.Windows.MessageBoxResult]::Yes) {
            return
        }
    }

    if (-not (Test-EnsureFreshToken -Owner $Window -TokenBox $TokenBox -MinSecondsRemaining 90 -ActionLabel "submit time entries to HaloPSA" -OnTokenUpdated $UpdateTokenStatusUI)) {
        return
    }

    $HaloUrl = &$EnsureHaloUrlConfigured
    if ([string]::IsNullOrWhiteSpace($HaloUrl)) { return }

    $StatusText.Text = "Calculating and posting time entries..."
    $StatusText.Foreground = "Blue"
    [System.Windows.Forms.Application]::DoEvents()

    $BearerToken = Get-NormalizedBearerToken -Token $TokenBox.Password
    $Headers = @{
        "Authorization" = "Bearer $BearerToken"
        "Content-Type"  = "application/json"
    }

    $DefaultNote   = $NoteBox.Text
    $CurrentData   = $TimesheetGrid.ItemsSource
    $PostCount     = 0
    $ErrorCount    = 0
    $TokenExpired  = $false
    $UserCancelled = $false
    $WorkflowCache = @{}
    $StatusCache   = @{}

    :RowLoop foreach ($CurrentRow in $CurrentData) {
        $OriginalRow = $Global:OriginalData | Where-Object { $_.TicketID -eq $CurrentRow.TicketID } | Select-Object -First 1
        if ($null -eq $OriginalRow) { continue }

        $Days = @("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")
        foreach ($Day in $Days) {
            $CurrentVal = 0
            if (-not [double]::TryParse($CurrentRow.$Day, [ref]$CurrentVal)) {
                $StatusText.Text = "Warning: Invalid number detected in Ticket $($CurrentRow.TicketID) on $Day. Skipped."
                $StatusText.Foreground = "DarkOrange"
                $InvalidMsg = "Invalid number '$($CurrentRow.$Day)' detected in Ticket $($CurrentRow.TicketID) on $Day.`n`nThis entry was skipped."
                [System.Windows.MessageBox]::Show($InvalidMsg, "Invalid Time Entry", 0, 48) | Out-Null
                $ErrorCount++
                continue
            }

            $OriginalVal = [double]($OriginalRow.$Day)
            $Diff = [math]::Round([decimal]$CurrentVal - [decimal]$OriginalVal, 4)

            if ($Diff -eq 0) { continue }

            if ($Diff -gt 0 -and (($Diff % [decimal]0.25) -ne 0)) {
                $WarnMsg = "Added time must be in increments of 0.25.`n`nTicket $($CurrentRow.TicketID) on $Day (+$Diff hrs) was skipped."
                [System.Windows.MessageBox]::Show($WarnMsg, "Invalid Time Entry", 0, 48) | Out-Null
                $ErrorCount++
                continue
            }

            if ($Diff -gt 0) {
                $HoursToLog = [double]$Diff
                $EntryHour = 17
                $EntryMinute = 0

                $CurrentTicketType    = [int]$OriginalRow.TicketTypeID
                $IsServiceTicket      = ($CurrentTicketType -eq 3 -or $CurrentTicketType -eq 114)
                $DefaultChargeRate    = if ($null -ne $CurrentRow.SelectedChargeCode -and [string]$CurrentRow.SelectedChargeCode -ne "") { [string]$CurrentRow.SelectedChargeCode } else { "30" }
                $AvailableChargeCodes = $CurrentRow.ChargeCodeOptions

                # Note precedence: DayNotes[$Day] -> Row.TicketNote -> DefaultNote (Override popup can customize further)
                $PerDayNote = if ($null -ne $CurrentRow.DayNotes -and $CurrentRow.DayNotes.ContainsKey($Day)) { [string]$CurrentRow.DayNotes[$Day] } else { "" }
                $BaseNote = if (-not [string]::IsNullOrWhiteSpace($PerDayNote)) {
                    $PerDayNote
                } elseif (-not [string]::IsNullOrWhiteSpace($CurrentRow.TicketNote)) {
                    $CurrentRow.TicketNote
                } else {
                    $DefaultNote
                }
                $FinalNote = $BaseNote
                $FinalChargeRate = $DefaultChargeRate

                # Retry loop allows seamless in-place token refresh on HTTP 401
                $AttemptDone = $false
                while (-not $AttemptDone) {
                    try {
                        # Quick Time rows (Admin / Internal Meeting) post to POST /api/TimesheetEvent
                        $IsQuickTime = -not [string]::IsNullOrWhiteSpace($OriginalRow.QuickTimeCategory)
                        if ($IsQuickTime) {
                            if ($CurrentRow.HasOverride) {
                                $PromptMsg = "OVERRIDE for Quick Time ($($CurrentRow.TicketSummary)) on $Day ($Diff hrs)"
                                $OverrideResult = Show-OverrideInputBox -Title "Quick Time Override ($Day)" -PromptMessage $PromptMsg -DefaultNote $BaseNote -ChargeCodes $AvailableChargeCodes -SelectedChargeCode $DefaultChargeRate -DefaultHour $EntryHour -DefaultMinute $EntryMinute

                                if ($null -ne $OverrideResult) {
                                    $FinalNote = $OverrideResult.Note
                                    if ($null -ne $OverrideResult.ChargeCode -and [string]$OverrideResult.ChargeCode -ne "") { $FinalChargeRate = [string]$OverrideResult.ChargeCode }
                                    $EntryHour = $OverrideResult.Hour
                                    $EntryMinute = $OverrideResult.Minute
                                } else {
                                    $CancelDialog = [System.Windows.MessageBox]::Show("You cancelled override for $($CurrentRow.TicketSummary) on $Day.`n`nDo you want to SKIP this entry and continue, or CANCEL all remaining postings?", "Override Cancelled", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
                                    if ($CancelDialog -eq [System.Windows.MessageBoxResult]::No) {
                                        $UserCancelled = $true
                                        break RowLoop
                                    } else {
                                        $AttemptDone = $true
                                        continue
                                    }
                                }
                            }

                            $LocalEnd   = $Global:LoadedDates[$Day].AddHours($EntryHour).AddMinutes($EntryMinute)
                            $LocalStart = $LocalEnd.AddHours(-$HoursToLog)

                            $QtEventObj = [ordered]@{
                                end_date      = $LocalEnd.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ss.000Z")
                                start_date    = $LocalStart.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ss.000Z")
                                ticket_id     = $null
                                tickettype_id = $null
                                lognewticket  = $false
                                client_id     = $null
                                agent_id      = $Global:AgentID
                                agents        = @(@{ id = $Global:AgentID; name = $Global:AgentName })
                                category1     = $OriginalRow.QuickTimeCategory
                                event_type    = 0
                                charge_rate   = [string]$FinalChargeRate
                                note          = $FinalNote
                                subject       = "Quick Time - $($Global:AgentName) - $($LocalEnd.ToString('dd/MM/yyyy HH:mm'))"
                            }

                            $QtPayload = "[$($QtEventObj | ConvertTo-Json -Depth 4 -Compress)]"
                            $Utf8Payload = [System.Text.Encoding]::UTF8.GetBytes($QtPayload)

                            Invoke-RestMethod -Uri "$HaloUrl/api/TimesheetEvent" -Method Post -Headers $Headers -Body $Utf8Payload -ContentType "application/json; charset=utf-8" | Out-Null
                            $PostCount++

                            $OriginalRow.$Day = $CurrentVal
                            $CurrentRow."${Day}HasTime" = $true
                            $AttemptDone = $true
                            continue
                        }

                        # Dynamically resolve the Outcome ID from workflow (cached per submit run)
                        $MatchedAction = $null
                        $WorkflowIdInt = 0
                        if ([int]::TryParse([string]$OriginalRow.WorkflowID, [ref]$WorkflowIdInt) -and $WorkflowIdInt -gt 0) {
                            if ($WorkflowCache.ContainsKey($WorkflowIdInt)) {
                                $WorkflowResp = $WorkflowCache[$WorkflowIdInt]
                            } else {
                                $WorkflowUri = "$HaloUrl/api/workflow/$WorkflowIdInt"
                                $WorkflowResp = Invoke-RestMethod -Uri $WorkflowUri -Method Get -Headers $Headers
                                $WorkflowCache[$WorkflowIdInt] = $WorkflowResp
                            }

                            if ($null -ne $WorkflowResp -and $null -ne $WorkflowResp.steps) {
                                $MatchedStep = $WorkflowResp.steps | Where-Object { $_.step_id -eq $OriginalRow.WorkflowStep }
                                if ($null -ne $MatchedStep) {
                                    if ($IsServiceTicket) {
                                        $MatchedAction = $MatchedStep.actions | Where-Object { [string]$_.action_id -eq "108" } | Select-Object -First 1
                                    }
                                    if (-not $MatchedAction) {
                                        $MatchedAction = $MatchedStep.actions | Where-Object { $_.action_name -match '(Project|Private|Internal) Note|Add Time' } | Select-Object -First 1
                                    }
                                }
                            }
                        }

                        if ($MatchedAction) {
                            $SubmitOutcomeId = [string]$MatchedAction.action_id
                        } elseif ($IsServiceTicket) {
                            $SubmitOutcomeId = "108"
                        } else {
                            throw "No 'Note' or 'Add Time' action is available on the current workflow step for Ticket $($CurrentRow.TicketID)."
                        }

                        $IsLicAction = ($null -ne $MatchedAction -and $MatchedAction.action_name -match '^LIC')

                        if ($CurrentRow.HasOverride) {
                            $PromptMsg = "OVERRIDE for Ticket $($CurrentRow.TicketID) ($($CurrentRow.TicketType)) on $Day ($Diff hrs):`nProject: $($CurrentRow.Project)`nSummary: $($CurrentRow.TicketSummary)"

                            $OverrideChargeCodes = $AvailableChargeCodes
                            try {
                                $OverrideLookupUri = "$HaloUrl/api/lookup?lookupid=17&use=0&client_id=$($OriginalRow.ClientID)&contract_id=$($OriginalRow.ContractID)&outcome_id=$SubmitOutcomeId&tickettype_id=$CurrentTicketType"
                                $OverrideLookupResp = Invoke-RestMethod -Uri $OverrideLookupUri -Method Get -Headers $Headers
                                $OverrideLookupData = @()
                                foreach ($Item in ($OverrideLookupResp | Where-Object { -not $_.inactive })) {
                                    $OverrideLookupData += [PSCustomObject]@{ ID = [string]$Item.id; Name = $Item.name }
                                }
                                if ($OverrideLookupData.Count -gt 0) { $OverrideChargeCodes = $OverrideLookupData }
                            } catch { }

                            $OverrideResult = Show-OverrideInputBox -Title "Time Entry Override ($Day)" -PromptMessage $PromptMsg -DefaultNote $BaseNote -ChargeCodes $OverrideChargeCodes -SelectedChargeCode $DefaultChargeRate -DefaultHour $EntryHour -DefaultMinute $EntryMinute

                            if ($null -ne $OverrideResult) {
                                $FinalNote = $OverrideResult.Note
                                if ($null -ne $OverrideResult.ChargeCode -and [string]$OverrideResult.ChargeCode -ne "") { $FinalChargeRate = [string]$OverrideResult.ChargeCode }
                                $EntryHour = $OverrideResult.Hour
                                $EntryMinute = $OverrideResult.Minute
                            } else {
                                $CancelDialog = [System.Windows.MessageBox]::Show("You cancelled override for Ticket $($CurrentRow.TicketID) on $Day.`n`nDo you want to SKIP this entry and continue, or CANCEL all remaining postings?", "Override Cancelled", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
                                if ($CancelDialog -eq [System.Windows.MessageBoxResult]::No) {
                                    $UserCancelled = $true
                                    break RowLoop
                                } else {
                                    $AttemptDone = $true
                                    continue
                                }
                            }
                        }

                        $EntryDate = $Global:LoadedDates[$Day].AddHours($EntryHour).AddMinutes($EntryMinute).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")

                        if ($IsLicAction) {
                            $SubmitStatus = $null
                            $FinalChargeRate = "0"
                        } elseif ($IsServiceTicket) {
                            $SubmitStatus = $null
                        } else {
                            $StatusCacheKey = "$CurrentTicketType|$SubmitOutcomeId|$WorkflowIdInt|$($OriginalRow.WorkflowStep)"
                            if ($StatusCache.ContainsKey($StatusCacheKey)) {
                                $StatusResp = $StatusCache[$StatusCacheKey]
                            } else {
                                $StatusUri = "$HaloUrl/api/Status?type=ticket&excludepending=true&excludeclosed=true&tickettype_id=$CurrentTicketType&outcome_id=$SubmitOutcomeId&workflow_id=$($OriginalRow.WorkflowID)&workflow_step=$($OriginalRow.WorkflowStep)"
                                $StatusResp = Invoke-RestMethod -Uri $StatusUri -Method Get -Headers $Headers
                                $StatusCache[$StatusCacheKey] = $StatusResp
                            }
                            $SubmitStatus = ($StatusResp | Where-Object { $_.name -match 'Open|In Progress' } | Select-Object -First 1).id
                            if (-not $SubmitStatus) {
                                throw "No valid ticket Status was returned for Ticket $($CurrentRow.TicketID) with Outcome $SubmitOutcomeId."
                            }
                        }

                        $ParsedRate = 0
                        $ChargeRateValue = if ([int]::TryParse($FinalChargeRate, [ref]$ParsedRate)) { $ParsedRate } else { $FinalChargeRate }

                        $ActionObj = @{
                            ticket_id  = $CurrentRow.TicketID
                            note       = $FinalNote
                            timetaken  = $HoursToLog
                            datetime   = $EntryDate
                            outcome_id = $SubmitOutcomeId
                            chargerate = $ChargeRateValue
                        }
                        if ($null -ne $SubmitStatus) { $ActionObj["new_status"] = $SubmitStatus }
                        if ($IsServiceTicket) {
                            $ActionObj["hiddenfromuser"] = $true
                            $ActionObj["sendemail"]      = $false
                            $ActionObj["new_slastatus"]  = -1
                        }

                        $ActionPayload = "[$($ActionObj | ConvertTo-Json -Compress)]"
                        $Utf8Payload = [System.Text.Encoding]::UTF8.GetBytes($ActionPayload)

                        $PostUri = "$HaloUrl/api/Actions"
                        Invoke-RestMethod -Uri $PostUri -Method Post -Headers $Headers -Body $Utf8Payload -ContentType "application/json; charset=utf-8" | Out-Null
                        $PostCount++

                        $OriginalRow.$Day = $CurrentVal
                        $HasTimeProp = "${Day}HasTime"
                        $CurrentRow.$HasTimeProp = $true
                        $AttemptDone = $true
                    } catch {
                        $ErrorMessage = if ($_.ErrorDetails.Message) { $_.ErrorDetails.Message -join "`n" } else { $_.Exception.Message }
                        $IsUnauthorized = ($_.Exception.Response.StatusCode -eq 'Unauthorized' -or $_.Exception.Message -match "401")

                        if ($IsUnauthorized) {
                            $Fresh = Show-RefreshTokenDialog `
                                -Owner $Window `
                                -Title "Token Expired Mid-Submit ($PostCount Posted So Far)" `
                                -Message "HaloPSA returned 401 Unauthorized while posting Ticket $($CurrentRow.TicketID) on $Day.`n`n$PostCount entries are already saved. Paste a fresh Bearer Token to retry this entry and continue, or click Cancel to stop." `
                                -ConfirmButtonText "Retry & Resume Posting"

                            if (-not [string]::IsNullOrWhiteSpace($Fresh)) {
                                $TokenBox.Password = $Fresh
                                &$UpdateTokenStatusUI
                                $Headers["Authorization"] = "Bearer $Fresh"
                                continue  # Immediately retry this exact entry!
                            } else {
                                $TokenExpired = $true
                                $UserCancelled = $true
                                break RowLoop
                            }
                        } else {
                            $PromptBody = "Failed to post time for Ticket $($CurrentRow.TicketID) on $Day.`nError: $ErrorMessage`n`nDo you want to CONTINUE attempting to post remaining entries, or CANCEL all remaining postings?"
                            $DialogResult = [System.Windows.MessageBox]::Show($PromptBody, "Posting Error", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)
                            $ErrorCount++
                            $AttemptDone = $true
                            if ($DialogResult -eq [System.Windows.MessageBoxResult]::No) {
                                $UserCancelled = $true
                                break RowLoop
                            }
                        }
                    }
                }
            } elseif ($Diff -lt 0) {
                $WarnMsg = "Cannot reduce time for Ticket $($CurrentRow.TicketID) on $Day.`n`nPlease edit historical time directly in HaloPSA. This cell will now be reset to its original value of $OriginalVal."
                [System.Windows.MessageBox]::Show($WarnMsg, "Invalid Entry", 0, 48) | Out-Null
                $CurrentRow.$Day = $OriginalVal
                $ErrorCount++
            }
        }
    }

    &$UpdateTotals

    if ($TokenExpired) {
        $StatusText.Text = "Submission halted — Token Expired. ($PostCount entries were successfully saved)."
        $StatusText.Foreground = "Red"
    } elseif ($UserCancelled) {
        $StatusText.Text = "Submission cancelled by user. ($PostCount entries successfully posted)."
        $StatusText.Foreground = "Red"
    } elseif ($ErrorCount -eq 0) {
        $StatusText.Text = "Success! Created $PostCount new time entries."
        $StatusText.Foreground = "Green"
    } else {
        $StatusText.Text = "Finished with $ErrorCount errors. Check popups."
        $StatusText.Foreground = "Red"
    }
})

# 6. Initial Startup Load (Offline-First Work Notes + Cache Badge)
&$UpdateTokenStatusUI
&$UpdateCacheFreshnessUI
& $LoadWeekWorkLog ([datetime]::Today) ([datetime]::Today.ToString("ddd"))

# 7. Launch the App
$Window.ShowDialog() | Out-Null
