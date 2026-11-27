# lib/TokenHelper.ps1
# In-memory JWT Bearer Token expiry decoding and interactive refresh helpers.
# Security: Bearer tokens are NEVER written to disk or sent to any local AI process.

function Get-NormalizedBearerToken {
    param([string]$Token)
    if ([string]::IsNullOrWhiteSpace($Token)) { return "" }
    $Clean = $Token.Trim()
    if ($Clean -match '^(?i)Bearer\s+(.+)$') {
        $Clean = $Matches[1].Trim()
    }
    return $Clean
}

function Get-JwtExpiryInfo {
    param([string]$Token)

    $Clean = Get-NormalizedBearerToken -Token $Token
    if ([string]::IsNullOrEmpty($Clean)) {
        return [PSCustomObject]@{
            HasToken         = $false
            IsValidJwt       = $false
            ExpiresAtLocal   = $null
            SecondsRemaining = 0
            MinutesRemaining = 0
            IsExpired        = $false
            StatusLevel      = "none"
            DisplayText      = "Offline (No Token)"
            BadgeBackground  = "#E2E3E5"
            BadgeForeground  = "#495057"
        }
    }

    try {
        $Parts = $Clean.Split('.')
        if ($Parts.Length -lt 2) { throw "Not a JWT" }

        $PayloadB64 = $Parts[1].Replace('-', '+').Replace('_', '/')
        $Mod = $PayloadB64.Length % 4
        if ($Mod -eq 2) { $PayloadB64 += "==" }
        elseif ($Mod -eq 3) { $PayloadB64 += "=" }
        elseif ($Mod -eq 1) { throw "Invalid base64url length" }

        $PayloadBytes = [System.Convert]::FromBase64String($PayloadB64)
        $PayloadJson  = [System.Text.Encoding]::UTF8.GetString($PayloadBytes)
        $PayloadObj   = $PayloadJson | ConvertFrom-Json

        if ($null -eq $PayloadObj -or $null -eq $PayloadObj.exp) {
            return [PSCustomObject]@{
                HasToken         = $true
                IsValidJwt       = $true
                ExpiresAtLocal   = $null
                SecondsRemaining = 999999
                MinutesRemaining = 9999
                IsExpired        = $false
                StatusLevel      = "unknown"
                DisplayText      = "Token Set (No Exp)"
                BadgeBackground  = "#D1ECF1"
                BadgeForeground  = "#0C5460"
            }
        }

        $ExpUnix = [int64]$PayloadObj.exp
        $ExpiresAtLocal = [DateTimeOffset]::FromUnixTimeSeconds($ExpUnix).LocalDateTime
        $RemainingSpan  = $ExpiresAtLocal - [datetime]::Now
        $SecondsLeft    = [int][math]::Floor($RemainingSpan.TotalSeconds)
        $MinutesLeft    = [int][math]::Floor($RemainingSpan.TotalMinutes)

        if ($SecondsLeft -le 0) {
            $AgoMins = [math]::Abs($MinutesLeft)
            $AgoLabel = if ($AgoMins -lt 1) { "just now" } elseif ($AgoMins -lt 60) { "${AgoMins}m ago" } else { "$([math]::Floor($AgoMins / 60))h ago" }
            return [PSCustomObject]@{
                HasToken         = $true
                IsValidJwt       = $true
                ExpiresAtLocal   = $ExpiresAtLocal
                SecondsRemaining = $SecondsLeft
                MinutesRemaining = $MinutesLeft
                IsExpired        = $true
                StatusLevel      = "expired"
                DisplayText      = "Token Expired ($AgoLabel)"
                BadgeBackground  = "#F8D7DA"
                BadgeForeground  = "#721C24"
            }
        } elseif ($SecondsLeft -le 600) {
            $Label = if ($MinutesLeft -lt 1) { "<1m left" } else { "${MinutesLeft}m left" }
            return [PSCustomObject]@{
                HasToken         = $true
                IsValidJwt       = $true
                ExpiresAtLocal   = $ExpiresAtLocal
                SecondsRemaining = $SecondsLeft
                MinutesRemaining = $MinutesLeft
                IsExpired        = $false
                StatusLevel      = "expiring"
                DisplayText      = "Token Expiring ($Label)"
                BadgeBackground  = "#FFF3CD"
                BadgeForeground  = "#856404"
            }
        } else {
            $HoursLeft = [math]::Floor($MinutesLeft / 60)
            $RemMins   = $MinutesLeft % 60
            $Label = if ($HoursLeft -ge 1) { "${HoursLeft}h ${RemMins}m left" } else { "${MinutesLeft}m left" }
            return [PSCustomObject]@{
                HasToken         = $true
                IsValidJwt       = $true
                ExpiresAtLocal   = $ExpiresAtLocal
                SecondsRemaining = $SecondsLeft
                MinutesRemaining = $MinutesLeft
                IsExpired        = $false
                StatusLevel      = "valid"
                DisplayText      = "Token Valid ($Label)"
                BadgeBackground  = "#D4EDDA"
                BadgeForeground  = "#155724"
            }
        }
    } catch {
        return [PSCustomObject]@{
            HasToken         = $true
            IsValidJwt       = $false
            ExpiresAtLocal   = $null
            SecondsRemaining = 999999
            MinutesRemaining = 9999
            IsExpired        = $false
            StatusLevel      = "unknown"
            DisplayText      = "Token Set"
            BadgeBackground  = "#D1ECF1"
            BadgeForeground  = "#0C5460"
        }
    }
}

function Show-RefreshTokenDialog {
    param(
        [System.Windows.Window]$Owner = $null,
        [string]$Title = "Refresh HaloPSA Bearer Token",
        [string]$Message = "Your HaloPSA Bearer Token is missing or expired. Paste a fresh token from HaloPSA (DevTools -> Network -> Authorization header) to continue.",
        [string]$ConfirmButtonText = "Use Token & Continue"
    )

    [xml]$DialogXAML = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Height="260" Width="540" WindowStartupLocation="CenterScreen"
        ResizeMode="NoResize">
    <Grid Margin="16">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <TextBlock Name="MsgText" Grid.Row="0" TextWrapping="Wrap" Margin="0,0,0,12" FontSize="12.5" Foreground="#222"/>

        <Label Grid.Row="1" Content="Fresh Bearer Token (optional 'Bearer ' prefix is stripped automatically):" FontWeight="Bold" Padding="0,0,0,4"/>
        <PasswordBox Name="FreshTokenBox" Grid.Row="2" Height="30" VerticalContentAlignment="Center" Padding="6,2"/>

        <TextBlock Name="LivePreviewText" Grid.Row="3" Margin="0,8,0,0" FontSize="12" FontWeight="SemiBold" Foreground="Gray" Text="Waiting for token..."/>

        <StackPanel Grid.Row="4" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
            <Button Name="OkBtn" Content="Use Token &amp; Continue" MinWidth="150" Height="30" Padding="10,0" Margin="0,0,10,0" Background="#0078D7" Foreground="White" FontWeight="Bold" IsDefault="True"/>
            <Button Name="CancelBtn" Content="Cancel" Width="90" Height="30" IsCancel="True"/>
        </StackPanel>
    </Grid>
</Window>
"@

    $Reader = New-Object System.Xml.XmlNodeReader $DialogXAML
    $Dlg = [Windows.Markup.XamlReader]::Load($Reader)
    if ($null -ne $Owner -and $Owner.IsLoaded) { $Dlg.Owner = $Owner }
    $Dlg.Title = $Title

    $MsgText         = $Dlg.FindName("MsgText")
    $FreshTokenBox   = $Dlg.FindName("FreshTokenBox")
    $LivePreviewText = $Dlg.FindName("LivePreviewText")
    $OkBtn           = $Dlg.FindName("OkBtn")

    $MsgText.Text = $Message
    $OkBtn.Content = $ConfirmButtonText

    $FreshTokenBox.Add_PasswordChanged({
        $Info = Get-JwtExpiryInfo -Token $FreshTokenBox.Password
        $LivePreviewText.Text = $Info.DisplayText
        switch ($Info.StatusLevel) {
            "valid"    { $LivePreviewText.Foreground = "#155724" }
            "expiring" { $LivePreviewText.Foreground = "#856404" }
            "expired"  { $LivePreviewText.Foreground = "#721C24" }
            default    { $LivePreviewText.Foreground = "#495057" }
        }
    })

    $OkBtn.Add_Click({
        $Clean = Get-NormalizedBearerToken -Token $FreshTokenBox.Password
        if ([string]::IsNullOrWhiteSpace($Clean)) {
            [System.Windows.MessageBox]::Show("Please paste a Bearer Token before continuing.", "Token Required", 0, 48) | Out-Null
            return
        }
        $Dlg.DialogResult = $true
    })

    $Dlg.Add_ContentRendered({
        $FreshTokenBox.Focus() | Out-Null
    })

    $Res = $Dlg.ShowDialog()
    if ($Res -eq $true) {
        return (Get-NormalizedBearerToken -Token $FreshTokenBox.Password)
    }
    return $null
}

function Test-EnsureFreshToken {
    param(
        [System.Windows.Window]$Owner,
        [System.Windows.Controls.PasswordBox]$TokenBox,
        [int]$MinSecondsRemaining = 90,
        [string]$ActionLabel = "contact HaloPSA",
        [scriptblock]$OnTokenUpdated = $null
    )

    $Current = Get-NormalizedBearerToken -Token $TokenBox.Password
    if ($Current -ne $TokenBox.Password) {
        $TokenBox.Password = $Current
    }

    $Info = Get-JwtExpiryInfo -Token $Current
    $NeedsRefresh = (-not $Info.HasToken) -or $Info.IsExpired -or ($Info.IsValidJwt -and $Info.SecondsRemaining -lt $MinSecondsRemaining)

    if (-not $NeedsRefresh) {
        return $true
    }

    $ReasonMsg = if (-not $Info.HasToken) {
        "No HaloPSA Bearer Token is entered yet. Paste a fresh token to $ActionLabel."
    } elseif ($Info.IsExpired) {
        "Your HaloPSA Bearer Token expired ($($Info.DisplayText)). Paste a fresh token to $ActionLabel without losing your current screen."
    } else {
        "Your HaloPSA Bearer Token has less than $([math]::Max(1, [math]::Ceiling($Info.SecondsRemaining / 60))) minute remaining and may fail mid-operation. Paste a fresh token to $ActionLabel."
    }

    $Fresh = Show-RefreshTokenDialog -Owner $Owner -Title "Fresh Bearer Token Required" -Message $ReasonMsg
    if ([string]::IsNullOrWhiteSpace($Fresh)) {
        return $false
    }

    $TokenBox.Password = $Fresh
    if ($null -ne $OnTokenUpdated) {
        & $OnTokenUpdated
    }
    return $true
}
