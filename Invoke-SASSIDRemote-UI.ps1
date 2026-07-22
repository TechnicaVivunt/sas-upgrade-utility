<#
.SYNOPSIS
    SAS 9.4 SID File Remote Deployment Tool with Fluent UI (Fluence)

.DESCRIPTION
    Picks a new SAS 9.4 SID (license) file, validates it, copies it to a target
    machine, and activates it with the Renew SAS Software utility in quiet mode:

        "<SASRenew.exe>" -s "datafile:<staged SID file>"

    The SASHome root, SASRenew.exe, and setinit.log are all located
    automatically on the target - no paths to configure. setinit.log is the
    sole source of truth for both the pre-flight check (does the installed
    SAS match this SID's architecture/version?) and the post-run verification
    (did the license actually apply?). Nothing is written to a separate log
    file on this machine - the real setinit.log on the target IS the record,
    and the "Open setinit.log" button jumps straight to it over the C$ share.

.NOTES
    Requires: PowerShell 5+, WPF, Fluence.Wpf.dll (same folder as this script),
              PSRemoting (WinRM) + admin rights on target machines.
#>

$scriptRoot = if ($PSScriptRoot) { $PSScriptRoot } else { Get-Location }

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Xaml, System.Windows.Forms
Add-Type -Path (Join-Path $scriptRoot "Fluence.Wpf.dll")

$app = [System.Windows.Application]::Current
if (-not $app) { $app = New-Object System.Windows.Application }

[Fluence.Wpf.ApplicationThemeManager]::Apply(
    [Fluence.Wpf.ApplicationTheme]::Auto,
    [Fluence.Wpf.BackdropType]::Mica,
    $true)

[Fluence.Wpf.ApplicationAccentColorManager]::ApplyCustomAccent(
    [System.Windows.Media.Color]::FromRgb(0x02, 0x3C, 0x74)
)

# Fixed filename we always stage the new SID to on the target - keeps things
# predictable and idempotent (each run just overwrites the same file).
$script:StagedSidFileName = "SAS_Renewal_SID.txt"
$script:StagingPath = "C:\Windows\Temp\SAS_SID_Renewal"

# Candidate SASHome locations to check first, before falling back to a scan.
$script:SasHomeCandidates = @(
    'C:\Program Files\SASHome',
    'C:\Program Files (x86)\SASHome',
    'D:\Program Files\SASHome',
    'C:\SASHome',
    'D:\SASHome'
)

# Tracks, per computer, the setinit.log path we discovered this session -
# used by the "Open setinit.log" button.
$script:DiscoveredLogPaths = @{}

# ============================================================
# XAML UI
# ============================================================
$xaml = @"
<ui:FluenceWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:ui="clr-namespace:Fluence.Wpf.Controls;assembly=Fluence.Wpf"
    Title="SAS 9.4 SID Deployment"
    Width="920"
    Height="920"
    MinWidth="880"
    MinHeight="880"
    WindowStartupLocation="CenterScreen"
    SystemBackdropType="Mica"
    ExtendsContentIntoTitleBar="True"
    Background="Transparent"
    CornerStyle="Round"
    UseLayoutRounding="True">

    <ui:FluenceWindow.Resources>
        <SolidColorBrush x:Key="AccentFillColorDefaultBrush" Color="#023c74"/>
        <SolidColorBrush x:Key="AccentFillColorSecondaryBrush" Color="#0c274a"/>
        <SolidColorBrush x:Key="AccentFillColorTertiaryBrush" Color="#021f3d"/>
        <SolidColorBrush x:Key="AccentFillColorDisabledBrush" Color="#023c74"/>

        <Style x:Key="UnifiedButton"
               TargetType="ui:Button"
               BasedOn="{StaticResource {x:Type ui:Button}}">
            <Setter Property="Appearance" Value="Accent"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="Padding" Value="8,3"/>
            <Setter Property="Height" Value="38"/>
            <Setter Property="HorizontalAlignment" Value="Stretch"/>
        </Style>

        <Style x:Key="SectionCard" TargetType="Border">
            <Setter Property="Background" Value="{DynamicResource LayerFillColorDefaultBrush}"/>
            <Setter Property="CornerRadius" Value="8"/>
            <Setter Property="Padding" Value="20"/>
            <Setter Property="Margin" Value="0,0,0,18"/>
        </Style>

        <Style x:Key="FieldLabel" TargetType="TextBlock">
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="Margin" Value="0,0,0,6"/>
            <Setter Property="Foreground" Value="{DynamicResource TextFillColorPrimaryBrush}"/>
        </Style>

        <Style x:Key="FieldInput" TargetType="TextBox">
            <Setter Property="Height" Value="38"/>
            <Setter Property="Padding" Value="10,8"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
        </Style>

        <Style x:Key="BrowseButton"
               TargetType="ui:Button"
               BasedOn="{StaticResource {x:Type ui:Button}}">
            <Setter Property="Appearance" Value="Accent"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="Height" Value="38"/>
            <Setter Property="Width" Value="88"/>
            <Setter Property="Padding" Value="8,3"/>
        </Style>
    </ui:FluenceWindow.Resources>

    <DockPanel>
        <!-- Bottom Navigation -->
        <StackPanel DockPanel.Dock="Bottom"
                    Orientation="Horizontal"
                    HorizontalAlignment="Center"
                    Margin="0,16,0,16"
                    Height="44">
            <ui:Button x:Name="BtnOpenSetinitLog"
                       Style="{StaticResource UnifiedButton}"
                       Content="Open setinit.log"
                       Margin="6,0"
                       Width="180"/>
            <ui:Button x:Name="BtnClose"
                       Style="{StaticResource UnifiedButton}"
                       Content="Close"
                       Margin="6,0"
                       Width="150"/>
        </StackPanel>

        <!-- PAGE HEADER -->
        <StackPanel DockPanel.Dock="Top" Margin="32,26,32,20">
            <TextBlock Text="SAS 9.4 SID Deployment"
                       FontSize="28"
                       FontWeight="Bold"
                       Foreground="{DynamicResource TextFillColorPrimaryBrush}"/>
            <TextBlock x:Name="Subtitle"
                       Text="Ready"
                       FontSize="14"
                       Margin="0,8,0,0"
                       Foreground="{DynamicResource TextFillColorSecondaryBrush}"/>
        </StackPanel>

        <!-- MAIN CONTENT -->
        <Grid Margin="32,0,32,20">
            <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="*"/>
            </Grid.RowDefinitions>

            <!-- Config card -->
            <Border Grid.Row="0" Style="{StaticResource SectionCard}">
                <StackPanel>
                    <TextBlock Text="New SID File:" Style="{StaticResource FieldLabel}"/>
                    <Grid Margin="0,0,0,10">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="10"/>
                            <ColumnDefinition Width="Auto"/>
                            <ColumnDefinition Width="10"/>
                            <ColumnDefinition Width="Auto"/>
                        </Grid.ColumnDefinitions>
                        <TextBox x:Name="SidFileInput"
                                 Grid.Column="0"
                                 Style="{StaticResource FieldInput}"/>
                        <ui:Button x:Name="BtnBrowseSid"
                                   Grid.Column="2"
                                   Style="{StaticResource BrowseButton}"
                                   Content="Browse..."/>
                        <ui:Button x:Name="BtnCheckSid"
                                   Grid.Column="4"
                                   Style="{StaticResource BrowseButton}"
                                   Content="Check"/>
                    </Grid>

                    <Border x:Name="SidInfoBorder"
                            Background="{DynamicResource LayerFillColorDefaultBrush}"
                            CornerRadius="6"
                            Padding="12"
                            Margin="0,0,0,16">
                        <StackPanel>
                            <TextBlock x:Name="SidValidationHeader"
                                       Text="No SID file checked yet."
                                       FontSize="13"
                                       FontWeight="SemiBold"
                                       Foreground="{DynamicResource TextFillColorSecondaryBrush}"/>

                            <Grid Margin="0,10,0,0">
                                <Grid.ColumnDefinitions>
                                    <ColumnDefinition Width="*"/>
                                    <ColumnDefinition Width="*"/>
                                    <ColumnDefinition Width="*"/>
                                </Grid.ColumnDefinitions>

                                <StackPanel Grid.Column="0">
                                    <TextBlock Text="SITE NAME" FontSize="10" FontWeight="SemiBold"
                                               Foreground="{DynamicResource TextFillColorSecondaryBrush}"/>
                                    <TextBlock x:Name="SidSiteNameText" Text="-" FontSize="14" FontWeight="SemiBold"
                                               TextWrapping="Wrap" Margin="0,2,10,0"
                                               Foreground="{DynamicResource TextFillColorPrimaryBrush}"/>
                                </StackPanel>

                                <StackPanel Grid.Column="1">
                                    <TextBlock Text="EXPIRES" FontSize="10" FontWeight="SemiBold"
                                               Foreground="{DynamicResource TextFillColorSecondaryBrush}"/>
                                    <TextBlock x:Name="SidExpiryText" Text="-" FontSize="14" FontWeight="SemiBold"
                                               Margin="0,2,10,0"
                                               Foreground="{DynamicResource TextFillColorPrimaryBrush}"/>
                                </StackPanel>

                                <StackPanel Grid.Column="2">
                                    <TextBlock Text="ARCHITECTURE" FontSize="10" FontWeight="SemiBold"
                                               Foreground="{DynamicResource TextFillColorSecondaryBrush}"/>
                                    <TextBlock x:Name="SidArchText" Text="-" FontSize="14" FontWeight="SemiBold"
                                               Margin="0,2,0,0"
                                               Foreground="{DynamicResource TextFillColorPrimaryBrush}"/>
                                </StackPanel>
                            </Grid>

                            <TextBlock x:Name="SidValidationDetails"
                                       Text=""
                                       FontSize="12"
                                       TextWrapping="Wrap"
                                       Margin="0,12,0,0"
                                       Foreground="{DynamicResource TextFillColorSecondaryBrush}"/>
                        </StackPanel>
                    </Border>

                    <TextBlock Text="Target Computer(s) - comma separated:" Style="{StaticResource FieldLabel}"/>
                    <TextBox x:Name="ComputerInput"
                             Style="{StaticResource FieldInput}"
                             Margin="0,0,0,16"/>

                    <CheckBox x:Name="ChkRunRenew"
                              Content="Run SASRenew.exe after copying (uncheck to just stage the file)"
                              IsChecked="True"
                              Margin="0,0,0,16"
                              Foreground="{DynamicResource TextFillColorPrimaryBrush}"/>

                    <ui:Button x:Name="BtnStart"
                               Style="{StaticResource UnifiedButton}"
                               Content="Deploy and Activate SID"/>
                </StackPanel>
            </Border>

            <!-- Output card -->
            <Border Grid.Row="1" Style="{StaticResource SectionCard}" Margin="0">
                <Grid>
                    <Grid.RowDefinitions>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="*"/>
                    </Grid.RowDefinitions>

                    <TextBlock Grid.Row="0"
                               Text="Deployment Progress"
                               FontSize="16"
                               FontWeight="SemiBold"
                               Margin="0,0,0,14"/>

                    <TextBlock x:Name="StatusText"
                               Grid.Row="1"
                               Text="Ready"
                               FontSize="13"
                               Margin="0,0,0,10"
                               Foreground="{DynamicResource TextFillColorSecondaryBrush}"/>

                    <ProgressBar x:Name="ProgressBar"
                                 Grid.Row="2"
                                 Height="6"
                                 Margin="0,0,0,14"
                                 Foreground="#023c74"/>

                    <TextBox x:Name="OutputBox"
                             Grid.Row="3"
                             AcceptsReturn="True"
                             VerticalScrollBarVisibility="Auto"
                             HorizontalScrollBarVisibility="Disabled"
                             BorderThickness="0"
                             Background="{DynamicResource LayerFillColorDefaultBrush}"
                             Foreground="{DynamicResource TextFillColorPrimaryBrush}"
                             IsReadOnly="True"
                             TextWrapping="Wrap"
                             FontFamily="Consolas"
                             FontSize="12"
                             Padding="12"/>
                </Grid>
            </Border>
        </Grid>
    </DockPanel>
</ui:FluenceWindow>
"@

$window = [System.Windows.Markup.XamlReader]::Parse($xaml)

# ============================================================
# Bind Controls
# ============================================================
$SidFileInput          = $window.FindName("SidFileInput")
$BtnBrowseSid          = $window.FindName("BtnBrowseSid")
$BtnCheckSid           = $window.FindName("BtnCheckSid")
$SidValidationHeader   = $window.FindName("SidValidationHeader")
$SidValidationDetails  = $window.FindName("SidValidationDetails")
$SidSiteNameText       = $window.FindName("SidSiteNameText")
$SidExpiryText         = $window.FindName("SidExpiryText")
$SidArchText           = $window.FindName("SidArchText")
$ComputerInput         = $window.FindName("ComputerInput")
$ChkRunRenew           = $window.FindName("ChkRunRenew")
$BtnStart              = $window.FindName("BtnStart")
$BtnOpenSetinitLog     = $window.FindName("BtnOpenSetinitLog")
$BtnClose              = $window.FindName("BtnClose")
$Subtitle              = $window.FindName("Subtitle")
$StatusText            = $window.FindName("StatusText")
$ProgressBar           = $window.FindName("ProgressBar")
$OutputBox             = $window.FindName("OutputBox")

# ============================================================
# Helper Functions
# ============================================================
function Add-OutputLine {
    param([string]$Message, [string]$Level = "INFO")
    $line = "[{0}] [{1}] {2}" -f (Get-Date -Format "HH:mm:ss"), $Level, $Message
    if ($OutputBox.Text.Length -gt 60000) {
        $OutputBox.Text = $OutputBox.Text.Substring([Math]::Max(0, $OutputBox.Text.Length - 40000))
    }
    $OutputBox.Text += "$line`n"
    $OutputBox.ScrollToEnd()
    $window.Dispatcher.Invoke([System.Action]{}, "Render")
}

function Set-Status {
    param([string]$Message)
    $StatusText.Text = $Message
    $Subtitle.Text = $Message
}

function Set-Progress {
    param([int]$Value)
    $ProgressBar.Value = [Math]::Min([Math]::Max($Value, 0), 100)
    $window.Dispatcher.Invoke([System.Action]{}, "Render")
}

function Convert-ToAdminShare {
    param([string]$ComputerName, [string]$LocalPath)
    if ($LocalPath -match '^([A-Za-z]):\\(.*)$') {
        return "\\$ComputerName\$($Matches[1])`$\$($Matches[2])"
    }
    return $null
}

# ============================================================
# SID file parsing / validation
#
# SAS 9.4 SID files are INI-style with a [_SID_] header block
# (Version, Order, License_prod, Setnumid, etc.) followed by a
# [_FileData_] block whose $_Stream value embeds the actual
# PROC SETINIT statement - that's where the real SITE number and
# BIRTHDAY/EXPIRE dates live.
#
# Filenames follow SAS94_order-number_site-number_host-platform.txt,
# e.g. SAS94_111ABC_70000000_Win_x64_wrkstn.txt (64-bit) vs
# SAS94_111ABC_70000000_Win_wrkstn.txt (32-bit).
# ============================================================
function Get-SidFileInfo {
    param([Parameter(Mandatory)][string]$Path)

    $issues = New-Object System.Collections.Generic.List[string]

    $info = [ordered]@{
        Path         = $Path
        FileName     = $(if ($Path) { Split-Path $Path -Leaf } else { $null })
        IsValid      = $false
        Issues       = $issues
        Version      = $null
        Order        = $null
        LicenseProd  = $null
        Setnumid     = $null
        PlatformLong = $null
        Release      = $null
        SiteName     = $null
        Site         = $null
        OsName       = $null
        WarnDays     = $null
        GraceDays    = $null
        Birthday     = $null
        Expire       = $null
        Bitness      = "Unknown"
    }

    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        $issues.Add("File not found: $Path")
        return [pscustomobject]$info
    }

    $content = Get-Content -LiteralPath $Path -Raw -ErrorAction SilentlyContinue
    if ([string]::IsNullOrWhiteSpace($content)) {
        $issues.Add("File is empty or could not be read.")
        return [pscustomobject]$info
    }

    if ($content -notmatch '\[_SID_\]') {
        $issues.Add("Missing [_SID_] section - this does not look like a SAS SID file.")
    }

    function local:Get-SidKeyValue {
        param([string]$Text, [string]$Key)
        $m = [regex]::Match($Text, "(?im)^\s*$Key\s*=\s*(.+?)\s*$")
        if ($m.Success) { return $m.Groups[1].Value.Trim() }
        return $null
    }

    $info.Version      = Get-SidKeyValue -Text $content -Key "Version"
    $info.Order        = Get-SidKeyValue -Text $content -Key "Order"
    $info.LicenseProd  = Get-SidKeyValue -Text $content -Key "License_prod"
    $info.Setnumid     = Get-SidKeyValue -Text $content -Key "Setnumid"
    $info.PlatformLong = Get-SidKeyValue -Text $content -Key "Platform_long"

    $releaseMatch  = [regex]::Match($content, "RELEASE\s*=\s*'([^']+)'")
    $siteNameMatch = [regex]::Match($content, "SITEINFO\s+NAME\s*=\s*'([^']+)'")
    $siteMatch     = [regex]::Match($content, "\bSITE\s*=\s*(\d+)")
    $osMatch       = [regex]::Match($content, "OSNAME\s*=\s*'([^']+)'")
    $warnMatch     = [regex]::Match($content, "\bWARN\s*=\s*(\d+)")
    $graceMatch    = [regex]::Match($content, "\bGRACE\s*=\s*(\d+)")
    $birthdayMatch = [regex]::Match($content, "BIRTHDAY\s*=\s*'([^']+)'")
    $expireMatch   = [regex]::Match($content, "EXPIRE\s*=\s*'([^']+)'")

    if ($releaseMatch.Success)  { $info.Release  = $releaseMatch.Groups[1].Value }
    if ($siteNameMatch.Success) { $info.SiteName = $siteNameMatch.Groups[1].Value }
    if ($siteMatch.Success)     { $info.Site     = $siteMatch.Groups[1].Value }
    if ($osMatch.Success)       { $info.OsName   = $osMatch.Groups[1].Value }
    if ($warnMatch.Success)     { $info.WarnDays = [int]$warnMatch.Groups[1].Value }
    if ($graceMatch.Success)    { $info.GraceDays = [int]$graceMatch.Groups[1].Value }

    if ($birthdayMatch.Success) {
        try {
            $info.Birthday = [datetime]::ParseExact($birthdayMatch.Groups[1].Value, "ddMMMyyyy", [System.Globalization.CultureInfo]::InvariantCulture)
        } catch {
            $issues.Add("Could not parse BIRTHDAY date '$($birthdayMatch.Groups[1].Value)'.")
        }
    } else {
        $issues.Add("BIRTHDAY date not found in the SETINIT stream.")
    }

    if ($expireMatch.Success) {
        try {
            $info.Expire = [datetime]::ParseExact($expireMatch.Groups[1].Value, "ddMMMyyyy", [System.Globalization.CultureInfo]::InvariantCulture)
        } catch {
            $issues.Add("Could not parse EXPIRE date '$($expireMatch.Groups[1].Value)'.")
        }
    } else {
        $issues.Add("EXPIRE date not found in the SETINIT stream.")
    }

    $fileNameBitness = $null
    if ($info.FileName -match '(?i)x64') {
        $fileNameBitness = "64-bit"
    } elseif ($info.FileName -match '(?i)win') {
        $fileNameBitness = "32-bit"
    }

    $contentBitness = $null
    $archSource = "$($info.PlatformLong) $($info.OsName)"
    if ($archSource -match '(?i)x64') {
        $contentBitness = "64-bit"
    } elseif ($archSource.Trim()) {
        $contentBitness = "32-bit"
    }

    if ($fileNameBitness -and $contentBitness -and ($fileNameBitness -ne $contentBitness)) {
        $issues.Add("Architecture mismatch: filename suggests $fileNameBitness but SID content ($archSource) indicates $contentBitness.")
    }

    $info.Bitness = if ($contentBitness) { $contentBitness } elseif ($fileNameBitness) { $fileNameBitness } else { "Unknown" }
    if ($info.Bitness -eq "Unknown") {
        $issues.Add("Could not determine 32-bit vs 64-bit from the filename or SID content.")
    }

    if (-not $info.Order)       { $issues.Add("Missing Order field.") }
    if (-not $info.LicenseProd) { $issues.Add("Missing License_prod field.") }
    if (-not $info.Setnumid)    { $issues.Add("Missing Setnumid field.") }

    if ($info.Setnumid -and $info.Site -and ($info.Setnumid -ne $info.Site)) {
        $issues.Add("Site number mismatch: header Setnumid=$($info.Setnumid) vs SETINIT SITE=$($info.Site)")
    }
    if ($info.Version -and $info.Release -and ($info.Version -ne $info.Release)) {
        $issues.Add("Version mismatch: header Version=$($info.Version) vs SETINIT RELEASE=$($info.Release)")
    }
    if ($info.Expire -and $info.Expire.Date -lt (Get-Date).Date) {
        $issues.Add("EXPIRE date ($($info.Expire.ToString('dd MMM yyyy'))) is in the past - this SID is already expired.")
    }

    $info.IsValid = ($issues.Count -eq 0)
    return [pscustomobject]$info
}

function Update-SidValidationUI {
    param($SidInfo)

    $greenBrush = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.Color]::FromRgb(0x2E,0x7D,0x32))
    $redBrush   = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.Color]::FromRgb(0xC6,0x28,0x28))
    $normalBrush = $SidSiteNameText.Foreground

    if (-not $SidInfo) {
        $SidValidationHeader.Text = "No SID file checked yet."
        $SidValidationDetails.Text = ""
        $SidSiteNameText.Text = "-"
        $SidExpiryText.Text = "-"
        $SidExpiryText.Foreground = $normalBrush
        $SidArchText.Text = "-"
        return
    }

    if ($SidInfo.IsValid) {
        $SidValidationHeader.Text = "Valid SID file"
        $SidValidationHeader.Foreground = $greenBrush
    } else {
        $SidValidationHeader.Text = "SID file has issues"
        $SidValidationHeader.Foreground = $redBrush
    }

    $SidSiteNameText.Text = if ($SidInfo.SiteName) { "$($SidInfo.SiteName) (#$($SidInfo.Site))" } else { "Unknown" }

    if ($SidInfo.Expire) {
        $SidExpiryText.Text = $SidInfo.Expire.ToString('dd MMM yyyy')
        $SidExpiryText.Foreground = if ($SidInfo.Expire.Date -lt (Get-Date).Date) { $redBrush } else { $normalBrush }
    } else {
        $SidExpiryText.Text = "Unknown"
        $SidExpiryText.Foreground = $redBrush
    }

    $SidArchText.Text = $SidInfo.Bitness

    $lines = New-Object System.Collections.Generic.List[string]
    if ($SidInfo.Order)    { $lines.Add("Order: $($SidInfo.Order)   License: $($SidInfo.LicenseProd)   Release: $($SidInfo.Release)") }
    if ($SidInfo.PlatformLong -or $SidInfo.OsName) { $lines.Add("Platform: $($SidInfo.PlatformLong) ($($SidInfo.OsName))") }
    if ($SidInfo.Birthday) {
        $lines.Add("Valid from: $($SidInfo.Birthday.ToString('dd MMM yyyy'))   (Warn: $($SidInfo.WarnDays)d, Grace: $($SidInfo.GraceDays)d)")
    }
    if ($SidInfo.FileName) { $lines.Add("File: $($SidInfo.FileName)") }
    if ($SidInfo.Issues.Count -gt 0) {
        $lines.Add("Issues:")
        foreach ($iss in $SidInfo.Issues) { $lines.Add("  - $iss") }
    }

    $SidValidationDetails.Text = ($lines -join "`n")
}

# ============================================================
# setinit.log parsing - this is our ONLY source of truth for what's
# actually installed and whether a renewal actually took effect.
# Based on a real setinit.log:
#
#   NOTE: SAS (r) Proprietary Software 9.4 (TS1M7)
#         Licensed to KY COMMONWEALTH OFFICE OF TECHNOLOGY, Site 70108670.
#   NOTE: This session is executing on the X64_10PRO  platform.
#   ...
#   Site validation data before saving/zapping
#   Current version: 9.04.01M7P080520
#   Site name:    'KY COMMONWEALTH OFFICE OF TECHNOLOGY'.
#   Site number:  70108670.
#   Expiration:   03AUG2026.
#   Grace Period:  0 days (ending 03AUG2026).
#   Warning Period: 15 days (ending 18AUG2026).
#   System birthday:   07JUL2026.
#   Operating System:   WX64_WKS.
#   ...
#   NOTE: Siteinfo data have been updated.
#
# The log can accumulate multiple runs over time, so every field pulls
# the LAST (most recent) match rather than the first.
# ============================================================
function Get-SetinitLogInfo {
    param([string]$Content)

    $info = [ordered]@{
        Version          = $null
        TsLevel          = $null
        Platform         = $null
        Bitness          = "Unknown"
        SiteName         = $null
        SiteNumber       = $null
        Expiration       = $null
        GraceDays        = $null
        GraceEnd         = $null
        WarnDays         = $null
        WarnEnd          = $null
        Birthday         = $null
        OperatingSystem  = $null
        UpdatedConfirmed = $false
    }

    if ([string]::IsNullOrWhiteSpace($Content)) { return [pscustomobject]$info }

    function local:Get-LastMatch {
        param([string]$Text, [string]$Pattern)
        $ms = [regex]::Matches($Text, $Pattern)
        if ($ms.Count -gt 0) { return $ms[$ms.Count - 1] }
        return $null
    }

    $m = Get-LastMatch $Content "SAS \(r\) Proprietary Software\s+(\S+)\s*\(([^)]+)\)"
    if ($m) { $info.Version = $m.Groups[1].Value; $info.TsLevel = $m.Groups[2].Value }

    $m = Get-LastMatch $Content "executing on the\s+(\S+)\s+platform"
    if ($m) { $info.Platform = $m.Groups[1].Value }

    $m = Get-LastMatch $Content "Licensed to\s+(.+?),\s*Site\s+(\d+)\."
    if ($m) { $info.SiteName = $m.Groups[1].Value.Trim(); $info.SiteNumber = $m.Groups[2].Value }

    # The post-SETINIT validation block is the most authoritative for what
    # was actually just applied - let it override the header values above.
    $m = Get-LastMatch $Content "Site name:\s*'([^']+)'\."
    if ($m) { $info.SiteName = $m.Groups[1].Value.Trim() }

    $m = Get-LastMatch $Content "Site number:\s*(\d+)\."
    if ($m) { $info.SiteNumber = $m.Groups[1].Value }

    $m = Get-LastMatch $Content "Expiration:\s*(\d{2}[A-Za-z]{3}\d{4})\."
    if ($m) { $info.Expiration = $m.Groups[1].Value.ToUpper() }

    $m = Get-LastMatch $Content "Grace Period:\s*(\d+)\s*days\s*\(ending\s*(\d{2}[A-Za-z]{3}\d{4})\)\."
    if ($m) { $info.GraceDays = $m.Groups[1].Value; $info.GraceEnd = $m.Groups[2].Value.ToUpper() }

    $m = Get-LastMatch $Content "Warning Period:\s*(\d+)\s*days\s*\(ending\s*(\d{2}[A-Za-z]{3}\d{4})\)\."
    if ($m) { $info.WarnDays = $m.Groups[1].Value; $info.WarnEnd = $m.Groups[2].Value.ToUpper() }

    $m = Get-LastMatch $Content "System birthday:\s*(\d{2}[A-Za-z]{3}\d{4})\."
    if ($m) { $info.Birthday = $m.Groups[1].Value.ToUpper() }

    $m = Get-LastMatch $Content "Operating System:\s*(\S+)\."
    if ($m) { $info.OperatingSystem = $m.Groups[1].Value }

    $archSource = "$($info.Platform) $($info.OperatingSystem)"
    if ($archSource -match '(?i)x64') { $info.Bitness = "64-bit" }
    elseif ($archSource.Trim()) { $info.Bitness = "32-bit" }

    # Only trust "Siteinfo data have been updated" if it appears after the
    # LAST "Current version:" marker - i.e. it belongs to the latest block.
    $verMatch = Get-LastMatch $Content "Current version:\s*(\S+)"
    if ($verMatch) {
        $tail = $Content.Substring($verMatch.Index)
        $info.UpdatedConfirmed = [bool]($tail -match '(?i)Siteinfo data have been updated')
    } else {
        $info.UpdatedConfirmed = [bool]($Content -match '(?i)Siteinfo data have been updated')
    }

    return [pscustomobject]$info
}

# ============================================================
# Main deployment logic - one computer at a time
# ============================================================
function Invoke-SidDeployment {
    param(
        [Parameter(Mandatory)][string]$SidFilePath,
        [Parameter(Mandatory)][string]$ComputerName,
        [Parameter(Mandatory)][bool]$DoRunRenew,
        [Parameter(Mandatory)][string]$SidBitness,
        [Parameter(Mandatory)][string]$SidVersion,
        [Parameter(Mandatory)][string]$SidSiteNumber,
        [Parameter(Mandatory)][string]$SidExpireLogFormat
    )

    Add-OutputLine "------------------------------------------------------------"
    Add-OutputLine "Starting SID deployment to $ComputerName"

    if (-not (Test-Connection -ComputerName $ComputerName -Count 1 -Quiet)) {
        Add-OutputLine "Cannot reach $ComputerName (ping failed)." "ERROR"
        return $false
    }

    $session = $null
    try {
        $session = New-PSSession -ComputerName $ComputerName -ErrorAction Stop
    }
    catch {
        Add-OutputLine "Could not open a PSSession to ${ComputerName}: $($_.Exception.Message)" "ERROR"
        return $false
    }

    try {
        # --------------------------------------------------------------
        # Auto-discover the SASHome root, then SASRenew.exe and
        # setinit.log underneath it. Nothing here is manually configured.
        # --------------------------------------------------------------
        Add-OutputLine "Locating SASHome on $ComputerName ..."

        $paths = Invoke-Command -Session $session -ScriptBlock {
            param($Candidates)

            $out = [ordered]@{
                SasHomeRoot    = $null
                RenewExePath   = $null
                SetinitLogPath = $null
                Issues         = New-Object System.Collections.Generic.List[string]
            }

            # 1) Check the well-known candidate paths first (fast).
            foreach ($c in $Candidates) {
                if (Test-Path $c) { $out.SasHomeRoot = $c; break }
            }

            # 2) Fall back to a shallow scan of each fixed drive's root and
            #    its "Program Files" folders for a directory named SASHome.
            if (-not $out.SasHomeRoot) {
                $drives = Get-PSDrive -PSProvider FileSystem -ErrorAction SilentlyContinue |
                    Where-Object { $_.Root -match '^[A-Za-z]:\\$' }

                foreach ($d in $drives) {
                    $checkPaths = @(
                        (Join-Path $d.Root "SASHome"),
                        (Join-Path $d.Root "Program Files\SASHome"),
                        (Join-Path $d.Root "Program Files (x86)\SASHome")
                    )
                    foreach ($cp in $checkPaths) {
                        if (Test-Path $cp) { $out.SasHomeRoot = $cp; break }
                    }
                    if ($out.SasHomeRoot) { break }
                }
            }

            if (-not $out.SasHomeRoot) {
                $out.Issues.Add("Could not locate a SASHome folder on this machine.")
                return [pscustomobject]$out
            }

            $renew = Get-ChildItem -Path $out.SasHomeRoot -Filter "SASRenew.exe" -Recurse -File -ErrorAction SilentlyContinue
            $log   = Get-ChildItem -Path $out.SasHomeRoot -Filter "setinit.log"  -Recurse -File -ErrorAction SilentlyContinue

            if (-not $renew) {
                $out.Issues.Add("SASRenew.exe not found anywhere under $($out.SasHomeRoot)")
            } else {
                $pick = $renew | Where-Object { $_.FullName -match '\\9\.4\\' } | Select-Object -First 1
                $out.RenewExePath = if ($pick) { $pick.FullName } else { $renew[0].FullName }
                if ($renew.Count -gt 1) { $out.Issues.Add("Multiple copies of SASRenew.exe found - using $($out.RenewExePath)") }
            }

            if (-not $log) {
                $out.Issues.Add("setinit.log not found anywhere under $($out.SasHomeRoot)")
            } else {
                $pick = $log | Where-Object { $_.FullName -match '\\9\.4\\' } | Select-Object -First 1
                $out.SetinitLogPath = if ($pick) { $pick.FullName } else { $log[0].FullName }
                if ($log.Count -gt 1) { $out.Issues.Add("Multiple copies of setinit.log found - using $($out.SetinitLogPath)") }
            }

            return [pscustomobject]$out
        } -ArgumentList (,$script:SasHomeCandidates)

        foreach ($iss in $paths.Issues) { Add-OutputLine "  $iss" "WARN" }

        if (-not $paths.SasHomeRoot) {
            Add-OutputLine "Could not locate SASHome on ${ComputerName} - skipping this machine." "ERROR"
            return $false
        }
        if (-not $paths.RenewExePath) {
            Add-OutputLine "Could not locate SASRenew.exe on ${ComputerName} - skipping this machine." "ERROR"
            return $false
        }
        if (-not $paths.SetinitLogPath) {
            Add-OutputLine "Could not locate setinit.log on ${ComputerName} - skipping this machine (verification requires it)." "ERROR"
            return $false
        }

        Add-OutputLine "  SASHome     : $($paths.SasHomeRoot)"
        Add-OutputLine "  SASRenew.exe: $($paths.RenewExePath)"
        Add-OutputLine "  setinit.log : $($paths.SetinitLogPath)"
        $script:DiscoveredLogPaths[$ComputerName] = $paths.SetinitLogPath

        # --------------------------------------------------------------
        # Pre-flight: read the CURRENT setinit.log to confirm the installed
        # SAS matches this SID's architecture and version before we touch it
        # --------------------------------------------------------------
        Add-OutputLine "Checking currently installed SAS via setinit.log ..."

        $preLogContent = Invoke-Command -Session $session -ScriptBlock {
            param($Path)
            if (Test-Path $Path) { Get-Content -Path $Path -Raw -ErrorAction SilentlyContinue } else { $null }
        } -ArgumentList $paths.SetinitLogPath

        if ($preLogContent) {
            $preInfo = Get-SetinitLogInfo -Content $preLogContent
            Add-OutputLine "  Installed: SAS $($preInfo.Version) ($($preInfo.TsLevel)), Bitness=$($preInfo.Bitness), Platform=$($preInfo.Platform)"

            if ($SidBitness -ne "Unknown" -and $preInfo.Bitness -ne "Unknown" -and $preInfo.Bitness -ne $SidBitness) {
                Add-OutputLine "Architecture mismatch on ${ComputerName}: installed SAS is $($preInfo.Bitness) but the SID file is for $SidBitness - skipping this machine." "ERROR"
                return $false
            }
            if ($SidVersion -and $preInfo.Version -and ($preInfo.Version -notlike "$SidVersion*")) {
                Add-OutputLine "Version mismatch on ${ComputerName}: installed SAS reports version '$($preInfo.Version)' but the SID file is for version $SidVersion - skipping this machine." "ERROR"
                return $false
            }
        } else {
            Add-OutputLine "  setinit.log is currently empty or unreadable - proceeding without a pre-check." "WARN"
        }

        # --------------------------------------------------------------
        # Stage the SID file
        # --------------------------------------------------------------
        $remoteSidFile = Join-Path $script:StagingPath $script:StagedSidFileName

        Invoke-Command -Session $session -ScriptBlock {
            param($Folder)
            if (-not (Test-Path $Folder)) { New-Item -ItemType Directory -Path $Folder -Force | Out-Null }
        } -ArgumentList $script:StagingPath

        Add-OutputLine "Copying new SID file to ${ComputerName}:$remoteSidFile ..."
        Copy-Item -Path $SidFilePath -Destination $remoteSidFile -ToSession $session -Force
        Add-OutputLine "Copy complete."

        if (-not $DoRunRenew) {
            Add-OutputLine "Skipped running SASRenew.exe (checkbox unchecked) - file was only copied."
            Add-OutputLine "Deployment to $ComputerName finished (copy only)." "OK"
            return $true
        }

        # --------------------------------------------------------------
        # Activate
        # --------------------------------------------------------------
        Add-OutputLine "Running SAS Renewal Utility on $ComputerName ..."
        Add-OutputLine "  Command: `"$($paths.RenewExePath)`" -s `"datafile:$remoteSidFile`""

        $execResult = Invoke-Command -Session $session -ScriptBlock {
            param($ExePath, $DataFile)
            $argument = "datafile:$DataFile"
            $stdout = & $ExePath -s $argument 2>&1 | Out-String
            [pscustomobject]@{ ExitCode = $LASTEXITCODE; Output = $stdout }
        } -ArgumentList $paths.RenewExePath, $remoteSidFile

        if ($execResult.Output) {
            foreach ($outLine in ($execResult.Output -split "`r?`n")) {
                if ($outLine.Trim()) { Add-OutputLine "  [SASRenew] $outLine" }
            }
        }
        Add-OutputLine "  SASRenew.exe exit code: $($execResult.ExitCode) (informational only - setinit.log decides success below)"

        # --------------------------------------------------------------
        # Verify - setinit.log is the ONLY thing that decides success
        # --------------------------------------------------------------
        Add-OutputLine "Verifying renewal via setinit.log ..."

        $postLogContent = Invoke-Command -Session $session -ScriptBlock {
            param($Path)
            if (Test-Path $Path) { Get-Content -Path $Path -Raw -ErrorAction SilentlyContinue } else { $null }
        } -ArgumentList $paths.SetinitLogPath

        if (-not $postLogContent) {
            Add-OutputLine "setinit.log could not be read after renewal on ${ComputerName} - cannot confirm success." "ERROR"
            return $false
        }

        $postInfo = Get-SetinitLogInfo -Content $postLogContent

        if (-not $postInfo.UpdatedConfirmed) {
            Add-OutputLine "setinit.log does NOT show 'Siteinfo data have been updated' on ${ComputerName} - renewal did not apply." "ERROR"
            return $false
        }

        Add-OutputLine "  setinit.log confirms update: Site=$($postInfo.SiteName) (#$($postInfo.SiteNumber)), Expiration=$($postInfo.Expiration)"

        if ($SidSiteNumber -and $postInfo.SiteNumber -and ($postInfo.SiteNumber -ne $SidSiteNumber)) {
            Add-OutputLine "Site number in setinit.log ($($postInfo.SiteNumber)) does not match the SID file ($SidSiteNumber) on ${ComputerName}." "ERROR"
            return $false
        }
        if ($SidExpireLogFormat -and $postInfo.Expiration -and ($postInfo.Expiration -ne $SidExpireLogFormat)) {
            Add-OutputLine "Expiration in setinit.log ($($postInfo.Expiration)) does not match the SID file ($SidExpireLogFormat) on ${ComputerName}." "ERROR"
            return $false
        }

        Add-OutputLine "Renewal verified successfully via setinit.log." "OK"
        Add-OutputLine "Deployment to $ComputerName finished successfully." "OK"
        return $true
    }
    catch {
        Add-OutputLine "Deployment to ${ComputerName} failed: $($_.Exception.Message)" "ERROR"
        return $false
    }
    finally {
        if ($session) { Remove-PSSession $session -ErrorAction SilentlyContinue }
    }
}

# ============================================================
# Event Handlers
# ============================================================
$BtnBrowseSid.Add_Click({
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Title  = "Select the new SAS 9.4 SID file"
    $dialog.Filter = "SID / Text files (*.txt)|*.txt|All files (*.*)|*.*"
    if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $SidFileInput.Text = $dialog.FileName
        $script:CurrentSidInfo = Get-SidFileInfo -Path $dialog.FileName
        Update-SidValidationUI -SidInfo $script:CurrentSidInfo
    }
})

$BtnCheckSid.Add_Click({
    $path = $SidFileInput.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($path)) {
        [System.Windows.MessageBox]::Show("Enter or browse to a SID file first.", "Check SID File", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning)
        return
    }
    $script:CurrentSidInfo = Get-SidFileInfo -Path $path
    Update-SidValidationUI -SidInfo $script:CurrentSidInfo
})

$BtnStart.Add_Click({
    $sidPath = $SidFileInput.Text.Trim()
    $computersRaw = $ComputerInput.Text.Trim()

    if ([string]::IsNullOrWhiteSpace($sidPath) -or -not (Test-Path $sidPath)) {
        [System.Windows.MessageBox]::Show("Please select a valid SID file.", "Validation", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning)
        return
    }
    if ([string]::IsNullOrWhiteSpace($computersRaw)) {
        [System.Windows.MessageBox]::Show("Please enter at least one target computer.", "Validation", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning)
        return
    }

    $sidInfo = Get-SidFileInfo -Path $sidPath
    Update-SidValidationUI -SidInfo $sidInfo

    if (-not $sidInfo.IsValid) {
        $issueText = ($sidInfo.Issues -join "`n - ")
        $proceed = [System.Windows.MessageBox]::Show(
            "The selected SID file has problems:`n`n - $issueText`n`nDeploy it anyway?",
            "SID File Validation Failed",
            [System.Windows.MessageBoxButton]::YesNo,
            [System.Windows.MessageBoxImage]::Warning)
        if ($proceed -ne [System.Windows.MessageBoxResult]::Yes) {
            Add-OutputLine "Deployment cancelled - SID file failed validation." "WARN"
            return
        }
        Add-OutputLine "SID file failed validation but user chose to proceed anyway." "WARN"
    }

    $computers = $computersRaw -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ }

    $BtnStart.IsEnabled = $false
    $BtnBrowseSid.IsEnabled = $false
    $SidFileInput.IsReadOnly = $true
    $ComputerInput.IsReadOnly = $true
    $OutputBox.Clear()
    Set-Progress 0
    Set-Status "Starting deployment..."

    Add-OutputLine "============================================================"
    Add-OutputLine "SAS 9.4 SID Deployment"
    Add-OutputLine "Source SID file : $sidPath"
    Add-OutputLine "SID valid       : $($sidInfo.IsValid)"
    if ($sidInfo.SiteName) { Add-OutputLine "SID site        : $($sidInfo.SiteName) (#$($sidInfo.Site))" }
    if ($sidInfo.Order)    { Add-OutputLine "SID order/prod  : $($sidInfo.Order) / $($sidInfo.LicenseProd) (Release $($sidInfo.Release))" }
    Add-OutputLine "SID architecture: $($sidInfo.Bitness)"
    if ($sidInfo.Birthday -or $sidInfo.Expire) {
        $bday = if ($sidInfo.Birthday) { $sidInfo.Birthday.ToString('dd MMM yyyy') } else { "?" }
        $exp  = if ($sidInfo.Expire)   { $sidInfo.Expire.ToString('dd MMM yyyy') }   else { "?" }
        Add-OutputLine "SID valid dates : $bday -> $exp"
    }
    Add-OutputLine "Targets         : $($computers -join ', ')"
    Add-OutputLine "SASHome / SASRenew.exe / setinit.log will be located automatically on each target."
    Add-OutputLine "============================================================"

    $successCount = 0
    $failCount = 0
    $total = $computers.Count
    $i = 0

    foreach ($comp in $computers) {
        $i++
        Set-Status "Deploying to $comp ($i/$total)..."

        $expectedExpire = if ($sidInfo.Expire) { $sidInfo.Expire.ToString('ddMMMyyyy').ToUpper() } else { "" }

        $ok = Invoke-SidDeployment `
            -SidFilePath $sidPath `
            -ComputerName $comp `
            -DoRunRenew ([bool]$ChkRunRenew.IsChecked) `
            -SidBitness $sidInfo.Bitness `
            -SidVersion ($(if ($sidInfo.Version) { $sidInfo.Version } else { "" })) `
            -SidSiteNumber ($(if ($sidInfo.Site) { $sidInfo.Site } else { "" })) `
            -SidExpireLogFormat $expectedExpire

        if ($ok) { $successCount++ } else { $failCount++ }
        Set-Progress ([math]::Round(($i / $total) * 100, 0))
    }

    Add-OutputLine "============================================================"
    Add-OutputLine "Deployment complete. Success: $successCount  Failed: $failCount"
    Add-OutputLine "============================================================"

    Set-Status "Done - $successCount succeeded, $failCount failed"

    $BtnStart.IsEnabled = $true
    $BtnBrowseSid.IsEnabled = $true
    $SidFileInput.IsReadOnly = $false
    $ComputerInput.IsReadOnly = $false

    if ($failCount -eq 0) {
        [System.Windows.MessageBox]::Show("SID deployment finished.`n`nSuccess: $successCount`nFailed: $failCount", "Deployment Complete", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Information)
    } else {
        [System.Windows.MessageBox]::Show("SID deployment finished with errors.`n`nSuccess: $successCount`nFailed: $failCount`n`nSee the output above for details.", "Deployment Complete", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning)
    }
})

$BtnOpenSetinitLog.Add_Click({
    if ($script:DiscoveredLogPaths.Count -eq 0) {
        [System.Windows.MessageBox]::Show("No setinit.log has been located yet - run a deployment first.", "Open setinit.log", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Information)
        return
    }
    foreach ($kvp in $script:DiscoveredLogPaths.GetEnumerator()) {
        $unc = Convert-ToAdminShare -ComputerName $kvp.Key -LocalPath $kvp.Value
        if ($unc) {
            try { explorer.exe "/select,`"$unc`"" }
            catch { Add-OutputLine "Could not open $unc : $_" "WARN" }
        }
    }
})

$BtnClose.Add_Click({ $window.Close() })

$window.Add_Closed({
    [System.Windows.Threading.Dispatcher]::ExitAllFrames()
    [System.Environment]::Exit(0)
})

# ============================================================
# Show Form
# ============================================================
$OutputBox.Text = "Ready."
$app.Run($window)
