#Requires -Version 3.0
<#
.SYNOPSIS
    Windows GUI for the SMTP migration engine. Normally started by SmtpMigrationUtility.exe,
    which passes -LauncherPath, -AppVersion and -DataRoot.

.DESCRIPTION
    Works on any domain-joined Windows computer (Windows Server 2012 / PowerShell 3.0 and later).
    No RSAT needed. The Exchange Online part additionally needs PowerShell 5.1 + .NET 4.7.2;
    the app checks and explains.

    Same safeguards as the command line:
      1. Preflight (read-only) shows exactly what would change and writes the backup + plan.
      2. Apply is enabled only after a preflight, only while settings are unchanged,
         and only after you type APPLY.
      3. Rollback restores any run from its PreChange-Backup.json after a preview and ROLLBACK.
#>
[CmdletBinding()]
param(
    [switch]$DemoMode,
    [string]$Server,
    [string]$LauncherPath,
    [string]$AppVersion = 'dev',
    [string]$DataRoot,
    # Testing and documentation: open, render, write a result file, close.
    [string]$SmokeTest,
    [string]$ScreenshotDir,
    # Testing: show the update card in a given state with a sample release (no network).
    [ValidateSet('', 'Available', 'Downloading', 'Ready', 'Error', 'UpToDate')][string]$UpdatePreview = ''
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
$script:SmokeRendered = $false

# WPF needs a single-threaded apartment. Relaunch if necessary.
if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -ne [System.Threading.ApartmentState]::STA) {
    $exe = (Get-Process -Id $PID).Path
    $argList = @('-NoProfile', '-STA', '-ExecutionPolicy', 'Bypass', '-File', "`"$PSCommandPath`"")
    if ($DemoMode) { $argList += '-DemoMode' }
    foreach ($pair in @(@('-LauncherPath', $LauncherPath), @('-AppVersion', $AppVersion), @('-DataRoot', $DataRoot), @('-SmokeTest', $SmokeTest), @('-ScreenshotDir', $ScreenshotDir), @('-UpdatePreview', $UpdatePreview))) {
        if ($pair[1]) { $argList += @($pair[0], "`"$($pair[1])`"") }
    }
    Start-Process -FilePath $exe -ArgumentList $argList | Out-Null
    return
}

# Console window helper: the launcher's console is hidden once the window is up,
# and shown again if something goes wrong, so errors are never invisible.
try {
    Add-Type -Namespace SmtpMigrationGui -Name Native -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("kernel32.dll")] public static extern System.IntPtr GetConsoleWindow();
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool ShowWindow(System.IntPtr hWnd, int nCmdShow);
'@ -ErrorAction Stop
}
catch { }

function Set-ConsoleVisible([bool]$Visible) {
    try {
        $h = [SmtpMigrationGui.Native]::GetConsoleWindow()
        if ($h -ne [IntPtr]::Zero) { [void][SmtpMigrationGui.Native]::ShowWindow($h, $(if ($Visible) { 5 } else { 0 })) }
    }
    catch { }
}

if (-not $DataRoot) { $DataRoot = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'SmtpMigrationUtility' }
try { if (-not (Test-Path -LiteralPath $DataRoot)) { New-Item -ItemType Directory -Path $DataRoot -Force | Out-Null } } catch { }
$startupLog = Join-Path $DataRoot 'startup-error.log'

try {

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms

# Files extracted from a downloaded zip are "blocked"; unblock ours so they load cleanly.
try { Get-ChildItem -LiteralPath $PSScriptRoot -Recurse -File -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue } catch { }

Import-Module (Join-Path $PSScriptRoot 'SmtpMigration\SmtpMigration.psd1') -Force
. (Join-Path $PSScriptRoot 'Samples\DemoDirectory.ps1')
. (Join-Path $PSScriptRoot 'SelfTest\Invoke-SelfTest.ps1')
. (Join-Path $PSScriptRoot 'AppUpdates.ps1')
. (Join-Path $PSScriptRoot 'HelpGuide.ps1')
. (Join-Path $PSScriptRoot 'GuiExtras.ps1')

# The app runs inside powershell.exe, so without its own identity Windows shows the PowerShell
# icon on the taskbar and groups the window with other PowerShell windows. An explicit
# AppUserModelID (set before the first window exists) makes the taskbar treat this as its own
# app and use the window's icon.
$script:AppUserModelId = 'TechSavage.SmtpMigrationUtility'
$script:AppUserModelIdSet = $false
$script:ShownInFront = $false
try {
    if (-not ('SmtpMigrationUtility.Shell' -as [type])) {
        Add-Type -Namespace SmtpMigrationUtility -Name Shell -MemberDefinition @"
[System.Runtime.InteropServices.DllImport("shell32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
public static extern int SetCurrentProcessExplicitAppUserModelID(string appId);
[System.Runtime.InteropServices.DllImport("shell32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
public static extern int GetCurrentProcessExplicitAppUserModelID(out System.IntPtr appId);
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern System.IntPtr GetWindow(System.IntPtr hWnd, uint uCmd);
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern bool SetForegroundWindow(System.IntPtr hWnd);
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern bool SetCursorPos(int x, int y);
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern void mouse_event(uint flags, uint dx, uint dy, uint data, System.UIntPtr extra);
[System.Runtime.InteropServices.DllImport("kernel32.dll")]
public static extern uint SetThreadExecutionState(uint flags);
"@
    }
    $script:AppUserModelIdSet = ([SmtpMigrationUtility.Shell]::SetCurrentProcessExplicitAppUserModelID($script:AppUserModelId) -eq 0)
}
catch { }

[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="SMTP Migration Utility" Width="1280" Height="860" MinWidth="760" MinHeight="560"
        WindowStartupLocation="CenterScreen" FontFamily="Segoe UI" FontSize="13"
        Background="{DynamicResource B.Bg}" Foreground="{DynamicResource B.Text}"
        TextOptions.TextFormattingMode="Display" UseLayoutRounding="True">
  <Window.Resources>
    <!-- Theme colors. The app replaces these at runtime for the dark theme (Set-AppTheme). -->
    <SolidColorBrush x:Key="B.Bg" Color="#F3F5F9"/>
    <SolidColorBrush x:Key="B.Surface" Color="#FFFFFF"/>
    <SolidColorBrush x:Key="B.Surface2" Color="#EEF1F6"/>
    <SolidColorBrush x:Key="B.Line" Color="#D9DEE7"/>
    <SolidColorBrush x:Key="B.Text" Color="#1B2330"/>
    <SolidColorBrush x:Key="B.Muted" Color="#5B6577"/>
    <SolidColorBrush x:Key="B.Accent" Color="#2B5FD9"/>
    <SolidColorBrush x:Key="B.AccentSoft" Color="#E4ECFC"/>
    <SolidColorBrush x:Key="B.AccentText" Color="#1E4BB8"/>
    <SolidColorBrush x:Key="B.OnAccent" Color="#FFFFFF"/>
    <SolidColorBrush x:Key="B.Green" Color="#1E7F4F"/>
    <SolidColorBrush x:Key="B.GreenSoft" Color="#E3F4EA"/>
    <SolidColorBrush x:Key="B.Red" Color="#C2312B"/>
    <SolidColorBrush x:Key="B.RedSoft" Color="#FCE6E5"/>
    <SolidColorBrush x:Key="B.Amber" Color="#94600A"/>
    <SolidColorBrush x:Key="B.AmberSoft" Color="#FFF3DC"/>
    <SolidColorBrush x:Key="B.Input" Color="#FFFFFF"/>
    <SolidColorBrush x:Key="B.Hover" Color="#E2E7F0"/>

    <Style x:Key="Card" TargetType="Border">
      <Setter Property="Background" Value="{DynamicResource B.Surface}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource B.Line}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="CornerRadius" Value="10"/>
      <Setter Property="Padding" Value="16,14"/>
      <Setter Property="Margin" Value="0,0,0,12"/>
    </Style>
    <Style x:Key="CardTitle" TargetType="TextBlock">
      <Setter Property="FontSize" Value="15"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Margin" Value="0,0,0,8"/>
      <Setter Property="TextWrapping" Value="Wrap"/>
    </Style>
    <Style x:Key="Step" TargetType="TextBlock">
      <Setter Property="FontSize" Value="11"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Foreground" Value="{DynamicResource B.AccentText}"/>
      <Setter Property="Margin" Value="0,0,0,2"/>
    </Style>
    <Style x:Key="Hint" TargetType="TextBlock">
      <Setter Property="Foreground" Value="{DynamicResource B.Muted}"/>
      <Setter Property="VerticalAlignment" Value="Center"/>
      <Setter Property="TextWrapping" Value="Wrap"/>
    </Style>
    <Style x:Key="Label" TargetType="TextBlock">
      <Setter Property="VerticalAlignment" Value="Center"/>
      <Setter Property="Margin" Value="0,0,8,0"/>
    </Style>
    <Style x:Key="Field" TargetType="StackPanel">
      <Setter Property="Orientation" Value="Horizontal"/>
      <Setter Property="Margin" Value="0,4,18,4"/>
    </Style>

    <!-- Scroll bars in the app's own colours (the Windows ones stay white in dark mode): a slim
         rounded thumb on a clear track, in every window, list and text box. -->
    <Style x:Key="ScrollThumb" TargetType="Thumb">
      <Setter Property="OverridesDefaultStyle" Value="True"/>
      <Setter Property="IsTabStop" Value="False"/>
      <Setter Property="Focusable" Value="False"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Thumb">
            <Border Background="Transparent">
              <Border x:Name="T" Background="{DynamicResource B.Line}" CornerRadius="4" Margin="2"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="T" Property="Background" Value="{DynamicResource B.Muted}"/></Trigger>
              <Trigger Property="IsDragging" Value="True"><Setter TargetName="T" Property="Background" Value="{DynamicResource B.Muted}"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="ScrollPage" TargetType="RepeatButton">
      <Setter Property="OverridesDefaultStyle" Value="True"/>
      <Setter Property="IsTabStop" Value="False"/>
      <Setter Property="Focusable" Value="False"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="RepeatButton"><Border Background="Transparent"/></ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="ScrollBar">
      <Setter Property="OverridesDefaultStyle" Value="True"/>
      <Setter Property="Background" Value="Transparent"/>
      <Setter Property="Width" Value="12"/>
      <Setter Property="MinWidth" Value="12"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ScrollBar">
            <Border Background="{TemplateBinding Background}">
              <Track x:Name="PART_Track" IsDirectionReversed="True">
                <Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource ScrollPage}" Command="ScrollBar.PageUpCommand"/></Track.DecreaseRepeatButton>
                <Track.Thumb><Thumb Style="{StaticResource ScrollThumb}"/></Track.Thumb>
                <Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource ScrollPage}" Command="ScrollBar.PageDownCommand"/></Track.IncreaseRepeatButton>
              </Track>
            </Border>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
      <Style.Triggers>
        <Trigger Property="Orientation" Value="Horizontal">
          <Setter Property="Width" Value="Auto"/>
          <Setter Property="MinWidth" Value="0"/>
          <Setter Property="Height" Value="12"/>
          <Setter Property="MinHeight" Value="12"/>
          <Setter Property="Template">
            <Setter.Value>
              <ControlTemplate TargetType="ScrollBar">
                <Border Background="{TemplateBinding Background}">
                  <Track x:Name="PART_Track" IsDirectionReversed="False">
                    <Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource ScrollPage}" Command="ScrollBar.PageLeftCommand"/></Track.DecreaseRepeatButton>
                    <Track.Thumb><Thumb Style="{StaticResource ScrollThumb}"/></Track.Thumb>
                    <Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource ScrollPage}" Command="ScrollBar.PageRightCommand"/></Track.IncreaseRepeatButton>
                  </Track>
                </Border>
              </ControlTemplate>
            </Setter.Value>
          </Setter>
        </Trigger>
      </Style.Triggers>
    </Style>
    <Style TargetType="Button">
      <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
      <Setter Property="Background" Value="{DynamicResource B.Surface2}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource B.Line}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="14,6"/>
      <Setter Property="Margin" Value="0,0,8,0"/>
      <Setter Property="MinHeight" Value="32"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}"
                    BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="7" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" RecognizesAccessKey="True"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Hover}"/></Trigger>
              <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter TargetName="Bd" Property="BorderThickness" Value="2"/><Setter TargetName="Bd" Property="Margin" Value="-1"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Bd" Property="Opacity" Value="0.45"/><Setter Property="Cursor" Value="Arrow"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="Primary" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Setter Property="Background" Value="{DynamicResource B.Accent}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/>
      <Setter Property="Foreground" Value="{DynamicResource B.OnAccent}"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Style.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter Property="Opacity" Value="0.92"/></Trigger>
      </Style.Triggers>
    </Style>
    <!-- The compact form of the standard button, for small actions beside a heading or a value.
         It has the same border, fill and hover as every other button: nothing clickable is a bare text link. -->
    <Style x:Key="Quiet" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Setter Property="Padding" Value="10,4"/>
      <Setter Property="MinHeight" Value="28"/>
    </Style>

    <!-- The small menus of the bar under the list: a card that opens above its button. -->
    <Style x:Key="MenuCard" TargetType="Border">
      <Setter Property="Background" Value="{DynamicResource B.Surface}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource B.Line}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="CornerRadius" Value="10"/>
      <Setter Property="Padding" Value="0,8"/>
      <Setter Property="Margin" Value="8"/>
      <Setter Property="TextElement.Foreground" Value="{DynamicResource B.Text}"/>
      <Setter Property="Effect"><Setter.Value><DropShadowEffect BlurRadius="14" ShadowDepth="2" Opacity="0.28"/></Setter.Value></Setter>
    </Style>
    <Style x:Key="MenuHead" TargetType="TextBlock">
      <Setter Property="FontSize" Value="11"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Foreground" Value="{DynamicResource B.Muted}"/>
      <Setter Property="Margin" Value="12,6,12,4"/>
    </Style>
    <Style x:Key="MenuItem" TargetType="Button">
      <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
      <Setter Property="Background" Value="Transparent"/>
      <Setter Property="Padding" Value="12,7"/>
      <Setter Property="Margin" Value="4,0"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="ToolTipService.ShowOnDisabled" Value="True"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="Bd" Background="{TemplateBinding Background}" CornerRadius="6" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Left" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Hover}"/></Trigger>
              <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Hover}"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Bd" Property="Opacity" Value="0.45"/><Setter Property="Cursor" Value="Arrow"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <!-- A small round button: the "?" that opens the guide, and icons on a field. -->
    <Style x:Key="RoundIcon" TargetType="Button">
      <Setter Property="Foreground" Value="{DynamicResource B.AccentText}"/>
      <Setter Property="Background" Value="{DynamicResource B.Surface2}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource B.Line}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Width" Value="24"/>
      <Setter Property="Height" Value="24"/>
      <Setter Property="Padding" Value="0"/>
      <Setter Property="FontSize" Value="12.5"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="12">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Hover}"/><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource B.Accent}"/></Trigger>
              <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter TargetName="Bd" Property="BorderThickness" Value="2"/><Setter TargetName="Bd" Property="Margin" Value="-1"/></Trigger>
              <Trigger Property="IsPressed" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Accent}"/><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="Foreground" Value="{DynamicResource B.OnAccent}"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Bd" Property="Opacity" Value="0.45"/><Setter Property="Cursor" Value="Arrow"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType="TextBox">
      <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
      <Setter Property="Background" Value="{DynamicResource B.Input}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource B.Line}"/>
      <Setter Property="CaretBrush" Value="{DynamicResource B.Text}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="6,5"/>
      <Setter Property="MinHeight" Value="32"/>
      <Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="TextBox">
            <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="7">
              <ScrollViewer x:Name="PART_ContentHost" Margin="{TemplateBinding Padding}" VerticalAlignment="{TemplateBinding VerticalContentAlignment}"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter TargetName="Bd" Property="BorderThickness" Value="2"/><Setter TargetName="Bd" Property="Margin" Value="-1"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Bd" Property="Opacity" Value="0.5"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType="ComboBoxItem">
      <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
      <Setter Property="Padding" Value="10,6"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ComboBoxItem">
            <Border x:Name="Bd" Background="Transparent" Padding="{TemplateBinding Padding}" CornerRadius="5">
              <ContentPresenter/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsHighlighted" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.AccentSoft}"/></Trigger>
              <Trigger Property="IsSelected" Value="True"><Setter Property="FontWeight" Value="SemiBold"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="ComboBox">
      <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
      <Setter Property="MinHeight" Value="32"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ComboBox">
            <Grid>
              <ToggleButton x:Name="Toggle" Focusable="False" ClickMode="Press"
                            IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}">
                <ToggleButton.Template>
                  <ControlTemplate TargetType="ToggleButton">
                    <Border x:Name="Bd" Background="{DynamicResource B.Input}" BorderBrush="{DynamicResource B.Line}" BorderThickness="1" CornerRadius="7">
                      <Path HorizontalAlignment="Right" VerticalAlignment="Center" Margin="0,0,10,0" Data="M 0 0 L 4 4 L 8 0" Stroke="{DynamicResource B.Muted}" StrokeThickness="1.6"/>
                    </Border>
                    <ControlTemplate.Triggers>
                      <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource B.Accent}"/></Trigger>
                    </ControlTemplate.Triggers>
                  </ControlTemplate>
                </ToggleButton.Template>
              </ToggleButton>
              <ContentPresenter IsHitTestVisible="False" Margin="10,5,28,5" VerticalAlignment="Center" HorizontalAlignment="Left"
                                Content="{TemplateBinding SelectionBoxItem}" ContentTemplate="{TemplateBinding SelectionBoxItemTemplate}"/>
              <Popup x:Name="PART_Popup" IsOpen="{TemplateBinding IsDropDownOpen}" Placement="Bottom" AllowsTransparency="True" Focusable="False" PopupAnimation="Fade">
                <Border Background="{DynamicResource B.Surface}" BorderBrush="{DynamicResource B.Line}" BorderThickness="1" CornerRadius="8" Padding="4" Margin="0,4,0,0"
                        MinWidth="{Binding ActualWidth, RelativeSource={RelativeSource TemplatedParent}}" MaxHeight="360">
                  <ScrollViewer><ItemsPresenter/></ScrollViewer>
                </Border>
              </Popup>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.5"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="CheckBox">
      <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
      <Setter Property="VerticalAlignment" Value="Center"/>
      <Setter Property="Margin" Value="0,4,10,4"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="CheckBox">
            <Grid Background="Transparent"><Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
              <Border x:Name="Box" Width="16" Height="16" CornerRadius="4" VerticalAlignment="Center" Background="{DynamicResource B.Input}" BorderBrush="{DynamicResource B.Muted}" BorderThickness="1.5">
                <Path x:Name="Mark" Data="M 2.5,6.5 L 5.5,9.5 L 10.5,3" Stroke="{DynamicResource B.OnAccent}" StrokeThickness="2" StrokeStartLineCap="Round" StrokeEndLineCap="Round" StrokeLineJoin="Round" Visibility="Collapsed"/>
              </Border>
              <ContentPresenter x:Name="Text" Grid.Column="1" Margin="6,0,0,0" VerticalAlignment="Center" RecognizesAccessKey="True"/>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="HasContent" Value="False"><Setter TargetName="Text" Property="Margin" Value="0"/></Trigger>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Accent}"/></Trigger>
              <Trigger Property="IsChecked" Value="True">
                <Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Accent}"/>
                <Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Accent}"/>
                <Setter TargetName="Mark" Property="Visibility" Value="Visible"/>
              </Trigger>
              <Trigger Property="IsChecked" Value="{x:Null}">
                <Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Accent}"/>
                <Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Accent}"/>
                <Setter TargetName="Mark" Property="Data" Value="M 3,6.5 L 10,6.5"/>
                <Setter TargetName="Mark" Property="Visibility" Value="Visible"/>
              </Trigger>
              <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter TargetName="Box" Property="BorderThickness" Value="2"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/><Setter Property="Cursor" Value="Arrow"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="RadioButton">
      <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
      <Setter Property="VerticalAlignment" Value="Center"/>
      <Setter Property="Margin" Value="0,4,10,4"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="RadioButton">
            <Grid Background="Transparent"><Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
              <Grid Width="16" Height="16" VerticalAlignment="Center">
                <Ellipse x:Name="Ring" Fill="{DynamicResource B.Input}" Stroke="{DynamicResource B.Muted}" StrokeThickness="1.5"/>
                <Ellipse x:Name="Dot" Width="6" Height="6" Fill="{DynamicResource B.OnAccent}" Visibility="Collapsed"/>
              </Grid>
              <ContentPresenter Grid.Column="1" Margin="6,0,0,0" VerticalAlignment="Center" RecognizesAccessKey="True"/>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Ring" Property="Stroke" Value="{DynamicResource B.Accent}"/></Trigger>
              <Trigger Property="IsChecked" Value="True">
                <Setter TargetName="Ring" Property="Fill" Value="{DynamicResource B.Accent}"/>
                <Setter TargetName="Ring" Property="Stroke" Value="{DynamicResource B.Accent}"/>
                <Setter TargetName="Dot" Property="Visibility" Value="Visible"/>
              </Trigger>
              <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Ring" Property="Stroke" Value="{DynamicResource B.Accent}"/><Setter TargetName="Ring" Property="StrokeThickness" Value="2.5"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/><Setter Property="Cursor" Value="Arrow"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <!-- A choice that is on or off, as a pill (columns of a report, status filters). -->
    <Style x:Key="Chip" TargetType="ToggleButton">
      <Setter Property="Foreground" Value="{DynamicResource B.Muted}"/>
      <Setter Property="Margin" Value="0,0,6,6"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ToggleButton">
            <Border x:Name="Bd" Background="Transparent" BorderBrush="{DynamicResource B.Line}" BorderThickness="1" CornerRadius="14" Padding="10,4,12,4">
              <StackPanel Orientation="Horizontal">
                <Path x:Name="Mark" Data="M 1,5 L 4,8 L 9.5,1.5" Stroke="{DynamicResource B.AccentText}" StrokeThickness="1.8" StrokeStartLineCap="Round" StrokeEndLineCap="Round" StrokeLineJoin="Round" Margin="0,0,6,0" VerticalAlignment="Center" Visibility="Collapsed"/>
                <ContentPresenter VerticalAlignment="Center"/>
              </StackPanel>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource B.Accent}"/></Trigger>
              <Trigger Property="IsChecked" Value="True">
                <Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.AccentSoft}"/>
                <Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource B.Accent}"/>
                <Setter TargetName="Mark" Property="Visibility" Value="Visible"/>
                <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
              </Trigger>
              <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter TargetName="Bd" Property="BorderThickness" Value="2"/><Setter TargetName="Bd" Property="Padding" Value="9,3,11,3"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <!-- One of a few choices, as joined buttons (the format of a report). -->
    <Style x:Key="Segment" TargetType="RadioButton">
      <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
      <Setter Property="Margin" Value="0,0,6,0"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="RadioButton">
            <Border x:Name="Bd" Background="{DynamicResource B.Surface2}" BorderBrush="{DynamicResource B.Line}" BorderThickness="1" CornerRadius="7" Padding="14,7">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource B.Accent}"/></Trigger>
              <Trigger Property="IsChecked" Value="True">
                <Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.AccentSoft}"/>
                <Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource B.Accent}"/>
                <Setter Property="FontWeight" Value="SemiBold"/>
              </Trigger>
              <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter TargetName="Bd" Property="BorderThickness" Value="2"/><Setter TargetName="Bd" Property="Padding" Value="13,6"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="ProgressBar">
      <Setter Property="Foreground" Value="{DynamicResource B.Accent}"/>
      <Setter Property="Background" Value="{DynamicResource B.Line}"/>
      <Setter Property="BorderThickness" Value="0"/>
      <Setter Property="Height" Value="8"/>
    </Style>

    <!-- Navigation: the TabControl's tabs are drawn as a side menu (top bar on narrow windows). -->
    <Style TargetType="TabItem">
      <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="TabItem">
            <Border x:Name="Bd" Background="Transparent" CornerRadius="8" Padding="14,9" Margin="0,0,0,4" Cursor="Hand">
              <ContentPresenter ContentSource="Header" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Hover}"/></Trigger>
              <Trigger Property="IsSelected" Value="True">
                <Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.AccentSoft}"/>
                <Setter Property="Foreground" Value="{DynamicResource B.AccentText}"/>
                <Setter Property="FontWeight" Value="SemiBold"/>
              </Trigger>
              <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter TargetName="Bd" Property="BorderThickness" Value="1"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <!-- Drag handles: a visible grip with dots, a resize cursor and a highlight under the mouse. -->
    <Style x:Key="Grip" TargetType="Thumb">
      <Setter Property="Cursor" Value="SizeNS"/>
      <Setter Property="Height" Value="12"/>
      <Setter Property="Focusable" Value="False"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Thumb">
            <Border x:Name="Bar" Background="Transparent" CornerRadius="5">
              <Border x:Name="Pill" Width="64" Height="10" CornerRadius="5" Background="{DynamicResource B.Line}" HorizontalAlignment="Center" VerticalAlignment="Center">
                <StackPanel Orientation="Horizontal" HorizontalAlignment="Center" VerticalAlignment="Center"><Ellipse Width="3" Height="3" Margin="2" Fill="{DynamicResource B.Muted}"/><Ellipse Width="3" Height="3" Margin="2" Fill="{DynamicResource B.Muted}"/><Ellipse Width="3" Height="3" Margin="2" Fill="{DynamicResource B.Muted}"/><Ellipse Width="3" Height="3" Margin="2" Fill="{DynamicResource B.Muted}"/><Ellipse Width="3" Height="3" Margin="2" Fill="{DynamicResource B.Muted}"/></StackPanel>
              </Border>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bar" Property="Background" Value="{DynamicResource B.Hover}"/><Setter TargetName="Pill" Property="Background" Value="{DynamicResource B.Accent}"/></Trigger>
              <Trigger Property="IsDragging" Value="True"><Setter TargetName="Bar" Property="Background" Value="{DynamicResource B.Hover}"/><Setter TargetName="Pill" Property="Background" Value="{DynamicResource B.Accent}"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="GripV" TargetType="Thumb">
      <Setter Property="Cursor" Value="SizeWE"/>
      <Setter Property="Width" Value="12"/>
      <Setter Property="Focusable" Value="False"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Thumb">
            <Border x:Name="Bar" Background="Transparent" CornerRadius="5">
              <Border x:Name="Pill" Width="10" Height="64" CornerRadius="5" Background="{DynamicResource B.Line}" HorizontalAlignment="Center" VerticalAlignment="Center">
                <StackPanel Orientation="Vertical" HorizontalAlignment="Center" VerticalAlignment="Center"><Ellipse Width="3" Height="3" Margin="2" Fill="{DynamicResource B.Muted}"/><Ellipse Width="3" Height="3" Margin="2" Fill="{DynamicResource B.Muted}"/><Ellipse Width="3" Height="3" Margin="2" Fill="{DynamicResource B.Muted}"/><Ellipse Width="3" Height="3" Margin="2" Fill="{DynamicResource B.Muted}"/><Ellipse Width="3" Height="3" Margin="2" Fill="{DynamicResource B.Muted}"/></StackPanel>
              </Border>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bar" Property="Background" Value="{DynamicResource B.Hover}"/><Setter TargetName="Pill" Property="Background" Value="{DynamicResource B.Accent}"/></Trigger>
              <Trigger Property="IsDragging" Value="True"><Setter TargetName="Bar" Property="Background" Value="{DynamicResource B.Hover}"/><Setter TargetName="Pill" Property="Background" Value="{DynamicResource B.Accent}"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="TabControl">
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="TabControl">
            <DockPanel>
              <Border x:Name="Strip" DockPanel.Dock="{TemplateBinding TabStripPlacement}" Background="{DynamicResource B.Surface}" BorderBrush="{DynamicResource B.Line}" BorderThickness="0,0,1,0" Padding="10,14">
                <WrapPanel x:Name="HeaderPanel" IsItemsHost="True" Orientation="Vertical" Width="210"/>
              </Border>
              <Thumb x:Name="SideSizer" DockPanel.Dock="Left" Style="{StaticResource GripV}" Margin="0,0,-12,0" Panel.ZIndex="5" ToolTip="Drag to make the menu wider or narrower. Double-click to reset."/>
              <ContentPresenter ContentSource="SelectedContent" Margin="20,16,20,0"/>
            </DockPanel>
            <ControlTemplate.Triggers>
              <Trigger Property="TabStripPlacement" Value="Top">
                <Setter TargetName="HeaderPanel" Property="Orientation" Value="Horizontal"/>
                <Setter TargetName="HeaderPanel" Property="Width" Value="Auto"/>
                <Setter TargetName="Strip" Property="BorderThickness" Value="0,0,0,1"/>
                <Setter TargetName="Strip" Property="Padding" Value="12,8,12,4"/>
                <Setter TargetName="SideSizer" Property="Visibility" Value="Collapsed"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <!-- A list drawn as cards, one per row, with the selection and keys of any list. -->
    <Style x:Key="CardRow" TargetType="ListBoxItem">
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="HorizontalContentAlignment" Value="Stretch"/>
      <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ListBoxItem">
            <Border x:Name="Bd" Background="{DynamicResource B.Surface}" BorderBrush="{DynamicResource B.Line}" BorderThickness="1" CornerRadius="10" Padding="14,10" Margin="0,0,6,8" SnapsToDevicePixels="True">
              <ContentPresenter/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource B.Accent}"/></Trigger>
              <Trigger Property="IsSelected" Value="True">
                <Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.AccentSoft}"/>
                <Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource B.Accent}"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="CardList" TargetType="ListBox">
      <Setter Property="Background" Value="Transparent"/>
      <Setter Property="BorderThickness" Value="0"/>
      <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
      <Setter Property="ItemContainerStyle" Value="{StaticResource CardRow}"/>
      <Setter Property="ScrollViewer.HorizontalScrollBarVisibility" Value="Disabled"/>
      <Setter Property="ScrollViewer.CanContentScroll" Value="False"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ListBox">
            <ScrollViewer Focusable="False" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
              <ItemsPresenter/>
            </ScrollViewer>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <!-- A card row: Title, Line (wrapped details) and a Badge coloured by Tone (good, bad, warn or anything else). -->
    <DataTemplate x:Key="CardRowContent">
      <DockPanel>
        <Border x:Name="Badge" DockPanel.Dock="Right" CornerRadius="10" Padding="10,3" Margin="12,0,0,0" VerticalAlignment="Center" Background="{DynamicResource B.Surface2}">
          <TextBlock x:Name="BadgeText" Text="{Binding Badge}" FontSize="12" FontWeight="SemiBold" Foreground="{DynamicResource B.Muted}"/>
        </Border>
        <StackPanel>
          <TextBlock Text="{Binding Title}" FontSize="14" FontWeight="SemiBold" TextWrapping="Wrap"/>
          <TextBlock x:Name="Line" Text="{Binding Line}" Foreground="{DynamicResource B.Muted}" TextWrapping="Wrap" Margin="0,2,0,0"/>
        </StackPanel>
      </DockPanel>
      <DataTemplate.Triggers>
        <DataTrigger Binding="{Binding Tone}" Value="good">
          <Setter TargetName="Badge" Property="Background" Value="{DynamicResource B.GreenSoft}"/>
          <Setter TargetName="BadgeText" Property="Foreground" Value="{DynamicResource B.Green}"/>
        </DataTrigger>
        <DataTrigger Binding="{Binding Tone}" Value="bad">
          <Setter TargetName="Badge" Property="Background" Value="{DynamicResource B.RedSoft}"/>
          <Setter TargetName="BadgeText" Property="Foreground" Value="{DynamicResource B.Red}"/>
        </DataTrigger>
        <DataTrigger Binding="{Binding Tone}" Value="warn">
          <Setter TargetName="Badge" Property="Background" Value="{DynamicResource B.AmberSoft}"/>
          <Setter TargetName="BadgeText" Property="Foreground" Value="{DynamicResource B.Amber}"/>
        </DataTrigger>
        <DataTrigger Binding="{Binding Badge}" Value="">
          <Setter TargetName="Badge" Property="Visibility" Value="Collapsed"/>
        </DataTrigger>
        <DataTrigger Binding="{Binding Line}" Value="">
          <Setter TargetName="Line" Property="Visibility" Value="Collapsed"/>
        </DataTrigger>
      </DataTemplate.Triggers>
    </DataTemplate>

    <Style TargetType="DataGrid">
      <Setter Property="Background" Value="{DynamicResource B.Surface}"/>
      <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
      <Setter Property="RowBackground" Value="{DynamicResource B.Surface}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource B.Line}"/>
      <Setter Property="HorizontalGridLinesBrush" Value="{DynamicResource B.Line}"/>
      <Setter Property="VerticalGridLinesBrush" Value="{DynamicResource B.Line}"/>
      <Setter Property="GridLinesVisibility" Value="Horizontal"/>
      <Setter Property="HeadersVisibility" Value="Column"/>
      <Setter Property="RowHeight" Value="30"/>
      <Setter Property="IsReadOnly" Value="True"/>
      <Setter Property="CanUserAddRows" Value="False"/>
      <Setter Property="ClipboardCopyMode" Value="IncludeHeader"/>
    </Style>
    <Style TargetType="DataGridColumnHeader">
      <Setter Property="Background" Value="{DynamicResource B.Surface2}"/>
      <Setter Property="Foreground" Value="{DynamicResource B.Muted}"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Padding" Value="8,7"/>
      <Setter Property="BorderBrush" Value="{DynamicResource B.Line}"/>
      <Setter Property="BorderThickness" Value="0,0,1,1"/>
    </Style>
    <Style TargetType="DataGridCell">
      <Setter Property="Padding" Value="6,0"/>
      <Setter Property="BorderThickness" Value="0"/>
      <Setter Property="VerticalContentAlignment" Value="Center"/>
      <Style.Triggers>
        <Trigger Property="IsSelected" Value="True">
          <Setter Property="Background" Value="{DynamicResource B.AccentSoft}"/>
          <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
        </Trigger>
      </Style.Triggers>
    </Style>
    <Style x:Key="StatusRows" TargetType="DataGridRow">
      <Style.Triggers>
        <DataTrigger Binding="{Binding Status}" Value="READY"><Setter Property="Background" Value="{DynamicResource B.GreenSoft}"/></DataTrigger>
        <DataTrigger Binding="{Binding Status}" Value="SKIP"><Setter Property="Background" Value="{DynamicResource B.AmberSoft}"/></DataTrigger>
        <DataTrigger Binding="{Binding Status}" Value="EXCLUDED"><Setter Property="Background" Value="{DynamicResource B.Surface2}"/></DataTrigger>
        <DataTrigger Binding="{Binding Status}" Value="ERROR"><Setter Property="Background" Value="{DynamicResource B.RedSoft}"/></DataTrigger>
        <DataTrigger Binding="{Binding Status}" Value="RESTORE"><Setter Property="Background" Value="{DynamicResource B.AccentSoft}"/></DataTrigger>
        <DataTrigger Binding="{Binding Status}" Value="BLOCKED"><Setter Property="Background" Value="{DynamicResource B.RedSoft}"/></DataTrigger>
        <DataTrigger Binding="{Binding Status}" Value="NOT FOUND"><Setter Property="Background" Value="{DynamicResource B.RedSoft}"/></DataTrigger>
        <DataTrigger Binding="{Binding Status}" Value="WARN"><Setter Property="Background" Value="{DynamicResource B.AmberSoft}"/></DataTrigger>
        <DataTrigger Binding="{Binding Status}" Value="OK"><Setter Property="Background" Value="{DynamicResource B.GreenSoft}"/></DataTrigger>
        <DataTrigger Binding="{Binding Result}" Value="SUCCESS"><Setter Property="Background" Value="{DynamicResource B.GreenSoft}"/></DataTrigger>
        <DataTrigger Binding="{Binding Result}" Value="RESTORED"><Setter Property="Background" Value="{DynamicResource B.GreenSoft}"/></DataTrigger>
        <DataTrigger Binding="{Binding Result}" Value="PASS"><Setter Property="Background" Value="{DynamicResource B.GreenSoft}"/></DataTrigger>
        <DataTrigger Binding="{Binding Result}" Value="FAILED"><Setter Property="Background" Value="{DynamicResource B.RedSoft}"/></DataTrigger>
        <DataTrigger Binding="{Binding Result}" Value="FAIL"><Setter Property="Background" Value="{DynamicResource B.RedSoft}"/></DataTrigger>
      </Style.Triggers>
    </Style>
  </Window.Resources>

  <Grid x:Name="RootGrid">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>

    <!-- Header -->
    <Border Grid.Row="0" Background="{DynamicResource B.Surface}" BorderBrush="{DynamicResource B.Line}" BorderThickness="0,0,0,1" Padding="20,12">
      <DockPanel LastChildFill="True">
        <WrapPanel DockPanel.Dock="Right" VerticalAlignment="Center" HorizontalAlignment="Right">
          <!-- One theme toggle (1.2.1): it shows the mode a click switches to, sun in dark mode and moon in light mode (Set-AppTheme). -->
          <Button x:Name="ThemeToggleButton" Style="{StaticResource Quiet}" Padding="7,5" MinHeight="28" Margin="0,0,14,0" ToolTip="Switch to dark mode">
            <Grid Width="16" Height="16">
              <Path x:Name="ThemeSunIcon" Visibility="Collapsed" Stretch="Uniform" Stroke="{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}" StrokeThickness="1.7" StrokeStartLineCap="Round" StrokeEndLineCap="Round" Data="M12,7.5 A4.5,4.5 0 1 1 11.99,7.5 Z M12,1 V3.5 M12,20.5 V23 M1,12 H3.5 M20.5,12 H23 M4.2,4.2 L6,6 M18,18 L19.8,19.8 M4.2,19.8 L6,18 M18,6 L19.8,4.2"/>
              <Path x:Name="ThemeMoonIcon" Stretch="Uniform" Stroke="{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}" StrokeThickness="1.7" StrokeLineJoin="Round" Data="M20.5,14.2 A8.6,8.6 0 1 1 9.8,3.5 A6.8,6.8 0 0 0 20.5,14.2 Z"/>
            </Grid>
          </Button>
          <CheckBox x:Name="DemoModeBox" Content="Demo mode" ToolTip="Practise with built-in sample accounts. Nothing real is read or changed."/>
          <Button x:Name="SelfTestButton" Content="Run self-test"/>
          <Button x:Name="GuideButton" Content="Help" Margin="0"/>
        </WrapPanel>
        <StackPanel VerticalAlignment="Center" Margin="0,0,16,0">
          <StackPanel Orientation="Horizontal">
            <TextBlock Text="SMTP Migration Utility" FontSize="19" FontWeight="SemiBold" VerticalAlignment="Center"/>
            <Border Background="{DynamicResource B.Surface2}" CornerRadius="9" Padding="8,1" Margin="10,2,0,0" VerticalAlignment="Center">
              <TextBlock x:Name="AppVersionText" FontSize="11" Foreground="{DynamicResource B.Muted}" Text="dev"/>
            </Border>
          </StackPanel>
          <TextBlock x:Name="HeaderConnText" Style="{StaticResource Hint}" FontSize="12" Margin="0,2,0,0" TextTrimming="CharacterEllipsis" TextWrapping="NoWrap"/>
        </StackPanel>
      </DockPanel>
    </Border>
    <Border x:Name="DemoBanner" Grid.Row="1" Background="{DynamicResource B.AmberSoft}" Padding="20,7" Visibility="Collapsed">
      <TextBlock FontWeight="SemiBold" Foreground="{DynamicResource B.Amber}" TextWrapping="Wrap"
                 Text="Demo mode: built-in sample accounts. Active Directory, Exchange and Microsoft 365 are not touched."/>
    </Border>

    <TabControl x:Name="Tabs" Grid.Row="2" TabStripPlacement="Left" Background="Transparent" BorderThickness="0">
      <!-- ================================================================ CONNECT -->
      <TabItem Header="1  Connect">
        <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
          <StackPanel Margin="0,0,0,16" MaxWidth="1320" HorizontalAlignment="Left">
            <TextBlock Text="Connect" FontSize="22" FontWeight="SemiBold" Margin="0,0,0,4"/>
            <TextBlock Style="{StaticResource Hint}" Margin="0,0,0,14" Text="Connect to where the accounts live. Nothing is changed by connecting. Most organisations only need Active Directory; Exchange Online is for cloud-only mailboxes and groups."/>
            <Grid x:Name="ConnectGrid">
              <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
              <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
              <Border x:Name="AdCard" Style="{StaticResource Card}" Grid.Column="0" Grid.Row="0">
                <StackPanel>
                  <DockPanel>
                    <Button x:Name="HelpTipConnect" Tag="connect" DockPanel.Dock="Right" Content="?" Style="{StaticResource RoundIcon}" Margin="8,0,0,0" VerticalAlignment="Top" ToolTip="Show the guide for this part"/>
                    <TextBlock Style="{StaticResource CardTitle}" Text="Active Directory (on-premises, synced accounts)"/>
                  </DockPanel>
                  <WrapPanel>
                    <StackPanel Style="{StaticResource Field}">
                      <TextBlock Style="{StaticResource Label}" Text="Domain controller"/>
                      <TextBox x:Name="ServerBox" MinWidth="200" ToolTip="Leave blank to find one automatically. Every read and write uses this one DC."/>
                    </StackPanel>
                    <CheckBox x:Name="AltCredBox" Content="Use other credentials"/>
                  </WrapPanel>
                  <WrapPanel Margin="0,6,0,0">
                    <Button x:Name="ConnectAdButton" Content="Connect" Style="{StaticResource Primary}"/>
                  </WrapPanel>
                  <TextBlock x:Name="AdStatus" Text="Not connected." Style="{StaticResource Hint}" Margin="0,8,0,0"/>
                </StackPanel>
              </Border>
              <Border Grid.Column="1" Width="12" x:Name="ConnectGap"/>
              <Border x:Name="CloudCard" Style="{StaticResource Card}" Grid.Column="2" Grid.Row="0">
                <StackPanel>
                  <TextBlock Style="{StaticResource CardTitle}" Text="Exchange Online (optional)"/>
                  <WrapPanel>
                    <StackPanel Style="{StaticResource Field}">
                      <TextBlock Style="{StaticResource Label}" Text="Cloud"/>
                      <ComboBox x:Name="CloudEnvBox" MinWidth="160" SelectedIndex="0" ToolTip="Use 'Commercial / GCC' unless your tenant is GCC High or DoD.">
                        <ComboBoxItem Content="Commercial / GCC" Tag="O365Default"/>
                        <ComboBoxItem Content="GCC High" Tag="O365USGovGCCHigh"/>
                        <ComboBoxItem Content="DoD" Tag="O365USGovDoD"/>
                      </ComboBox>
                    </StackPanel>
                    <StackPanel Style="{StaticResource Field}">
                      <TextBlock Style="{StaticResource Label}" Text="Admin sign-in"/>
                      <TextBox x:Name="CloudAdminBox" MinWidth="200" ToolTip="Optional: admin sign-in name, e.g. admin@yourtenant.onmicrosoft.com"/>
                    </StackPanel>
                  </WrapPanel>
                  <WrapPanel Margin="0,6,0,0">
                    <Button x:Name="ConnectCloudButton" Content="Connect" Style="{StaticResource Primary}"/>
                    <Button x:Name="CloudCheckButton" Content="Check this PC"/>
                    <Button x:Name="CloudInstallButton" Content="Install module"/>
                  </WrapPanel>
                  <TextBlock x:Name="CloudStatus" Text="Not connected (optional)." Style="{StaticResource Hint}" Margin="0,8,0,0"/>
                </StackPanel>
              </Border>
            </Grid>
            <Border Style="{StaticResource Card}">
              <StackPanel>
                <TextBlock Style="{StaticResource CardTitle}" Text="Domains found"/>
                <TextBlock x:Name="DomainInfoText" Style="{StaticResource Hint}" TextWrapping="Wrap" Text="Connect to Active Directory to see the domain, its sign-in suffixes and the email domains your accounts use."/>
                <Grid x:Name="DomainInfoGrid" Visibility="Collapsed" Margin="0,2,0,0">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="Auto" MinWidth="150"/>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                  </Grid.ColumnDefinitions>
                </Grid>
                <Border x:Name="SuffixStatus" Visibility="Collapsed" HorizontalAlignment="Left" CornerRadius="12" Padding="10,4" Margin="0,10,0,0" Background="{DynamicResource B.GreenSoft}">
                  <StackPanel Orientation="Horizontal">
                    <Ellipse x:Name="SuffixStatusDot" Width="8" Height="8" Margin="0,0,8,0" VerticalAlignment="Center" Fill="{DynamicResource B.Green}"/>
                    <TextBlock x:Name="SuffixStatusText" VerticalAlignment="Center" Foreground="{DynamicResource B.Text}"/>
                  </StackPanel>
                </Border>
                <WrapPanel Margin="0,10,0,0">
                  <Button x:Name="RefreshDomainsButton" Content="Refresh" IsEnabled="False"/>
                  <Button x:Name="CopyDomainsButton" Content="Copy all" IsEnabled="False" ToolTip="Copy everything in this card as text"/>
                  <Button x:Name="GoMigrateButton" Content="Next: choose what to change" Style="{StaticResource Primary}"/>
                </WrapPanel>
              </StackPanel>
            </Border>
          </StackPanel>
        </ScrollViewer>
      </TabItem>

      <!-- ================================================================ MIGRATE -->
      <TabItem Header="2  Migrate">
        <ScrollViewer x:Name="MigrateScroll" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
        <Grid x:Name="MigrateGrid">
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*" MinHeight="120"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
          </Grid.RowDefinitions>

          <!-- Steps 2 and 3 fold away to this one line once a check has run. -->
          <Border x:Name="SetupSummaryBar" Grid.Row="0" Style="{StaticResource Card}" Padding="14,8" Margin="0,0,0,8" Visibility="Collapsed">
            <DockPanel>
              <Button x:Name="SetupShowButton" DockPanel.Dock="Right" Content="Edit settings" Margin="12,0,0,0" ToolTip="Show steps 2 and 3 again to change the domains or the list of accounts"/>
              <TextBlock Style="{StaticResource Step}" Text="STEPS 2 AND 3" VerticalAlignment="Center" Margin="0,0,12,0"/>
              <TextBlock x:Name="SetupSummaryText" VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>
            </DockPanel>
          </Border>

          <ScrollViewer x:Name="StepsScroll" Grid.Row="0" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
            <Grid x:Name="StepsGrid">
              <Grid.ColumnDefinitions><ColumnDefinition Width="11*"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="9*"/></Grid.ColumnDefinitions>
              <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
              <Border x:Name="Step2Card" Style="{StaticResource Card}" Grid.Column="0" Grid.Row="0">
                <StackPanel>
                  <DockPanel Margin="0,0,0,6">
                    <Button x:Name="HelpTipChange" Tag="change" DockPanel.Dock="Right" Content="?" Style="{StaticResource RoundIcon}" Margin="8,0,0,0" VerticalAlignment="Center" ToolTip="Show the guide for this part"/>
                    <TextBlock Style="{StaticResource Step}" Text="STEP 2" VerticalAlignment="Center" Margin="0,0,10,0"/>
                    <TextBlock Style="{StaticResource CardTitle}" Text="What to change" VerticalAlignment="Center" Margin="0"/>
                  </DockPanel>
                  <!-- One label column, one field column: everything lines up. -->
                  <Grid x:Name="Step2Form">
                    <Grid.ColumnDefinitions><ColumnDefinition Width="Auto" MinWidth="100"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
                    <Grid.RowDefinitions>
                      <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
                      <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
                    </Grid.RowDefinitions>
                    <TextBlock Grid.Row="0" Style="{StaticResource Label}" Text="Accounts in"/>
                    <WrapPanel Grid.Row="0" Grid.Column="1">
                      <RadioButton GroupName="Target" x:Name="TargetAdRadio" Content="Active Directory (synced)" IsChecked="True" Margin="0,4,12,4"/>
                      <RadioButton GroupName="Target" x:Name="TargetCloudRadio" Content="Exchange Online (cloud-only)" Margin="0,4,0,4"/>
                    </WrapPanel>
                    <TextBlock Grid.Row="1" Style="{StaticResource Label}" Text="Old domain"/>
                    <DockPanel Grid.Row="1" Grid.Column="1" Margin="0,2">
                      <ComboBox x:Name="OldDomainPick" DockPanel.Dock="Right" Width="34" Margin="4,0,0,0" ToolTip="Domains found in your directory" IsEnabled="False"/>
                      <TextBox x:Name="OldDomainBox"/>
                    </DockPanel>
                    <TextBlock Grid.Row="2" Style="{StaticResource Label}" Text="New domain"/>
                    <DockPanel Grid.Row="2" Grid.Column="1" Margin="0,2">
                      <ComboBox x:Name="NewDomainPick" DockPanel.Dock="Right" Width="34" Margin="4,0,0,0" ToolTip="Sign-in suffixes and accepted domains found" IsEnabled="False"/>
                      <TextBox x:Name="NewDomainBox"/>
                    </DockPanel>
                    <Border x:Name="UpnSuffixNote" Grid.Row="3" Grid.ColumnSpan="2" Background="{DynamicResource B.AmberSoft}" CornerRadius="7" Padding="10,6" Margin="0,2" Visibility="Collapsed">
                      <DockPanel>
                        <Button x:Name="AddUpnSuffixButton" DockPanel.Dock="Right" Content="Add sign-in suffix..." Margin="8,0,0,0"/>
                        <TextBlock x:Name="UpnSuffixText" TextWrapping="Wrap" VerticalAlignment="Center" Foreground="{DynamicResource B.Amber}"/>
                      </DockPanel>
                    </Border>
                    <TextBlock Grid.Row="4" Style="{StaticResource Label}" Text="Change"/>
                    <WrapPanel Grid.Row="4" Grid.Column="1">
                      <RadioButton GroupName="Change" x:Name="ChangeSmtpRadio" Content="Email addresses" IsChecked="True"/>
                      <RadioButton GroupName="Change" x:Name="ChangeUpnRadio" Content="Sign-in names only (UPN suffix)" ToolTip="Changes only the part after @ in people's sign-in names. Email addresses are not touched."/>
                      <RadioButton GroupName="Change" x:Name="ChangeRoutingRadio" Content="Hybrid mail routing" ToolTip="Hybrid Exchange only: routing addresses and targetAddress for accounts whose mailbox is (or is not) in Microsoft 365."/>
                    </WrapPanel>
                    <TextBlock x:Name="NewLocalPartLabel" Grid.Row="5" Style="{StaticResource Label}" Text="New address"/>
                    <ComboBox x:Name="NewLocalPartBox" Grid.Row="5" Grid.Column="1" Margin="0,2" SelectedIndex="0" ToolTip="What goes before the @ in the new address.">
                      <ComboBoxItem Content="New address keeps the current name (jane.doe@)" Tag="Current"/>
                      <ComboBoxItem Content="New address uses the logon name (jdoe@)" Tag="Username"/>
                    </ComboBox>
                    <TextBlock x:Name="UpnLabel" Grid.Row="6" Style="{StaticResource Label}" Text="Sign-in names"/>
                    <DockPanel x:Name="UpnRow" Grid.Row="6" Grid.Column="1" Margin="0,2">
                      <CheckBox x:Name="UpdateUpnBox" DockPanel.Dock="Left" Margin="0,0,12,0" Content="Also change sign-in names (UPN)" ToolTip="Off by default. Changes how people sign in; leave off unless it was agreed."/>
                      <ComboBox x:Name="UpnModeBox" IsEnabled="False" SelectedIndex="0">
                        <ComboBoxItem Content="Keep the current name, change only the domain" Tag="KeepUpnPrefix"/>
                        <ComboBoxItem Content="Make the sign-in name match the new email address" Tag="SmtpPrefix"/>
                      </ComboBox>
                    </DockPanel>
                    <TextBlock x:Name="RoutingLabel" Grid.Row="7" Style="{StaticResource Label}" Text="Routing" VerticalAlignment="Top" Margin="0,11,8,0" Visibility="Collapsed"/>
                    <StackPanel x:Name="RoutingPanel" Grid.Row="7" Grid.Column="1" Visibility="Collapsed">
                      <ComboBox x:Name="RoutingActionBox" Margin="0,2" SelectedIndex="0">
                        <ComboBoxItem Content="Add the Microsoft 365 routing address (alias@tenant.mail.onmicrosoft.com)" Tag="RoutingAddress"/>
                        <ComboBoxItem Content="Point mail to Microsoft 365 (set targetAddress) for accounts with no on-prem mailbox" Tag="TargetAddress"/>
                        <ComboBoxItem Content="Repair: remove a wrong Microsoft 365 targetAddress from on-prem mailboxes" Tag="ClearTargetAddress"/>
                      </ComboBox>
                      <DockPanel Margin="0,2">
                        <TextBlock Style="{StaticResource Label}" Text="Routing domain" DockPanel.Dock="Left"/>
                        <TextBox x:Name="RoutingDomainBox" ToolTip="Your tenant's routing domain, for example contoso.mail.onmicrosoft.com (Exchange admin center, Accepted domains)."/>
                      </DockPanel>
                    </StackPanel>
                    <TextBlock Grid.Row="8" Style="{StaticResource Label}" Text="Save reports to"/>
                    <DockPanel Grid.Row="8" Grid.Column="1" Margin="0,2,0,0">
                      <Button x:Name="BrowseOutputButton" Content="Browse..." DockPanel.Dock="Right" Margin="8,0,0,0"/>
                      <TextBox x:Name="OutputBox"/>
                    </DockPanel>
                  </Grid>
                </StackPanel>
              </Border>
              <Thumb Grid.Column="1" x:Name="StepsGap" Style="{StaticResource GripV}" ToolTip="Drag to share the width between steps 2 and 3. Double-click to reset."/>
              <Border x:Name="Step3Card" Style="{StaticResource Card}" Grid.Column="2" Grid.Row="0">
                <StackPanel>
                  <DockPanel Margin="0,0,0,6">
                    <Button x:Name="HelpTipAccounts" Tag="accounts" DockPanel.Dock="Right" Content="?" Style="{StaticResource RoundIcon}" Margin="8,0,0,0" VerticalAlignment="Center" ToolTip="Show the guide for this part"/>
                    <Button x:Name="WorkbookButton" DockPanel.Dock="Right" Content="Open review workbook..." Padding="12,2" MinHeight="24" MaxHeight="26" Margin="8,0,0,0" VerticalAlignment="Center" ToolTip="Opens an Excel review workbook (.xlsx with Users Review and Groups Review tabs). The app reads the rows marked Yes and makes the lists for you. Excel is not needed and the workbook is not changed."/>
                    <TextBlock Style="{StaticResource Step}" Text="STEP 3" VerticalAlignment="Center" Margin="0,0,10,0"/>
                    <TextBlock Style="{StaticResource CardTitle}" Text="Which accounts" VerticalAlignment="Center" Margin="0"/>
                  </DockPanel>
                  <DockPanel>
                    <Button x:Name="BatchesButton" DockPanel.Dock="Right" Content="Batches..." Padding="12,2" MinHeight="24" Margin="8,0,0,0" VerticalAlignment="Center" ToolTip="Saved batches: choose one and check it, see which are done, run the next one or run failures again. Make batches with 'Save batch files...' under the list after a check."/>
                    <WrapPanel>
                      <RadioButton GroupName="Source" x:Name="UseCsvRadio" Content="From a file" IsChecked="True" ToolTip="A CSV list of accounts, or an Excel review workbook"/>
                      <RadioButton GroupName="Source" x:Name="UseListRadio" Content="Type or paste names"/>
                    </WrapPanel>
                  </DockPanel>
                  <StackPanel x:Name="CsvPanel" Margin="0,4,0,0">
                    <DockPanel>
                      <Button x:Name="SampleCsvButton" DockPanel.Dock="Right" Content="Save sample CSV..." Margin="8,0,0,0" ToolTip="Saves a ready-to-fill CSV with every supported column and example rows."/>
                      <Button x:Name="BrowseCsvButton" DockPanel.Dock="Right" Content="Browse..." Margin="8,0,0,0"/>
                      <TextBox x:Name="CsvBox"/>
                    </DockPanel>
                    <TextBlock Style="{StaticResource Hint}" Margin="0,6,0,0" FontSize="12"
                               Text="CSV or Excel review workbook. One CSV column is enough: Username, LogonName, SamAccountName, GroupName or EmailAddress."
                               ToolTip="Optional columns: Migrate (Yes/No) leaves rows out; NewEmailAddress gives someone a specific new address. Not sure? Save the sample CSV and fill it in."/>
                  </StackPanel>
                  <Grid>
                    <TextBox x:Name="IdentityListBox" Visibility="Collapsed" AcceptsReturn="True" Height="76" VerticalContentAlignment="Top" VerticalScrollBarVisibility="Auto" Margin="0,4,0,0"
                           ToolTip="One per line: logon name, display name, group name or email address. Lines starting with # are ignored."/>
                    <Button x:Name="NamesExpandButton" Style="{StaticResource RoundIcon}" HorizontalAlignment="Right" VerticalAlignment="Top" Margin="0,9,24,0" Visibility="Collapsed" ToolTip="Opens the list in a large window with line numbers and a count. You can also drag the handle under the box to make it taller.">
                      <Path Width="11" Height="11" Stretch="Uniform" Stroke="{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}" StrokeThickness="1.6" StrokeStartLineCap="Round" StrokeEndLineCap="Round" StrokeLineJoin="Round" Data="M9,2 H14 V7 M14,2 L9,7 M7,14 H2 V9 M2,14 L7,9"/>
                    </Button>
                  </Grid>
                  <Thumb x:Name="NamesSizer" Style="{StaticResource Grip}" Margin="0,0,0,-4" Visibility="Collapsed" ToolTip="Drag to make the box taller or shorter. Double-click to reset."/>
                  <TextBlock Text="Or find everyone on the old domain, optionally only in one OU or group:" Style="{StaticResource Hint}" Margin="0,6,0,4"/>
                  <DockPanel Margin="0,2,0,2">
                    <TextBlock Style="{StaticResource Label}" Text="Only in OU" Width="96" DockPanel.Dock="Left"/>
                    <Button x:Name="PickOuButton" DockPanel.Dock="Right" Content="Browse OUs..." Margin="8,0,0,0"/>
                    <TextBox x:Name="LimitOuBox" ToolTip="Optional. Pick from the tree with Browse OUs, or type a distinguished name, e.g. OU=Staff,DC=corp,DC=example (sub-OUs included)."/>
                  </DockPanel>
                  <DockPanel Margin="0,2,0,2">
                    <TextBlock Style="{StaticResource Label}" Text="Only in group" Width="96" DockPanel.Dock="Left"/>
                    <Button x:Name="PickGroupButton" DockPanel.Dock="Right" Content="Search groups..." Margin="8,0,0,0"/>
                    <TextBox x:Name="LimitGroupBox" ToolTip="Optional. Search with Search groups, or type a group name; members of nested groups are included."/>
                  </DockPanel>
                  <WrapPanel Margin="104,4,0,0">
                    <Button x:Name="FindAllButton" Content="Find all on the old domain" ToolTip="Lists every account on the old domain (optionally only in one OU or group) so you can review it."/>
                  </WrapPanel>
                </StackPanel>
              </Border>
            </Grid>
          </ScrollViewer>

          <!-- Drag to give steps 2 and 3 more or less room (shown while they are open above a list). -->
          <Thumb x:Name="SetupSizer" Grid.Row="1" Style="{StaticResource Grip}" Margin="0,-6,0,2" ToolTip="Drag to share the height between the settings and the area below. Double-click to reset."/>

          <DockPanel x:Name="CheckBar" Grid.Row="2" Margin="0,0,0,8">
            <Button x:Name="PreflightButton" DockPanel.Dock="Left" Content="Step 4: Check (no changes)" Style="{StaticResource Primary}" VerticalAlignment="Top"/>
            <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Top">
              <Button x:Name="SetupHideButton" Content="Hide settings" Style="{StaticResource Quiet}" Margin="4,0,0,0" Visibility="Collapsed" ToolTip="Fold steps 2 and 3 to one line to give the list more room"/>
              <Button x:Name="HelpTipCheck" Tag="check" Content="?" Style="{StaticResource RoundIcon}" Margin="4,0,0,0" ToolTip="Show the guide for the check"/>
            </StackPanel>
            <WrapPanel VerticalAlignment="Center" Margin="4,0,0,0">
              <ComboBox x:Name="FilterBox" Width="104" SelectedIndex="0" Margin="4,0,10,0" ToolTip="Show every account, or only one group. The coloured counts beside this do the same with one click.">
                <ComboBoxItem Content="All"/><ComboBoxItem Content="READY"/><ComboBoxItem Content="SKIP"/><ComboBoxItem Content="EXCLUDED"/><ComboBoxItem Content="ERROR"/>
              </ComboBox>
              <WrapPanel x:Name="SummaryChips" VerticalAlignment="Center"/>
              <TextBlock x:Name="SummaryText" VerticalAlignment="Center" FontWeight="SemiBold" TextWrapping="Wrap"/>
            </WrapPanel>
          </DockPanel>

          <Border x:Name="NoPlanHint" Grid.Row="3" Style="{StaticResource Card}" Margin="0,0,0,8">
            <TextBlock Style="{StaticResource Hint}" HorizontalAlignment="Center" VerticalAlignment="Center" TextAlignment="Center"
                       Text="Run the check to list the accounts here. Nothing is changed by the check."/>
          </Border>

          <DataGrid x:Name="PlanGrid" Grid.Row="3" Visibility="Collapsed" AutoGenerateColumns="False" RowStyle="{StaticResource StatusRows}" SelectionMode="Extended">
            <DataGrid.Columns>
              <DataGridTemplateColumn Width="38" CanUserResize="False" CanUserSort="False" CanUserReorder="False">
                <DataGridTemplateColumn.HeaderStyle>
                  <!-- Centred like the row boxes below it. The heading's 1 px right border is paid back on the left. -->
                  <Style TargetType="DataGridColumnHeader" BasedOn="{StaticResource {x:Type DataGridColumnHeader}}">
                    <Setter Property="Padding" Value="1,7,0,7"/>
                    <Setter Property="HorizontalContentAlignment" Value="Center"/>
                  </Style>
                </DataGridTemplateColumn.HeaderStyle>
                <DataGridTemplateColumn.Header>
                  <CheckBox x:Name="SelectAllBox" IsEnabled="False" Margin="0" HorizontalAlignment="Center" ToolTip="Tick to select every row shown; untick to select none"/>
                </DataGridTemplateColumn.Header>
                <DataGridTemplateColumn.CellTemplate>
                  <DataTemplate>
                    <CheckBox IsChecked="{Binding IsSelected, RelativeSource={RelativeSource AncestorType={x:Type DataGridRow}}, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}"
                              HorizontalAlignment="Center" VerticalAlignment="Center" Margin="0" Focusable="False" ToolTip="Select this row"/>
                  </DataTemplate>
                </DataGridTemplateColumn.CellTemplate>
              </DataGridTemplateColumn>
              <DataGridTemplateColumn Header="This run" Width="112" SortMemberPath="Status">
                <DataGridTemplateColumn.CellTemplate>
                  <DataTemplate>
                    <TextBlock FontWeight="SemiBold" Margin="6,0" VerticalAlignment="Center">
                      <TextBlock.Style>
                        <Style TargetType="TextBlock">
                          <Setter Property="Text" Value="No change"/>
                          <Setter Property="Foreground" Value="{DynamicResource B.Muted}"/>
                          <Style.Triggers>
                            <DataTrigger Binding="{Binding Status}" Value="READY"><Setter Property="Text" Value="Will change"/><Setter Property="Foreground" Value="{DynamicResource B.Green}"/></DataTrigger>
                            <DataTrigger Binding="{Binding Status}" Value="EXCLUDED"><Setter Property="Text" Value="Left out"/></DataTrigger>
                            <DataTrigger Binding="{Binding Status}" Value="ERROR"><Setter Property="Text" Value="Cannot change"/><Setter Property="Foreground" Value="{DynamicResource B.Red}"/></DataTrigger>
                            <DataTrigger Binding="{Binding Result}" Value="SUCCESS"><Setter Property="Text" Value="Changed"/><Setter Property="Foreground" Value="{DynamicResource B.Green}"/></DataTrigger>
                            <DataTrigger Binding="{Binding Result}" Value="FAILED"><Setter Property="Text" Value="Failed"/><Setter Property="Foreground" Value="{DynamicResource B.Red}"/></DataTrigger>
                          </Style.Triggers>
                        </Style>
                      </TextBlock.Style>
                    </TextBlock>
                  </DataTemplate>
                </DataGridTemplateColumn.CellTemplate>
              </DataGridTemplateColumn>
              <DataGridTextColumn Header="Status" Binding="{Binding Status}" Width="80"/>
              <DataGridTextColumn Header="Input" Binding="{Binding InputIdentifier}" Width="210">
                <DataGridTextColumn.ElementStyle>
                  <Style TargetType="TextBlock"><Setter Property="Margin" Value="2,0"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="ToolTip" Value="{Binding InputIdentifier}"/></Style>
                </DataGridTextColumn.ElementStyle>
              </DataGridTextColumn>
              <DataGridTextColumn Header="Type" Binding="{Binding ObjectType}" Width="64"/>
              <DataGridTextColumn Header="Name" Binding="{Binding Name}" Width="150"/>
              <DataGridTextColumn Header="Current address" Binding="{Binding CurrentPrimarySMTP}" Width="220"/>
              <DataGridTextColumn Header="New address" Binding="{Binding ProposedPrimarySMTP}" Width="220"/>
              <DataGridTextColumn Header="Extra new aliases" Binding="{Binding NewAliases}" Width="150"/>
              <DataGridTextColumn Header="New sign-in" Binding="{Binding ProposedUPN}" Width="170"/>
              <DataGridTextColumn Header="targetAddress now" Binding="{Binding CurrentTargetAddress}" Width="170" Visibility="Collapsed"/>
              <DataGridTextColumn Header="New targetAddress" Binding="{Binding ProposedTargetAddress}" Width="170" Visibility="Collapsed"/>
              <DataGridTextColumn Header="Reason" Binding="{Binding Reason}" Width="360">
                <DataGridTextColumn.ElementStyle>
                  <Style TargetType="TextBlock">
                    <Setter Property="Margin" Value="2,0"/>
                    <Setter Property="TextTrimming" Value="CharacterEllipsis"/>
                    <Setter Property="ToolTip" Value="{Binding Reason}"/>
                    <Style.Triggers>
                      <DataTrigger Binding="{Binding Reason}" Value=""><Setter Property="ToolTip" Value="{x:Null}"/></DataTrigger>
                    </Style.Triggers>
                  </Style>
                </DataGridTextColumn.ElementStyle>
              </DataGridTextColumn>
            </DataGrid.Columns>
          </DataGrid>

          <!-- One line of grouped commands under the list. Each group opens a small menu; what acts on the
               ticked rows, and How to fix for the selected row, stay on the bar. -->
          <WrapPanel x:Name="PlanActions" Grid.Row="4" Margin="0,8,0,0" Visibility="Collapsed">
            <Button x:Name="SelectMenuButton" Margin="0,0,8,6" ToolTip="Tick rows by group: the ones that will change, the ones left out, or the opposite of what is ticked">
              <StackPanel Orientation="Horizontal"><TextBlock Text="Select"/><Path Data="M0,0 L4,4 L8,0" Stroke="{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}" StrokeThickness="1.6" StrokeStartLineCap="Round" StrokeEndLineCap="Round" Margin="8,2,0,0" VerticalAlignment="Center"/></StackPanel>
            </Button>
            <Popup x:Name="SelectMenu" PlacementTarget="{Binding ElementName=SelectMenuButton}" Placement="Top" StaysOpen="False" AllowsTransparency="True" VerticalOffset="-2" HorizontalOffset="-8">
              <Border Style="{StaticResource MenuCard}">
                <StackPanel MinWidth="240">
                  <TextBlock Style="{StaticResource MenuHead}" Text="Tick rows"/>
                  <Button x:Name="SelectReadyButton" Content="Rows that will change" Style="{StaticResource MenuItem}"  ToolTip="Select only READY rows"/>
                  <Button x:Name="SelectExcludedButton" Content="Rows that are left out" Style="{StaticResource MenuItem}"  ToolTip="Select only rows you left out"/>
                  <Button x:Name="SelectInvertButton" Content="The opposite of what is ticked" Style="{StaticResource MenuItem}"  ToolTip="Select the rows that are not selected"/>
                </StackPanel>
              </Border>
            </Popup>
            <TextBlock x:Name="SelectionText" Style="{StaticResource Hint}" VerticalAlignment="Center" Text="0 selected" Margin="2,0,10,6"/>
            <Button x:Name="ExcludeButton" Content="Leave out" Margin="0,0,6,6" />
            <Button x:Name="IncludeButton" Content="Put back" Margin="0,0,18,6" />
            <Button x:Name="PilotMenuButton" Margin="0,0,8,6" ToolTip="Try a few accounts first, or split the run into batches">
              <StackPanel Orientation="Horizontal"><TextBlock Text="Pilot and batches"/><Path Data="M0,0 L4,4 L8,0" Stroke="{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}" StrokeThickness="1.6" StrokeStartLineCap="Round" StrokeEndLineCap="Round" Margin="8,2,0,0" VerticalAlignment="Center"/></StackPanel>
            </Button>
            <Popup x:Name="PilotMenu" PlacementTarget="{Binding ElementName=PilotMenuButton}" Placement="Top" StaysOpen="False" AllowsTransparency="True" VerticalOffset="-2" HorizontalOffset="-8">
              <Border Style="{StaticResource MenuCard}">
                <StackPanel MinWidth="240">
                  <TextBlock Style="{StaticResource MenuHead}" Text="Pilot"/>
                  <StackPanel Orientation="Horizontal" Margin="12,2,12,8">
                    <TextBlock Style="{StaticResource Label}" Text="Only the first"/>
                    <TextBox x:Name="FirstNBox" Width="56" Text="5"/>
                    <Button x:Name="FirstNButton" Content="Keep" Margin="6,0,0,0" />
                  </StackPanel>
                  <TextBlock Style="{StaticResource MenuHead}" Text="Batches"/>
                  <StackPanel Orientation="Horizontal" Margin="12,2,12,4">
                    <TextBlock Style="{StaticResource Label}" Text="Batches of"/>
                    <TextBox x:Name="BatchSizeBox" Width="56" Text="100" ToolTip="How many accounts go in each batch file"/>
                    <Button x:Name="BatchButton" Content="Save batch files..." Margin="6,0,0,0" ToolTip="Saves the accounts marked 'Will change' as separate CSV files (Batch-01.csv, Batch-02.csv, ...). Nothing is changed. Then choose 'Batches...' to check and apply them one at a time, so you can migrate in stages."/>
                  </StackPanel>
                  <Button x:Name="BatchListButton" Content="Saved batches..." Style="{StaticResource MenuItem}"  ToolTip="Saved batches: choose one and check it, see which are done, run the next one or run failures again"/>
                </StackPanel>
              </Border>
            </Popup>
            <Button x:Name="NotifyMenuButton" Margin="0,0,8,6" ToolTip="Tell people about the change: a notice for each person, one announcement for everyone, or a notice on outgoing mail">
              <StackPanel Orientation="Horizontal"><TextBlock Text="Notify people"/><Path Data="M0,0 L4,4 L8,0" Stroke="{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}" StrokeThickness="1.6" StrokeStartLineCap="Round" StrokeEndLineCap="Round" Margin="8,2,0,0" VerticalAlignment="Center"/></StackPanel>
            </Button>
            <Popup x:Name="NotifyMenu" PlacementTarget="{Binding ElementName=NotifyMenuButton}" Placement="Top" StaysOpen="False" AllowsTransparency="True" VerticalOffset="-2" HorizontalOffset="-8">
              <Border Style="{StaticResource MenuCard}">
                <StackPanel MinWidth="240">
                  <TextBlock Style="{StaticResource MenuHead}" Text="A notice for each person"/>
                  <Button x:Name="NoticeButton" Content="Write and save the notices..." Style="{StaticResource MenuItem}"  ToolTip="Writes a filled-in notice for each person (name, old and new address, sign-in change, the date and who to contact), plus a list for a mail merge"/>
                  <Button x:Name="OutlookDraftsButton" Content="Create Outlook drafts..." Style="{StaticResource MenuItem}" IsEnabled="False" ToolTip="Puts each person's filled-in notice in the Drafts folder of Outlook on this computer, so you can review and send them. Nothing is sent by the app."/>
                  <Button x:Name="SendNoticesButton" Content="Send the notices..." Style="{StaticResource MenuItem}" IsEnabled="False" ToolTip="Nothing has to be saved first. Sign in to Microsoft 365 and send each person their notice from the app, with a test message first, a typed confirmation and a send log. Best for hundreds or thousands of people."/>
                  <Button x:Name="OpenNoticeButton" Content="Open the saved notice" Style="{StaticResource MenuItem}" IsEnabled="False" ToolTip="Open the saved, filled-in notices in their default app"/>
                  <TextBlock Style="{StaticResource MenuHead}" Text="For everyone"/>
                  <Button x:Name="AnnounceButton" Content="Announcement..." Style="{StaticResource MenuItem}"  ToolTip="One general message for anyone or everyone: the addresses are changing, when, and what to expect. Choose who gets it, then save it as Outlook drafts or send it through Microsoft 365"/>
                  <Button x:Name="BannerButton" Content="Notice on outgoing mail..." Style="{StaticResource MenuItem}"  ToolTip="Exchange Online adds a short notice to mail your people send to outside recipients, saying the address is new. One mail flow rule, with a backup, a confirmation and an undo"/>
                </StackPanel>
              </Border>
            </Popup>
            <Button x:Name="ExportMenuButton" Margin="0,0,8,6" ToolTip="Copy the rows, build a report or open the folder of this run">
              <StackPanel Orientation="Horizontal"><TextBlock Text="Export"/><Path Data="M0,0 L4,4 L8,0" Stroke="{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}" StrokeThickness="1.6" StrokeStartLineCap="Round" StrokeEndLineCap="Round" Margin="8,2,0,0" VerticalAlignment="Center"/></StackPanel>
            </Button>
            <Popup x:Name="ExportMenu" PlacementTarget="{Binding ElementName=ExportMenuButton}" Placement="Top" StaysOpen="False" AllowsTransparency="True" VerticalOffset="-2" HorizontalOffset="-8">
              <Border Style="{StaticResource MenuCard}">
                <StackPanel MinWidth="240">
                  <Button x:Name="CopyRowsButton" Content="Copy rows" Style="{StaticResource MenuItem}"  ToolTip="Copies the selected rows, or every row when none is selected, so you can paste them into Excel or an email"/>
                  <Button x:Name="ReportButton" Content="Build a report..." Style="{StaticResource MenuItem}"  ToolTip="Save any list from this run (the plan, skipped rows, results, the Microsoft 365 comparison and more) as CSV or a printable page, with the columns and filters you choose"/>
                  <Button x:Name="OpenFolderButton" Content="Open folder" Style="{StaticResource MenuItem}"  ToolTip="Opens this run's folder with its backup and reports"/>
                </StackPanel>
              </Border>
            </Popup>
            <Button x:Name="FixButton" Content="How to fix..." Margin="10,0,8,6" IsEnabled="False" ToolTipService.ShowOnDisabled="True" ToolTip="Explains in plain words why the selected row is skipped or failed, and how to fix it. You can also double-click a row."/>
            <Button x:Name="HelpTipPilot" Tag="pilot" Content="?" Style="{StaticResource RoundIcon}" Margin="0,0,8,6" ToolTip="Show the guide for pilots, batches and reports"/>
          </WrapPanel>

          <Thumb x:Name="Step5Sizer" Grid.Row="5" Style="{StaticResource Grip}" VerticalAlignment="Top" Margin="0,-8,0,0" Panel.ZIndex="5" ToolTip="Drag down to fold Step 5 to one line, drag up to open it again. Double-click to switch."/>
          <Border x:Name="Step5Card" Grid.Row="5" Style="{StaticResource Card}" Padding="16,8" Margin="0,4,0,8">
            <StackPanel>
              <DockPanel>
                <Button x:Name="HelpTipApply" Tag="apply" DockPanel.Dock="Right" Content="?" Style="{StaticResource RoundIcon}" Margin="8,0,0,0" VerticalAlignment="Center" ToolTip="Show the guide for this part"/>
                <TextBlock DockPanel.Dock="Left" Style="{StaticResource Step}" Text="STEP 5" VerticalAlignment="Center" Margin="0,0,10,0"/>
                <TextBlock DockPanel.Dock="Left" Style="{StaticResource CardTitle}" Text="Apply, then sync" VerticalAlignment="Center" Margin="0,0,18,0"/>
                <StackPanel x:Name="ApplyTypedPanel" DockPanel.Dock="Left" Style="{StaticResource Field}">
                  <TextBlock Style="{StaticResource Label}" Text="Type APPLY to confirm"/>
                  <TextBox x:Name="ApplyConfirmBox" Width="110" IsEnabled="False"/>
                </StackPanel>
                <CheckBox x:Name="ApplyTick" DockPanel.Dock="Left" Content="I have reviewed the check and want to apply these changes" Visibility="Collapsed" IsEnabled="False" Margin="0,4,18,4" VerticalAlignment="Center"/>
                <Button x:Name="ApplyButton" DockPanel.Dock="Left" Content="Apply changes" Style="{StaticResource Primary}" IsEnabled="False" Margin="0,4,12,4"/>
                <TextBlock x:Name="ApplyHint" Style="{StaticResource Hint}" Text="Run the check first."/>
              </DockPanel>
              <WrapPanel x:Name="Step5Extra">
                <StackPanel Style="{StaticResource Field}">
                  <TextBlock Style="{StaticResource Label}" Text="Entra Connect sync server"/>
                  <TextBox x:Name="SyncServerBox" MinWidth="200" ToolTip="The server running Microsoft Entra Connect (Azure AD Connect). Leave blank if it is this computer."/>
                  <Button x:Name="DetectSyncButton" Content="Detect" Margin="6,0,0,0" ToolTip="Looks for your Entra Connect server (from the sync account in Active Directory, or the sync service on this computer) and fills it in. Read-only."/>
                </StackPanel>
                <Button x:Name="SyncButton" Content="Run delta sync now" Margin="0,4,12,4" ToolTip="Optional. Otherwise the next automatic sync (usually within 30 minutes) picks up the changes."/>
                <Button x:Name="ReconcileButton" Content="Compare with Microsoft 365" Margin="0,4,12,4" ToolTip="After the sync: compares each account of this run in Active Directory with Exchange Online (main address, aliases, sign-in name) and lists any that do not match yet. Read-only."/>
              </WrapPanel>
            </StackPanel>
          </Border>
        </Grid>
        </ScrollViewer>
      </TabItem>

      <!-- ================================================================ REPORTS AND TOOLS -->
      <TabItem Header="Reports and tools">
        <Grid>
          <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*" MinHeight="160"/></Grid.RowDefinitions>
          <ScrollViewer x:Name="ToolsScroll" Grid.Row="0" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" MaxHeight="440">
            <StackPanel>
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Style="{StaticResource CardTitle}" Text="Exchange server (on-premises, only for Exchange server reports and tools)"/>
                  <WrapPanel>
                    <StackPanel Style="{StaticResource Field}">
                      <TextBlock Style="{StaticResource Label}" Text="Server"/>
                      <TextBox x:Name="ExchServerBox" MinWidth="240" ToolTip="Full name of an Exchange 2013-2019 / SE server, e.g. exch01.corp.example. Uses 'Use other credentials' from the Connect page if ticked."/>
                    </StackPanel>
                    <Button x:Name="ExchConnectButton" Content="Connect" Margin="0,4,12,4"/>
                    <TextBlock x:Name="ExchStatus" Text="Not connected (optional)." Style="{StaticResource Hint}"/>
                  </WrapPanel>
                </StackPanel>
              </Border>
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <DockPanel>
                    <Button x:Name="HelpTipReports" Tag="reports" DockPanel.Dock="Right" Content="?" Style="{StaticResource RoundIcon}" Margin="8,0,0,0" VerticalAlignment="Top" ToolTip="Show the guide for this part"/>
                    <TextBlock Style="{StaticResource CardTitle}" Text="Reports (read-only, saved as CSV)"/>
                  </DockPanel>
                  <WrapPanel>
                    <ComboBox x:Name="ReportBox" MinWidth="320" MaxWidth="520" SelectedIndex="0" Margin="0,4,12,4">
                      <ComboBoxItem Content="Active Directory: every mail-enabled account (addresses, UPN, routing)" Tag="AdMailAccounts"/>
                      <ComboBoxItem Content="Active Directory: members of mail-enabled groups" Tag="AdGroupMembers"/>
                      <ComboBoxItem Content="Active Directory: find logon names from people's names (list below)" Tag="NameLookup"/>
                      <ComboBoxItem Content="Mailboxes (type, forwarding, holds, size)" Tag="Mailboxes"/>
                      <ComboBoxItem Content="Groups and their members" Tag="Groups"/>
                      <ComboBoxItem Content="Mailbox permissions (Full Access, Send As, Send on Behalf)" Tag="Delegations"/>
                      <ComboBoxItem Content="Environment inventory and readiness checks" Tag="Environment"/>
                      <ComboBoxItem Content="Microsoft 365: synced from AD or cloud-only (list below, blank = all)" Tag="SyncStatus"/>
                      <ComboBoxItem Content="Microsoft 365: migration batches and mailbox moves" Tag="MailboxMoves"/>
                    </ComboBox>
                    <StackPanel Style="{StaticResource Field}">
                      <TextBlock Style="{StaticResource Label}" Text="from"/>
                      <ComboBox x:Name="ReportSourceBox" Width="150" SelectedIndex="0">
                        <ComboBoxItem Content="Exchange Online" Tag="EXO"/>
                        <ComboBoxItem Content="Exchange server" Tag="OnPrem"/>
                      </ComboBox>
                    </StackPanel>
                    <CheckBox x:Name="IncludeStatsBox" Content="Include size and last logon (slower)"/>
                    <Button x:Name="RunReportButton" Content="Run report" Style="{StaticResource Primary}" Margin="0,4,8,4"/>
                    <Button x:Name="OpenReportButton" Content="Open report folder" IsEnabled="False" Margin="0,4,8,4"/>
                  </WrapPanel>
                  <TextBlock Style="{StaticResource Hint}" Margin="0,4,0,0" FontSize="12" Text="Uses the old and new domains (and the OU limit) from the Migrate page when they are filled in. 'from' applies to the Exchange reports."/>
                </StackPanel>
              </Border>
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Style="{StaticResource CardTitle}" Text="Mailbox tools"/>
                  <WrapPanel>
                    <TextBlock Style="{StaticResource Label}" Text="Convert the mailboxes listed below to"/>
                    <ComboBox x:Name="MbxTargetBox" Width="110" SelectedIndex="0" Margin="0,4,8,4">
                      <ComboBoxItem Content="Shared" Tag="Shared"/>
                      <ComboBoxItem Content="Regular" Tag="Regular"/>
                    </ComboBox>
                    <TextBlock Style="{StaticResource Label}" Text="in"/>
                    <ComboBox x:Name="MbxSourceBox" Width="150" SelectedIndex="0" Margin="0,4,8,4" ToolTip="Synced (hybrid) mailboxes must be converted on the Exchange server.">
                      <ComboBoxItem Content="Exchange Online" Tag="EXO"/>
                      <ComboBoxItem Content="Exchange server" Tag="OnPrem"/>
                    </ComboBox>
                    <Button x:Name="MbxPreviewButton" Content="Preview" Margin="0,4,12,4"/>
                    <StackPanel x:Name="MbxTypedPanel" Style="{StaticResource Field}">
                      <TextBlock Style="{StaticResource Label}" Text="Type APPLY"/>
                      <TextBox x:Name="MbxConfirmBox" Width="90" IsEnabled="False"/>
                    </StackPanel>
                    <CheckBox x:Name="MbxTick" Content="I have reviewed the preview" Visibility="Collapsed" IsEnabled="False" Margin="0,4,18,4" VerticalAlignment="Center"/>
                    <Button x:Name="MbxApplyButton" Content="Convert" Style="{StaticResource Primary}" Margin="0,4,8,4" IsEnabled="False"/>
                  </WrapPanel>
                  <WrapPanel Margin="0,6,0,0">
                    <TextBlock Style="{StaticResource Label}" Text="Microsoft 365 mailbox moves stuck in 'NeedsApproval'"/>
                    <Button x:Name="MovesPreviewButton" Content="Show them" Margin="0,4,12,4"/>
                    <StackPanel x:Name="ApproveTypedPanel" Style="{StaticResource Field}">
                      <TextBlock Style="{StaticResource Label}" Text="Type APPROVE"/>
                      <TextBox x:Name="ApproveConfirmBox" Width="90" IsEnabled="False"/>
                    </StackPanel>
                    <CheckBox x:Name="ApproveTick" Content="I accept that skipped items are not copied" Visibility="Collapsed" IsEnabled="False" Margin="0,4,18,4" VerticalAlignment="Center"/>
                    <Button x:Name="ApproveButton" Content="Approve skipped items" Margin="0,4,8,4" IsEnabled="False"/>
                  </WrapPanel>
                  <TextBlock Style="{StaticResource Hint}" FontSize="12" Text="Approving accepts that the skipped (bad or missing) items are not copied. It cannot be undone."/>
                  <TextBlock Text="List for name lookup, sync status and mailbox conversion (names, logon names or email addresses, one per line):" Margin="0,10,0,4"/>
                  <TextBox x:Name="ToolsListBox" AcceptsReturn="True" Height="70" VerticalContentAlignment="Top" VerticalScrollBarVisibility="Auto"/>
                </StackPanel>
              </Border>
            </StackPanel>
          </ScrollViewer>
          <Thumb x:Name="ToolsSizer" Grid.Row="1" Style="{StaticResource Grip}" Margin="0,0,0,4" ToolTip="Drag to share the height between the tools and the results. Double-click to reset."/>
          <TextBlock x:Name="ToolsSummaryText" Grid.Row="2" Margin="0,0,0,6" FontWeight="SemiBold" TextWrapping="Wrap"/>
          <DataGrid x:Name="ToolsGrid" Grid.Row="3" AutoGenerateColumns="True" RowStyle="{StaticResource StatusRows}" Margin="0,0,0,12"/>
        </Grid>
      </TabItem>

      <!-- ================================================================ ROLLBACK -->
      <TabItem x:Name="UndoTab" Header="Undo a run">
        <Grid>
          <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
          <StackPanel Grid.Row="0" Margin="0,0,0,10">
            <TextBlock Text="Undo a run" FontSize="22" FontWeight="SemiBold" Margin="0,0,0,4"/>
            <TextBlock Style="{StaticResource Hint}"
                       Text="Puts addresses, mail, sign-in names, targetAddress, mailbox types or an added sign-in suffix back exactly as they were, using that run's backup. Choose a run, then Preview; nothing changes until you confirm. Connect to the same place(s) first."/>
            <DockPanel Margin="0,10,0,4">
              <Button x:Name="RunsRefreshButton" DockPanel.Dock="Right" Content="Refresh" Style="{StaticResource Quiet}" Padding="8,2" MinHeight="24" Margin="0" ToolTip="Look in the reports folder again"/>
              <Button x:Name="RunsDeleteAllButton" DockPanel.Dock="Right" Content="Delete all..." Style="{StaticResource Quiet}" Padding="8,2" MinHeight="24" Margin="0,0,4,0" IsEnabled="False" ToolTip="Deletes every past run in the list: its reports and its backup. A deleted run can no longer be undone."/>
              <Button x:Name="RunsDeleteButton" DockPanel.Dock="Right" Content="Delete selected..." Style="{StaticResource Quiet}" Padding="8,2" MinHeight="24" Margin="0,0,4,0" IsEnabled="False" ToolTip="Deletes the selected past runs: their reports and their backups. Select several with Ctrl or Shift. A deleted run can no longer be undone."/>
              <TextBlock x:Name="RunsText" Style="{StaticResource Label}" Text="Past runs" VerticalAlignment="Center"/>
            </DockPanel>
            <DataGrid x:Name="RunsGrid" AutoGenerateColumns="False" Height="158" SelectionMode="Extended" ToolTip="Click a run to choose it. Double-click to preview it. Select several with Ctrl or Shift to delete them.">
              <DataGrid.Columns>
                <DataGridTextColumn Header="When" Binding="{Binding When}" Width="140"/>
                <DataGridTextColumn Header="What" Binding="{Binding Type}" Width="160"/>
                <DataGridTextColumn Header="Where" Binding="{Binding Where}" Width="200"/>
                <DataGridTextColumn Header="Accounts" Binding="{Binding Accounts}" Width="80"/>
                <DataGridTextColumn Header="Changed" Binding="{Binding Changed}" Width="80"/>
                <DataGridTextColumn Header="State" Binding="{Binding State}" Width="230"/>
                <DataGridTextColumn Header="Folder" Binding="{Binding Folder}" Width="220"/>
              </DataGrid.Columns>
            </DataGrid>
            <Thumb x:Name="RunsSizer" Style="{StaticResource Grip}" Margin="0,2,0,-6" ToolTip="Drag to make the list of past runs taller or shorter. Double-click to reset."/>
          </StackPanel>
          <DockPanel Grid.Row="1" Margin="0,0,0,10">
            <TextBlock Style="{StaticResource Label}" Text="Backup file" DockPanel.Dock="Left"/>
            <Button x:Name="RollbackPreviewButton" DockPanel.Dock="Right" Content="Preview" Style="{StaticResource Primary}" Margin="8,0,0,0"/>
            <Button x:Name="BrowseBackupButton" DockPanel.Dock="Right" Content="Browse..." Margin="8,0,0,0"/>
            <TextBox x:Name="BackupBox"/>
          </DockPanel>
          <DataGrid x:Name="RollbackGrid" Grid.Row="2" AutoGenerateColumns="False" RowStyle="{StaticResource StatusRows}">
            <DataGrid.Columns>
              <DataGridTextColumn Header="Status" Binding="{Binding Status}" Width="90"/>
              <DataGridTextColumn Header="Where" Binding="{Binding Directory}" Width="60"/>
              <DataGridTextColumn Header="Type" Binding="{Binding ObjectType}" Width="70"/>
              <DataGridTextColumn Header="Name" Binding="{Binding Name}" Width="150"/>
              <DataGridTextColumn Header="Current address" Binding="{Binding CurrentPrimarySMTP}" Width="200"/>
              <DataGridTextColumn Header="Restore address" Binding="{Binding RestorePrimarySMTP}" Width="200"/>
              <DataGridTextColumn Header="Will remove" Binding="{Binding AddressesToRemove}" Width="200"/>
              <DataGridTextColumn Header="Note" Binding="{Binding Note}" Width="360"/>
            </DataGrid.Columns>
          </DataGrid>
          <WrapPanel Grid.Row="3" Margin="0,10,0,12">
            <StackPanel x:Name="RollbackTypedPanel" Style="{StaticResource Field}">
              <TextBlock Style="{StaticResource Label}" Text="Type ROLLBACK to confirm"/>
              <TextBox x:Name="RollbackConfirmBox" Width="120" IsEnabled="False"/>
            </StackPanel>
            <CheckBox x:Name="RollbackTick" Content="I have reviewed the preview and want to undo this run" Visibility="Collapsed" IsEnabled="False" Margin="0,4,18,4" VerticalAlignment="Center"/>
            <Button x:Name="RollbackButton" Content="Undo changes" Style="{StaticResource Primary}" Margin="0,4,12,4" IsEnabled="False"/>
            <Button x:Name="UndoCopyButton" Content="Copy rows" Margin="0,4,12,4" ToolTip="Copies the selected rows, or every row when none is selected"/>
            <Button x:Name="UndoReportButton" Content="Build a report..." Margin="0,4,12,4" ToolTip="Save the undo preview or the undo results as CSV or a printable page"/>
            <Button x:Name="HelpTipUndo" Tag="undo" Content="?" Style="{StaticResource RoundIcon}" Margin="0,4,12,4" ToolTip="Show the guide for undoing a run"/>
            <TextBlock x:Name="RollbackHint" Style="{StaticResource Hint}" Text="Preview a backup first."/>
          </WrapPanel>
        </Grid>
      </TabItem>

      <!-- ================================================================ SETTINGS -->
      <TabItem Header="Settings" x:Name="SettingsTab">
        <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
          <StackPanel Margin="0,0,0,16" MaxWidth="880" HorizontalAlignment="Left">
            <TextBlock Text="Settings" FontSize="22" FontWeight="SemiBold" Margin="0,0,0,14"/>
            <Border Style="{StaticResource Card}">
              <StackPanel>
                <TextBlock Style="{StaticResource CardTitle}" Text="Appearance"/>
                <WrapPanel>
                  <TextBlock Style="{StaticResource Label}" Text="Theme"/>
                  <ComboBox x:Name="ThemeBox" Width="200" SelectedIndex="0">
                    <ComboBoxItem Content="Match Windows" Tag="System"/>
                    <ComboBoxItem Content="Light" Tag="Light"/>
                    <ComboBoxItem Content="Dark" Tag="Dark"/>
                  </ComboBox>
                </WrapPanel>
                <WrapPanel Margin="0,10,0,0">
                  <Button x:Name="ResetLayoutButton" Content="Reset layout" ToolTip="Puts every dragged size and folded section back to how the app first opens: the menu, steps 2 and 3, the box for names, Step 5, the activity log and the lists on the Reports and Undo pages"/>
                  <TextBlock Style="{StaticResource Hint}" Text="Drag the grips between sections to resize them. Sizes are remembered."/>
                </WrapPanel>
              </StackPanel>
            </Border>
            <Border Style="{StaticResource Card}">
              <StackPanel>
                <DockPanel Margin="0,0,0,8">
                  <Button x:Name="CheckUpdatesButton" DockPanel.Dock="Right" Content="Check for updates" Margin="0"/>
                  <TextBlock Style="{StaticResource CardTitle}" Text="App updates" Margin="0" VerticalAlignment="Center"/>
                </DockPanel>
                <ContentControl x:Name="SettingsUpdateHost" Focusable="False"/>
                <CheckBox x:Name="AutoCheckBox" Content="Check for updates automatically" IsChecked="True" Margin="0,10,0,4"/>
                <Expander x:Name="UpdateInfoExpander" Header="Update information" Foreground="{DynamicResource B.Text}" Margin="0,4,0,0">
                  <StackPanel Margin="20,6,0,0">
                    <TextBlock x:Name="UpdateInfoText" Style="{StaticResource Hint}"/>
                    <Button x:Name="ReleaseHistoryButton" Content="Release history" Style="{StaticResource Quiet}" HorizontalAlignment="Left" Margin="0,8,0,0"/>
                  </StackPanel>
                </Expander>
              </StackPanel>
            </Border>
            <Border Style="{StaticResource Card}">
              <StackPanel>
                <TextBlock Style="{StaticResource CardTitle}" Text="Confirmations"/>
                <TextBlock Style="{StaticResource Hint}" Margin="0,0,0,8" Text="How you confirm a change (apply, undo, convert mailboxes, approve moves, add a sign-in suffix). Either way you first see a preview, and a pop-up asks once more before anything changes."/>
                <RadioButton GroupName="ConfirmStyle" x:Name="ConfirmTypedRadio" Content="Type the word (APPLY, ROLLBACK, ...)" IsChecked="True" Margin="0,0,0,6"/>
                <RadioButton GroupName="ConfirmStyle" x:Name="ConfirmTickRadio" Content="Tick a box, then confirm in the pop-up"/>
                <StackPanel Orientation="Horizontal" Margin="0,12,0,0">
                  <TextBlock Style="{StaticResource Label}" Text="Deleting past runs"/>
                  <ComboBox x:Name="RunDeleteConfirmBox" MinWidth="300" SelectedIndex="0" ToolTip="When the app asks before it deletes past runs on the Undo page. A deleted run can no longer be undone.">
                    <ComboBoxItem Content="Always ask first" Tag="Always"/>
                    <ComboBoxItem Content="Ask only for several runs or all of them" Tag="Multiple"/>
                    <ComboBoxItem Content="Never ask" Tag="Never"/>
                  </ComboBox>
                </StackPanel>
              </StackPanel>
            </Border>
            <Border Style="{StaticResource Card}">
              <StackPanel>
                <TextBlock Style="{StaticResource CardTitle}" Text="Reports"/>
                <WrapPanel>
                  <TextBlock Style="{StaticResource Label}" Text="Organization name on reports"/>
                  <TextBox x:Name="ReportOrgBox" Width="280" ToolTip="Shown above the title of every report you build. Optional."/>
                </WrapPanel>
              </StackPanel>
            </Border>
            <Border Style="{StaticResource Card}">
              <StackPanel>
                <TextBlock Style="{StaticResource CardTitle}" Text="Help"/>
                <TextBlock Style="{StaticResource Hint}" Margin="0,0,0,8" Text="The guide is built in and works offline. The small ? buttons open the part of it for that area of the window."/>
                <WrapPanel>
                  <Button x:Name="OpenGuideButton" Content="Open the guide"/>
                </WrapPanel>
              </StackPanel>
            </Border>
            <Border Style="{StaticResource Card}">
              <StackPanel>
                <TextBlock Style="{StaticResource CardTitle}" Text="Data and files"/>
                <TextBlock x:Name="DataFolderText" Style="{StaticResource Hint}" Margin="0,0,0,8"/>
                <WrapPanel>
                  <Button x:Name="OpenDataFolderButton" Content="Open app data folder"/>
                </WrapPanel>
              </StackPanel>
            </Border>
          </StackPanel>
        </ScrollViewer>
      </TabItem>
    </TabControl>

    <!-- Status bar and activity log -->
    <Border Grid.Row="3" Background="{DynamicResource B.Surface}" BorderBrush="{DynamicResource B.Line}" BorderThickness="0,1,0,0" Padding="20,8">
      <StackPanel>
        <Grid>
          <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
          <TextBlock x:Name="StatusText" Grid.Column="0" Text="Ready." VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>
          <ProgressBar x:Name="Progress" Grid.Column="1" Width="180" Minimum="0" Maximum="100" Margin="12,0" VerticalAlignment="Center"/>
          <StackPanel Grid.Column="2" Orientation="Horizontal">
            <Button x:Name="CopyLogButton" Content="Copy log" Style="{StaticResource Quiet}" Margin="0,0,4,0" MinHeight="28" Padding="8,3" ToolTip="Copies the whole activity log. You can also select lines in the log and press Ctrl+C."/>
            <Button x:Name="SaveLogButton" Content="Save log..." Style="{StaticResource Quiet}" Margin="0,0,8,0" MinHeight="28" Padding="8,3" ToolTip="Saves the activity log as a text file"/>
            <Button x:Name="LogToggle" Content="Show activity log" Margin="0" MinHeight="28" Padding="10,3"/>
          </StackPanel>
        </Grid>
        <Thumb x:Name="LogSizer" Style="{StaticResource Grip}" Margin="0,4,0,-6" Visibility="Collapsed" ToolTip="Drag to make the activity log taller or shorter. Double-click to reset."/>
        <TextBox x:Name="LogBox" IsReadOnly="True" FontFamily="Consolas" FontSize="12" Height="140" Margin="0,8,0,0" Visibility="Collapsed"
                 VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" TextWrapping="NoWrap" VerticalContentAlignment="Top"/>
      </StackPanel>
    </Border>

    <!-- The update notice (bottom right, non-modal). Drawn by Update-AppUpdateViews. -->
    <ContentControl x:Name="UpdateNoticeHost" Grid.Row="0" Grid.RowSpan="4" HorizontalAlignment="Right" VerticalAlignment="Bottom"
                    Margin="0,0,20,64" Width="380" Panel.ZIndex="10" Visibility="Collapsed" Focusable="False"/>
  </Grid>
</Window>
'@

$reader = New-Object System.Xml.XmlNodeReader $xaml
$window = [Windows.Markup.XamlReader]::Load($reader)
# The same icon the launcher embeds in the exe, for the title bar and taskbar.
try {
    $iconPath = Join-Path $PSScriptRoot 'Assets\SmtpMigrationUtility.ico'
    if (Test-Path -LiteralPath $iconPath) {
        $window.Icon = [System.Windows.Media.Imaging.BitmapFrame]::Create((New-Object System.Uri $iconPath))
    }
} catch { }

$ui = @{}
$script:XamlNames = New-Object System.Collections.Generic.List[string]
foreach ($node in $xaml.SelectNodes('//*[@*[local-name()="Name"]][not(ancestor::*[local-name()="ControlTemplate" or local-name()="DataTemplate"])]')) {
    $name = $node.Attributes | Where-Object { $_.LocalName -eq 'Name' } | Select-Object -First 1 -ExpandProperty Value
    $ui[$name] = $window.FindName($name)
    $script:XamlNames.Add($name)
}

# All mutable state lives in this hashtable so event handlers can change it.
$state = @{
    Demo         = $false
    Preflight    = $null
    Paths        = $null
    Batch        = $null
    SettingsKey  = $null
    Results      = $null
    RollbackPlan = $null
    Busy         = $false
    Credential   = $null
    Report       = $null
    MbxPlan      = $null
    MbxDone      = $false
    Moves        = $null
    DomainInfo   = $null
    NoticePath   = $null
    Reconciliation  = $null
    RollbackResults = $null
    Runs = $null
    SyncServers     = $null
    SignInWarnings  = @()
    SetupCollapsed  = $false
    SetupFolded     = $false
    NoticeOptions   = $null
    ThemeName    = 'Light'
    Closing      = $false
}

# Form fields kept between runs (and across an update restart). Never in demo mode.
$script:RememberedFields = @('ServerBox', 'CloudAdminBox', 'OldDomainBox', 'NewDomainBox', 'RoutingDomainBox', 'OutputBox', 'CsvBox', 'LimitOuBox', 'LimitGroupBox', 'SyncServerBox', 'ExchServerBox')
# Everything else on the Connect and Migrate pages that is kept between runs and updates:
# the typed names, the small number boxes, the choices (radio buttons and tick boxes) and the lists.
$script:RememberedText = @($script:RememberedFields) + @('IdentityListBox', 'BatchSizeBox', 'FirstNBox')
$script:RememberedChecks = @('TargetAdRadio', 'TargetCloudRadio', 'ChangeSmtpRadio', 'ChangeUpnRadio', 'ChangeRoutingRadio', 'UseCsvRadio', 'UseListRadio', 'UpdateUpnBox')
$script:RememberedPicks = @('CloudEnvBox', 'NewLocalPartBox', 'UpnModeBox', 'RoutingActionBox')
$script:FormSaved = ''

# -----------------------------------------------------------------------------
# Theme (light / dark / match Windows)
# -----------------------------------------------------------------------------

$script:Palettes = @{
    Light = @{
        'B.Bg' = '#F3F5F9'; 'B.Surface' = '#FFFFFF'; 'B.Surface2' = '#EEF1F6'; 'B.Line' = '#D9DEE7'; 'B.Text' = '#1B2330'; 'B.Muted' = '#5B6577'
        'B.Accent' = '#2B5FD9'; 'B.AccentSoft' = '#E4ECFC'; 'B.AccentText' = '#1E4BB8'; 'B.OnAccent' = '#FFFFFF'
        'B.Green' = '#1E7F4F'; 'B.GreenSoft' = '#E3F4EA'; 'B.Red' = '#C2312B'; 'B.RedSoft' = '#FCE6E5'; 'B.Amber' = '#8A5A08'; 'B.AmberSoft' = '#FFF3DC'
        'B.Input' = '#FFFFFF'; 'B.Hover' = '#E2E7F0'
    }
    Dark  = @{
        'B.Bg' = '#12161D'; 'B.Surface' = '#1A2029'; 'B.Surface2' = '#232A35'; 'B.Line' = '#333C4A'; 'B.Text' = '#E6EAF0'; 'B.Muted' = '#A3ADBC'
        'B.Accent' = '#6E9BFF'; 'B.AccentSoft' = '#1F2C47'; 'B.AccentText' = '#A9C2FF'; 'B.OnAccent' = '#0B1220'
        'B.Green' = '#5CCB95'; 'B.GreenSoft' = '#16291F'; 'B.Red' = '#FF8A80'; 'B.RedSoft' = '#3A1E1E'; 'B.Amber' = '#E9BD55'; 'B.AmberSoft' = '#2E2614'
        'B.Input' = '#141A22'; 'B.Hover' = '#2A3340'
    }
}

function Get-WindowsPrefersDark {
    try {
        $v = Get-ItemProperty -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize' -Name AppsUseLightTheme -ErrorAction Stop
        return ($v.AppsUseLightTheme -eq 0)
    }
    catch { return $false }
}

function Set-AppTheme {
    param([ValidateSet('System', 'Light', 'Dark')][string]$Theme)
    $name = $Theme
    if ($Theme -eq 'System') { $name = $(if (Get-WindowsPrefersDark) { 'Dark' } else { 'Light' }) }
    $state.ThemeName = $name
    $palette = $script:Palettes[$name]
    foreach ($key in $palette.Keys) {
        $color = [System.Windows.Media.Color]([System.Windows.Media.ColorConverter]::ConvertFromString($palette[$key]))
        $brush = New-Object System.Windows.Media.SolidColorBrush -ArgumentList $color
        $brush.Freeze()
        # Store the brush itself, not PowerShell's wrapper: a wrapped value
        # reaches DynamicResource consumers as text and WPF rejects it.
        [void]$window.Resources.Remove($key)
        $window.Resources.Add($key, [System.Windows.Media.SolidColorBrush]$brush.PSObject.BaseObject)
    }
    # The header's one theme toggle shows the mode a click switches to.
    $ui.ThemeSunIcon.Visibility = $(if ($name -eq 'Dark') { 'Visible' } else { 'Collapsed' })
    $ui.ThemeMoonIcon.Visibility = $(if ($name -eq 'Dark') { 'Collapsed' } else { 'Visible' })
    $ui.ThemeToggleButton.ToolTip = $(if ($name -eq 'Dark') { 'Switch to light mode' } else { 'Switch to dark mode' })
    Update-AppUpdateViews
}

function Select-AppTheme {
    # Light or dark from the header toggle: same as choosing it in Settings (applied and remembered).
    param([string]$Theme)
    foreach ($item in $ui.ThemeBox.Items) { if ([string]$item.Tag -eq $Theme) { $ui.ThemeBox.SelectedItem = $item } }
}

function Get-Brush([string]$Key) { return $window.Resources[$Key] }

# -----------------------------------------------------------------------------
# Responsive layout
# -----------------------------------------------------------------------------

function Set-ResponsiveLayout {
    $w = $window.ActualWidth
    $h = $window.ActualHeight
    if ($w -le 0) { return }
    $narrow = $w -lt 1100
    $ui.Tabs.TabStripPlacement = $(if ($narrow) { 'Top' } else { 'Left' })
    # The menu on the left can be dragged wider or narrower (remembered).
    $side = [Math]::Max(150, [Math]::Min(420, (Get-LayoutNumber 'SideWidth' 210)))
    $menu = Get-TabPart 'HeaderPanel'
    if ($menu) {
        if ($narrow) { $menu.ClearValue([System.Windows.FrameworkElement]::WidthProperty) } else { $menu.Width = $side }
        Initialize-SideSizer
    }
    $content = $w - $(if ($narrow) { 40 } else { $side + 60 })

    # Two cards side by side when there is room, otherwise one above the other.
    foreach ($pair in @(@('AdCard', 'CloudCard', 'ConnectGap', 760), @('Step2Card', 'Step3Card', 'StepsGap', 900))) {
        $a = $ui[$pair[0]]; $b = $ui[$pair[1]]; $gap = $ui[$pair[2]]
        $side = $content -ge $pair[3]
        if ($side) {
            [System.Windows.Controls.Grid]::SetColumn($a, 0); [System.Windows.Controls.Grid]::SetColumnSpan($a, 1); [System.Windows.Controls.Grid]::SetRow($a, 0)
            [System.Windows.Controls.Grid]::SetColumn($b, 2); [System.Windows.Controls.Grid]::SetColumnSpan($b, 1); [System.Windows.Controls.Grid]::SetRow($b, 0)
            $gap.Visibility = 'Visible'
        }
        else {
            [System.Windows.Controls.Grid]::SetColumn($a, 0); [System.Windows.Controls.Grid]::SetColumnSpan($a, 3); [System.Windows.Controls.Grid]::SetRow($a, 0)
            [System.Windows.Controls.Grid]::SetColumn($b, 0); [System.Windows.Controls.Grid]::SetColumnSpan($b, 3); [System.Windows.Controls.Grid]::SetRow($b, 1)
            $gap.Visibility = 'Collapsed'
        }
    }
    Set-StepsSplit
    Set-MigrateLayout
    if (Get-Command Set-PageSplits -ErrorAction SilentlyContinue) { Set-PageSplits } else { $ui.ToolsScroll.MaxHeight = [Math]::Max(200, $h * 0.5) }
    $ui.UpdateNoticeHost.Width = [Math]::Min(380, [Math]::Max(260, $w - 40))
}

# -----------------------------------------------------------------------------
# Migrate page: what is shown, and how the height is shared
# -----------------------------------------------------------------------------

function Get-LayoutNumber {
    # A remembered size (Settings file, "Layout"), or the default.
    param([string]$Name, [double]$Default)
    $v = 0.0
    $saved = $script:AppSettings.Layout
    if ($saved -and $saved.ContainsKey($Name) -and [double]::TryParse([string]$saved[$Name], [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$v) -and $v -gt 0) { return $v }
    return $Default
}

function Set-LayoutNumber {
    param([string]$Name, [double]$Value, [switch]$Save)
    if (-not $script:AppSettings.Layout) { $script:AppSettings.Layout = @{} }
    $script:AppSettings.Layout[$Name] = ([Math]::Round($Value)).ToString([System.Globalization.CultureInfo]::InvariantCulture)
    if ($Save -and -not $SmokeTest) { Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings }
}

function Get-SetupSummary {
    # Steps 2 and 3 in one line, shown while they are folded away.
    $dot = " $([char]0x00B7) "
    $parts = New-Object System.Collections.Generic.List[string]
    if (Test-RoutingChange) { $parts.Add('Hybrid mail routing') }
    else {
        $parts.Add("$($ui.OldDomainBox.Text.Trim()) $([char]0x2192) $($ui.NewDomainBox.Text.Trim())")
        $parts.Add($(if ((Get-Change) -eq 'UpnOnly') { 'Sign-in names only' } elseif ([bool]$ui.UpdateUpnBox.IsChecked) { 'Email addresses and sign-in names' } else { 'Email addresses' }))
    }
    $parts.Add($(if ((Get-Directory) -eq 'EXO') { 'Exchange Online' } else { 'Active Directory' }))
    if ($state.Preflight) { $parts.Add("$(@($state.Preflight.Plan).Count) account(s)") }
    if ($state.Batch) { $parts.Add([string]$state.Batch.Name) }
    return ($parts -join $dot)
}

function Get-TabPart {
    # A named part of the menu's template (once the window has been drawn), or nothing.
    param([string]$Name)
    try { if ($ui.Tabs.Template) { return $ui.Tabs.Template.FindName($Name, $ui.Tabs) } } catch { }
    return $null
}

$script:SideSizerReady = $false
function Initialize-SideSizer {
    # The handle between the menu and the page lives in the menu's template, so it is wired up here.
    if ($script:SideSizerReady) { return }
    $sizer = Get-TabPart 'SideSizer'
    if (-not $sizer) { return }
    $script:SideSizerReady = $true
    $sizer.Add_DragDelta({
            param($src, $e)
            $menu = Get-TabPart 'HeaderPanel'
            if (-not $menu) { return }
            Set-LayoutNumber 'SideWidth' ([Math]::Max(150, [Math]::Min(420, $menu.ActualWidth + $e.HorizontalChange)))
            Set-ResponsiveLayout
        })
    $sizer.Add_DragCompleted({ Set-LayoutNumber 'SideWidth' (Get-LayoutNumber 'SideWidth' 210) -Save })
    $sizer.Add_MouseDoubleClick({ $script:AppSettings.Layout.Remove('SideWidth'); if (-not $SmokeTest) { Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings }; Set-ResponsiveLayout })
}

function Set-StepsSplit {
    # Steps 2 and 3 side by side: step 2 gets a sensible width (not half of a very wide window)
    # unless it was dragged; step 3, with the box for names, gets the rest.
    $cols = $ui.StepsGrid.ColumnDefinitions
    $sideBySide = ([System.Windows.Controls.Grid]::GetRow($ui.Step3Card) -eq 0)
    $total = $ui.MigrateScroll.ActualWidth
    if (-not $sideBySide -or $total -le 0) {
        $cols[0].Width = New-Object System.Windows.GridLength 11, ([System.Windows.GridUnitType]::Star)
        $cols[2].Width = New-Object System.Windows.GridLength 9, ([System.Windows.GridUnitType]::Star)
        return
    }
    $default = [Math]::Min($total * 0.55, 760)
    $width = [Math]::Max(380, [Math]::Min($total - 12 - 340, (Get-LayoutNumber 'Step2Width' $default)))
    $cols[0].Width = New-Object System.Windows.GridLength $width
    $cols[2].Width = New-Object System.Windows.GridLength 1, ([System.Windows.GridUnitType]::Star)
}

function Set-ReasonWidth {
    # The last column of the list takes the width the others leave (never less than 280).
    # Not a star column: that would squeeze the other columns instead of letting the list scroll.
    $grid = $ui.PlanGrid
    if ($grid.ActualWidth -le 0) { return }
    $reason = $null; $used = 0.0
    foreach ($c in $grid.Columns) {
        if ([string]$c.Header -eq 'Reason') { $reason = $c }
        elseif ([string]$c.Visibility -eq 'Visible') { $used += $c.ActualWidth }
    }
    if ($reason) { $reason.Width = New-Object System.Windows.Controls.DataGridLength ([Math]::Max(280, [Math]::Floor($grid.ActualWidth - $used - 28))) }
}

function Get-NamesHeight {
    # Height of the box for typed names: what was dragged, else the given default.
    param([double]$Default = 76)
    return [Math]::Max(48, [Math]::Min(700, (Get-LayoutNumber 'NamesHeight' $Default)))
}

$script:InMigrateLayout = $false

function Test-InsideElement {
    # True when the element is shown and lies wholly inside the other element (not cut off).
    param($Element, $Container)
    if (-not $Element -or -not $Element.IsVisible) { return $false }
    $r = $Element.TransformToAncestor($Container).TransformBounds((New-Object System.Windows.Rect(0, 0, $Element.ActualWidth, $Element.ActualHeight)))
    return ($r.Top -ge -0.5 -and $r.Left -ge -0.5 -and $r.Bottom -le ($Container.ActualHeight + 0.5) -and $r.Right -le ($Container.ActualWidth + 0.5))
}

function Set-MigrateLayout {
    # Before a check: steps 2 and 3, the Check button and step 5. After a check: steps 2 and 3
    # fold to one line and the list gets the room. "Edit settings" shows both, with a handle
    # to drag between them. The page itself only scrolls when the window is too small for all of it.
    if (-not $ui.MigrateScroll -or $script:InMigrateLayout) { return }
    $script:InMigrateLayout = $true
    try {
        $hasPlan = [bool]$state.Preflight
        # Folded after a check, or folded by hand before one. Every handle is there in every state.
        $collapsed = [bool]$state.SetupCollapsed -and ($hasPlan -or [bool]$state.SetupFolded)
        $both = $hasPlan -and -not $collapsed
        $show = { param($element, [bool]$on) $v = $(if ($on) { 'Visible' } else { 'Collapsed' }); if ([string]$element.Visibility -ne $v) { $element.Visibility = $v } }
        & $show $ui.StepsScroll (-not $collapsed)
        & $show $ui.SetupSummaryBar $collapsed
        & $show $ui.SetupHideButton (-not $collapsed)
        & $show $ui.SetupSizer (-not $collapsed)
        & $show $ui.PlanGrid $hasPlan
        & $show $ui.PlanActions $hasPlan
        # The coloured counts belong to a list: without one they would only take a line of height.
        & $show $ui.SummaryChips $hasPlan
        if ($hasPlan) { & $show $ui.NoPlanHint $false }
        if ($collapsed) { $ui.SetupSummaryText.Text = Get-SetupSummary }
        $listMin = $(if ($hasPlan) { 150 } else { 0 })
        $ui.MigrateGrid.RowDefinitions[3].MinHeight = $listMin

        $view = $ui.MigrateScroll.ActualHeight
        if ($view -le 0) { return }
        $setupFixed = [bool]($script:AppSettings.Layout -and $script:AppSettings.Layout.ContainsKey('SetupHeight'))
        $step5Folded = ((Get-LayoutNumber 'Step5Folded' 0) -gt 0)
        & $show $ui.Step5Extra (-not $step5Folded)
        $namesFixed = ($script:AppSettings.Layout -and $script:AppSettings.Layout.ContainsKey('NamesHeight'))
        $ui.IdentityListBox.Height = Get-NamesHeight
        $ui.MigrateGrid.UpdateLayout()
        $fixed = [Math]::Max($ui.CheckBar.ActualHeight, 36) + 8 + [Math]::Max($ui.Step5Card.ActualHeight, $(if ($step5Folded) { 44 } else { 100 })) + 12 + $listMin
        if ($hasPlan) { $fixed += [Math]::Max($ui.PlanActions.ActualHeight, 40) + 8 }
        $room = $view - $fixed
        if ($collapsed) {
            $need = $fixed + [Math]::Max($ui.SetupSummaryBar.ActualHeight, 44) + 8
        }
        else {
            $content = $ui.StepsGrid.ActualHeight
            if ($content -le 0) { $content = 340 }
            if (-not $hasPlan) { $room -= 8 }
            if ($both -or $setupFixed) {
                # Whole by default (the page scrolls if the window is short); smaller if dragged smaller.
                $height = [Math]::Min($content, [Math]::Max(120, (Get-LayoutNumber 'SetupHeight' $content)))
                $ui.StepsScroll.MaxHeight = [double]::PositiveInfinity
                $ui.StepsScroll.Height = $height
                $need = $fixed + $height + 12
                if (-not $hasPlan) { & $show $ui.NoPlanHint (($view - $need) -ge 64) }
            }
            else {
                # Nothing to list yet: the box for names takes spare height instead of an empty area.
                if (-not $namesFixed -and $ui.IdentityListBox.IsVisible -and ($room - $content - 72) -gt 24) {
                    $ui.IdentityListBox.Height = [Math]::Min(320, 76 + ($room - $content - 72))
                    $ui.MigrateGrid.UpdateLayout()
                    $content = $ui.StepsGrid.ActualHeight
                }
                $max = [Math]::Max(180, $room)
                $ui.StepsScroll.Height = [double]::NaN
                $ui.StepsScroll.MaxHeight = $max
                $need = $fixed + 8 + [Math]::Min($content, $max)
                # The "run the check" hint only when there is spare room for it.
                & $show $ui.NoPlanHint (($view - $need) -ge 64)
            }
        }
        $ui.MigrateGrid.Height = [Math]::Max($view, [Math]::Ceiling($need))
    }
    finally { $script:InMigrateLayout = $false }
}

function Set-LogHeight {
    $max = [Math]::Max(80, $window.ActualHeight * 0.5)
    $ui.LogBox.Height = [Math]::Max(80, [Math]::Min($max, (Get-LayoutNumber 'LogHeight' 140)))
}

# -----------------------------------------------------------------------------
# Small dialogs (typed confirmation, OU tree, group search)
# -----------------------------------------------------------------------------

function New-DialogWindow {
    param([string]$Title, [double]$Width = 560, [double]$Height = 520)
    $d = New-Object System.Windows.Window
    $d.Title = $Title
    $d.Width = $Width; $d.Height = $Height
    $d.MinWidth = 360; $d.MinHeight = 260
    $d.Owner = $window
    $d.WindowStartupLocation = 'CenterOwner'
    $d.FontFamily = $window.FontFamily
    $d.FontSize = 13
    $d.Background = Get-Brush 'B.Bg'
    $d.Foreground = Get-Brush 'B.Text'
    $d.ShowInTaskbar = $false
    # The app's icon, not PowerShell's, in the title bar of every dialog.
    if ($window.Icon) { $d.Icon = $window.Icon }
    foreach ($k in $window.Resources.Keys) { $d.Resources[$k] = $window.Resources[$k] }
    return $d
}

function New-DialogButton {
    param([string]$Text, [switch]$Primary)
    $b = New-Object System.Windows.Controls.Button
    $b.Content = $Text
    if ($Primary) { $b.Style = $window.Resources['Primary'] }
    $b.Margin = '8,0,0,0'
    return $b
}

function Show-TypedConfirm {
    # A clear "type WORD to continue" dialog. Returns $true only if the word was typed exactly.
    # -NoShow returns the window without opening it (window test).
    param([string]$Title, [string]$Text, [string]$Word, [string]$ActionText, [switch]$NoShow)
    $d = New-DialogWindow -Title $Title -Width 520 -Height 300
    $d.SizeToContent = 'Height'
    $root = New-Object System.Windows.Controls.StackPanel
    $t = New-Object System.Windows.Controls.TextBlock
    $t.Text = $Text; $t.TextWrapping = 'Wrap'; $t.Margin = '0,0,0,12'
    [void]$root.Children.Add($t)
    $l = New-Object System.Windows.Controls.TextBlock
    $l.Text = "Type $Word to confirm:"; $l.Margin = '0,0,0,4'
    [void]$root.Children.Add($l)
    $box = New-Object System.Windows.Controls.TextBox
    [void]$root.Children.Add($box)
    if (Test-TickConfirm) {
        # Settings > Confirmations: a tick box instead of typing. The button still only
        # unlocks once the box holds the exact word.
        $l.Visibility = 'Collapsed'; $box.Visibility = 'Collapsed'
        $tick = New-Object System.Windows.Controls.CheckBox
        $tick.Content = 'I have read this and want to continue'
        $tick.Add_Click({ $box.Text = $(if ($tick.IsChecked) { $Word } else { '' }) })
        [void]$root.Children.Add($tick)
    }
    $buttons = New-Object System.Windows.Controls.StackPanel
    $buttons.Orientation = 'Horizontal'
    $cancel = New-DialogButton 'Cancel'
    $ok = New-DialogButton $ActionText -Primary
    $ok.IsEnabled = $false
    [void]$buttons.Children.Add($cancel); [void]$buttons.Children.Add($ok)
    Set-DialogFrame -Dialog $d -Top (New-DialogHeading -Title $Title) -Body $root -Footer $buttons
    $box.Add_TextChanged({ $ok.IsEnabled = ($box.Text -ceq $Word) })
    $cancel.Add_Click({ $d.DialogResult = $false })
    $ok.Add_Click({ $d.DialogResult = $true })
    $d.Add_ContentRendered({ [void]$box.Focus() })
    if ($NoShow) { return $d }
    return [bool]$d.ShowDialog()
}

function Show-OuPicker {
    # Browse the domain's OUs as a tree, or search them by name. Returns a DN or $null.
    # -NoShow returns the window without opening it (window test).
    param([object[]]$Ous, [string]$Current, [switch]$NoShow)
    $d = New-DialogWindow -Title 'Choose an OU' -Width 620 -Height 600
    $grid = New-Object System.Windows.Controls.Grid
    foreach ($h in @('Auto', '*', 'Auto', 'Auto')) { $r = New-Object System.Windows.Controls.RowDefinition; $r.Height = $h; [void]$grid.RowDefinitions.Add($r) }
    $search = New-Object System.Windows.Controls.TextBox
    $search.ToolTip = 'Type part of an OU name to search'
    $searchRow = New-Object System.Windows.Controls.DockPanel
    $searchRow.Margin = '0,0,0,10'
    $searchLabel = New-Object System.Windows.Controls.TextBlock
    $searchLabel.Text = 'Search'; $searchLabel.VerticalAlignment = 'Center'; $searchLabel.Margin = '0,0,10,0'; $searchLabel.Foreground = Get-Brush 'B.Muted'
    [void]$searchRow.Children.Add($searchLabel); [void]$searchRow.Children.Add($search)
    [System.Windows.Controls.Grid]::SetRow($searchRow, 0); [void]$grid.Children.Add($searchRow)

    $tree = New-Object System.Windows.Controls.TreeView
    $tree.Background = Get-Brush 'B.Surface'; $tree.Foreground = Get-Brush 'B.Text'; $tree.BorderBrush = Get-Brush 'B.Line'; $tree.Padding = '4'
    $list = New-Object System.Windows.Controls.ListBox
    $list.Background = Get-Brush 'B.Surface'; $list.Foreground = Get-Brush 'B.Text'; $list.BorderBrush = Get-Brush 'B.Line'; $list.Visibility = 'Collapsed'
    $list.DisplayMemberPath = 'Display'
    $tree.BorderThickness = '0'; $list.BorderThickness = '0'
    $tree.Background = [System.Windows.Media.Brushes]::Transparent; $list.Background = [System.Windows.Media.Brushes]::Transparent
    $treeCard = New-Object System.Windows.Controls.Border
    $treeCard.Background = Get-Brush 'B.Surface'; $treeCard.BorderBrush = Get-Brush 'B.Line'; $treeCard.BorderThickness = '1'; $treeCard.CornerRadius = '10'; $treeCard.Padding = '8'
    $treeHost = New-Object System.Windows.Controls.Grid
    [void]$treeHost.Children.Add($tree); [void]$treeHost.Children.Add($list)
    $treeCard.Child = $treeHost
    [System.Windows.Controls.Grid]::SetRow($treeCard, 1); [void]$grid.Children.Add($treeCard)

    $pathText = New-Object System.Windows.Controls.TextBlock
    $pathText.Margin = '0,8,0,0'; $pathText.TextWrapping = 'Wrap'; $pathText.Foreground = Get-Brush 'B.Muted'
    [System.Windows.Controls.Grid]::SetRow($pathText, 2); [void]$grid.Children.Add($pathText)

    $buttons = New-Object System.Windows.Controls.StackPanel
    $buttons.Orientation = 'Horizontal'
    $cancel = New-DialogButton 'Cancel'
    $ok = New-DialogButton 'Use this OU' -Primary
    $ok.IsEnabled = $false
    [void]$buttons.Children.Add($cancel); [void]$buttons.Children.Add($ok)
    Set-DialogFrame -Dialog $d -Top (New-DialogHeading -Title 'Choose an OU' -Intro 'Open the tree, or type part of a name in the box to search. Accounts in the OUs under the one you choose are included.') -Body $grid -Footer $buttons

    # Build the tree: parents first (the list is sorted by path).
    $items = @{}
    $pick = @{ DN = $null }
    foreach ($ou in $Ous) {
        $node = New-Object System.Windows.Controls.TreeViewItem
        $node.Header = $ou.Name
        $node.Tag = $ou.DistinguishedName
        $node.Foreground = Get-Brush 'B.Text'
        $node.ToolTip = $ou.DistinguishedName
        $items[$ou.DistinguishedName.ToLowerInvariant()] = $node
        $parentKey = ([string]$ou.ParentDN).ToLowerInvariant()
        if ($items.ContainsKey($parentKey)) { [void]$items[$parentKey].Items.Add($node) } else { [void]$tree.Items.Add($node) }
        if ($Current -and $ou.DistinguishedName -ieq $Current) { $node.IsSelected = $true; $p = $node.Parent; while ($p -is [System.Windows.Controls.TreeViewItem]) { $p.IsExpanded = $true; $p = $p.Parent } }
    }
    foreach ($top in $tree.Items) { $top.IsExpanded = $true }
    $flat = @($Ous | ForEach-Object { New-Object PSObject -Property @{ Display = "$($_.Name)    ($((Get-MigOuSortKey $_.DistinguishedName) -replace '/', ' > '))"; DN = $_.DistinguishedName; Name = $_.Name } })

    $select = { param($dn) $pick.DN = $dn; $ok.IsEnabled = [bool]$dn; $pathText.Text = $(if ($dn) { $dn } else { '' }) }
    $tree.Add_SelectedItemChanged({ if ($tree.SelectedItem) { & $select ([string]$tree.SelectedItem.Tag) } })
    $list.Add_SelectionChanged({ if ($list.SelectedItem) { & $select ([string]$list.SelectedItem.DN) } })
    $search.Add_TextChanged({
            $q = $search.Text.Trim()
            if ($q) {
                $list.ItemsSource = @($flat | Where-Object { $_.Name -like "*$q*" -or $_.DN -like "*$q*" })
                $list.Visibility = 'Visible'; $tree.Visibility = 'Collapsed'
            }
            else { $list.Visibility = 'Collapsed'; $tree.Visibility = 'Visible' }
        })
    $cancel.Add_Click({ $d.DialogResult = $false })
    $ok.Add_Click({ $d.DialogResult = $true })
    $tree.Add_MouseDoubleClick({ if ($pick.DN) { $d.DialogResult = $true } })
    $list.Add_MouseDoubleClick({ if ($pick.DN) { $d.DialogResult = $true } })
    $d.Add_ContentRendered({ [void]$search.Focus() })
    if ($NoShow) { return $d }
    if ($d.ShowDialog()) { return $pick.DN }
    return $null
}

function New-CardList {
    # A list drawn as cards (the CardList style). Each row needs Title, Line, Badge and Tone:
    # see Set-CardRowText. It has ItemsSource, SelectedItem and the usual keys, like any list.
    $list = New-Object System.Windows.Controls.ListBox
    $list.Style = $window.FindResource('CardList')
    $list.ItemTemplate = $window.FindResource('CardRowContent')
    $list.SelectionMode = 'Single'
    return $list
}

function Set-CardRowText {
    # Gives a row what a card shows: a title, one line of details, and a badge with its colour
    # (Tone: good, bad, warn or '' for grey).
    param($Row, [string]$Title, [string]$Line, [string]$Badge, [string]$Tone)
    foreach ($pair in @(@('Title', $Title), @('Line', $Line), @('Badge', $Badge), @('Tone', $Tone))) {
        $Row | Add-Member -NotePropertyName $pair[0] -NotePropertyValue ([string]$pair[1]) -Force
    }
}

function Show-GroupPicker {
    # Search the directory's groups by name, logon name or email. Returns the chosen group (name or DN) or $null.
    # -NoShow returns the window, already searched, without opening it (window test).
    param([string]$Initial, [switch]$NoShow)
    $d = New-DialogWindow -Title 'Choose a group' -Width 720 -Height 600
    $grid = New-Object System.Windows.Controls.Grid
    foreach ($h in @('Auto', 'Auto', '*', 'Auto')) { $r = New-Object System.Windows.Controls.RowDefinition; $r.Height = $h; [void]$grid.RowDefinitions.Add($r) }
    $top = New-Object System.Windows.Controls.DockPanel
    $go = New-DialogButton 'Search' -Primary
    [System.Windows.Controls.DockPanel]::SetDock($go, 'Right')
    [void]$top.Children.Add($go)
    $search = New-Object System.Windows.Controls.TextBox
    $search.Text = $Initial
    $search.ToolTip = 'Part of the group name, logon name or email address. Leave blank to list groups.'
    [void]$top.Children.Add($search)
    [System.Windows.Controls.Grid]::SetRow($top, 0); [void]$grid.Children.Add($top)
    $info = New-Object System.Windows.Controls.TextBlock
    $info.Margin = '0,8,0,8'; $info.Foreground = Get-Brush 'B.Muted'
    [System.Windows.Controls.Grid]::SetRow($info, 1); [void]$grid.Children.Add($info)
    $dg = New-CardList
    $dg.Name = 'GroupList'
    [System.Windows.Controls.Grid]::SetRow($dg, 2); [void]$grid.Children.Add($dg)
    $buttons = New-Object System.Windows.Controls.StackPanel
    $buttons.Orientation = 'Horizontal'
    $cancel = New-DialogButton 'Cancel'
    $ok = New-DialogButton 'Use this group' -Primary
    $ok.IsEnabled = $false
    [void]$buttons.Children.Add($cancel); [void]$buttons.Children.Add($ok)
    Set-DialogFrame -Dialog $d -Top (New-DialogHeading -Title 'Choose a group' -Intro 'Search by part of the name, logon name or email address. Members of groups inside the one you choose are included.') -Body $grid -Footer $buttons

    $found = @{ Rows = @() }
    $runSearch = {
        try {
            $d.Cursor = [System.Windows.Input.Cursors]::Wait
            $rows = @(Find-SmtpMigrationGroups -Text $search.Text -Max 500)
            foreach ($r in $rows) {
                $sam = [string]$r.SamAccountName; $mail = [string]$r.Mail
                $line = @($(if ($sam) { "Logon name: $sam" }), $(if ($mail) { $mail })) | Where-Object { $_ }
                Set-CardRowText -Row $r -Title ([string]$r.Name) -Line ($line -join '     ') -Badge '' -Tone ''
            }
            $found.Rows = $rows
            $dg.ItemsSource = $rows
            $info.Text = $(if ($rows.Count -ge 500) { 'Showing the first 500 groups. Type more of the name to narrow it down.' } elseif ($rows.Count -eq 0) { 'No groups found.' } else { "$($rows.Count) group(s) found. Members of nested groups are included when you use a group." })
        }
        catch { $info.Text = "Search failed: $($_.Exception.Message)" }
        finally { $d.Cursor = $null }
    }
    $go.Add_Click($runSearch)
    $go.IsDefault = $true
    $dg.Add_SelectionChanged({ $ok.IsEnabled = $null -ne $dg.SelectedItem })
    $cancel.Add_Click({ $d.DialogResult = $false })
    $ok.Add_Click({ $d.DialogResult = $true })
    $dg.Add_MouseDoubleClick({ if ($dg.SelectedItem) { $d.DialogResult = $true } })
    $d.Add_ContentRendered({ & $runSearch; [void]$search.Focus() })
    if ($NoShow) { & $runSearch; return $d }
    if ($d.ShowDialog() -and $dg.SelectedItem) {
        $g = $dg.SelectedItem
        # A name is easier to read; use the full DN only if the name is not unique.
        $same = @($found.Rows | Where-Object { $_.Name -ieq $g.Name }).Count
        if ($same -gt 1) { return $g.DistinguishedName }
        return $g.Name
    }
    return $null
}

# -----------------------------------------------------------------------------
# Domains found in the directory
# -----------------------------------------------------------------------------

function Set-PickItems {
    param($Combo, [string[]]$Items)
    $Combo.Items.Clear()
    foreach ($i in $Items) { [void]$Combo.Items.Add($i) }
    $Combo.SelectedIndex = -1
    $Combo.IsEnabled = $Items.Count -gt 0
}

# -----------------------------------------------------------------------------
# Domains found card: labelled rows of selectable domain chips, copy buttons
# -----------------------------------------------------------------------------

$script:DomainCopyText = ''

$script:ClipboardHook = $null     # window test: a script block used instead of the real clipboard
$script:ClipboardError = ''
$script:LastCopyOk = $false

function Set-ClipboardText([string]$Text) {
    # Another program (a clipboard manager, a remote desktop session) often holds the
    # clipboard for a moment, so try several times before giving up.
    $script:ClipboardError = ''
    for ($try = 1; $try -le 4; $try++) {
        try {
            if ($script:ClipboardHook) { & $script:ClipboardHook $Text | Out-Null }
            else { [System.Windows.Forms.Clipboard]::SetDataObject($Text, $true, 5, 40) }
            return $true
        }
        catch {
            $script:ClipboardError = $_.Exception.Message
            if ($try -lt 4) { Start-Sleep -Milliseconds 60 }
        }
    }
    return $false
}

function Copy-TextToClipboard([string]$Text, [string]$What) {
    $script:LastCopyOk = [bool](Set-ClipboardText $Text)
    if ($script:LastCopyOk) {
        Set-Status "Copied $What." 100
        if (-not $SmokeTest) {
            # The line clears itself, so an old "Copied" is not mistaken for the latest click.
            $t = New-Object System.Windows.Threading.DispatcherTimer
            $t.Interval = [TimeSpan]::FromSeconds(6)
            $t.Tag = "Copied $What."
            $t.Add_Tick({ param($src, $e) $src.Stop(); if ([string]$ui.StatusText.Text -eq [string]$src.Tag) { $ui.StatusText.Text = '' } })
            $t.Start()
        }
    }
    else { Set-Status "Could not copy $What because another program is using the clipboard. Try again." 0 }
}

function New-DomainChip([string]$Text, [string]$Badge, [switch]$OldTextBox) {
    $chip = New-Object System.Windows.Controls.Border
    $chip.CornerRadius = New-Object System.Windows.CornerRadius 12
    $chip.BorderThickness = New-Object System.Windows.Thickness 1
    $chip.Padding = New-Object System.Windows.Thickness 10, 3, $(if ($Badge) { 4 } else { 10 }), 3
    $chip.Margin = New-Object System.Windows.Thickness 0, 0, 6, 6
    $chip.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'B.Surface2')
    $chip.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'B.Line')
    $panel = New-Object System.Windows.Controls.StackPanel
    $panel.Orientation = 'Horizontal'
    # Plain text, not a text box. Up to 1.1.3 this was a read-only TextBox: it took hold of the
    # mouse on the first click and never let go once its text changed to "Copied", so every
    # later click, on any chip, went to the first one. -OldTextBox builds that old kind, only
    # so the window test can show that its real mouse clicks would catch the fault.
    if ($OldTextBox) {
        $box = New-Object System.Windows.Controls.TextBox
        $box.Style = New-Object System.Windows.Style ([System.Windows.Controls.TextBox])
        $box.IsReadOnly = $true
        $box.BorderThickness = New-Object System.Windows.Thickness 0
        $box.Background = [System.Windows.Media.Brushes]::Transparent
        $box.Padding = New-Object System.Windows.Thickness 0
    }
    else { $box = New-Object System.Windows.Controls.TextBlock }
    $box.Text = $Text
    $box.VerticalAlignment = 'Center'
    $box.FontFamily = New-Object System.Windows.Media.FontFamily 'Consolas, Segoe UI'
    $box.SetResourceReference([System.Windows.Documents.TextElement]::ForegroundProperty, 'B.Text')
    [void]$panel.Children.Add($box)
    if ($Badge) {
        $b = New-Object System.Windows.Controls.Border
        $b.CornerRadius = New-Object System.Windows.CornerRadius 9
        $b.Padding = New-Object System.Windows.Thickness 7, 0, 7, 1
        $b.Margin = New-Object System.Windows.Thickness 8, 0, 0, 0
        $b.VerticalAlignment = 'Center'
        $b.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'B.AccentSoft')
        $t = New-Object System.Windows.Controls.TextBlock
        $t.Text = $Badge
        $t.FontSize = 11
        $t.FontWeight = 'SemiBold'
        $t.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'B.AccentText')
        $b.Child = $t
        $b.ToolTip = "$Badge account(s) use this domain"
        [void]$panel.Children.Add($b)
    }
    $chip.Child = $panel
    # Click anywhere on the chip to copy its value; it says "Copied" for a moment.
    $chip.Tag = $Text
    $chip.ToolTip = 'Click to copy'
    $chip.Cursor = [System.Windows.Input.Cursors]::Hand
    $box.Cursor = [System.Windows.Input.Cursors]::Hand
    $chip.Add_PreviewMouseLeftButtonUp({ param($src, $e); Invoke-DomainChipCopy $src })
    if (-not $OldTextBox) {
        # Nothing inside the chip may keep the mouse after a click.
        $chip.Add_MouseLeftButtonUp({ param($src, $e) if ([System.Windows.Input.Mouse]::Captured) { [void][System.Windows.Input.Mouse]::Capture($null) } })
    }
    return $chip
}

$script:ChipShown = $null       # the one chip that currently says "Copied" or "Couldn't copy"
$script:ChipTimer = $null
$script:ChipCopiedMs = 1500

function Reset-DomainChip {
    # Puts the chip that shows "Copied" back to its domain name.
    if ($script:ChipTimer) { $script:ChipTimer.Stop() }
    $chip = $script:ChipShown
    $script:ChipShown = $null
    if ($null -eq $chip) { return }
    try {
        $label = $chip.Child.Children[0]
        $label.Text = [string]$chip.Tag
        $label.MinWidth = 0
        $label.SetResourceReference([System.Windows.Documents.TextElement]::ForegroundProperty, 'B.Text')
        $chip.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'B.Line')
    }
    catch { }
}

function Invoke-DomainChipCopy($Chip) {
    # Only ever one chip shows the result: the one just clicked.
    Reset-DomainChip
    $value = [string]$Chip.Tag
    $label = $Chip.Child.Children[0]
    $label.MinWidth = $label.ActualWidth       # keep the chip from shrinking
    Copy-TextToClipboard $value "'$value'"
    $brush = $(if ($script:LastCopyOk) { 'B.Green' } else { 'B.Amber' })
    $label.Text = $(if ($script:LastCopyOk) { ([string][char]0x2713) + ' Copied' } else { "Couldn't copy" })
    $Chip.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, $brush)
    $label.SetResourceReference([System.Windows.Documents.TextElement]::ForegroundProperty, $brush)
    $script:ChipShown = $Chip
    if ($null -eq $script:ChipTimer) {
        $script:ChipTimer = New-Object System.Windows.Threading.DispatcherTimer
        $script:ChipTimer.Add_Tick({ Reset-DomainChip })
    }
    $script:ChipTimer.Stop()
    $script:ChipTimer.Interval = [TimeSpan]::FromMilliseconds($script:ChipCopiedMs)
    $script:ChipTimer.Start()
}

function Wait-UiMilliseconds([int]$Milliseconds) {
    # Lets the window keep working (timers, drawing) for a moment. Used by the window test.
    $frame = New-Object System.Windows.Threading.DispatcherFrame
    $t = New-Object System.Windows.Threading.DispatcherTimer
    $t.Interval = [TimeSpan]::FromMilliseconds($Milliseconds)
    $t.Tag = $frame
    $t.Add_Tick({ param($src, $e) $src.Stop(); $src.Tag.Continue = $false })
    $t.Start()
    [System.Windows.Threading.Dispatcher]::PushFrame($frame)
}

function Add-DomainInfoRow([string]$Label, [object[]]$Chips, [string]$CopyText, [string]$Empty = 'none found') {
    $grid = $ui.DomainInfoGrid
    $row = $grid.RowDefinitions.Count
    $def = New-Object System.Windows.Controls.RowDefinition
    $def.Height = [System.Windows.GridLength]::Auto
    $grid.RowDefinitions.Add($def)

    $caption = New-Object System.Windows.Controls.TextBlock
    $caption.Text = $Label
    $caption.FontWeight = 'SemiBold'
    $caption.Margin = New-Object System.Windows.Thickness 0, 5, 16, 6
    $caption.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'B.Muted')
    [System.Windows.Controls.Grid]::SetRow($caption, $row)
    [void]$grid.Children.Add($caption)

    $wrap = New-Object System.Windows.Controls.WrapPanel
    if (@($Chips).Count) { foreach ($c in $Chips) { [void]$wrap.Children.Add($c) } }
    else {
        $none = New-Object System.Windows.Controls.TextBlock
        $none.Text = $Empty
        $none.FontStyle = 'Italic'
        $none.Margin = New-Object System.Windows.Thickness 0, 5, 0, 6
        $none.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'B.Muted')
        [void]$wrap.Children.Add($none)
    }
    [System.Windows.Controls.Grid]::SetRow($wrap, $row)
    [System.Windows.Controls.Grid]::SetColumn($wrap, 1)
    [void]$grid.Children.Add($wrap)

    if ($CopyText) {
        $btn = New-Object System.Windows.Controls.Button
        $btn.Content = 'Copy'
        $btn.Style = $window.FindResource('Quiet')
        $btn.Margin = New-Object System.Windows.Thickness 6, 0, 0, 6
        $btn.VerticalAlignment = 'Center'
        $btn.ToolTip = "Copy $($Label.ToLowerInvariant())"
        $btn.Tag = @{ Text = $CopyText; What = $Label.ToLowerInvariant() }
        $btn.Add_Click({ param($src, $e); Copy-TextToClipboard $src.Tag.Text $src.Tag.What })
        # Right after the domains, not at the far edge of a wide window.
        [void]$wrap.Children.Add($btn)
    }
}

function Clear-DomainInfoCard([string]$Message) {
    $ui.DomainInfoGrid.Children.Clear()
    $ui.DomainInfoGrid.RowDefinitions.Clear()
    $ui.DomainInfoGrid.Visibility = 'Collapsed'
    $ui.SuffixStatus.Visibility = 'Collapsed'
    $ui.DomainInfoText.Text = $Message
    $ui.DomainInfoText.Visibility = 'Visible'
    $ui.CopyDomainsButton.IsEnabled = $false
    $script:DomainCopyText = ''
}

function Get-DomainInfoLines($Info) {
    $mail = @($Info.MailDomains | ForEach-Object { "$($_.Domain) ($($_.Accounts))" })
    $lines = @(
        "Domain: $($Info.DomainName)",
        "Sign-in (UPN) suffixes: $(@($Info.UpnSuffixes) -join ', ')",
        "Email domains on accounts: $(if ($mail.Count) { $mail -join ', ' } else { 'none found' })"
    )
    if (@($Info.AcceptedDomains).Count -gt 0) { $lines += "Exchange accepted domains: $(@($Info.AcceptedDomains) -join ', ')" }
    $lines += $(if ($Info.CanAddUpnSuffix) { 'This account can add sign-in suffixes.' } else { 'This account cannot add sign-in suffixes (needs Enterprise Admins).' })
    return $lines
}

function Show-DomainInfoCard($Info) {
    Clear-DomainInfoCard ''
    $ui.DomainInfoText.Visibility = 'Collapsed'
    $ui.DomainInfoGrid.Visibility = 'Visible'
    Add-DomainInfoRow 'Active Directory domain' @(New-DomainChip ([string]$Info.DomainName) '') ([string]$Info.DomainName)
    $suffixes = @($Info.UpnSuffixes | Where-Object { $_ })
    Add-DomainInfoRow 'Sign-in (UPN) suffixes' @($suffixes | ForEach-Object { New-DomainChip $_ '' }) ($suffixes -join "`r`n")
    $mail = @($Info.MailDomains | Where-Object { $_ })
    Add-DomainInfoRow 'Email domains in use' @($mail | ForEach-Object { New-DomainChip ([string]$_.Domain) ([string]$_.Accounts) }) (@($mail | ForEach-Object { "$($_.Domain)`t$($_.Accounts)" }) -join "`r`n")
    $accepted = @($Info.AcceptedDomains | Where-Object { $_ })
    if ($accepted.Count) { Add-DomainInfoRow 'Exchange accepted domains' @($accepted | ForEach-Object { New-DomainChip $_ '' }) ($accepted -join "`r`n") }

    $ok = [bool]$Info.CanAddUpnSuffix
    $ui.SuffixStatus.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, $(if ($ok) { 'B.GreenSoft' } else { 'B.AmberSoft' }))
    $ui.SuffixStatusDot.SetResourceReference([System.Windows.Shapes.Shape]::FillProperty, $(if ($ok) { 'B.Green' } else { 'B.Amber' }))
    $ui.SuffixStatusText.Text = $(if ($ok) { 'This account can add sign-in suffixes' } else { 'This account cannot add sign-in suffixes (needs an Enterprise Admin)' })
    $ui.SuffixStatus.Visibility = 'Visible'
    $script:DomainCopyText = (Get-DomainInfoLines $Info) -join "`r`n"
    $ui.CopyDomainsButton.IsEnabled = $true
}

function Update-DomainInfo {
    $state.DomainInfo = $null
    try { $state.DomainInfo = Get-SmtpMigrationDomainInfo }
    catch { Clear-DomainInfoCard "Could not read the domains: $($_.Exception.Message)"; Update-UpnSuffixNote; return }
    $i = $state.DomainInfo
    Show-DomainInfoCard $i
    Set-PickItems $ui.OldDomainPick ([string[]]@($i.MailDomains | ForEach-Object { $_.Domain }))
    $newChoices = New-Object System.Collections.Generic.List[string]
    foreach ($d in @($i.UpnSuffixes) + @($i.AcceptedDomains)) { if ($d -and -not $newChoices.Contains($d) -and $d -notlike '*.local') { $newChoices.Add($d) } }
    Set-PickItems $ui.NewDomainPick ([string[]]$newChoices)
    if (-not $ui.OldDomainBox.Text.Trim() -and $i.SuggestedOldDomain -and -not (Test-RoutingChange)) {
        $ui.OldDomainBox.Text = $i.SuggestedOldDomain
        Write-Log "Old domain filled in from the directory: $($i.SuggestedOldDomain) (most used email domain). Change it if that's not right."
    }
    $ui.RefreshDomainsButton.IsEnabled = $true
    Update-UpnSuffixNote
}

function Update-UpnSuffixNote {
    $show = $false
    $new = $ui.NewDomainBox.Text.Trim().ToLowerInvariant()
    if ($state.DomainInfo -and $new -and (Get-Directory) -eq 'AD' -and -not (Test-RoutingChange) -and (Test-MigUpnSuffixText $new)) {
        if (-not (@($state.DomainInfo.UpnSuffixes) -contains $new)) {
            $show = $true
            $needed = [bool]$ui.ChangeUpnRadio.IsChecked -or [bool]$ui.UpdateUpnBox.IsChecked
            $ui.UpnSuffixText.Text = "$new is not a sign-in (UPN) suffix in this forest yet. " + $(if ($needed) { 'It is needed before sign-in names can use it.' } else { 'Only needed if you also change sign-in names.' })
            $ui.AddUpnSuffixButton.IsEnabled = -not $state.Busy
        }
    }
    $ui.UpnSuffixNote.Visibility = $(if ($show) { 'Visible' } else { 'Collapsed' })
}

# -----------------------------------------------------------------------------
# Sample CSV
# -----------------------------------------------------------------------------

$script:SampleCsv = @'
Username,EmailAddress,GroupName,NewEmailAddress,Migrate,Notes
jsmith,,,,Yes,Logon name: the person's current address moves to the new domain
,alice.doe@old.example.com,,,Yes,Current email address works too
,,Sales Team,,Yes,A mail-enabled group (by name)
bwalker,,,ben.walker@new.example.org,Yes,Optional: give this person a specific new address
ckerr,,,,No,Migrate = No leaves the row out without deleting it
'@

# -----------------------------------------------------------------------------
# App updates: drawing (one set of functions for the notice, the settings card
# and the install dialog, so they always agree; see AGENTS.md)
# -----------------------------------------------------------------------------

$upd = @{
    State = 'Idle'; Release = $null; Error = ''; ErrorKind = ''; Done = 0L; Total = 0L; Staged = ''; ShaText = ''
    CheckJob = $null; DownloadJob = $null; Sync = $null; NotesExpanded = $false; AllNotesExpanded = $false; Manual = $false
}
$script:ReduceMotion = -not [System.Windows.SystemParameters]::ClientAreaAnimation

function New-TextBlock {
    param([string]$Text, [double]$Size = 13, [string]$Brush = 'B.Text', [switch]$Bold, [switch]$SemiBold, [string]$Margin = '0')
    $t = New-Object System.Windows.Controls.TextBlock
    $t.Text = $Text; $t.FontSize = $Size; $t.Foreground = Get-Brush $Brush; $t.TextWrapping = 'Wrap'; $t.Margin = $Margin
    if ($Bold) { $t.FontWeight = 'Bold' } elseif ($SemiBold) { $t.FontWeight = 'SemiBold' }
    return $t
}

function New-VersionTag {
    param([string]$Text, [switch]$New, [switch]$Muted)
    $b = New-Object System.Windows.Controls.Border
    $b.CornerRadius = 6; $b.BorderThickness = 1; $b.Padding = '6,1'; $b.Margin = '0,0,6,0'; $b.VerticalAlignment = 'Center'
    $b.BorderBrush = Get-Brush $(if ($New) { 'B.Accent' } else { 'B.Line' })
    $b.Background = Get-Brush $(if ($New) { 'B.AccentSoft' } else { 'B.Surface' })
    $t = New-TextBlock $Text 12 $(if ($New) { 'B.AccentText' } elseif ($Muted) { 'B.Muted' } else { 'B.Text' })
    [System.Windows.Documents.Typography]::SetNumeralAlignment($t, 'Tabular')
    $b.Child = $t
    return $b
}

function New-VersionTags {
    param([switch]$WithSize)
    $p = New-Object System.Windows.Controls.WrapPanel
    $installed = $AppVersion
    $latest = $(if ($upd.Release) { $upd.Release.Version } else { '' })
    if ($latest -and (Compare-AppVersion $latest $installed) -ne 0) {
        [void]$p.Children.Add((New-VersionTag $installed))
        [void]$p.Children.Add((New-TextBlock ([string][char]0x2192) 13 'B.Muted' -Margin '0,0,6,0'))
        [void]$p.Children.Add((New-VersionTag $latest -New))
    }
    else { [void]$p.Children.Add((New-VersionTag "Installed $installed")) }
    if ($WithSize -and $upd.Release -and $upd.Release.AssetSize -gt 0 -and $latest -and (Compare-AppVersion $latest $installed) -gt 0) {
        [void]$p.Children.Add((New-VersionTag (Format-AppSize $upd.Release.AssetSize) -Muted))
    }
    return $p
}

function Add-ReleaseNoteInlines {
    # Plain text runs only (bold and inline code); release notes can never inject markup.
    param($TextBlock, [object[]]$Segments)
    foreach ($seg in $Segments) {
        $run = New-Object System.Windows.Documents.Run ([string]$seg.Text)
        if ($seg.Bold) { $run.FontWeight = 'SemiBold' }
        if ($seg.Code) { $run.FontFamily = 'Consolas'; $run.Background = Get-Brush 'B.Surface2' }
        [void]$TextBlock.Inlines.Add($run)
    }
}

function New-ReleaseNoteBlocks {
    param([object[]]$Blocks)
    $panel = New-Object System.Windows.Controls.StackPanel
    foreach ($b in $Blocks) {
        $t = New-Object System.Windows.Controls.TextBlock
        $t.TextWrapping = 'Wrap'; $t.Foreground = Get-Brush 'B.Text'; $t.Margin = '0,2,0,2'
        if ($b.Kind -eq 'Heading') { $t.FontSize = 11; $t.FontWeight = 'SemiBold'; $t.Foreground = Get-Brush 'B.Muted'; $t.Margin = '0,8,0,2'; Add-ReleaseNoteInlines $t $b.Segments }
        elseif ($b.Kind -eq 'Bullet') {
            [void]$t.Inlines.Add((New-Object System.Windows.Documents.Run ([string][char]0x2022 + '  ')))
            Add-ReleaseNoteInlines $t $b.Segments
        }
        else { Add-ReleaseNoteInlines $t $b.Segments }
        [void]$panel.Children.Add($t)
    }
    return $panel
}

function New-WhatsNewCard {
    param([switch]$Full)
    if (-not $upd.Release -or -not $upd.Release.Notes) { return $null }
    $outer = New-Object System.Windows.Controls.Border
    $outer.CornerRadius = 8; $outer.BorderThickness = '3,1,1,1'; $outer.BorderBrush = Get-Brush 'B.Line'; $outer.Background = Get-Brush 'B.Surface2'; $outer.Padding = '12,10'; $outer.Margin = '0,10,0,0'
    # The 3 px accent bar on the left.
    $outer.BorderBrush = Get-Brush 'B.Line'
    $bar = New-Object System.Windows.Controls.Grid
    $c1 = New-Object System.Windows.Controls.ColumnDefinition; $c1.Width = '3'
    $c2 = New-Object System.Windows.Controls.ColumnDefinition
    [void]$bar.ColumnDefinitions.Add($c1); [void]$bar.ColumnDefinitions.Add($c2)
    $accent = New-Object System.Windows.Shapes.Rectangle
    $accent.Fill = Get-Brush 'B.Accent'; $accent.Margin = '-12,-10,0,-10'; $accent.RadiusX = 2; $accent.RadiusY = 2
    [void]$bar.Children.Add($accent)
    $outer.BorderThickness = 1
    $stack = New-Object System.Windows.Controls.StackPanel
    $stack.Margin = '6,0,0,0'
    [System.Windows.Controls.Grid]::SetColumn($stack, 1)
    [void]$bar.Children.Add($stack)
    $outer.Child = $bar

    $head = New-Object System.Windows.Controls.DockPanel
    $tags = New-VersionTags
    [System.Windows.Controls.DockPanel]::SetDock($tags, 'Right')
    [void]$head.Children.Add($tags)
    [void]$head.Children.Add((New-TextBlock "What's new" 13 -SemiBold))
    [void]$stack.Children.Add($head)

    $h = Get-AppReleaseHighlights -Markdown $upd.Release.Notes -Max 4
    if ($Full) { [void]$stack.Children.Add((New-ReleaseNoteBlocks @($h.All))); return $outer }
    [void]$stack.Children.Add((New-ReleaseNoteBlocks @($h.Items)))
    if ($h.HasMore) {
        $exp = New-Object System.Windows.Controls.Expander
        $exp.Header = 'All release notes'; $exp.Foreground = Get-Brush 'B.AccentText'; $exp.Margin = '0,6,0,0'
        $exp.IsExpanded = [bool]$upd.AllNotesExpanded
        $exp.Content = New-ReleaseNoteBlocks @($h.All)
        $exp.Add_Expanded({ $upd.AllNotesExpanded = $true })
        $exp.Add_Collapsed({ $upd.AllNotesExpanded = $false })
        [void]$stack.Children.Add($exp)
    }
    return $outer
}

function New-DownloadBar {
    $panel = New-Object System.Windows.Controls.StackPanel
    $panel.Margin = '0,12,0,0'
    $verifying = $upd.State -eq 'Verifying'
    $total = [Math]::Max(1, $upd.Total)
    $pct = [int][Math]::Min(100, [Math]::Floor(($upd.Done * 100.0) / $total))
    if ($verifying) { $pct = 100 }
    $labels = New-Object System.Windows.Controls.DockPanel
    $right = New-TextBlock "$pct%" 12 -Bold
    [System.Windows.Documents.Typography]::SetNumeralAlignment($right, 'Tabular')
    [System.Windows.Controls.DockPanel]::SetDock($right, 'Right')
    [void]$labels.Children.Add($right)
    $left = New-TextBlock $(if ($verifying) { 'Verifying download' } else { "$(Format-AppSize $upd.Done) of $(Format-AppSize $upd.Total)" }) 12 'B.Muted'
    [System.Windows.Documents.Typography]::SetNumeralAlignment($left, 'Tabular')
    [void]$labels.Children.Add($left)
    [void]$panel.Children.Add($labels)
    $bar = New-Object System.Windows.Controls.ProgressBar
    $bar.Minimum = 0; $bar.Maximum = 100; $bar.Value = $pct; $bar.Height = 9; $bar.Margin = '0,4,0,4'
    $bar.Background = Get-Brush 'B.Line'
    $bar.Foreground = Get-Brush $(if ($verifying) { 'B.Green' } else { 'B.Accent' })
    [System.Windows.Automation.AutomationProperties]::SetName($bar, 'Update download progress')
    $bar.Name = 'UpdateProgress'
    [void]$panel.Children.Add($bar)
    $note = New-Object System.Windows.Controls.TextBlock
    $note.TextWrapping = 'Wrap'; $note.FontSize = 12; $note.Foreground = Get-Brush 'B.Muted'
    $check = New-Object System.Windows.Documents.Run ([string][char]0x2713 + ' ')
    $check.Foreground = Get-Brush 'B.Green'; $check.FontWeight = 'Bold'
    [void]$note.Inlines.Add($check)
    [void]$note.Inlines.Add((New-Object System.Windows.Documents.Run "Checked against the release's SHA-256 digest before it can be installed."))
    [void]$panel.Children.Add($note)
    return $panel
}

function Get-AppUpdateText {
    # Title and next-step sentence for the current state.
    switch ($upd.State) {
        'Checking' { return @('Checking for updates', 'Looking for a newer version.') }
        'Available' { return @('Update available', 'Download now and choose when to restart.') }
        'Downloading' { return @('Downloading update', 'You can keep working while it downloads.') }
        'Verifying' { return @('Verifying update', 'Checking the download before it can be installed.') }
        'Ready' { return @('Ready to install', 'Review the update, then restart when you are ready.') }
        'Installing' { return @('Installing update', 'The app will close, install the update and reopen.') }
        'UpToDate' { return @('You are up to date', "Last checked $(Get-AppLocalTime $script:AppSettings.LastSuccessUtc).") }
        'Error' { return @('Update needs attention', $upd.Error) }
    }
    return @('App updates', $(if ($script:AppSettings.AutoCheck) { 'Checks automatically when the app starts and every few minutes.' } else { 'Automatic checks are off. Use Check for updates.' }))
}

function Get-AppLocalTime {
    param([string]$Utc)
    $t = [datetime]::MinValue
    if ($Utc -and [datetime]::TryParse($Utc, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]'AdjustToUniversal,AssumeUniversal', [ref]$t)) { return $t.ToLocalTime().ToString('g') }
    return 'never'
}

function New-AppUpdateCard {
    param([ValidateSet('Notice', 'Settings')][string]$Variant)
    $card = New-Object System.Windows.Controls.Border
    $card.CornerRadius = 12
    $card.Background = Get-Brush 'B.Surface'
    $card.BorderBrush = Get-Brush 'B.Line'
    $topBrush = $(if ($upd.State -eq 'Ready' -or $upd.State -eq 'UpToDate') { 'B.Green' } elseif ($upd.State -eq 'Error') { 'B.Red' } else { 'B.Accent' })
    $card.BorderThickness = $(if ($Variant -eq 'Notice') { '1,3,1,1' } else { '1' })
    if ($Variant -eq 'Notice') {
        $card.BorderBrush = Get-Brush $topBrush
        $shadow = New-Object System.Windows.Media.Effects.DropShadowEffect
        $shadow.BlurRadius = 18; $shadow.ShadowDepth = 3; $shadow.Opacity = 0.22; $shadow.Direction = 270
        $card.Effect = $shadow
    }
    $card.Padding = '16,14'
    $stack = New-Object System.Windows.Controls.StackPanel
    $card.Child = $stack

    # Header: icon tile, app-name kicker, state title.
    $head = New-Object System.Windows.Controls.DockPanel
    $tile = New-Object System.Windows.Controls.Border
    $tile.Width = 40; $tile.Height = 40; $tile.CornerRadius = 10; $tile.Margin = '0,0,12,0'; $tile.VerticalAlignment = 'Top'
    $tileSoft = $(if ($topBrush -eq 'B.Green') { 'B.GreenSoft' } elseif ($topBrush -eq 'B.Red') { 'B.RedSoft' } else { 'B.AccentSoft' })
    $tile.Background = Get-Brush $tileSoft
    $glyphChar = switch ($upd.State) { 'Ready' { 0x2713 } 'UpToDate' { 0x2713 } 'Error' { 0x0021 } 'Checking' { 0x21BB } 'Installing' { 0x21BB } default { 0x2193 } }
    $glyph = New-TextBlock ([string][char]$glyphChar) 18 $topBrush -Bold
    $glyph.HorizontalAlignment = 'Center'; $glyph.VerticalAlignment = 'Center'; $glyph.TextAlignment = 'Center'
    if (($upd.State -eq 'Checking' -or $upd.State -eq 'Installing') -and -not $script:ReduceMotion) {
        $glyph.RenderTransformOrigin = '0.5,0.5'
        $rot = New-Object System.Windows.Media.RotateTransform
        $glyph.RenderTransform = $rot
        $anim = New-Object System.Windows.Media.Animation.DoubleAnimation(0, 360, (New-Object System.Windows.Duration ([TimeSpan]::FromSeconds(1.6))))
        $anim.RepeatBehavior = [System.Windows.Media.Animation.RepeatBehavior]::Forever
        $rot.BeginAnimation([System.Windows.Media.RotateTransform]::AngleProperty, $anim)
    }
    $tile.Child = $glyph
    [System.Windows.Controls.DockPanel]::SetDock($tile, 'Left')
    [void]$head.Children.Add($tile)
    $titles = New-Object System.Windows.Controls.StackPanel
    $text = Get-AppUpdateText
    [void]$titles.Children.Add((New-TextBlock 'SMTP Migration Utility' 11 'B.Muted'))
    $title = New-TextBlock $text[0] 16 -SemiBold
    [System.Windows.Automation.AutomationProperties]::SetName($title, $text[0])
    $title.Name = 'UpdateStatus'
    [void]$titles.Children.Add($title)
    [void]$titles.Children.Add((New-TextBlock $text[1] 13 'B.Muted' -Margin '0,2,0,0'))
    [void]$head.Children.Add($titles)
    [void]$stack.Children.Add($head)

    $tagsRow = New-VersionTags -WithSize
    $tagsRow.Margin = '52,10,0,0'
    [void]$stack.Children.Add($tagsRow)

    if (@('Available', 'Downloading', 'Verifying', 'Ready') -contains $upd.State -or ($upd.State -eq 'Error' -and $upd.ErrorKind -eq 'download')) {
        if ($Variant -eq 'Notice') {
            # The notice stays compact: the full notes are in Settings (Details) and in the
            # install review window, so here one line says how much is new.
            $changes = 0
            try { $changes = @([string]$upd.Release.Notes -split "`r?`n" | Where-Object { $_ -match '^\s*[-*]\s+\S' }).Count } catch { }
            $line = $(if ($changes -gt 0) { "$changes change(s) in this version. Details shows what is new." } else { 'Details shows what is new.' })
            $summary = New-TextBlock $line 12 'B.Muted' -Margin '52,8,0,0'
            $summary.Name = 'UpdateSummary'
            [void]$stack.Children.Add($summary)
        }
        else {
            $wn = New-WhatsNewCard
            if ($wn) { [void]$stack.Children.Add($wn) }
        }
    }
    if ($upd.State -eq 'Downloading' -or $upd.State -eq 'Verifying') { [void]$stack.Children.Add((New-DownloadBar)) }

    # Actions.
    $actions = New-Object System.Windows.Controls.WrapPanel
    $actions.Margin = '0,14,0,0'
    $primary = $null
    if (-not $LauncherPath -and @('Available', 'Ready') -contains $upd.State) {
        $primary = New-DialogButton 'Open download page' -Primary; $primary.Tag = 'open-page'
    }
    else {
        switch ($upd.State) {
            'Available' { $primary = New-DialogButton ([string][char]0x2193 + '  Download update') -Primary; $primary.Tag = 'download' }
            'Downloading' { $primary = New-DialogButton 'Downloading...' -Primary; $primary.Tag = 'downloading'; $primary.IsEnabled = $false }
            'Verifying' { $primary = New-DialogButton 'Verifying...' -Primary; $primary.Tag = 'downloading'; $primary.IsEnabled = $false }
            'Ready' { $primary = New-DialogButton ([string][char]0x21BB + '  Review and restart') -Primary; $primary.Tag = 'review' }
            'Error' { if ($upd.ErrorKind -eq 'download' -and $upd.Release) { $primary = New-DialogButton 'Retry download' -Primary; $primary.Tag = 'download' } }
        }
    }
    if ($primary) { $primary.Margin = '0,0,8,0'; [void]$actions.Children.Add($primary) }
    if ($Variant -eq 'Notice') {
        $details = New-DialogButton 'Details'; $details.Style = $window.Resources['Quiet']; $details.Tag = 'details'; $details.Margin = '0'
        [void]$actions.Children.Add($details)
        if ($upd.State -ne 'Downloading' -and $upd.State -ne 'Verifying') {
            $later = New-DialogButton 'Later'; $later.Style = $window.Resources['Quiet']; $later.Tag = 'later'; $later.Margin = '0'
            [void]$actions.Children.Add($later)
        }
    }
    foreach ($b in $actions.Children) { $b.Add_Click({ param($sender, $e) Invoke-AppUpdateAction ([string]$sender.Tag) }) }
    if ($actions.Children.Count -gt 0) { [void]$stack.Children.Add($actions) }
    return $card
}

function Test-AppUpdateNoticeVisible {
    if ($upd.State -eq 'Installing') { return $false }
    if (-not $upd.Release) { return $false }
    # Settings shows the same card in its App updates section.
    if ($ui.SettingsTab.IsSelected) { return $false }
    if ($script:AppSettings.PostponedVersion -and $script:AppSettings.PostponedVersion -eq $upd.Release.Version -and $upd.State -ne 'Downloading' -and $upd.State -ne 'Verifying') { return $false }
    if (@('Available', 'Downloading', 'Verifying', 'Ready') -contains $upd.State) { return $true }
    return ($upd.State -eq 'Error' -and $upd.ErrorKind -eq 'download')
}

function Update-AppUpdateViews {
    # Re-draws the notice and the settings card without moving keyboard focus.
    if (-not $ui -or -not $ui.ContainsKey('UpdateNoticeHost')) { return }
    $focusTag = $null; $focusHost = $null
    $focused = [System.Windows.Input.Keyboard]::FocusedElement
    if ($focused -is [System.Windows.Controls.Button] -and $focused.Tag) {
        $p = $focused
        while ($p -and $p -ne $ui.UpdateNoticeHost -and $p -ne $ui.SettingsUpdateHost) { $p = [System.Windows.Media.VisualTreeHelper]::GetParent($p) }
        if ($p) { $focusTag = [string]$focused.Tag; $focusHost = $p }
    }
    $ui.SettingsUpdateHost.Content = New-AppUpdateCard -Variant Settings
    if (Test-AppUpdateNoticeVisible) {
        $ui.UpdateNoticeHost.Content = New-AppUpdateCard -Variant Notice
        $ui.UpdateNoticeHost.Visibility = 'Visible'
    }
    else { $ui.UpdateNoticeHost.Visibility = 'Collapsed'; $ui.UpdateNoticeHost.Content = $null }
    $ui.UpdateInfoText.Text = (@(
            "Installed version: $AppVersion",
            "Last check: $(Get-AppLocalTime $script:AppSettings.LastCheckUtc)",
            "Next automatic check: $(if ($script:AppSettings.AutoCheck) { 'within 5 minutes while the app is open' } else { 'off' })",
            "Updates come only from github.com/$($script:AppRepo) over HTTPS. A download is installed only if it matches the release's SHA-256 digest, is this app at the expected version and, when this copy is signed, carries the same publisher signature. Nothing is downloaded or restarted until you choose to.",
            "The previous version is kept in $DataRoot\rollback for recovery."
        ) -join "`r`n")
    $ui.CheckUpdatesButton.IsEnabled = -not (@('Checking', 'Downloading', 'Verifying', 'Installing') -contains $upd.State)
    if ($focusTag) {
        # Keep the keyboard focus on the same button after the card is re-drawn.
        $script:PendingFocusTag = $focusTag
        $window.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Input, [action] {
                foreach ($h in @($ui.UpdateNoticeHost, $ui.SettingsUpdateHost)) {
                    $btn = Find-TaggedButton $h $script:PendingFocusTag
                    if ($btn -and $btn.IsEnabled) { [void]$btn.Focus(); break }
                }
            }) | Out-Null
    }
}

function Find-TaggedButton {
    param($Root, [string]$Tag)
    if ($null -eq $Root) { return $null }
    if ($Root -is [System.Windows.Controls.Button] -and [string]$Root.Tag -eq $Tag) { return $Root }
    $count = 0
    try { $count = [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($Root) } catch { return $null }
    for ($i = 0; $i -lt $count; $i++) {
        $r = Find-TaggedButton ([System.Windows.Media.VisualTreeHelper]::GetChild($Root, $i)) $Tag
        if ($r) { return $r }
    }
    return $null
}

# -----------------------------------------------------------------------------
# App updates: actions
# -----------------------------------------------------------------------------

function Set-AppUpdateState {
    param([string]$State, [string]$ErrorText = '', [string]$ErrorKind = '')
    $upd.State = $State
    $upd.Error = $ErrorText
    $upd.ErrorKind = $ErrorKind
    Update-AppUpdateViews
}

function Start-AppUpdateCheck {
    param([ValidateSet('Startup', 'Timer', 'Focus', 'Manual')][string]$Reason)
    if ($UpdatePreview) { return }
    $online = $true
    try { $online = [System.Net.NetworkInformation.NetworkInterface]::GetIsNetworkAvailable() } catch { }
    $busyUpdate = $null -ne $upd.CheckJob -or @('Downloading', 'Verifying', 'Installing') -contains $upd.State
    if ($Reason -eq 'Manual' -and -not $online) { Set-AppUpdateState 'Error' 'This computer appears to be offline, so updates could not be checked.' 'check'; return }
    if (-not (Test-AppShouldCheck -Settings $script:AppSettings -Reason $Reason -NowUtc ([datetime]::UtcNow) -Online $online -InFlight $busyUpdate)) {
        if ($Reason -eq 'Manual' -and -not $busyUpdate) { Write-Log 'Updates were checked moments ago; try again in a few seconds.' }
        return
    }
    $upd.Manual = $Reason -eq 'Manual'
    $script:AppSettings.LastCheckUtc = [datetime]::UtcNow.ToString('o')
    $etag = $(if ($script:AppSettings.CachedRelease) { $script:AppSettings.ETag } else { '' })
    $upd.CheckJob = Start-AppJob -ScriptBlock $script:AppCheckJob -ArgumentList @($script:AppLatestApi, $etag, "SmtpMigrationUtility/$AppVersion (+https://github.com/$($script:AppRepo))")
    if ($upd.State -eq 'Idle' -or $upd.State -eq 'UpToDate' -or ($upd.State -eq 'Error' -and $upd.ErrorKind -eq 'check')) { Set-AppUpdateState 'Checking' }
}

function Complete-AppUpdateCheck {
    param($Result)
    $now = [datetime]::UtcNow
    $body = ''
    $status = [int]$Result.Status
    if ($status -eq 200) {
        $body = [string]$Result.Body
        $script:AppSettings.ETag = [string]$Result.ETag
        $script:AppSettings.CachedRelease = $body
        $script:AppSettings.BackoffUntilUtc = ''
    }
    elseif ($status -eq 304 -and $script:AppSettings.CachedRelease) { $body = $script:AppSettings.CachedRelease }
    elseif ($status -eq 403 -or $status -eq 429) {
        $until = Get-AppBackoffUntil -NowUtc $now -RetryAfter $Result.RetryAfter -RateLimitReset $Result.RateLimitReset
        $script:AppSettings.BackoffUntilUtc = $until.ToString('o')
        Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings
        Set-AppUpdateState 'Error' "GitHub is limiting update checks from this network. The app will try again after $($until.ToLocalTime().ToString('t'))." 'check'
        return
    }
    elseif ($status -eq 404) {
        Set-AppUpdateState 'Error' 'No release has been published yet, so there is nothing to compare with.' 'check'
        Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings
        return
    }
    else {
        $why = $(if ($Result.Error) { $Result.Error } else { "GitHub answered $status." })
        Set-AppUpdateState 'Error' "Couldn't check for updates: $why" 'check'
        return
    }
    $release = $null
    try { $release = ConvertFrom-AppRelease ($body | ConvertFrom-Json) } catch { $release = $null }
    if (-not $release -or -not $release.Usable) {
        Set-AppUpdateState 'Error' $(if ($release) { $release.Reason } else { 'The release information could not be read.' }) 'check'
        return
    }
    $script:AppSettings.LastSuccessUtc = $now.ToString('o')
    Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings
    $upd.Release = $release
    if ((Compare-AppVersion $release.Version $AppVersion) -gt 0) {
        $staged = Get-AppStagedPath $release.Version
        if ($upd.State -eq 'Ready' -and $upd.Staged -eq $staged -and (Test-Path -LiteralPath $staged)) { Update-AppUpdateViews; return }
        if ($upd.State -ne 'Downloading' -and $upd.State -ne 'Verifying') { Set-AppUpdateState 'Available' }
    }
    else { Set-AppUpdateState 'UpToDate' }
}

function Get-AppStagedPath {
    param([string]$Version)
    return Join-Path (Join-Path $DataRoot 'update') ("SmtpMigrationUtility-$Version.exe")
}

function Start-AppUpdateDownload {
    if (-not $upd.Release -or $upd.State -eq 'Downloading' -or $upd.State -eq 'Verifying') { return }
    $dir = Join-Path $DataRoot 'update'
    try {
        if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        # Only app-owned staging files are cleaned.
        Get-ChildItem -LiteralPath $dir -Filter 'SmtpMigrationUtility-*.exe*' -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
    }
    catch { }
    $dest = Get-AppStagedPath $upd.Release.Version
    $upd.Staged = $dest
    $upd.Done = 0; $upd.Total = $upd.Release.AssetSize
    $upd.Sync = [hashtable]::Synchronized(@{ Done = 0L; Total = $upd.Release.AssetSize; Result = ''; Error = ''; Cancel = $false; ShaText = '' })
    $upd.DownloadJob = Start-AppJob -ScriptBlock $script:AppDownloadJob -ArgumentList @($upd.Release.AssetUrl, $upd.Release.ShaAssetUrl, $dest, [long]$upd.Release.AssetSize, "SmtpMigrationUtility/$AppVersion", $upd.Sync)
    $script:AppSettings.PostponedVersion = ''
    Set-AppUpdateState 'Downloading'
}

function Invoke-AppUpdatePump {
    # Runs on a UI timer: collects finished background work and shows progress.
    if ($upd.CheckJob) {
        $r = Receive-AppJob $upd.CheckJob
        if ($null -ne $r) { $upd.CheckJob = $null; Complete-AppUpdateCheck $r }
    }
    if ($upd.DownloadJob) {
        $changed = $upd.Done -ne $upd.Sync.Done
        $upd.Done = $upd.Sync.Done
        $r = Receive-AppJob $upd.DownloadJob
        if ($null -ne $r -or $upd.Sync.Result) {
            if (-not $upd.Sync.Result) { return }
            $upd.DownloadJob = $null
            if ($upd.Sync.Result -ne 'OK') { Set-AppUpdateState 'Error' "The download failed: $($upd.Sync.Error)" 'download'; return }
            $upd.Done = $upd.Total
            Set-AppUpdateState 'Verifying'
            Update-Ui
            $problem = Test-AppStagedUpdate -Path $upd.Staged -ExpectedSha256 $upd.Release.Sha256 -ShaFileText $upd.Sync.ShaText -Version $upd.Release.Version -LauncherPath $LauncherPath
            if ($problem) {
                try { Remove-Item -LiteralPath $upd.Staged -Force -ErrorAction SilentlyContinue } catch { }
                Set-AppUpdateState 'Error' "The download was rejected: $problem" 'download'
                return
            }
            $upd.ShaText = $upd.Sync.ShaText
            Write-Log "Update $($upd.Release.Version) downloaded and verified."
            Set-AppUpdateState 'Ready'
        }
        elseif ($changed) { Update-AppUpdateViews }
    }
}

function Invoke-AppUpdateAction {
    param([string]$Action)
    switch ($Action) {
        'download' { Start-AppUpdateDownload }
        'review' { Show-AppUpdateInstallDialog }
        'details' { $ui.SettingsTab.IsSelected = $true }
        'later' {
            if ($upd.Release) { $script:AppSettings.PostponedVersion = $upd.Release.Version; Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings }
            Update-AppUpdateViews
        }
        'open-page' { try { Start-Process $(if ($upd.Release) { $upd.Release.HtmlUrl } else { $script:AppReleasesUrl }) } catch { } }
    }
}

function Get-ScreenAreas {
    # The usable area of every monitor, in the window's own units.
    $scale = 1.0
    try {
        $px = [double][System.Windows.Forms.SystemInformation]::VirtualScreen.Width
        $dip = [double][System.Windows.SystemParameters]::VirtualScreenWidth
        if ($px -gt 0 -and $dip -gt 0) { $scale = $px / $dip }
    }
    catch { }
    return @([System.Windows.Forms.Screen]::AllScreens | ForEach-Object {
            $a = $_.WorkingArea
            @{ Left = $a.Left / $scale; Top = $a.Top / $scale; Width = $a.Width / $scale; Height = $a.Height / $scale }
        })
}

function Restore-WindowPlacement {
    # Opens the window where it was last time: same monitor, size and maximized state.
    if ($SmokeTest) { return }
    try {
        $p = Get-AppWindowPlacement -Saved $script:AppSettings.Window -Screens (Get-ScreenAreas) -MinWidth $window.MinWidth -MinHeight $window.MinHeight
        if ($null -eq $p) { return }
        $window.WindowStartupLocation = 'Manual'
        $window.Left = $p.Left; $window.Top = $p.Top; $window.Width = $p.Width; $window.Height = $p.Height
        if ($p.Maximized) { $window.WindowState = 'Maximized' }
    }
    catch { Write-Log "Window position: $($_.Exception.Message)" }
}

function Save-WindowPlacement {
    if ($SmokeTest) { return }
    try {
        $b = $window.RestoreBounds
        if ($b.IsEmpty) { return }
        $inv = [Globalization.CultureInfo]::InvariantCulture
        $script:AppSettings.Window = @{
            Left = $b.Left.ToString('0.#', $inv); Top = $b.Top.ToString('0.#', $inv)
            Width = $b.Width.ToString('0.#', $inv); Height = $b.Height.ToString('0.#', $inv)
            State = $(if ($window.WindowState -eq 'Maximized') { 'Maximized' } else { 'Normal' })
        }
        Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings
    }
    catch { }
}

function Get-FormSnapshot {
    # What is filled in and chosen on the Connect and Migrate pages, as text, for settings.json.
    $form = @{}
    foreach ($n in $script:RememberedText) { $form[$n] = [string]$ui[$n].Text }
    foreach ($n in $script:RememberedChecks) { $form[$n] = [string][bool]$ui[$n].IsChecked }
    foreach ($n in $script:RememberedPicks) { $form[$n] = (Get-ComboTag $ui[$n] '') }
    $o = $script:NoticeOldAddress
    $form.NoticeOldMode = [string]$o.Mode; $form.NoticeOldCount = [string]$o.Count; $form.NoticeOldUnit = [string]$o.Unit
    $form.NoticeOldUntil = $(if ($null -ne $o.Until) { ([datetime]$o.Until).ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture) } else { '' })
    return $form
}

function Set-FormSnapshot {
    # Puts a saved snapshot back. A key that is missing (saved by an older version) leaves
    # that field as it is, so an update never blanks anything.
    param([hashtable]$Form)
    if (-not $Form) { return }
    foreach ($n in $script:RememberedChecks) {
        if (-not $Form.ContainsKey($n)) { continue }
        $on = ([string]$Form[$n] -eq 'True')
        # A radio button is only ever switched on: its group switches the others off.
        if ($ui[$n] -is [System.Windows.Controls.RadioButton]) { if ($on) { $ui[$n].IsChecked = $true } }
        else { $ui[$n].IsChecked = $on }
    }
    foreach ($n in $script:RememberedPicks) { if ($Form.ContainsKey($n) -and $Form[$n]) { Set-ComboByTag $ui[$n] ([string]$Form[$n]) } }
    foreach ($n in $script:RememberedText) { if ($Form.ContainsKey($n) -and $Form[$n]) { $ui[$n].Text = [string]$Form[$n] } }
    $ui.UpnModeBox.IsEnabled = [bool]$ui.UpdateUpnBox.IsChecked
    if ($Form.ContainsKey('NoticeOldMode') -and @('None', 'Always', 'Until', 'For') -contains [string]$Form['NoticeOldMode']) {
        $until = $null
        try { if ($Form['NoticeOldUntil']) { $until = [datetime]::ParseExact([string]$Form['NoticeOldUntil'], 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture) } } catch { }
        $script:NoticeOldAddress = @{
            Mode  = [string]$Form['NoticeOldMode']
            Count = $(if ($Form['NoticeOldCount']) { [string]$Form['NoticeOldCount'] } else { '3' })
            Unit  = $(if (@('Days', 'Weeks', 'Months') -contains [string]$Form['NoticeOldUnit']) { [string]$Form['NoticeOldUnit'] } else { 'Months' })
            Until = $until
        }
    }
}

function Save-FormSettings {
    # -IfChanged: only when something differs from what was last saved (used when the window
    # loses focus, so the entries also survive a crash or a forced restart).
    param([switch]$IfChanged)
    if ($state.Demo -or $SmokeTest) { return }
    $form = Get-FormSnapshot
    $mark = (@($form.Keys | Sort-Object | ForEach-Object { "$_=$($form[$_])" }) -join "`n")
    if ($IfChanged -and $mark -eq $script:FormSaved) { return }
    $script:AppSettings.Form = $form
    Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings
    $script:FormSaved = $mark
}

function Show-AppUpdateInstallDialog {
    # -NoShow returns the window without opening it (window test).
    param([switch]$NoShow)
    if ($upd.State -ne 'Ready' -or -not $upd.Release) { return }
    $d = New-DialogWindow -Title 'Install update' -Width 560 -Height 640
    $grid = New-Object System.Windows.Controls.Grid
    foreach ($h in @('Auto', '*', 'Auto', 'Auto', 'Auto')) { $r = New-Object System.Windows.Controls.RowDefinition; $r.Height = $h; [void]$grid.RowDefinitions.Add($r) }
    $head = New-DialogHeading -Title "Install SMTP Migration Utility $($upd.Release.Version)?" -Intro 'Review the update before restarting.'
    $scroll = New-Object System.Windows.Controls.ScrollViewer
    $scroll.VerticalScrollBarVisibility = 'Auto'
    $scroll.Content = New-WhatsNewCard -Full
    [System.Windows.Controls.Grid]::SetRow($scroll, 1); [void]$grid.Children.Add($scroll)
    $list = New-Object System.Windows.Controls.StackPanel
    $list.Margin = '0,14,0,0'
    foreach ($line in @(
            'The app closes, installs the verified update and reopens.',
            'Your entries on the Connect and Migrate pages are kept and filled in again.',
            'Preferences, reports, backups and the app data folder are kept, and the previous version is kept for recovery.'
        )) {
        $row = New-Object System.Windows.Controls.DockPanel
        $row.Margin = '0,3,0,3'
        $dot = New-Object System.Windows.Controls.Border
        $dot.Width = 20; $dot.Height = 20; $dot.CornerRadius = 10; $dot.Background = Get-Brush 'B.GreenSoft'; $dot.Margin = '0,0,10,0'; $dot.VerticalAlignment = 'Top'
        $ck = New-TextBlock ([string][char]0x2713) 11 'B.Green' -Bold
        $ck.HorizontalAlignment = 'Center'; $ck.VerticalAlignment = 'Center'
        $dot.Child = $ck
        [System.Windows.Controls.DockPanel]::SetDock($dot, 'Left')
        [void]$row.Children.Add($dot)
        [void]$row.Children.Add((New-TextBlock $line))
        [void]$list.Children.Add($row)
    }
    [void]$list.Children.Add((New-TextBlock 'Finish any check, apply, report or undo that is running, and close other copies of the app first.' 12 'B.Muted' -Margin '0,8,0,0'))
    [System.Windows.Controls.Grid]::SetRow($list, 2); [void]$grid.Children.Add($list)
    $err = New-Object System.Windows.Controls.Border
    $err.Background = Get-Brush 'B.RedSoft'; $err.CornerRadius = 7; $err.Padding = '10,6'; $err.Margin = '0,10,0,0'; $err.Visibility = 'Collapsed'
    $errText = New-TextBlock '' 13 'B.Red'
    [System.Windows.Automation.AutomationProperties]::SetName($errText, 'Installation problem')
    $err.Child = $errText
    [System.Windows.Controls.Grid]::SetRow($err, 3); [void]$grid.Children.Add($err)
    $buttons = New-Object System.Windows.Controls.StackPanel
    $buttons.Orientation = 'Horizontal'
    $cancel = New-DialogButton 'Cancel'
    $install = New-DialogButton ([string][char]0x21BB + '  Install and restart') -Primary
    $install.Tag = 'install'
    [void]$buttons.Children.Add($cancel); [void]$buttons.Children.Add($install)
    Set-DialogFrame -Dialog $d -Top $head -Body $grid -Footer $buttons
    if ($NoShow) { return $d }
    $cancel.Add_Click({ $d.DialogResult = $false })
    $install.Add_Click({
            $problem = Start-AppUpdateInstall
            if ($problem) { $errText.Text = $problem; $err.Visibility = 'Visible' }
            else { $d.DialogResult = $true }
        })
    if ($d.ShowDialog()) {
        Set-AppUpdateState 'Installing'
        $state.Closing = $true
        $window.Close()
    }
}

function Start-AppUpdateInstall {
    # Returns '' when the installer was started, otherwise the reason it was not.
    if ($state.Busy) { return 'A task is still running. Wait for it to finish, then install.' }
    if (-not $LauncherPath -or -not (Test-Path -LiteralPath $LauncherPath)) { return 'This copy was not started from SmtpMigrationUtility.exe, so it cannot update itself. Download the new version from the release page.' }
    $problem = Test-AppStagedUpdate -Path $upd.Staged -ExpectedSha256 $upd.Release.Sha256 -ShaFileText $upd.ShaText -Version $upd.Release.Version -LauncherPath $LauncherPath
    if ($problem) { return "The downloaded update no longer verifies: $problem Download it again." }
    $sha = Get-AppFileSha256 $upd.Staged
    Save-FormSettings
    $pids = @($PID)
    try {
        $parent = (Get-WmiObject -Class Win32_Process -Filter "ProcessId=$PID" -ErrorAction Stop).ParentProcessId
        if ($parent) { $pids += [int]$parent }
    }
    catch { }
    $argText = '--install-update --staged "{0}" --sha256 {1} --version {2} --target "{3}"' -f $upd.Staged, $sha, $upd.Release.Version, $LauncherPath
    foreach ($p in $pids) { $argText += " --wait-pid $p" }
    try { Start-Process -FilePath $LauncherPath -ArgumentList $argText | Out-Null }
    catch { return "Could not start the installer: $($_.Exception.Message)" }
    return ''
}

function Set-AppUpdatePreview {
    # Sample release for -UpdatePreview (tests and screenshots). Never touches the network.
    param([string]$Preview)
    $next = '9.9.0'
    $upd.Release = New-Object PSObject -Property @{
        Usable = $true; Version = $next; PublishedAt = ''; HtmlUrl = $script:AppReleasesUrl; AssetUrl = ''; AssetSize = 9437184; Sha256 = ('0' * 64); ShaAssetUrl = ''
        Notes = "## Highlights`n- **Faster checks** for large directories`n- New ``Save sample CSV`` button`n- OU tree and group search pickers`n- Clearer messages when a domain is missing`n## Fixes`n- Minor layout fixes"
    }
    switch ($Preview) {
        'Downloading' { $upd.Done = 4404019; $upd.Total = 9437184; Set-AppUpdateState 'Downloading' }
        'Ready' { Set-AppUpdateState 'Ready' }
        'Error' { Set-AppUpdateState 'Error' 'The download failed: the connection was closed.' 'download' }
        'UpToDate' { $upd.Release.Version = $AppVersion; Set-AppUpdateState 'UpToDate' }
        default { Set-AppUpdateState 'Available' }
    }
}

# -----------------------------------------------------------------------------
# Screenshots and smoke test (real renders of this window; fictional demo data)
# -----------------------------------------------------------------------------

function Save-WindowImage {
    param([string]$Path, $Visual = $window.Content)
    $Visual.UpdateLayout()
    Update-Ui
    $w = [int]$Visual.ActualWidth; $h = [int]$Visual.ActualHeight
    $bmp = New-Object System.Windows.Media.Imaging.RenderTargetBitmap($w, $h, 96, 96, [System.Windows.Media.PixelFormats]::Pbgra32)
    $bg = New-Object System.Windows.Media.DrawingVisual
    $dc = $bg.RenderOpen(); $dc.DrawRectangle((Get-Brush 'B.Bg'), $null, (New-Object System.Windows.Rect(0, 0, $w, $h))); $dc.Close()
    $bmp.Render($bg)
    $bmp.Render($Visual)
    $enc = New-Object System.Windows.Media.Imaging.PngBitmapEncoder
    $enc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($bmp))
    $fs = [IO.File]::Create($Path)
    try { $enc.Save($fs) } finally { $fs.Close() }
}

function Get-WindowHandle {
    param($Target)
    return (New-Object System.Windows.Interop.WindowInteropHelper($Target)).Handle
}

function Test-WindowAbove {
    # True when window $Upper is above window $Lower in the desktop's stacking order.
    param($Upper, $Lower)
    $want = Get-WindowHandle $Upper
    $h = Get-WindowHandle $Lower
    for ($i = 0; $i -lt 5000 -and $h -ne [IntPtr]::Zero; $i++) {
        $h = [SmtpMigrationUtility.Shell]::GetWindow($h, 3)   # GW_HWNDPREV: the next window up
        if ($h -eq $want) { return $true }
    }
    return $false
}

function Show-WindowInFront {
    # Windows may refuse to give a newly started program the foreground, and the window then
    # opens behind whatever is on screen (1.1.1 did this). Making it topmost for a moment
    # raises it above the other windows whether or not Windows also gives it the focus.
    try {
        if ($window.WindowState -eq 'Minimized') { $window.WindowState = 'Normal' }
        $window.Topmost = $true
        $window.Topmost = $false
        [void]$window.Activate()
        try { [void][SmtpMigrationUtility.Shell]::SetForegroundWindow((Get-WindowHandle $window)) } catch { }
        $script:ShownInFront = $true
    }
    catch { Write-Log "Bring to front: $($_.Exception.Message)" }
}

function Invoke-SmokeAndScreenshots {
    $log = New-Object System.Collections.Generic.List[string]
    $ok = $true
    try {
        $log.Add("Window rendered: $([int]$window.ActualWidth)x$([int]$window.ActualHeight)")
        $missing = @($script:XamlNames | Where-Object { $null -eq $ui[$_] })
        if ($missing.Count) { $ok = $false; $log.Add("Missing controls: $($missing -join ', ')") }
        if ($null -eq $window.Icon) { $ok = $false; $log.Add('The window has no icon.') } else { $log.Add("Window icon: $($window.Icon.PixelWidth) px") }
        # Taskbar identity: the process must carry the app's own ID, not PowerShell's.
        $idNow = ''
        try {
            $ptr = [IntPtr]::Zero
            if ([SmtpMigrationUtility.Shell]::GetCurrentProcessExplicitAppUserModelID([ref]$ptr) -eq 0) { $idNow = [System.Runtime.InteropServices.Marshal]::PtrToStringUni($ptr); [System.Runtime.InteropServices.Marshal]::FreeCoTaskMem($ptr) }
        }
        catch { $log.Add("Taskbar identity check failed: $($_.Exception.Message)") }
        $log.Add("Taskbar identity: '$idNow' (set: $script:AppUserModelIdSet)")
        if ($idNow -ne $script:AppUserModelId) { $ok = $false; $log.Add('The taskbar identity was not set, so the taskbar would show the PowerShell icon.') }
        # Opening in front: put another window on top of this one, as a busy desktop would,
        # then check that the start-up step raises the app above it again.
        if (-not $script:ShownInFront) { $ok = $false; $log.Add('The window was not brought to the front at startup.') }
        $cover = New-Object System.Windows.Window
        $cover.Title = 'Cover'; $cover.WindowStyle = 'ToolWindow'; $cover.ShowInTaskbar = $false
        $cover.WindowStartupLocation = 'Manual'
        $cover.Left = $window.Left + 40; $cover.Top = $window.Top + 40; $cover.Width = 320; $cover.Height = 200
        try {
            $cover.Show()
            $cover.Topmost = $true; $cover.Topmost = $false
            $covered = Test-WindowAbove $cover $window
            Show-WindowInFront
            $front = Test-WindowAbove $window $cover
            $log.Add("In front: covered first $covered, raised above the other window $front, active $($window.IsActive), topmost $($window.Topmost), state $($window.WindowState)")
            if (-not $covered) { $ok = $false; $log.Add('The test could not put another window on top, so opening in front was not proven.') }
            if (-not $front) { $ok = $false; $log.Add('The app window stayed behind another window.') }
            if ($window.Topmost) { $ok = $false; $log.Add('The app window was left always-on-top.') }
        }
        finally { $cover.Close() }
        # The demo directory: run a real check so the screenshots show real output.
        $ui.DemoModeBox.IsChecked = $true
        Set-DemoMode $true
        $ui.Tabs.SelectedIndex = 1
        $ui.PreflightButton.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
        Update-Ui
        $planRows = $(if ($state.Preflight) { @($state.Preflight.Plan).Count } else { 0 })
        $gridRows = $ui.PlanGrid.Items.Count
        $log.Add("Demo check rows: plan $planRows, shown $gridRows")
        if ($planRows -lt 3 -or $gridRows -ne $planRows) {
            $ok = $false; $log.Add('The demo check did not show every row.')
            foreach ($l in @($ui.LogBox.Text -split "`r?`n" | Where-Object { $_ -match 'ERROR|message\]' })) { $log.Add("  log: $l") }
        }
        $ous = @(Get-SmtpMigrationOrganizationalUnits)
        $log.Add("Demo OUs: $($ous.Count)")
        if ($ous.Count -lt 2) { $ok = $false }
        $info = Get-SmtpMigrationDomainInfo
        $log.Add("Demo suffixes: $(@($info.UpnSuffixes) -join ',')")
        # Domains found card: rows of chips and the copy text.
        Update-DomainInfo
        $log.Add("Domains card: $($ui.DomainInfoGrid.Children.Count) element(s), $($ui.DomainInfoGrid.RowDefinitions.Count) row(s)")
        if ($ui.DomainInfoGrid.RowDefinitions.Count -lt 3 -or $script:DomainCopyText -notmatch 'demo\.local' -or -not $ui.CopyDomainsButton.IsEnabled) { $ok = $false; $log.Add('The Domains found card is incomplete.') }
        # Regression (1.0.0 crash): leave out / put back with nothing usable selected.
        try {
            $ui.PlanGrid.UnselectAll()
            Set-SelectedInclusion $true
            Set-SelectedInclusion $false
            Select-PlanRows { $_.Status -eq 'READY' }
            $readySel = $ui.PlanGrid.SelectedItems.Count
            Set-SelectedInclusion $false
            $left = @($state.Preflight.Plan | Where-Object { $_.Status -eq 'EXCLUDED' -and $_.Reason -eq 'Excluded by the operator for this run.' }).Count
            Select-PlanRows { $_.Status -eq 'EXCLUDED' }
            Set-SelectedInclusion $true
            $back = @($state.Preflight.Plan | Where-Object { $_.Status -eq 'READY' }).Count
            $ui.PlanGrid.SelectAll(); $all = $ui.PlanGrid.SelectedItems.Count
            $first = @($ui.PlanGrid.Items)[0]
            $ui.PlanGrid.UnselectAll(); [void]$ui.PlanGrid.SelectedItems.Add($first)
            $wasNow = @($ui.PlanGrid.SelectedItems)
            Select-PlanRows { $wasNow -notcontains $_ }
            $inv = $ui.PlanGrid.SelectedItems.Count
            $log.Add("Summary chips: $($ui.SummaryChips.Children.Count); preview: $(@(Get-ChangePreviewRows).Count) row(s)")
            if ($ui.SummaryChips.Children.Count -ne 5 -or @(Get-ChangePreviewRows | Where-Object { $_.Name -and $_.Before -and $_.After }).Count -lt 1) { $ok = $false; $log.Add('The summary chips or the change preview are missing.') }
            $log.Add("Selection: ready $readySel, left out $left, put back $back, all $all, inverted $inv")
            if ($readySel -lt 1 -or $left -ne $readySel -or $back -ne $readySel -or $all -ne $ui.PlanGrid.Items.Count -or $inv -ne ($all - 1)) { $ok = $false; $log.Add('Selection buttons did not work as expected.') }
            $ui.PlanGrid.UnselectAll()
        }
        catch { $ok = $false; $log.Add("Selection check failed: $($_.Exception.Message)") }
        # 1.1.0: guide, How to fix, reports, sync server detection, comparison, tick-box confirmations.
        $fixWindow = $null; $guideWindow = $null; $confirmWindow = $null; $reportWindow = $null; $bannerWindow = $null
        try {
            $topics = @(Get-HelpGuideTopics)
            $drawn = 0
            foreach ($t in $topics) { if (@(Get-LogicalText (New-HelpTopicView -Topic $t)).Count -ge 4) { $drawn++ } }
            $tips = @($script:XamlNames | Where-Object { $_ -like 'HelpTip*' })
            $badTips = @($tips | Where-Object { $key = [string]$ui[$_].Tag; @($topics | Where-Object { $_.Key -eq $key }).Count -ne 1 })
            $guideWindow = Show-HelpGuide -Key 'check' -NoShow
            $log.Add("Guide: $($topics.Count) topic(s), $drawn drawn, $($tips.Count) ? button(s)")
            if ($topics.Count -lt 8 -or $drawn -ne $topics.Count -or $tips.Count -lt 6 -or $badTips.Count -or $null -eq $guideWindow -or $null -eq $guideWindow.Content) { $ok = $false; $log.Add("The guide is incomplete. Bad ? buttons: $($badTips -join ', ')") }

            $skipRow = @($state.Preflight.Plan | Where-Object { $_.Status -eq 'SKIP' -and (Get-SmtpMigrationFixGuidance -Row $_).Action }) | Select-Object -First 1
            if ($null -eq $skipRow) { $skipRow = @($state.Preflight.Plan | Where-Object { $_.Status -ne 'READY' }) | Select-Object -First 1 }
            $fixWindow = Show-FixDialog -Row $skipRow -NoShow
            # Build a report: plain-word chips instead of field names, a preview of the report,
            # and buttons that stay at the bottom (no scrolling page around them).
            $reportWindow = Show-ReportBuilder -Preferred 'Check: every account' -NoShow
            $rv = $reportWindow.Tag
            $chipTexts = @($rv.ColumnPanel.Children | ForEach-Object { [string]$_.Content })
            $chipsOn = @($rv.ColumnPanel.Children | Where-Object { $_.IsChecked }).Count
            $fieldNames = @($chipTexts | Where-Object { $_ -cmatch '^[A-Z][a-z]+[A-Z]' })
            $statusTexts = @($rv.StatusPanel.Children | ForEach-Object { [string]$_.Content })
            $reportOk = ($chipTexts -contains 'Current address' -and $chipTexts -contains 'New address' -and $chipTexts -contains 'New sign-in name' -and $fieldNames.Count -eq 0 -and
                $statusTexts -contains 'Will change' -and $rv.Preview.Columns.Count -eq $chipsOn -and $chipsOn -ge 8 -and @($rv.Preview.ItemsSource).Count -ge 3 -and
                [string]$rv.Preview.Columns[0].Header -eq $chipTexts[0] -and [System.Windows.Controls.DockPanel]::GetDock($rv.Footer) -eq 'Bottom' -and
                -not ($reportWindow.Content -is [System.Windows.Controls.ScrollViewer]) -and $rv.Html.Style -eq $window.FindResource('Segment'))
            $log.Add("Report window: $($chipTexts.Count) column chip(s), $chipsOn on, field-style names left: '$($fieldNames -join ', ')', status chips '$($statusTexts -join ', ')', preview $($rv.Preview.Columns.Count) column(s) x $(@($rv.Preview.ItemsSource).Count) row(s), fixed footer and no page scrolling $reportOk; $($rv.Count.Text)")
            # Notice on outgoing mail: built from the same parts, works the rule out without
            # connecting, and offers no change while Exchange Online is not connected.
            $bannerWindow = Show-BannerRule -NoShow
            $bv = $bannerWindow.Tag
            $bannerOk = ($null -ne $bv.Settings -and [string]$bv.Settings.SentToScope -eq 'NotInOrganization' -and @($bv.Settings.SenderDomainIs).Count -eq 1 -and
                [string]$bv.Settings.ApplyHtmlDisclaimerText -match 'Address change notice' -and [System.Windows.Controls.DockPanel]::GetDock($bv.Footer) -eq 'Bottom' -and
                $bv.WhoDomain.Style -eq $window.FindResource('Segment') -and -not ($bannerWindow.Content -is [System.Windows.Controls.ScrollViewer]))
            $bannerSafe = ($bv.Connected -or (-not $bv.Apply.IsEnabled -and -not $bv.Remove.IsEnabled -and -not $bv.Undo.IsEnabled -and [string]$bv.Status.Text -match '^Not connected'))
            $wed = Get-Date -Year 2027 -Month 1 -Day 13
            $datesOk = ($bv.Dates.Count -eq 2 -and $bv.Presets.Count -eq 9 -and $null -ne $bv.Dates['Start'].Popup -and $bv.Dates['End'].DayButtons.Count -eq 42 -and
                (Get-BannerPresetDate -Preset 'Tomorrow' -Base $wed) -eq '2027-01-14' -and (Get-BannerPresetDate -Preset 'NextMonday' -Base $wed) -eq '2027-01-18' -and
                (Get-BannerPresetDate -Preset 'NextMonday' -Base $wed.AddDays(5)) -eq '2027-01-25' -and (Get-BannerPresetDate -Preset 'Days90' -Base $wed) -eq '2027-04-13' -and
                (Get-BannerPresetDate -Preset 'Months6' -Base $wed) -eq '2027-07-13' -and (Get-BannerPresetDate -Preset 'Now') -eq '' -and (Get-BannerPresetDate -Preset 'None') -eq '')
            $log.Add("Notice on outgoing mail dates: two calendars, nine presets and the right days $datesOk")
            if (-not $datesOk) { $ok = $false; $log.Add('The From and Until calendars or presets of the outgoing-mail notice are not as expected.') }
            # Colour: six choices in the one segment style, the preview follows the choice, your
            # own colour is typed, a wrong code is refused, and the choice is remembered.
            $wasColor = [string]$script:AppSettings.BannerColor
            $firstColor = [string]$bv.SampleBorder.BorderBrush.Color
            $bv.Colors['Red'].IsChecked = $true
            $redColor = "$($bv.SampleBorder.BorderBrush.Color) $($bv.SampleBorder.Background.Color) $($script:AppSettings.BannerColor) $($bv.ColorBox.Visibility)"
            $bv.Colors['Custom'].IsChecked = $true
            $bv.ColorBox.Text = '#7A3FD1'
            $ownColor = "$($bv.SampleBorder.BorderBrush.Color) $($script:AppSettings.BannerColor) $($bv.ColorBox.Visibility) $(Get-BannerColorChoice $bv)"
            $bv.Problem.Text = ''
            $bv.ColorBox.Text = 'purple'
            $badColor = "$($bv.Problem.Text) / $($script:AppSettings.BannerColor)"
            $redHtml = [string](Get-SmtpMigrationBannerSettings -NewDomain 'new.example.org' -Color 'Red').ApplyHtmlDisclaimerText
            $bv.Problem.Text = ''
            $bv.Colors['Green'].IsChecked = $true
            $script:AppSettings.BannerColor = $wasColor
            $colorOk = ($bv.Colors.Count -eq 6 -and $bv.Colors['Orange'].Style -eq $window.FindResource('Segment') -and $firstColor -eq '#FF0F8A7A' -and
                $redColor -eq '#FFC62828 #FFFDEAEA Red Collapsed' -and $ownColor -eq '#FF7A3FD1 #7a3fd1 Visible #7A3FD1' -and
                $badColor -match '^That is not a colour.* / #7a3fd1$' -and $redHtml -match 'bgcolor="#c62828"' -and $redHtml -match 'bgcolor="#fdeaea"' -and
                [string]$bv.SampleBorder.BorderBrush.Color -eq '#FF0F8A7A')
            $log.Add("Notice on outgoing mail colour: six choices, preview follows, own colour and refusal $colorOk (first $firstColor; red $redColor; own $ownColor; wrong '$badColor')")
            if (-not $colorOk) { $ok = $false; $log.Add('The colour choice of the outgoing-mail notice is not as expected.') }
            $log.Add("Notice on outgoing mail window: rule worked out $bannerOk, connected $($bv.Connected), no change offered while not connected $bannerSafe, status '$($bv.Status.Text)'")
            if (-not ($bannerOk -and $bannerSafe)) { $ok = $false; $log.Add('The notice on outgoing mail window is not as expected.') }
            if (-not $reportOk) { $ok = $false; $log.Add("The report window is not in the app's modern style. Chips: $($chipTexts -join ' | ')") }
            $fixTexts = @(Get-LogicalText $fixWindow.Content)
            $unknown = @($state.Preflight.Plan | Where-Object { $_.Status -ne 'READY' -and (Get-SmtpMigrationFixGuidance -Row $_).Key -eq 'Other' })
            $log.Add("How to fix: $($fixTexts.Count) text(s) for '$($skipRow.Reason)'; rows without specific guidance: $($unknown.Count)")
            if ($fixTexts -notcontains 'How to fix it' -or $fixTexts -notcontains 'What this means' -or $unknown.Count) { $ok = $false; $log.Add("How to fix is incomplete. No guidance for: $(@($unknown | ForEach-Object { $_.Reason }) -join ' | ')") }

            $sets = @(Get-ReportDataSets)
            $reportFile = Join-Path ([IO.Path]::GetTempPath()) ("smoke-report-{0}.html" -f [Guid]::NewGuid().ToString('N'))
            $made = Export-SmtpMigrationCustomReport -Rows $sets[0].Rows -Path $reportFile -Format Html -Columns @(Get-SmtpMigrationReportColumns -Rows $sets[0].Rows | Select-Object -First 4) -Title 'Smoke <b>report</b>' -Organization 'Example Org'
            $html = [IO.File]::ReadAllText($reportFile)
            Remove-Item -LiteralPath $reportFile -Force -ErrorAction SilentlyContinue
            $log.Add("Reports: $($sets.Count) list(s): $(@($sets | ForEach-Object { $_.Name }) -join '; '); sample $($made.Rows) row(s)")
            if ($sets.Count -lt 4 -or $made.Rows -lt 3 -or $html -notmatch 'Example Org' -or $html -match '<b>report</b>') { $ok = $false; $log.Add('The report builder lists or the HTML report are wrong.') }

            $servers = @(Invoke-SyncServerDetection)
            $log.Add("Sync server detection: $($servers.Count) found, box '$($ui.SyncServerBox.Text)'")
            if ($servers.Count -lt 1 -or -not $ui.SyncServerBox.Text) { $ok = $false; $log.Add('Entra Connect detection did not fill the box.') }

            if (-not (Get-SmtpMigrationConnection).CloudConnected) { Connect-SmtpMigrationDemoCloud | Out-Null }
            $compare = @(Invoke-Reconciliation)
            $log.Add("Microsoft 365 comparison: $($compare.Count) row(s), $(@($compare | Where-Object { $_.Status -eq 'OK' }).Count) OK")
            if ($compare.Count -lt 1) { $ok = $false; $log.Add('The Microsoft 365 comparison returned nothing.') }

            $ui.Tabs.SelectedIndex = 1; $window.UpdateLayout(); Update-Ui
            $rowNow = $ui.PlanGrid.ItemContainerGenerator.ContainerFromIndex(0)
            if ($null -eq $rowNow) { $ok = $false; $log.Add('The first row of the list is not drawn.') }
            else {
                $ui.PlanGrid.UnselectAll(); $rowNow.IsSelected = $true
                $kept = (-not (Switch-RowSelection -RowElement $rowNow -ClickCount 2)) -and (-not (Switch-RowSelection -RowElement $rowNow -Modifier $true)) -and $rowNow.IsSelected
                $off = (Switch-RowSelection -RowElement $rowNow) -and (-not $rowNow.IsSelected) -and ($ui.PlanGrid.SelectedItems.Count -eq 0)
                $again = -not (Switch-RowSelection -RowElement $rowNow)
                $log.Add("Click a selected row: kept on double/Ctrl click $kept, deselected $off, unselected row left alone $again")
                if (-not ($kept -and $off -and $again)) { $ok = $false; $log.Add('Clicking a selected row did not deselect it.') }
            }

            $click2 = New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)
            $ui.PlanGrid.UnselectAll(); Update-SelectionText
            $boxNone = ($ui.SelectAllBox.IsChecked -eq $false)
            $ui.SelectAllBox.IsChecked = $true; $ui.SelectAllBox.RaiseEvent($click2)
            $boxAll = ($ui.PlanGrid.SelectedItems.Count -eq $ui.PlanGrid.Items.Count -and $ui.SelectAllBox.IsChecked -eq $true)
            $ui.PlanGrid.SelectedItems.Remove(@($ui.PlanGrid.Items)[0]); Update-SelectionText
            $boxSome = ($null -eq $ui.SelectAllBox.IsChecked)
            $ui.SelectAllBox.IsChecked = $false; $ui.SelectAllBox.RaiseEvent($click2)
            $boxCleared = ($ui.PlanGrid.SelectedItems.Count -eq 0)
            $log.Add("Heading tick box: none $boxNone, all $boxAll, some $boxSome, cleared $boxCleared")
            if (-not ($boxNone -and $boxAll -and $boxSome -and $boxCleared)) { $ok = $false; $log.Add('The select-all tick box did not work as expected.') }

            # The heading's tick box sits in the same column as the rows' tick boxes (1.2.1).
            try {
                $window.UpdateLayout(); Update-Ui
                $rowBoxes = New-Object System.Collections.Generic.List[double]
                for ($ri = 0; $ri -lt [Math]::Min(3, $ui.PlanGrid.Items.Count); $ri++) {
                    $rowEl = $ui.PlanGrid.ItemContainerGenerator.ContainerFromIndex($ri)
                    if ($null -eq $rowEl) { continue }
                    $stack = New-Object System.Collections.Generic.Stack[object]; $stack.Push($rowEl); $rowBox = $null
                    while ($stack.Count -and $null -eq $rowBox) {
                        $node = $stack.Pop()
                        if ($node -is [System.Windows.Controls.CheckBox]) { $rowBox = $node; break }
                        for ($ci = [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($node) - 1; $ci -ge 0; $ci--) { $stack.Push([System.Windows.Media.VisualTreeHelper]::GetChild($node, $ci)) }
                    }
                    if ($rowBox) { $rowBoxes.Add($rowBox.TranslatePoint((New-Object System.Windows.Point(($rowBox.ActualWidth / 2), 0)), $ui.PlanGrid).X) }
                }
                $headX = $ui.SelectAllBox.TranslatePoint((New-Object System.Windows.Point(($ui.SelectAllBox.ActualWidth / 2), 0)), $ui.PlanGrid).X
                $worst = 0.0
                foreach ($x in $rowBoxes) { $worst = [Math]::Max($worst, [Math]::Abs($x - $headX)) }
                $aligned = ($rowBoxes.Count -ge 1 -and $worst -le 0.5)
                $log.Add(("Tick box column: heading centre {0:0.0} px, rows {1}, furthest off {2:0.0} px, in line {3}" -f $headX, (@($rowBoxes | ForEach-Object { '{0:0.0}' -f $_ }) -join ' '), $worst, $aligned))
                if (-not $aligned) { $ok = $false; $log.Add('The heading tick box is not in line with the rows.') }
                if ($ScreenshotDir) {
                    if (-not (Test-Path -LiteralPath $ScreenshotDir)) { New-Item -ItemType Directory -Path $ScreenshotDir -Force | Out-Null }
                    $gw = [int]$ui.PlanGrid.ActualWidth; $gh = [int]$ui.PlanGrid.ActualHeight
                    $gb = New-Object System.Windows.Media.Imaging.RenderTargetBitmap($gw, $gh, 96, 96, [System.Windows.Media.PixelFormats]::Pbgra32)
                    $bgv = New-Object System.Windows.Media.DrawingVisual
                    $bdc = $bgv.RenderOpen(); $bdc.DrawRectangle((Get-Brush 'B.Bg'), $null, (New-Object System.Windows.Rect(0, 0, $gw, $gh))); $bdc.Close()
                    $gb.Render($bgv); $gb.Render($ui.PlanGrid)
                    $crop = New-Object System.Windows.Media.Imaging.CroppedBitmap($gb, (New-Object System.Windows.Int32Rect(0, 0, [Math]::Min(260, $gw), [Math]::Min(220, $gh))))
                    $big = New-Object System.Windows.Media.Imaging.TransformedBitmap($crop, (New-Object System.Windows.Media.ScaleTransform(3, 3)))
                    $enc = New-Object System.Windows.Media.Imaging.PngBitmapEncoder
                    $enc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($big))
                    $fs = [IO.File]::Create((Join-Path $ScreenshotDir 'select-column.png'))
                    try { $enc.Save($fs) } finally { $fs.Close() }
                }
            }
            catch { $ok = $false; $log.Add("Tick box column check failed: $($_.Exception.Message)") }

            # The header's one theme toggle switches light and dark, shows the other mode, and remembers it (1.2.1).
            $themeBefore = [string]$script:AppSettings.Theme
            Select-AppTheme 'Light'
            $click = { $ui.ThemeToggleButton.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }
            & $click
            $darkOn = ($state.ThemeName -eq 'Dark' -and $script:AppSettings.Theme -eq 'Dark' -and (Get-AppSettings -DataRoot $DataRoot).Theme -eq 'Dark' -and
                $ui.ThemeSunIcon.Visibility -eq 'Visible' -and $ui.ThemeMoonIcon.Visibility -ne 'Visible' -and [string]$ui.ThemeToggleButton.ToolTip -eq 'Switch to light mode')
            & $click
            $lightOn = ($state.ThemeName -eq 'Light' -and $script:AppSettings.Theme -eq 'Light' -and (Get-AppSettings -DataRoot $DataRoot).Theme -eq 'Light' -and
                $ui.ThemeMoonIcon.Visibility -eq 'Visible' -and $ui.ThemeSunIcon.Visibility -ne 'Visible' -and [string]$ui.ThemeToggleButton.ToolTip -eq 'Switch to dark mode')
            $oneButton = ($null -eq $window.FindName('ThemeLightButton') -and $null -eq $window.FindName('ThemeDarkButton'))
            if ($ScreenshotDir) {
                foreach ($mode in @('Light', 'Dark')) {
                    Select-AppTheme $mode; $window.UpdateLayout(); Update-Ui
                    $tb = $ui.ThemeToggleButton; $tw = [int]$tb.ActualWidth + 16; $th = [int]$tb.ActualHeight + 16
                    $tbm = New-Object System.Windows.Media.Imaging.RenderTargetBitmap(($tw * 4), ($th * 4), 384, 384, [System.Windows.Media.PixelFormats]::Pbgra32)
                    $tdv = New-Object System.Windows.Media.DrawingVisual; $tdc = $tdv.RenderOpen()
                    $tdc.DrawRectangle((Get-Brush 'B.Surface'), $null, (New-Object System.Windows.Rect(0, 0, $tw, $th)))
                    $tdc.DrawRectangle((New-Object System.Windows.Media.VisualBrush($tb)), $null, (New-Object System.Windows.Rect(8, 8, $tb.ActualWidth, $tb.ActualHeight)))
                    $tdc.Close(); $tbm.Render($tdv)
                    $tenc = New-Object System.Windows.Media.Imaging.PngBitmapEncoder; $tenc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($tbm))
                    $tfs = [IO.File]::Create((Join-Path $ScreenshotDir ("theme-toggle-{0}.png" -f $mode.ToLowerInvariant())))
                    try { $tenc.Save($tfs) } finally { $tfs.Close() }
                }
            }
            Select-AppTheme $themeBefore
            $log.Add("Theme toggle: to dark $darkOn, to light $lightOn, one button $oneButton")
            if (-not ($darkOn -and $lightOn -and $oneButton)) { $ok = $false; $log.Add('The theme toggle did not switch, show the other mode and remember the theme.') }

            # The notice window: quick dates, a time, extra words, and the designed email.
            $noticeWindow = Show-NoticeOptions -Rows $state.Preflight.Plan -NoShow
            $nst = $noticeWindow.Tag
            $dayText = [datetime]::Today.ToString('dddd d MMMM yyyy')
            $nst.TodayButton.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
            $whenToday = Get-NoticeOptionsDate $nst
            $nst.NowButton.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
            $whenNow = Get-NoticeOptionsDate $nst
            $nst.TimeBox.SelectedIndex = 38
            $nst.NoteBox.Text = 'after hours'
            $whenPicked = Get-NoticeOptionsDate $nst
            # The pop-up calendar: it opens from the button, shows big day buttons in the app's
            # colours, and choosing a day sets the date and closes it.
            # This window is never shown, and a pop-up that closes on a click outside cannot stay
            # open without one: the check is that the button asked for it and drew the month.
            $nst.Popup.StaysOpen = $true
            $nst.PickButton.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
            $calendarOpened = ([int]$nst.PopupOpens -eq 1 -and [string]$nst.MonthText.Text -eq [datetime]::Today.ToString('MMMM yyyy'))
            $calendarShown = [bool]$nst.Popup.IsOpen
            $wanted = [datetime]::Today.AddDays(3)
            if ($wanted.Month -ne [datetime]::Today.Month) { $nst.Month = (Get-Date -Year $wanted.Year -Month $wanted.Month -Day 1).Date; Update-NoticeCalendar $nst }
            $dayButton = @($nst.DayButtons | Where-Object { $_.Tag.Date -eq $wanted })[0]
            $dayBig = ([double]$dayButton.Height -ge 40)
            $dayButton.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
            $calendarClosed = (-not $nst.Popup.IsOpen)
            $log.Add("Pop-up calendar: asked to open $calendarOpened (on screen in this hidden window: $calendarShown), 42 day buttons $($nst.DayButtons.Count -eq 42), big $dayBig, closed after a pick $calendarClosed, month '$($nst.MonthText.Text)'")
            if (-not ($calendarOpened -and $nst.DayButtons.Count -eq 42 -and $dayBig -and $calendarClosed)) { $ok = $false; $log.Add('The pop-up calendar of the notice window did not work as expected.') }
            $whenCalendar = Get-NoticeOptionsDate $nst
            $noticeHtml = [string]$nst.Html
            $noticePlain = [string]$nst.PlainBox.Text
            $nst.ClearButton.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
            $nst.NoteBox.Text = ''
            $whenCleared = Get-NoticeOptionsDate $nst
            $designed = ($null -ne $nst.Browser)
            $noticeWindow.Close()
            $slot = [datetime]::Today.AddMinutes(18 * 60).ToString('t')
            $log.Add("Notice dates: today '$whenToday', now '$whenNow', picked '$whenPicked', calendar '$whenCalendar', cleared '$whenCleared', designed preview $designed, HTML $($noticeHtml.Length) characters")
            if ($whenToday -ne $dayText -or $whenNow -notlike "$dayText at *" -or $whenPicked -ne "$dayText at $slot, after hours" -or $whenCleared -ne '') { $ok = $false; $log.Add('The notice date buttons did not give the expected wording.') }
            if ($whenCalendar -ne ([datetime]::Today.AddDays(3).ToString('dddd d MMMM yyyy') + " at $slot, after hours")) { $ok = $false; $log.Add('Choosing a date in the calendar did not change the notice.') }
            if ($noticeHtml -notmatch '<table' -or -not $noticeHtml.Contains("at $slot, after hours") -or $noticeHtml -match '\{\{' -or -not $noticePlain.Contains("at $slot, after hours")) { $ok = $false; $log.Add('The notice preview did not follow the chosen date.') }

            # The confirmation window in the app's own style.
            $confirmRows = @(Get-ChangePreviewRows)
            $confirmWindow = Show-AppDialog -Title "Change $($confirmRows.Count) account(s)?" -Text 'These accounts will be changed in the DEMO data.' -Kind 'Warning' -OkText "Change $($confirmRows.Count) account(s)" -CancelText 'Cancel' -Rows $confirmRows -Path 'C:\Users\Public\Documents\SMTP-Migration\AD-demo\PreChange-Backup.json' -Badge 'DEMO' -NoShow
            $confirmTexts = @(Get-LogicalText $confirmWindow.Content)
            $confirmButtons = @(Get-LogicalButtons $confirmWindow.Content)
            $confirmOk = ($confirmRows.Count -ge 3 -and $confirmTexts -contains 'DEMO' -and $confirmTexts -contains 'Backup saved to' -and $confirmTexts -contains [string]$confirmRows[0].Name -and $confirmTexts -contains [string]$confirmRows[0].After -and $confirmButtons -contains "Change $($confirmRows.Count) account(s)" -and $confirmButtons -contains 'Cancel' -and $confirmButtons -contains 'Copy' -and $confirmButtons -contains 'Open folder')
            $log.Add("Confirmation window: $($confirmRows.Count) row(s), $($confirmTexts.Count) text(s), complete $confirmOk")
            if (-not $confirmOk) { $ok = $false; $log.Add("The confirmation window is missing something. Texts: $((@($confirmTexts) | Select-Object -First 14) -join ' | ')") }

            # The announcement: the same windows in their second mode, the old-address wording,
            # the list of recipients, and a demo send that mails nobody twice.
            $about = Get-AnnouncementDomains
            $annWindow = Show-NoticeOptions -Rows $state.Preflight.Plan -Announcement $about -NoShow
            $ast = $annWindow.Tag
            $annGeneral = [string]$ast.PlainBox.Text
            Set-ComboByTag $ast.OldPick 'For'
            $ast.OldCount.Text = '6'
            $annFor = [string]$ast.PlainBox.Text
            $annForShown = ($ast.OldCount.Visibility -eq 'Visible' -and $ast.OldUntilButton.Visibility -eq 'Collapsed')
            Set-ComboByTag $ast.OldPick 'Until'
            $annUntilEmpty = [string]$ast.PlainBox.Text
            $ast.OldUntilButton.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
            $untilDay = [datetime]::Today.AddDays(2)
            if ($untilDay.Month -ne [datetime]::Today.Month) { $ast.Until.Month = (Get-Date -Year $untilDay.Year -Month $untilDay.Month -Day 1).Date; Update-NoticeCalendar $ast.Until }
            @($ast.Until.DayButtons | Where-Object { $_.Tag.Date -eq $untilDay })[0].RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
            $annUntil = [string]$ast.PlainBox.Text
            $annHtml = [string]$ast.Html
            $changeDateKept = ($null -eq $ast.Date)
            $annWindow.Close()
            # A user notice opened now carries the same wording; then back to the general one.
            $noteWindow = Show-NoticeOptions -Rows $state.Preflight.Plan -NoShow
            $noteCarries = ([string]$noteWindow.Tag.PlainBox.Text).Contains('keeps working until ' + $untilDay.ToString('dddd d MMMM yyyy'))
            Set-ComboByTag $noteWindow.Tag.OldPick 'None'
            $noteGeneral = ([string]$noteWindow.Tag.PlainBox.Text).Contains('will still reach you') -and (Get-SmtpMigrationNoticeOldAddressNote) -eq ''
            $noteWindow.Close()
            $annText = Get-SmtpMigrationAnnouncementText -OldDomain $about.OldDomain -NewDomain $about.NewDomain -ChangeDate 'Monday' -Organization 'Example Org' -SignIn $about.SignIn -PersonalNoticeFollows
            $annSend = Show-SendNotices -Rows $state.Preflight.Plan -Options @{ ChangeDate = 'Monday'; Organization = 'Example Org'; Contact = '' } -Announcement $annText -OldDomain $about.OldDomain -NoShow
            $annTexts = @(Get-LogicalText $annSend.Content)
            $annParsed = ConvertTo-SmtpMigrationAddressList -Text "one@example.com; Two Person <two@example.org>`r`nnot-an-address@`r`nONE@example.com"
            $annCount = @($annParsed.Valid).Count
            $annButtons = @(Get-LogicalButtons $annSend.Content)
            $annSend.Close()
            $annLog = Join-Path ([IO.Path]::GetTempPath()) ("smoke-announce-{0}.csv" -f [Guid]::NewGuid().ToString('N'))
            [void](Connect-SmtpMigrationMailSender)
            $annSent = @(Send-SmtpMigrationAnnouncement -Announcement $annText -Recipients @('one@example.com', 'two@example.org') -Confirmation 'SEND' -LogPath $annLog)
            $annAgain = @(Send-SmtpMigrationAnnouncement -Announcement $annText -Recipients @('one@example.com', 'two@example.org', 'three@example.org') -Confirmation 'SEND' -LogPath $annLog)
            Remove-Item -LiteralPath $annLog -Force -ErrorAction SilentlyContinue
            $annOk = ($annGeneral.Contains("@$($about.OldDomain)") -and $annGeneral.Contains('Our email addresses are changing') -and $annGeneral.Contains('will still reach its owner') -and
                $annFor.Contains('keeps working for 6 months after the change') -and $annForShown -and $annUntilEmpty.Contains('will still reach its owner') -and
                $annUntil.Contains('keeps working until ' + $untilDay.ToString('dddd d MMMM yyyy')) -and $annHtml.Contains('Our email addresses are changing') -and $annHtml -notmatch '\{\{' -and $changeDateKept)
            $annSendOk = ($annCount -eq 2 -and @($annParsed.Invalid).Count -eq 1 -and $annSend.Tag.WhoBox.Name -eq 'AnnouncementRecipients' -and $annTexts -contains 'Send the announcement' -and $annButtons -contains 'Save as drafts and files...' -and $annButtons -contains 'Send announcement' -and
                @($annSent | Where-Object { $_.Result -eq 'DEMO' }).Count -eq 2 -and @($annAgain | Where-Object { $_.Result -eq 'ALREADY SENT' }).Count -eq 2 -and @($annAgain | Where-Object { $_.Result -eq 'DEMO' }).Count -eq 1)
            $log.Add("Announcement: wording follows the old-address choice $annOk, the user notice carries it $noteCarries and goes back to general $noteGeneral, recipients window $annSendOk ($annCount address(es) from pasted text), button enabled $($ui.AnnounceButton.IsEnabled)")
            if (-not ($annOk -and $noteCarries -and $noteGeneral -and $annSendOk -and $ui.AnnounceButton.IsEnabled)) { $ok = $false; $log.Add("The announcement did not work as expected. General '$($annGeneral.Length)' for $($annFor.Contains('keeps working for 6 months')) until-empty $($annUntilEmpty.Contains('will still reach its owner')) until $($annUntil.Contains('keeps working until')) date kept $changeDateKept texts $($annTexts -contains 'Send the announcement') buttons $($annButtons -join ' | ') sent $($annSent.Count) again $($annAgain.Count)") }

            $sendWindow = Show-SendNotices -Rows $state.Preflight.Plan -Options @{ ChangeDate = 'Monday'; Organization = 'Example Org'; Contact = '' } -NoShow
            $sendTexts = @(Get-LogicalText $sendWindow.Content)
            # What "How to fix" finds is a card per object, and every value on it can be copied.
            $fixFound = New-Object PSObject -Property @{ Name = 'External Ben'; SamAccountName = 'contact-bw'; Mail = 'ben.walker@new.example.gov'; UserPrincipalName = '' }
            $fixCard = New-FixCandidateCard -Candidate $fixFound -AllowUse
            $fixCardTexts = @(Get-LogicalText $fixCard)
            $clipWas = $script:ClipboardHook
            $script:ClipboardHook = { param($t) $script:SmokeClip = $t }
            $fixCopied = New-Object System.Collections.Generic.List[string]
            for ($fi = 0; $fi -lt $fixCard.Tag.Copies.Count; $fi++) {
                $script:SmokeClip = ''
                $fixButton = [System.Windows.Controls.Button]$fixCard.Tag.Copies[$fi]
                $fixClick = New-Object System.Windows.RoutedEventArgs ([System.Windows.Controls.Button]::ClickEvent)
                $fixButton.RaiseEvent($fixClick)
                $fixCopied.Add([string]$script:SmokeClip)
            }
            $script:SmokeClip = ''
            $fixClick = New-Object System.Windows.RoutedEventArgs ([System.Windows.Controls.Button]::ClickEvent)
            ([System.Windows.Controls.Button]$fixCard.Tag.CopyCard).RaiseEvent($fixClick)
            $fixWhole = [string]$script:SmokeClip
            $script:ClipboardHook = $clipWas
            $fixCardOk = ($fixCardTexts -contains 'External Ben' -and $fixCardTexts -contains 'Logon name' -and $fixCardTexts -contains 'Email' -and $fixCardTexts -notcontains 'Sign-in name' -and $fixCopied.Count -eq 2 -and
                $fixCopied -contains 'contact-bw' -and $fixCopied -contains 'ben.walker@new.example.gov' -and $fixWhole -match 'Logon name: contact-bw' -and $fixWhole -match 'Email: ben\.walker@new\.example\.gov' -and $null -ne $fixCard.Tag.Use)
            $log.Add("How to fix, what was found: a card with plain-word labels, each value copies itself ($($fixCopied -join ' | ')), the card copies everything, Use this account on the card: $fixCardOk")
            if (-not $fixCardOk) { $ok = $false; $log.Add("The card for a found object is not as expected: $($fixCardTexts -join ' | ') / $fixWhole") }
            # The main buttons of a window that scrolls sit in a footer outside the scrolling part.
            $footed = @($fixWindow, $sendWindow, $annSend | ForEach-Object { ($_.Content -is [System.Windows.Controls.DockPanel]) -and ([string]$_.Content.Children[0].Name -eq 'DialogFooter') -and (@(Get-LogicalButtons $_.Content.Children[0]) -contains 'Close') })
            $log.Add("Dialog footers: How to fix, send notices and send announcement keep their buttons outside the scrolling part: $($footed -join ', ')")
            if ($footed -contains $false) { $ok = $false; $log.Add('A window lost its fixed footer.') }
            # Direct send: the window says to stay open, refuses to close mid-send and says why,
            # and the computer is kept awake only while sending.
            $staysOpenSaid = (@($sendTexts | Where-Object { $_ -match 'Keep this window open and the computer on' }).Count -eq 1)
            $sendWindow.Tag.Sending = $true
            $sendWindow.Close()
            $closeRefused = ([string]$sendWindow.Tag.Note.Text -match '^Still sending')
            $sendWindow.Tag.Sending = $false
            $sendWindow.Close()
            Set-KeepAwake $true; $awakeOn = $script:KeepAwake
            Set-KeepAwake $false; $awakeOff = (-not $script:KeepAwake)
            $log.Add("Direct send safeguards: says to stay open $staysOpenSaid, close refused with a reason while sending $closeRefused, keep awake on $awakeOn then off $awakeOff, time left '$(Format-SmtpMigrationTimeLeft -Done 30 -Total 330 -ElapsedSeconds 63)'")
            if (-not ($staysOpenSaid -and $closeRefused -and $awakeOn -and $awakeOff)) { $ok = $false; $log.Add('The direct-send safeguards are not all in place.') }
            $demoLog = Join-Path ([IO.Path]::GetTempPath()) ("smoke-sendlog-{0}.csv" -f [Guid]::NewGuid().ToString('N'))
            [void](Connect-SmtpMigrationMailSender)
            $refused = $false
            try { [void]@(Send-SmtpMigrationUserNotices -Rows $state.Preflight.Plan -Confirmation 'send' -LogPath $demoLog) } catch { $refused = $true }
            $mailed = @(Send-SmtpMigrationUserNotices -Rows $state.Preflight.Plan -Confirmation 'SEND' -LogPath $demoLog)
            $mailedAgain = @(Send-SmtpMigrationUserNotices -Rows $state.Preflight.Plan -Confirmation 'SEND' -LogPath $demoLog)
            Remove-Item -LiteralPath $demoLog -Force -ErrorAction SilentlyContinue
            $logFile = Join-Path ([IO.Path]::GetTempPath()) ("smoke-activity-{0}.txt" -f [Guid]::NewGuid().ToString('N'))
            Save-ActivityLog -Path $logFile
            $savedLog = [IO.File]::ReadAllText($logFile)
            Remove-Item -LiteralPath $logFile -Force -ErrorAction SilentlyContinue
            $tabText = ConvertTo-TabText @($state.Preflight.Plan)
            $log.Add("Send notices: $($sendTexts.Count) text(s); unconfirmed refused $refused; demo run $(@($mailed | Where-Object { $_.Result -eq 'DEMO' }).Count) of $($mailed.Count); second run already sent $(@($mailedAgain | Where-Object { $_.Result -eq 'ALREADY SENT' }).Count). Log saved: $($savedLog.Length) char(s); rows as text: $(@($tabText -split "`r`n").Count) line(s)")
            if ($sendTexts -notcontains '4.  Confirm and send' -or -not $refused -or $mailed.Count -lt 3 -or @($mailed | Where-Object { $_.Result -ne 'DEMO' }).Count -or @($mailedAgain | Where-Object { $_.Result -ne 'ALREADY SENT' }).Count -or $savedLog -notmatch 'Ready\.' -or @($tabText -split "`r`n").Count -ne (@($state.Preflight.Plan).Count + 1)) { $ok = $false; $log.Add('Sending notices, saving the log or copying rows did not work as expected.') }

            # Senders: every handler must act on the control that raised the event, not the first one made.
            $chips = @($ui.DomainInfoGrid.Children | Where-Object { $_ -is [System.Windows.Controls.WrapPanel] } | ForEach-Object { $_.Children } | Where-Object { $_ -is [System.Windows.Controls.Border] -and $_.Tag })
            $lastChip = $chips[$chips.Count - 1]
            $up = New-Object System.Windows.Input.MouseButtonEventArgs([System.Windows.Input.Mouse]::PrimaryDevice, 0, [System.Windows.Input.MouseButton]::Left)
            $up.RoutedEvent = [System.Windows.UIElement]::PreviewMouseLeftButtonUpEvent
            $lastChip.RaiseEvent($up)
            $shown = @($chips | Where-Object { [string]$_.Child.Children[0].Text -match 'Copied$' })
            $rightChip = ($shown.Count -eq 1 -and [object]::ReferenceEquals($shown[0], $lastChip))
            $clickNow = New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)
            Set-ConfirmStyle 'Tick'
            $ui.RollbackTick.IsChecked = $true; $ui.RollbackTick.RaiseEvent($clickNow)
            $rightBox = ($ui.RollbackConfirmBox.Text -ceq 'ROLLBACK' -and $ui.ApplyConfirmBox.Text -eq '' -and $ui.MbxConfirmBox.Text -eq '' -and $ui.ApproveConfirmBox.Text -eq '')
            $ui.RollbackConfirmBox.Text = ''
            Set-ConfirmStyle 'Typed'
            $lastCount = $ui.SummaryChips.Children[$ui.SummaryChips.Children.Count - 1]
            $lastCount.RaiseEvent($clickNow)
            $rightFilter = ([string]$ui.FilterBox.SelectedItem.Content -eq [string]$lastCount.Tag)
            $log.Add("Senders: $($chips.Count) domain chip(s), the clicked one shows Copied $rightChip; Undo tick fills only the Undo word $rightBox; last count filter $rightFilter (filter '$($ui.FilterBox.SelectedItem.Content)', tag '$($lastCount.Tag)')")
            if (-not ($rightChip -and $rightBox -and $rightFilter)) { $ok = $false; $log.Add('A handler acted on the wrong control.') }

            $chipNow = New-DomainChip 'old.example.com' '3'
            Invoke-DomainChipCopy $chipNow
            $chipText = [string]$chipNow.Child.Children[0].Text
            $log.Add("Domain chip after a click: '$($chipText -replace '[^ -~]', '')', tooltip '$($chipNow.ToolTip)', tag '$($chipNow.Tag)'")
            if ($chipText -notmatch 'Copied$' -or [string]$chipNow.Tag -ne 'old.example.com' -or [string]$chipNow.ToolTip -ne 'Click to copy') { $ok = $false; $log.Add('A domain chip did not show Copied after a click.') }
            # Two chips in a row: only the second may say "Copied". Then a busy clipboard, and
            # the chip must go back to its domain name by itself.
            $two = @($chips | Where-Object { $_ -ne $chipNow } | Select-Object -Last 1)[0]
            $script:ChipCopiedMs = 150
            $script:SmokeClip = ''
            $script:ClipboardHook = { param($t) $script:SmokeClip = $t }
            Invoke-DomainChipCopy $chipNow
            $up2 = New-Object System.Windows.Input.MouseButtonEventArgs([System.Windows.Input.Mouse]::PrimaryDevice, 0, [System.Windows.Input.MouseButton]::Left)
            $up2.RoutedEvent = [System.Windows.UIElement]::PreviewMouseLeftButtonUpEvent
            $two.RaiseEvent($up2)
            $firstBack = ([string]$chipNow.Child.Children[0].Text -eq [string]$chipNow.Tag)
            $secondOn = ([string]$two.Child.Children[0].Text -match 'Copied$' -and $script:SmokeClip -eq [string]$two.Tag)
            $script:SmokeTries = 0
            $script:ClipboardHook = { param($t) $script:SmokeTries++; throw 'OpenClipboard Failed' }
            $up3 = New-Object System.Windows.Input.MouseButtonEventArgs([System.Windows.Input.Mouse]::PrimaryDevice, 0, [System.Windows.Input.MouseButton]::Left)
            $up3.RoutedEvent = [System.Windows.UIElement]::PreviewMouseLeftButtonUpEvent
            $chipNow.RaiseEvent($up3)
            $busyText = [string]$chipNow.Child.Children[0].Text
            $secondBack = ([string]$two.Child.Children[0].Text -eq [string]$two.Tag)
            $script:ClipboardHook = { param($t) $script:SmokeTries++; if ($script:SmokeTries -lt 3) { throw 'OpenClipboard Failed' } }
            $script:SmokeTries = 0
            $retried = [bool](Set-ClipboardText 'retry') -and $script:SmokeTries -eq 3
            Wait-UiMilliseconds 700
            $revert = ([string]$chipNow.Child.Children[0].Text -eq [string]$chipNow.Tag -and $null -eq $script:ChipShown)
            $script:ClipboardHook = $null; $script:ChipCopiedMs = 1500
            # The same with the real mouse: move the pointer and click chip A, then within the
            # 1.5 seconds chip B in another row. (Raised events, as above, cannot show a control
            # that keeps hold of the mouse; that is how 1.1.1 to 1.1.3 shipped the fault.)
            $realClick = {
                param($Target)
                $pt = $Target.PointToScreen((New-Object System.Windows.Point(($Target.ActualWidth / 2), ($Target.ActualHeight / 2))))
                [void][SmtpMigrationUtility.Shell]::SetCursorPos([int]$pt.X, [int]$pt.Y)
                Wait-UiMilliseconds 80
                [SmtpMigrationUtility.Shell]::mouse_event(2, 0, 0, 0, [UIntPtr]::Zero)
                Wait-UiMilliseconds 60
                [SmtpMigrationUtility.Shell]::mouse_event(4, 0, 0, 0, [UIntPtr]::Zero)
                Wait-UiMilliseconds 250
            }
            $ui.Tabs.SelectedIndex = 0
            Show-WindowInFront
            Wait-UiMilliseconds 300
            $script:SmokeClip = ''
            $script:ClipboardHook = { param($t) $script:SmokeClip = $t }
            $chipA = $chips[$chips.Count - 1]; $chipB = $chips[1]
            & $realClick $chipA
            $aOn = ([string]$chipA.Child.Children[0].Text -match 'Copied$' -and $script:SmokeClip -eq [string]$chipA.Tag)
            & $realClick $chipB
            $bOn = ([string]$chipB.Child.Children[0].Text -match 'Copied$' -and $script:SmokeClip -eq [string]$chipB.Tag)
            $aBack = ([string]$chipA.Child.Children[0].Text -eq [string]$chipA.Tag)
            & $realClick $chipA
            $aAgain = ([string]$chipA.Child.Children[0].Text -match 'Copied$' -and $script:SmokeClip -eq [string]$chipA.Tag -and [string]$chipB.Child.Children[0].Text -eq [string]$chipB.Tag)
            Wait-UiMilliseconds 1900
            $allBack = ([string]$chipA.Child.Children[0].Text -eq [string]$chipA.Tag -and $null -eq $script:ChipShown)
            $log.Add("Real mouse on chips '$($chipA.Tag)' then '$($chipB.Tag)': first shows Copied $aOn, second shows Copied and is on the clipboard $bOn, first went back $aBack, first again $aAgain, all back after the wait $allBack, mouse held by $([System.Windows.Input.Mouse]::Captured)")
            if (-not ($aOn -and $bOn -and $aBack -and $aAgain -and $allBack)) { $ok = $false; $log.Add('With the real mouse, Copied did not follow the chip that was clicked.') }
            # Control: two chips of the old kind, clicked the same way, must show the old fault.
            # If they do not, these clicks are not a test of it.
            $oldRow = @($ui.DomainInfoGrid.Children | Where-Object { $_ -is [System.Windows.Controls.WrapPanel] })[0]
            $oldA = New-DomainChip 'first.example.com' -OldTextBox; $oldB = New-DomainChip 'second.example.com' -OldTextBox
            [void]$oldRow.Children.Add($oldA); [void]$oldRow.Children.Add($oldB)
            Wait-UiMilliseconds 200
            & $realClick $oldA
            & $realClick $oldB
            $oldFault = ($script:SmokeClip -ne 'second.example.com')
            $log.Add("Control with the old text-box chips: clicking the second one copied '$script:SmokeClip' (old fault shown: $oldFault), mouse held by $([System.Windows.Input.Mouse]::Captured)")
            [void][System.Windows.Input.Mouse]::Capture($null)
            Reset-DomainChip
            $oldRow.Children.Remove($oldA); $oldRow.Children.Remove($oldB)
            if (-not $oldFault) { $ok = $false; $log.Add('The control did not show the old fault, so the real-mouse test does not prove the fix.') }
            $script:ClipboardHook = $null
            $ui.Tabs.SelectedIndex = 1
            Update-Ui
            Set-Status 'Ready.' 0    # the screenshots that follow should not show the simulated failure
            $log.Add("Chips in a row: first went back $firstBack, second shows Copied $secondOn, busy clipboard shows '$busyText', second went back $secondBack, retried until it worked $retried, went back by itself $revert")
            if (-not ($firstBack -and $secondOn -and $secondBack -and $retried -and $revert) -or $busyText -ne "Couldn't copy") { $ok = $false; $log.Add('Copying from the domain chips did not behave as expected.') }
            $areas = @(Get-ScreenAreas)
            $log.Add("Screens: $($areas.Count), first $([int]$areas[0].Width)x$([int]$areas[0].Height)")
            if ($areas.Count -lt 1 -or $areas[0].Width -lt 100) { $ok = $false; $log.Add('The screens could not be read, so the window position cannot be restored.') }

            $click = New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)
            Set-ConfirmStyle 'Tick'
            Update-ApplyState
            $tickShown = ($ui.ApplyTick.Visibility -eq 'Visible' -and $ui.ApplyTypedPanel.Visibility -eq 'Collapsed' -and $ui.ApplyTick.IsEnabled)
            $ui.ApplyTick.IsChecked = $true; $ui.ApplyTick.RaiseEvent($click)
            $armed = ($ui.ApplyConfirmBox.Text -ceq 'APPLY' -and $ui.ApplyButton.IsEnabled)
            $ui.ApplyConfirmBox.Text = ''
            $cleared = (-not $ui.ApplyTick.IsChecked -and -not $ui.ApplyButton.IsEnabled)
            Set-ConfirmStyle 'Typed'
            $typedBack = ($ui.ApplyTick.Visibility -eq 'Collapsed' -and $ui.ApplyTypedPanel.Visibility -eq 'Visible' -and -not $ui.ApplyButton.IsEnabled)
            $log.Add("Tick-box confirmations: shown $tickShown, armed $armed, cleared $cleared, typed again $typedBack")
            if (-not ($tickShown -and $armed -and $cleared -and $typedBack)) { $ok = $false; $log.Add('Tick-box confirmations did not behave as expected.') }
        }
        catch { $ok = $false; $log.Add("1.1.0 checks failed: $($_.Exception.Message) $($_.ScriptStackTrace)") }
        if ($ScreenshotDir) {
            if (-not (Test-Path -LiteralPath $ScreenshotDir)) { New-Item -ItemType Directory -Path $ScreenshotDir -Force | Out-Null }
            Set-AppTheme 'Light'
            try {
                if ($guideWindow) { $c = $guideWindow.Content; $guideWindow.Content = $null; Save-DetachedImage -Path (Join-Path $ScreenshotDir 'help-guide.png') -Element $c -Width 940 -Height 700 }
                if ($fixWindow) { $c = $fixWindow.Content; $fixWindow.Content = $null; Save-DetachedImage -Path (Join-Path $ScreenshotDir 'how-to-fix.png') -Element $c -Width 760 -Height 640 }
                if ($bannerWindow) { $c = $bannerWindow.Content; $bannerWindow.Content = $null; $shot = New-Object System.Windows.Controls.Border; $shot.Background = Get-Brush 'B.Bg'; $shot.Child = $c; Save-DetachedImage -Path (Join-Path $ScreenshotDir 'outgoing-notice.png') -Element $shot -Width 980 -Height 680 }
                if ($reportWindow) { $c = $reportWindow.Content; $reportWindow.Content = $null; $shot = New-Object System.Windows.Controls.Border; $shot.Background = Get-Brush 'B.Bg'; $shot.Child = $c; Save-DetachedImage -Path (Join-Path $ScreenshotDir 'report-builder.png') -Element $shot -Width 1040 -Height 740 }
                if ($confirmWindow) { $c = $confirmWindow.Content; $confirmWindow.Content = $null; $shot = New-Object System.Windows.Controls.Border; $shot.Child = $c; Save-DetachedImage -Path (Join-Path $ScreenshotDir 'confirm-changes.png') -Element $shot -Width 760 -Height 570 }
            }
            catch { $ok = $false; $log.Add("Dialog screenshots failed: $($_.Exception.Message)") }
            # A review workbook can be read through with no connection: every row with its decision.
            $script:SmokeWorkbookRows = @(
                (New-Object PSObject -Property ([ordered]@{ Status = 'Will change'; Name = 'Ann Archer'; Type = 'User'; ChangedIn = 'Active Directory'; CurrentAddress = 'ann@old.example.com'; NewAddress = 'ann@new.example.org'; CurrentUPN = 'ann@old.example.com'; ProposedUPN = 'ann@new.example.org'; Reason = ''; Sheet = 'Users Review'; Row = '2' })),
                (New-Object PSObject -Property ([ordered]@{ Status = 'Will change'; Name = 'Sales Team'; Type = 'Distribution group'; ChangedIn = 'Microsoft 365 (cloud-only)'; CurrentAddress = 'sales@old.example.com'; NewAddress = 'sales@new.example.org'; CurrentUPN = ''; ProposedUPN = ''; Reason = ''; Sheet = 'Groups Review'; Row = '2' })),
                (New-Object PSObject -Property ([ordered]@{ Status = 'Stays as it is'; Name = 'Bob Baker'; Type = 'User'; ChangedIn = 'Active Directory'; CurrentAddress = 'bob@old.example.com'; NewAddress = ''; CurrentUPN = 'bob@old.example.com'; ProposedUPN = ''; Reason = ''; Sheet = 'Users Review'; Row = '3' })),
                (New-Object PSObject -Property ([ordered]@{ Status = 'To look at'; Name = 'Front Desk'; Type = 'User'; ChangedIn = 'Active Directory'; CurrentAddress = 'frontdesk@old.example.com'; NewAddress = ''; CurrentUPN = 'frontdesk@old.example.com'; ProposedUPN = ''; Reason = 'The email address decision is still needed (not Yes, No or N/A).'; Sheet = 'Users Review'; Row = '14' })),
                (New-Object PSObject -Property ([ordered]@{ Status = 'Nothing to change'; Name = 'Printer'; Type = 'User'; ChangedIn = 'Active Directory'; CurrentAddress = ''; NewAddress = ''; CurrentUPN = 'printer@demo.local'; ProposedUPN = ''; Reason = ''; Sheet = 'Users Review'; Row = '15' })))
            try {
                $wbResult = [pscustomobject]@{ Folder = $state.Paths.Folder; Workbook = 'Review.xlsx'; OldDomain = 'old.example.com'; NewDomain = 'new.example.org'; UpnMode = 'KeepUpnPrefix'; NotImportedFile = ''; Lists = @(); NotImported = @()
                    Counts = [pscustomobject]@{ Rows = 5; Yes = 2; No = 1; NotApplicable = 1; NotImported = 1 }; Rows = @($script:SmokeWorkbookRows) }
                $wbWindow = Show-WorkbookImport -NoShow -Result $wbResult
                $wbRows = Show-RowsDialog -Heading 'Review workbook: every row' -Intro 'x' -Rows @($wbWindow.Tag.RowsButton.Tag) -NoShow
                $wbFilters = @($wbRows.Tag.Filters | ForEach-Object { [string]$_.Content })
                $wbOk = ($null -ne $wbWindow.Tag.RowsButton -and @($wbRows.Tag.Rows).Count -eq 5 -and $wbFilters -contains 'All: 5' -and $wbFilters -contains 'Will change: 2' -and $wbFilters -contains 'To look at: 1' -and
                    $wbFilters -contains 'Stays as it is: 1' -and $wbFilters -contains 'Nothing to change: 1' -and $ui.WorkbookButton.IsEnabled)
                $log.Add("Review workbook without a connection: every row can be viewed $wbOk (filters: $($wbFilters -join ' | '))")
                if (-not $wbOk) { $ok = $false; $log.Add('The rows of a review workbook cannot be viewed as expected.') }
            }
            catch { $ok = $false; $log.Add("Review workbook rows failed: $($_.Exception.Message)") }
            # Every other window too, so each can be looked at after a change (one look for every window).
            $shots = @(
                @('notice-options.png', 1200, 760, { Show-NoticeOptions -Rows $state.Preflight.Plan -NoShow }),
                @('announcement-options.png', 1200, 760, { Show-NoticeOptions -Rows $state.Preflight.Plan -Announcement (Get-AnnouncementDomains) -NoShow }),
                @('send-notices.png', 760, 780, { Show-SendNotices -Rows $state.Preflight.Plan -Options @{ ChangeDate = 'Monday'; Organization = 'Example Org'; Contact = '' } -NoShow }),
                @('send-both.png', 760, 900, {
                        $w = Show-SendNotices -Rows $state.Preflight.Plan -Options @{ ChangeDate = 'Monday'; Organization = 'Example Org'; Contact = '' } -About (Get-AnnouncementDomains) -Mode 'Both' -NoShow
                        $at = (Get-Date).ToString('s')
                        Set-SendResultsView -Panel $w.Tag.Results -Rows @(
                            [pscustomobject]@{ Status = 'OK'; Result = 'SENT'; Name = 'one@example.com'; To = 'one@example.com'; Error = ''; Time = $at; What = 'Announcement' },
                            [pscustomobject]@{ Status = 'OK'; Result = 'ALREADY SENT'; Name = 'two@example.org'; To = 'two@example.org'; Error = ''; Time = $at; What = 'Announcement' },
                            [pscustomobject]@{ Status = 'OK'; Result = 'SENT'; Name = 'Jane Smith'; To = 'jane.smith@old.example.com'; Error = ''; Time = $at; What = 'Notice' },
                            [pscustomobject]@{ Status = 'ERROR'; Result = 'FAILED'; Name = 'Front Desk'; To = 'frontdesk@old.example.com'; Error = 'The mailbox is full.'; Time = $at; What = 'Notice' },
                            [pscustomobject]@{ Status = 'WARN'; Result = 'NOT SENT'; Name = 'Pat Onprem'; To = 'pat@old.example.com'; Error = 'The run was stopped before this one. Send again to continue.'; Time = $at; What = 'Notice' })
                        $w.Tag.Results.Visibility = 'Visible'
                        $w }),
                @('names-editor.png', 900, 640, { Show-NamesEditor -Text "jsmith`r`nalice.doe@old.example.com`r`n# a note`r`nSales Team" -NoShow }),
                @('rows-window.png', 980, 600, { Show-RowsDialog -Heading 'Microsoft 365 comparison' -Intro 'Rows marked WARN usually mean the directory sync has not run yet. Nothing was changed.' -Rows @($state.Preflight.Plan | Select-Object -First 8) -ReportName 'Check: every account' -NoShow }),
                @('ou-picker.png', 620, 600, { Show-OuPicker -Ous @(Get-SmtpMigrationOrganizationalUnits) -NoShow }),
                @('group-picker.png', 720, 600, { Show-GroupPicker -Initial '' -NoShow }),
                @('workbook-rows.png', 980, 600, { Show-RowsDialog -Heading 'Review workbook: every row' -Intro 'Every row of the workbook with what was decided for it. This is the workbook only: no directory was asked, and nothing is changed.' -Rows @($script:SmokeWorkbookRows) -NoShow }),
                @('review-workbook.png', 780, 640, { Show-WorkbookImport -NoShow -Result ([pscustomobject]@{
                            Folder = $state.Paths.Folder; Workbook = 'Review.xlsx'; OldDomain = 'old.example.com'; NewDomain = 'new.example.org'; UpnMode = 'KeepUpnPrefix'; NotImportedFile = ''
                            Counts = [pscustomobject]@{ Rows = 24; Yes = 17; No = 3; NotApplicable = 2; NotImported = 2 }
                            Lists = @(
                                [pscustomobject]@{ Key = 'AD-Email'; Label = 'Email addresses, changed in Active Directory'; Directory = 'AD'; Change = 'Smtp'; UpdateUpn = $true; Count = 11; File = (Join-Path $state.Paths.Folder 'Workbook-AD-Email.csv') },
                                [pscustomobject]@{ Key = 'Cloud-Email'; Label = 'Email addresses, changed in Microsoft 365 (cloud-only)'; Directory = 'EXO'; Change = 'Smtp'; UpdateUpn = $false; Count = 5; File = (Join-Path $state.Paths.Folder 'Workbook-Cloud-Email.csv') },
                                [pscustomobject]@{ Key = 'AD-SignInOnly'; Label = 'Sign-in names only, changed in Active Directory'; Directory = 'AD'; Change = 'UpnOnly'; UpdateUpn = $false; Count = 1; File = (Join-Path $state.Paths.Folder 'Workbook-AD-SignInOnly.csv') })
                            NotImported = @(
                                [pscustomobject]@{ Sheet = 'Users Review'; Row = 14; Name = 'Front Desk'; Type = 'User'; CurrentEmail = 'frontdesk@old.example.com'; CurrentSignInName = 'frontdesk@old.example.com'; Reason = 'The email address decision is still needed (not Yes, No or N/A).' },
                                [pscustomobject]@{ Sheet = 'Users Review'; Row = 19; Name = 'Scanner'; Type = 'User'; CurrentEmail = ''; CurrentSignInName = 'scanner@old.example.com'; Reason = 'The sign-in name decision is still needed (not Yes, No or N/A).' })
                            Rows = @($script:SmokeWorkbookRows)
                        }) }),
                @('update-install.png', 560, 640, { $was = [string]$upd.State; $rel = $upd.Release; $null = Set-AppUpdatePreview 'Ready'; $uw = Show-AppUpdateInstallDialog -NoShow; $upd.Release = $rel; $null = Set-AppUpdateState $was; $uw }),
                @('message.png', 520, 260, { Show-AppDialog -Title 'The report was saved' -Text 'The report has 24 rows. Open the folder to see it, or copy the path.' -Kind 'Information' -Path (Join-Path $state.Paths.Folder 'Report.pdf') -PathLabel 'Saved to' -NoShow }),
                @('message-error.png', 520, 240, { Show-AppDialog -Title 'Could not connect' -Text 'The directory did not answer. Check the server name in Step 1 and that this computer can reach it, then try again.' -Kind 'Error' -NoShow }),
                @('typed-confirm.png', 520, 300, { Show-TypedConfirm -Title 'Add a sign-in suffix' -Word 'ADD' -ActionText 'Add suffix' -Text "Add 'new.example.gov' as a sign-in (UPN) suffix for the whole forest?" -NoShow })
            )
            $framed = New-Object System.Collections.Generic.List[string]
            $linkLike = New-Object System.Collections.Generic.List[string]
            foreach ($bare in @(Get-LinkStyleButtons $window.Content)) { $linkLike.Add("main window: $bare") }
            foreach ($one in $shots) {
                try {
                    $w = & $one[3]
                    if ($null -eq $w) { $log.Add("No window for $($one[0])"); continue }
                    $c = $w.Content
                    foreach ($bare in @(Get-LinkStyleButtons $c)) { $linkLike.Add("$($one[0]): $bare") }
                    $w.Content = $null
                    if (($c -is [System.Windows.Controls.DockPanel]) -and ([string]$c.Children[0].Name -eq 'DialogFooter')) { $framed.Add([string]$one[0]) }
                    $shot = New-Object System.Windows.Controls.Border; $shot.Background = Get-Brush 'B.Bg'; $shot.Child = $c
                    Save-DetachedImage -Path (Join-Path $ScreenshotDir $one[0]) -Element $shot -Width $one[1] -Height $one[2]
                    try { if ($w.Tag -is [hashtable] -and $w.Tag.ContainsKey('Sending')) { $w.Tag.Sending = $false }; $w.Close() } catch { }
                }
                catch { $ok = $false; $log.Add("Window screenshot $($one[0]) failed: $($_.Exception.Message) $($_.ScriptStackTrace)") }
            }
            foreach ($menuShot in @('Select', 'Pilot', 'Notify', 'Export')) {
                try {
                    $mp = $ui["${menuShot}Menu"]; $c = $mp.Child; $mp.Child = $null
                    $shot = New-Object System.Windows.Controls.Border; $shot.Background = Get-Brush 'B.Bg'; $shot.Child = $c
                    Save-DetachedImage -Path (Join-Path $ScreenshotDir "menu-$($menuShot.ToLower()).png") -Element $shot -Width 340 -Height 300
                    $shot.Child = $null; $mp.Child = $c
                }
                catch { $ok = $false; $log.Add("Menu screenshot $menuShot failed: $($_.Exception.Message)") }
            }
            try {
                # The pop-up calendar of the notice window, drawn on its own.
                $cw = Show-NoticeOptions -Rows $state.Preflight.Plan -NoShow
                $cp = $cw.Tag.Popup; $c = $cp.Child; $cp.Child = $null
                foreach ($bare in @(Get-LinkStyleButtons $c)) { $linkLike.Add("calendar: $bare") }
                $shot = New-Object System.Windows.Controls.Border; $shot.Background = Get-Brush 'B.Bg'; $shot.Child = $c
                Save-DetachedImage -Path (Join-Path $ScreenshotDir 'calendar.png') -Element $shot -Width 420 -Height 440
                $shot.Child = $null
                $cw.Close()
            }
            catch { $ok = $false; $log.Add("Calendar screenshot failed: $($_.Exception.Message)") }
            $log.Add("One button design: $($linkLike.Count) action(s) drawn as a bare text link: '$($linkLike -join ', ')'")
            if ($linkLike.Count) { $ok = $false; $log.Add('Every clickable action must look like a button (see AGENTS.md).') }
            $log.Add("Window frames: $($framed.Count) of $($shots.Count) windows drawn with the shared frame and footer: $($framed -join ', ')")
            foreach ($must in @('update-install.png', 'send-both.png', 'review-workbook.png', 'names-editor.png', 'rows-window.png', 'ou-picker.png', 'group-picker.png', 'typed-confirm.png', 'send-notices.png')) { if ($framed -notcontains $must) { $ok = $false; $log.Add("$must is not drawn with the shared frame.") } }
            try { if ($guideWindow) { $guideWindow.Close() }; if ($fixWindow) { $fixWindow.Close() }; if ($confirmWindow) { $confirmWindow.Close() } } catch { }
            Save-WindowImage (Join-Path $ScreenshotDir 'hero.png')
            $ui.Tabs.SelectedIndex = 0
            Save-WindowImage (Join-Path $ScreenshotDir 'connect.png')
            Set-AppUpdatePreview 'Downloading'
            $ui.Tabs.SelectedIndex = 1
            Save-WindowImage (Join-Path $ScreenshotDir 'update-notice.png')
            $progress = Find-NamedElement $ui.UpdateNoticeHost 'UpdateProgress'
            $noticeTexts = @(Get-LogicalText $ui.UpdateNoticeHost.Content)
            $log.Add("Notice texts: $($noticeTexts.Count); summary: $(@($noticeTexts | Where-Object { $_ -match 'Details shows' }) -join '')")
            if ((@($noticeTexts) -match "^What's new") -or -not (@($noticeTexts) -match 'Details shows')) { $ok = $false; $log.Add('The update notice is not compact: it should show a one-line summary, not the release notes.') }
            $log.Add("Notice progress value: $(if ($progress) { $progress.Value } else { 'missing' })")
            if (-not $progress -or [int]$progress.Value -ne 46) { $ok = $false }
            Set-AppUpdatePreview 'Available'
            Set-AppTheme 'Dark'
            $ui.SettingsTab.IsSelected = $true
            Save-WindowImage (Join-Path $ScreenshotDir 'settings-dark.png')
            $ui.Tabs.SelectedIndex = 1
            Save-WindowImage (Join-Path $ScreenshotDir 'migrate-dark.png')
            Set-AppTheme 'Light'
            $ui.SettingsTab.IsSelected = $true
            Save-WindowImage (Join-Path $ScreenshotDir 'settings-light.png')
            # A 1280 x 768 screen leaves the window 1280 x 728 above the taskbar. Every step of the
            # Migrate page must fit in that, with no page scrollbar, in each of its three states.
            try {
                $window.WindowState = 'Normal'; $window.Left = 0; $window.Top = 0; $window.Width = 1280; $window.Height = 728
                $ui.Tabs.SelectedIndex = 1
                Update-Ui; Set-ResponsiveLayout; Update-Ui
                $log.Add("1280x768 window: $([int]$window.ActualWidth)x$([int]$window.ActualHeight), menu $($ui.Tabs.TabStripPlacement), page $([int]$ui.MigrateScroll.ActualWidth)x$([int]$ui.MigrateScroll.ActualHeight)")
                if ([int]$window.ActualWidth -ne 1280 -or [int]$window.ActualHeight -ne 728) { $ok = $false; $log.Add('The test screen is too small to open a 1280 x 728 window.') }
                $fits = {
                    param([string]$What, [object[]]$Elements, [bool]$StepsBarAllowed)
                    Set-MigrateLayout; $ui.MigrateGrid.UpdateLayout(); Update-Ui; Set-MigrateLayout; $ui.MigrateGrid.UpdateLayout(); Update-Ui
                    $bad = @($Elements | Where-Object { -not (Test-InsideElement $_ $ui.MigrateScroll) } | ForEach-Object { [string]$_.Name })
                    $pageBar = [string]$ui.MigrateScroll.ComputedVerticalScrollBarVisibility
                    $stepsBar = $(if ($ui.StepsScroll.IsVisible) { [string]$ui.StepsScroll.ComputedVerticalScrollBarVisibility } else { 'Hidden' })
                    $log.Add("1280x768 ${What}: page scrollbar $pageBar, steps scrollbar $stepsBar, steps $([int]$ui.StepsScroll.ActualHeight) of $([int]$ui.StepsGrid.ActualHeight), list $([int]$ui.PlanGrid.ActualHeight), cut off: '$($bad -join ', ')'")
                    return ($bad.Count -eq 0 -and $pageBar -ne 'Visible' -and ($StepsBarAllowed -or $stepsBar -ne 'Visible'))
                }
                $noticeWas = $ui.UpdateNoticeHost.Visibility
                $ui.UpdateNoticeHost.Visibility = 'Hidden'
                $state.SetupCollapsed = $true
                $afterCheck = & $fits 'after a check' @($ui.SetupShowButton, $ui.PreflightButton, $ui.FixButton, $ui.PlanGrid, $ui.PlanActions, $ui.Step5Card, $ui.ApplyButton, $ui.SyncButton, $ui.ReconcileButton) $false
                $listRoom = $ui.PlanGrid.ActualHeight -ge 150
                # The commands under the list: one line of groups at this width, and menus that open and close.
                $barOneLine = ($ui.PlanActions.ActualHeight -le 46)
                $menusOk = $true
                foreach ($menuName in @('Select', 'Pilot', 'Notify', 'Export')) {
                    $mb = [System.Windows.Controls.Button]$ui["${menuName}MenuButton"]; $mp = $ui["${menuName}Menu"]
                    $menuClick = New-Object System.Windows.RoutedEventArgs ([System.Windows.Controls.Button]::ClickEvent)
                    $mb.RaiseEvent($menuClick); Update-Ui
                    $opened = [bool]$mp.IsOpen
                    $mp.IsOpen = $false; Update-Ui
                    if (-not $opened -or $mp.IsOpen) { $menusOk = $false }
                }
                $ui.SelectMenu.IsOpen = $true; Update-Ui
                $invertClick = New-Object System.Windows.RoutedEventArgs ([System.Windows.Controls.Button]::ClickEvent)
                ([System.Windows.Controls.Button]$ui.SelectInvertButton).RaiseEvent($invertClick); Update-Ui
                $closesOnChoice = (-not $ui.SelectMenu.IsOpen)
                $ui.PlanGrid.UnselectAll()
                # Focus must not change a button's size: 1.1.9 thickened the border and the whole bar moved by a pixel.
                [void]$ui.PreflightButton.Focus(); Update-Ui
                $barBefore = "$($ui.ExportMenuButton.ActualHeight) $($ui.PlanActions.ActualHeight) $($ui.FixButton.TranslatePoint((New-Object System.Windows.Point(0, 0)), $window).Y)"
                [void]$ui.ExportMenuButton.Focus(); Update-Ui
                $barFocused = "$($ui.ExportMenuButton.ActualHeight) $($ui.PlanActions.ActualHeight) $($ui.FixButton.TranslatePoint((New-Object System.Windows.Point(0, 0)), $window).Y)"
                $focusKept = ($barBefore -eq $barFocused)
                $log.Add("Focus keeps the layout: focused $([bool]$ui.ExportMenuButton.IsKeyboardFocused), before '$barBefore', focused '$barFocused'")
                if (-not $focusKept) { $ok = $false; $log.Add('A focused button changed size or moved the bar.') }
                $ui.NotifyMenu.IsOpen = $true; Update-Ui
                Save-WindowImage (Join-Path $ScreenshotDir 'action-bar.png')
                $ui.NotifyMenu.IsOpen = $false; Update-Ui
                $log.Add("Action bar: one line at 1280 wide $barOneLine ($([int]$ui.PlanActions.ActualHeight) px), every menu opens and closes $menusOk, a menu closes when something in it is chosen $closesOnChoice")
                if (-not ($barOneLine -and $menusOk -and $closesOnChoice)) { $ok = $false; $log.Add('The bar under the list is not on one line, or a menu did not open and close.') }
                Save-WindowImage (Join-Path $ScreenshotDir 'fit-1280x768.png')
                $state.SetupCollapsed = $false
                # With both open the page may scroll on a screen this small, but steps 2 and 3 are shown whole.
                [void](& $fits 'with the settings open' @($ui.SetupHideButton, $ui.PreflightButton) $true)
                $withSettings = ($ui.StepsScroll.IsVisible -and [string]$ui.StepsScroll.ComputedVerticalScrollBarVisibility -ne 'Visible' -and $ui.PlanGrid.ActualHeight -ge 150)
                # Dragging the handle changes the height of steps 2 and 3, within limits.
                $before = $ui.StepsScroll.ActualHeight
                Set-LayoutNumber 'SetupHeight' 130; Set-MigrateLayout; $ui.MigrateGrid.UpdateLayout()
                $small = $ui.StepsScroll.ActualHeight
                Set-LayoutNumber 'SetupHeight' 5000; Set-MigrateLayout; $ui.MigrateGrid.UpdateLayout()
                $large = $ui.StepsScroll.ActualHeight
                $stillFits = ([Math]::Abs($large - $ui.StepsGrid.ActualHeight) -lt 1)
                $script:AppSettings.Layout.Remove('SetupHeight')
                $log.Add("Resizable steps: $([int]$before) by default, $([int]$small) when dragged small, $([int]$large) when dragged large")
                # Every drag handle can be seen and found: a grip with a resize cursor and a tooltip,
                # between the menu and the page, between steps 2 and 3, under the box for names,
                # between the settings and the list, and above the activity log.
                $sideSizer = Get-TabPart 'SideSizer'
                $grips = @($ui.SetupSizer, $ui.StepsGap, $ui.NamesSizer, $ui.LogSizer, $sideSizer, $ui.Step5Sizer, $ui.ToolsSizer, $ui.RunsSizer)
                $gripsOk = (@($grips | Where-Object { $_ -and $_.ToolTip -and ([string]$_.Cursor -match '^Size') }).Count -eq 8)
                $gripsShown = [bool]($sideSizer -and $sideSizer.IsVisible -and $ui.SetupSizer.IsVisible -and $ui.StepsGap.IsVisible -and $ui.NamesSizer.IsVisible -and $ui.NamesExpandButton.IsVisible -and $ui.SetupSizer.ActualHeight -ge 10 -and $ui.StepsGap.ActualWidth -ge 10)
                $namesBefore = $ui.IdentityListBox.ActualHeight
                $ui.NamesSizer.RaiseEvent((New-Object System.Windows.Controls.Primitives.DragDeltaEventArgs 0, 40))
                $ui.MigrateGrid.UpdateLayout()
                $namesAfter = $ui.IdentityListBox.ActualHeight
                $script:AppSettings.Layout.Remove('NamesHeight')
                Set-LayoutNumber 'Step2Width' 420; Set-StepsSplit; $ui.MigrateGrid.UpdateLayout()
                $step2Dragged = $ui.Step2Card.ActualWidth
                $script:AppSettings.Layout.Remove('Step2Width'); Set-StepsSplit
                Set-LayoutNumber 'SideWidth' 260; Set-ResponsiveLayout; $window.UpdateLayout()
                $menuDragged = (Get-TabPart 'HeaderPanel').ActualWidth
                $script:AppSettings.Layout.Remove('SideWidth'); Set-ResponsiveLayout; $window.UpdateLayout()
                $menuBack = (Get-TabPart 'HeaderPanel').ActualWidth
                Set-MigrateLayout; $ui.MigrateGrid.UpdateLayout()
                $editor = Show-NamesEditor -Text "jdoe`r`n# a note`r`nJane Smith" -NoShow
                $editorOk = ([string]$editor.Tag.Count.Text -eq '2 name(s), 1 note line(s) starting with #' -and [string]$editor.Tag.Numbers.Text -eq "1`r`n2`r`n3" -and [string]$editor.Tag.Box.Text -match 'Jane Smith')
                $editor.Close()
                Set-ReasonWidth; $ui.PlanGrid.UpdateLayout()
                $listColumns = @($ui.PlanGrid.Columns | Where-Object { [string]$_.Visibility -eq 'Visible' })
                $reasonFills = (@($listColumns | Where-Object { [string]$_.Header -eq 'Reason' })[0].ActualWidth -ge 279 -and @($listColumns | Where-Object { [string]$_.Header -eq 'Input' })[0].ActualWidth -ge 209 -and @($listColumns | Where-Object { [string]$_.Header -eq 'Name' })[0].ActualWidth -ge 149)
                $log.Add("Drag handles: all eight have a grip, cursor and tooltip $gripsOk, shown $gripsShown, names box $([int]$namesBefore) then $([int]$namesAfter) after a 40 px drag, step 2 dragged to $([int]$step2Dragged), menu dragged to $([int]$menuDragged) and back to $([int]$menuBack), large editor $editorOk, list columns keep their width and the reason column fills $reasonFills")
                if (-not ($gripsOk -and $gripsShown -and [Math]::Abs($namesAfter - $namesBefore - 40) -le 2 -and [Math]::Abs($step2Dragged - 420) -le 2 -and [Math]::Abs($menuDragged - 260) -le 2 -and [Math]::Abs($menuBack - 210) -le 2 -and $editorOk -and $reasonFills)) { $ok = $false; $log.Add('A drag handle, the large editor for names or the list columns are not as expected.') }
                $keptPlan = $state.Preflight
                $state.Preflight = $null
                $beforeCheck = & $fits 'before a check' @($ui.Step2Card, $ui.Step3Card, $ui.PreflightButton, $ui.Step5Card, $ui.ApplyButton, $ui.SyncButton) $false
                # Every section can be resized or folded before the first check too, and Reset layout undoes it all.
                $startGrips = [bool]($ui.SetupSizer.IsVisible -and $ui.SetupHideButton.IsVisible -and $ui.Step5Sizer.IsVisible -and $ui.StepsGap.IsVisible)
                $stepsWhole = $ui.StepsScroll.ActualHeight
                $ui.SetupSizer.RaiseEvent((New-Object System.Windows.Controls.Primitives.DragDeltaEventArgs 0, -90)); $ui.MigrateGrid.UpdateLayout()
                $stepsDragged = $ui.StepsScroll.ActualHeight
                $ui.SetupHideButton.RaiseEvent((New-Object System.Windows.RoutedEventArgs ([System.Windows.Controls.Button]::ClickEvent))); $ui.MigrateGrid.UpdateLayout()
                $foldedStart = [bool]($ui.SetupSummaryBar.IsVisible -and -not $ui.StepsScroll.IsVisible)
                $ui.Step5Sizer.RaiseEvent((New-Object System.Windows.Controls.Primitives.DragCompletedEventArgs 0, 20, $false)); $ui.MigrateGrid.UpdateLayout()
                $step5Folded = [bool](-not $ui.Step5Extra.IsVisible -and $ui.ApplyButton.IsVisible)
                Set-LayoutNumber 'ToolsHeight' 150; Set-LayoutNumber 'RunsHeight' 240; Set-PageSplits
                $pagesSized = ([int]$ui.ToolsScroll.Height -eq 150 -and [int]$ui.RunsGrid.Height -eq 240)
                $ui.ResetLayoutButton.RaiseEvent((New-Object System.Windows.RoutedEventArgs ([System.Windows.Controls.Button]::ClickEvent))); $ui.MigrateGrid.UpdateLayout(); Update-Ui
                $resetOk = [bool]($script:AppSettings.Layout.Count -eq 0 -and $ui.StepsScroll.IsVisible -and $ui.Step5Extra.IsVisible -and [Math]::Abs($ui.StepsScroll.ActualHeight - $stepsWhole) -le 2 -and [int]$ui.RunsGrid.Height -eq 158 -and [double]::IsNaN($ui.ToolsScroll.Height))
                $log.Add("Adjustable from the start: handles and fold button shown before a check $startGrips, steps $([int]$stepsWhole) then $([int]$stepsDragged) after a 90 px drag, folded by hand $foldedStart, Step 5 folded $step5Folded, Reports and Undo sized $pagesSized, Reset layout puts it all back $resetOk")
                if (-not ($startGrips -and $stepsDragged -lt $stepsWhole - 60 -and $foldedStart -and $step5Folded -and $pagesSized -and $resetOk)) { $ok = $false; $log.Add('A section cannot be adjusted before the first check, or Reset layout did not undo it.') }
                $sideBySide = ([System.Windows.Controls.Grid]::GetRow($ui.Step3Card) -eq 0)
                Save-WindowImage (Join-Path $ScreenshotDir 'fit-1280x768-settings.png')
                $state.Preflight = $keptPlan
                $state.SetupCollapsed = $true
                Set-MigrateLayout; $ui.MigrateGrid.UpdateLayout(); Update-Ui
                $ui.UpdateNoticeHost.Visibility = $noticeWas
                $log.Add("1280x768 fits: after a check $afterCheck (list room $listRoom), settings open $withSettings, dragged $stillFits, before a check $beforeCheck (cards side by side $sideBySide)")
                if (-not ($afterCheck -and $listRoom -and $withSettings -and $stillFits -and $beforeCheck -and $sideBySide)) { $ok = $false; $log.Add('The Migrate page does not fit a 1280 x 768 screen.') }
                if (-not ($small -lt $before -and $large -ge $before -and $small -ge 119 -and $small -le 131)) { $ok = $false; $log.Add('Dragging the handle did not resize steps 2 and 3.') }
            }
            catch { $ok = $false; $log.Add("1280x768 checks failed: $($_.Exception.Message) $($_.ScriptStackTrace)") }
            # Narrow window: the menu moves to the top and cards stack.
            $window.Width = 820
            Update-Ui; Set-ResponsiveLayout
            $ui.Tabs.SelectedIndex = 1
            Save-WindowImage (Join-Path $ScreenshotDir 'narrow.png')
            $log.Add("Narrow layout menu: $($ui.Tabs.TabStripPlacement)")
            if ([string]$ui.Tabs.TabStripPlacement -ne 'Top') { $ok = $false }
        }
        # Release notes must never become markup (checked with an <img onerror> line).
        Set-AppUpdatePreview 'Available'
        $upd.Release.Notes = "- <img src=x onerror=alert(1)> stays plain text`n- Second line"
        Update-AppUpdateViews
        $window.UpdateLayout(); Update-Ui
        # Check the card the notice draws, through its logical tree (no render needed).
        $card = New-WhatsNewCard
        $texts = @(Get-LogicalText $card)
        $images = @(Get-LogicalText $card -Images)
        if (-not (@($texts) -match 'onerror') -or $images.Count) {
            $ok = $false; $log.Add("The <img> line was not shown as plain text. Texts: $((@($texts) | Select-Object -First 8) -join ' | '); images: $($images.Count)")
        }
        else { $log.Add('Release notes rendered as plain text.') }
    }
    catch { $ok = $false; $log.Add("ERROR: $($_.Exception.Message) $($_.ScriptStackTrace)") }
    # Last, because it changes the demo accounts: tick the box instead of typing the word,
    # click Apply and answer the pop-up. The changes must really be made (1.1.2 refused with
    # "Confirmation must be exactly APPLY" because the tick was cleared as the work started).
    try {
        $ui.PreflightButton.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
        Set-ConfirmStyle 'Tick'
        Update-ApplyState
        $ui.ApplyTick.IsChecked = $true
        $ui.ApplyTick.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
        $tickArmed = [bool]$ui.ApplyButton.IsEnabled
        Set-Busy $true
        $keptWhileBusy = ([bool]$ui.ApplyTick.IsChecked -and $ui.ApplyConfirmBox.Text -ceq 'APPLY')
        Set-Busy $false
        $script:SmokeConfirm = $true
        $ui.ApplyButton.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
        $script:SmokeConfirm = $false
        $changed = @(@($state.Results) | Where-Object { $_ -and $_.Result -eq 'SUCCESS' }).Count
        $tickAfter = [bool]$ui.ApplyTick.IsChecked
        Set-ConfirmStyle 'Typed'
        $log.Add("Tick box then Apply: button ready $tickArmed, tick kept while busy $keptWhileBusy, accounts changed $changed, tick cleared afterwards $(-not $tickAfter)")
        if (-not $tickArmed -or -not $keptWhileBusy -or $changed -lt 1 -or $tickAfter) { $ok = $false; $log.Add('Applying with the tick box did not work.') }
        # That run must now be in the list on the Undo page, and choosing it fills in its backup.
        $ui.UndoTab.IsSelected = $true
        Update-RunHistory
        $runNow = @($state.Runs | Where-Object { [string]$_.BackupPath -eq [string]$state.Paths.BackupJson })
        if ($runNow.Count) { $ui.RunsGrid.SelectedItem = $runNow[0] }
        $runPicked = ($runNow.Count -eq 1 -and $ui.BackupBox.Text -eq [string]$state.Paths.BackupJson)
        $log.Add("Past runs: $(@($state.Runs).Count) listed, this run found $($runNow.Count), state '$(if ($runNow.Count) { $runNow[0].State })', where '$(if ($runNow.Count) { $runNow[0].Where })', changed '$(if ($runNow.Count) { $runNow[0].Changed })', choosing it fills the backup box $runPicked")
        if (-not $runPicked -or $runNow[0].State -ne 'Applied' -or $runNow[0].Where -ne 'Demo' -or [int]$runNow[0].Changed -ne $changed) { $ok = $false; $log.Add('The run just applied is not listed correctly on the Undo page.') }
        # Deleting past runs: a throw-away run is listed, kept when the question is answered No,
        # deleted on Yes, and with "Never ask" deleted without a question. The open run is never deleted.
        try {
            $runRoot = $ui.OutputBox.Text.Trim()
            $mkRun = { param($Name) $dir = Join-Path $runRoot $Name; New-Item -ItemType Directory -Path $dir -Force | Out-Null; Set-Content -LiteralPath (Join-Path $dir 'PreChange-Backup.json') -Value '{ "Kind": "Addresses", "Settings": { "Mode": "Demo" }, "Objects": [] }' -Encoding UTF8; $Name }
            $find = { param($Name) @($state.Runs | Where-Object { [string]$_.Folder -eq $Name }) }
            $a = & $mkRun 'ZZ-window-test-run-1'; $b = & $mkRun 'ZZ-window-test-run-2'
            Update-RunHistory
            $listed = (@(& $find $a).Count -eq 1 -and @(& $find $b).Count -eq 1)
            $ui.RunsGrid.SelectedItems.Clear(); [void]$ui.RunsGrid.SelectedItems.Add(@(& $find $a)[0]); [void]$ui.RunsGrid.SelectedItems.Add(@(& $find $b)[0])
            $armed = ($ui.RunsDeleteButton.IsEnabled -and [string]$ui.RunsDeleteButton.Content -eq 'Delete 2 selected...')
            $wasConfirm = $script:SmokeConfirm; $wasMode = $script:AppSettings.RunDeleteConfirm
            $script:AppSettings.RunDeleteConfirm = 'Always'; $script:SmokeConfirm = $false
            Remove-PastRuns -Runs @(& $find $a)
            $keptOnNo = (Test-Path -LiteralPath (Join-Path $runRoot $a))
            $script:SmokeConfirm = $true
            Remove-PastRuns -Runs @(& $find $a)
            $goneOnYes = (-not (Test-Path -LiteralPath (Join-Path $runRoot $a)) -and @(& $find $a).Count -eq 0)
            $script:AppSettings.RunDeleteConfirm = 'Never'; $script:SmokeConfirm = $false
            Remove-PastRuns -Runs @(& $find $b)
            $goneNoQuestion = (-not (Test-Path -LiteralPath (Join-Path $runRoot $b)))
            Remove-PastRuns -Runs @($state.Runs | Where-Object { [string]$_.BackupPath -eq [string]$state.Paths.BackupJson })
            $openKept = (Test-Path -LiteralPath ([string]$state.Paths.BackupJson))
            $script:SmokeConfirm = $wasConfirm; $script:AppSettings.RunDeleteConfirm = $wasMode
            $log.Add("Delete past runs: listed $listed, button for two $armed, kept on No $keptOnNo, deleted on Yes $goneOnYes, deleted without a question when set to never ask $goneNoQuestion, open run kept $openKept")
            if (-not ($listed -and $armed -and $keptOnNo -and $goneOnYes -and $goneNoQuestion -and $openKept)) { $ok = $false; $log.Add('Deleting past runs did not work as expected.') }
        }
        catch { $ok = $false; $log.Add("Delete past runs failed: $($_.Exception.Message) $($_.ScriptStackTrace)") }
        # Batches: saved files are listed with their status, a batch can be checked from the list
        # (which links it to its run), marked skipped, and failures of a run become a new batch.
        try {
            $bFolder = Join-Path $state.Paths.Folder 'Batches'
            $bFiles = @(Export-SmtpMigrationBatches -Preflight $state.Preflight -BatchSize 2 -OutputFolder $bFolder)
            $setPath = Join-Path $bFolder 'Batches.json'
            $setListed = (@(Get-SmtpMigrationBatchSets -Root $ui.OutputBox.Text.Trim() | Where-Object { [string]$_.SetPath -eq $setPath }).Count -eq 1)
            $bWindow = Show-BatchManager -SetPath $setPath -NoShow
            $bFramed = (($bWindow.Content -is [System.Windows.Controls.DockPanel]) -and ([string]$bWindow.Content.Children[0].Name -eq 'DialogFooter'))
            if (-not $bFramed) { $ok = $false; $log.Add('The Batches window is not drawn with the shared frame.') }
            $bRows = @($bWindow.Tag.Grid.ItemsSource).Count
            $bProgress = [string]$bWindow.Tag.Progress.Text
            $bPicked = [string]$bWindow.Tag.SetPath
            if ($ScreenshotDir) {
                try { $c = $bWindow.Content; $bWindow.Content = $null; $shot = New-Object System.Windows.Controls.Border; $shot.Background = Get-Brush 'B.Bg'; $shot.Child = $c; Save-DetachedImage -Path (Join-Path $ScreenshotDir 'batches.png') -Element $shot -Width 1000 -Height 660 }
                catch { $log.Add("Batches screenshot failed: $($_.Exception.Message)") }
            }
            $bWindow.Close()
            $bRan = Start-BatchCheck -SetPath $setPath -Name 'Batch-01'
            $bNow = @(Get-SmtpMigrationBatches -SetPath $setPath)
            $bFirst = @($bNow | Where-Object { $_.Name -eq 'Batch-01' })[0]
            $bLinked = ([string]$bFirst.Status -eq 'Checked' -and [string]$bFirst.Run -eq (Split-Path -Leaf $state.Paths.Folder) -and [string]$bFirst.BackupPath)
            $bSummary = (Get-SetupSummary) -match 'Batch-01'
            Set-SmtpMigrationBatchMark -SetPath $setPath -Name 'Batch-02' -Mark 'Skipped'
            $bSkipped = ([string]@(Get-SmtpMigrationBatches -SetPath $setPath | Where-Object { $_.Name -eq 'Batch-02' })[0].Status -eq 'Skipped')
            $log.Add("Batches: $($bFiles.Count) file(s) saved, set listed $setListed, window shows $bRows row(s) of the right set $($bPicked -eq $setPath), progress '$bProgress', check started from the list $bRan, linked to its run $bLinked, shown in the summary $bSummary, marked skipped $bSkipped")
            if (-not ($bFiles.Count -ge 2 -and $setListed -and $bRows -eq $bFiles.Count -and $bPicked -eq $setPath -and $bProgress -match '^0 of' -and $bRan -and $bLinked -and $bSummary -and $bSkipped)) { $ok = $false; $log.Add('Batches in the app did not work as expected.') }
        }
        catch { $ok = $false; $log.Add("Batches failed: $($_.Exception.Message) $($_.ScriptStackTrace)") }
    }
    catch { $ok = $false; $log.Add("Tick box apply failed: $($_.Exception.Message) $($_.ScriptStackTrace)") }
    # 1.2.0 How to fix: give an account an address of its own (no CSV edit), then delete the
    # duplicate contact that held its address, and undo that from its backup. In a fresh demo.
    $wasChoices = [string]$script:AppSettings.AddressChoices
    $fixShows = New-Object System.Collections.Generic.List[object]
    try {
        $script:AppSettings.AddressChoices = ''
        Set-ConfirmStyle 'Typed'
        $ui.TargetCloudRadio.IsChecked = $false; $ui.TargetAdRadio.IsChecked = $true
        $ui.ChangeSmtpRadio.IsChecked = $true; $ui.NewLocalPartBox.SelectedIndex = 0
        $ui.DemoModeBox.IsChecked = $true
        Set-DemoMode $true
        $ui.Tabs.SelectedIndex = 1
        Update-Ui
        $benRow = { @($state.Preflight.Plan | Where-Object { [string]$_.InputIdentifier -eq 'bwalker' })[0] }
        Start-PlanCheck
        $bw = & $benRow
        $fw = Show-FixDialog -Row $bw -NoShow
        $fixShows.Add($fw)
        $card = $fw.Tag.AddressCard
        $cardOk = ($null -ne $card -and [string]$bw.Status -eq 'SKIP' -and [string]$card.Tag.Box.Text -eq 'ben.walker@new.example.gov' -and $null -eq $card.Tag.Stop -and $card.Tag.Use.Style -eq $window.FindResource('Primary'))
        # The real mouse on the card's Check button, twice in a row: the taken address, then a free one.
        $fixClick = {
            param($Target)
            $pt = $Target.PointToScreen((New-Object System.Windows.Point(($Target.ActualWidth / 2), ($Target.ActualHeight / 2))))
            [void][SmtpMigrationUtility.Shell]::SetCursorPos([int]$pt.X, [int]$pt.Y)
            Wait-UiMilliseconds 80
            [SmtpMigrationUtility.Shell]::mouse_event(2, 0, 0, 0, [UIntPtr]::Zero)
            Wait-UiMilliseconds 60
            [SmtpMigrationUtility.Shell]::mouse_event(4, 0, 0, 0, [UIntPtr]::Zero)
            Wait-UiMilliseconds 250
        }
        $fw.Show(); $fw.Activate(); Wait-UiMilliseconds 400
        $card.Tag.Check.BringIntoView(); Wait-UiMilliseconds 150
        & $fixClick $card.Tag.Check
        $takenText = [string]$card.Tag.Result.Text
        $card.Tag.Box.Text = 'ben.walker2@new.example.gov'
        & $fixClick $card.Tag.Check
        $freeText = [string]$card.Tag.Result.Text
        $held = [System.Windows.Input.Mouse]::Captured
        $fw.Close()
        $mouseOk = ($takenText -match '^That address is already taken' -and $takenText -match 'External Ben' -and $freeText -eq 'ben.walker2@new.example.gov is free. Nothing was changed.' -and $null -eq $held)
        # Keep it and check again: Ben is ready with the chosen address, and the choice is remembered.
        $kept = Save-AddressChoice -View $card.Tag
        $keptText = [string]$script:AppSettings.AddressChoices
        Start-PlanCheck
        $bw2 = & $benRow
        $chosenOk = ($kept -and $keptText -match 'ben\.walker2@new\.example\.gov' -and [string]$bw2.Status -eq 'READY' -and [string]$bw2.ProposedPrimarySMTP -eq 'ben.walker2@new.example.gov' -and
            [string]$bw2.Reason -match 'chosen in How to fix' -and (Get-SmtpMigrationFixGuidance -Row $bw2).Key -eq 'ChosenAddress')
        $fw2 = Show-FixDialog -Row $bw2 -NoShow
        $fixShows.Add($fw2)
        $stopShown = ($null -ne $fw2.Tag.AddressCard -and $null -ne $fw2.Tag.AddressCard.Tag.Stop)
        $stopped = Save-AddressChoice -View $fw2.Tag.AddressCard.Tag -Remove
        $choiceGone = ([string]$script:AppSettings.AddressChoices -eq '')
        Start-PlanCheck
        $bw3 = & $benRow
        $log.Add("How to fix, different address: card $cardOk, real mouse on Check twice $mouseOk ('$takenText' then '$freeText'), kept and used by the check $chosenOk, stop shown $stopShown and forgotten $($stopped -and $choiceGone), row skipped again $([string]$bw3.Status -eq 'SKIP')")
        if (-not ($cardOk -and $mouseOk -and $chosenOk -and $stopShown -and $stopped -and $choiceGone -and [string]$bw3.Status -eq 'SKIP')) { $ok = $false; $log.Add('Use a different address in How to fix did not work as expected.') }

        # The other object: Show who has it offers the fixes on it.
        $fw3 = Show-FixDialog -Row $bw3 -NoShow
        $fixShows.Add($fw3)
        $fw3.Tag.Find.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
        $found = @($fw3.Tag.Results.Children)
        $fixButtons = @($found | ForEach-Object { @($_.Tag.Fixes) })
        $del = @($fixButtons | Where-Object { $_.Tag.Action -eq 'DeleteContact' })[0]
        $remove = @($fixButtons | Where-Object { $_.Tag.Action -eq 'RemoveAddress' })[0]
        $hidden = @($found | ForEach-Object { @($_.Tag.Grid.Children) } | Where-Object { $_ -is [System.Windows.Controls.TextBox] -and [string]$_.Text -match '^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-' })
        $bare = @(Get-LinkStyleButtons $fw3.Content)
        $ownerOk = ($null -ne $del -and $null -ne $remove -and [string]$del.Tag.Candidate.Address -eq 'ben.walker@new.example.gov' -and $hidden.Count -eq 0 -and $bare.Count -eq 0)
        $holder = @(Get-SmtpMigrationFixCandidates -Row $bw3 -Action ShowOwner | Where-Object { [string](Get-RowValue $_ 'Type') -ieq 'contact' })[0]
        if (-not $ownerOk) {
            # Say what the dialog showed, then go on with the object the lookup returns so the rest is still checked.
            $log.Add("How to fix, other object: $($found.Count) card(s), $($fixButtons.Count) fix button(s), found text '$([string]$fw3.Tag.Find.Tag.Found.Text)', plan there $($null -ne $state.Preflight), holder fields '$(if ($holder) { @($holder.PSObject.Properties | ForEach-Object { $_.Name }) -join ',' })'")
        }
        $holderGuid = $(if ($remove) { [string]$remove.Tag.Candidate.ObjectGUID } elseif ($holder) { [string](Get-RowValue $holder 'ObjectGUID') } else { '' })
        if ($ScreenshotDir) {
            try {
                if (-not (Test-Path -LiteralPath $ScreenshotDir)) { New-Item -ItemType Directory -Path $ScreenshotDir -Force | Out-Null }
                $c = $fw3.Content; $fw3.Content = $null
                $shot = New-Object System.Windows.Controls.Border; $shot.Background = Get-Brush 'B.Bg'; $shot.Child = $c
                Save-DetachedImage -Path (Join-Path $ScreenshotDir 'how-to-fix-owner.png') -Element $shot -Width 760 -Height 1100
                $shot.Child = $null; $fw3.Content = $c
            }
            catch { $log.Add("How to fix screenshot failed: $($_.Exception.Message)") }
        }
        # Removing his address from a contact is refused: it is that contact's main address.
        $removePlan = Get-SmtpMigrationOwnerFixPlan -Row $bw3 -ObjectGUID $holderGuid -Directory 'AD' -Address 'ben.walker@new.example.gov' -Action RemoveAddress
        $removeBlocked = ([string]$removePlan.Status -eq 'BLOCKED' -and [string]$removePlan.Reason -match 'main address')
        # Delete the contact: the wrong word is refused, the right one deletes it with a backup.
        $plan = Get-SmtpMigrationOwnerFixPlan -Row $bw3 -ObjectGUID $holderGuid -Directory 'AD' -Address 'ben.walker@new.example.gov' -Action DeleteContact
        if ($ScreenshotDir) {
            try {
                $cw = Show-AppDialog -Title 'Delete this contact?' -Text "Delete the contact '$($plan.Name)' in Active Directory? It has $($plan.Address), which $($plan.ForRow) needs.`n`nIts name, addresses and groups are saved to a backup first. Undo can make it again, as a new object." -Kind 'Warning' `
                    -OkText 'Delete contact' -Danger -Rows @([pscustomobject]@{ Name = [string]$plan.Name; Before = "Contact with $($plan.Address)"; After = 'Deleted' }) -Path $ui.OutputBox.Text.Trim() -PathLabel 'Backups are saved in' -Badge 'DEMO' -NoShow
                $c = $cw.Content; $cw.Content = $null
                $shot = New-Object System.Windows.Controls.Border; $shot.Background = Get-Brush 'B.Bg'; $shot.Child = $c
                Save-DetachedImage -Path (Join-Path $ScreenshotDir 'fix-delete-contact.png') -Element $shot -Width 620 -Height 420
                $cw.Close()
            }
            catch { $log.Add("Delete contact screenshot failed: $($_.Exception.Message)") }
        }
        $wrongWord = Invoke-OwnerFixChange -Plan $plan -Word 'APPLY'
        $deleted = Invoke-OwnerFixChange -Plan $plan -Word 'DELETE'
        Start-PlanCheck
        $bw4 = & $benRow
        $backupPath = $(if ($script:LastOwnerFix) { [string]$script:LastOwnerFix.Paths.BackupJson } else { '' })
        $deleteOk = (-not $wrongWord -and $deleted -and [string]$bw4.Status -eq 'READY' -and [string]$bw4.ProposedPrimarySMTP -eq 'ben.walker@new.example.gov' -and $backupPath -match 'Fix-DeleteContact' -and (Test-Path -LiteralPath $backupPath))
        # Undo from that backup: the contact is made again and Ben is skipped again.
        $rb = @(Get-SmtpMigrationRollbackPlan -BackupPath $backupPath)
        $res = @(Invoke-SmtpMigrationRollback -RollbackPlan $rb -Confirmation 'ROLLBACK')
        Start-PlanCheck
        $bw5 = & $benRow
        $undoOk = ([string]$rb[0].Status -eq 'RESTORE' -and [string]$res[0].Result -eq 'RESTORED' -and [string]$bw5.Status -eq 'SKIP')
        $runs = @(Get-SmtpMigrationRunHistory -Root (Split-Path -Parent (Split-Path -Parent $backupPath)) | Where-Object { [string]$_.Type -eq 'Contact deleted (How to fix)' })
        $log.Add("How to fix, other object: fix buttons $ownerOk (bare links $($bare.Count), ids shown $($hidden.Count)), removing a main address refused $removeBlocked, wrong word refused $(-not $wrongWord), deleted with a backup and Ben ready $deleteOk, undone $undoOk, listed on the Undo page $($runs.Count -ge 1)")
        if (-not ($ownerOk -and $removeBlocked -and $deleteOk -and $undoOk -and $runs.Count -ge 1)) { $ok = $false; $log.Add('The fixes on the other object in How to fix did not work as expected.') }
    }
    catch { $ok = $false; $log.Add("How to fix (1.2.0) failed: $($_.Exception.Message) $($_.ScriptStackTrace)") }
    finally {
        foreach ($w in $fixShows) { try { $w.Close() } catch { } }
        $script:AppSettings.AddressChoices = $wasChoices
    }
    # Entries and choices survive a restart and an update: change them, save them the way the app
    # does, blank the form, read the file back as a new start would, and compare every field.
    try {
        $formBefore = Get-FormSnapshot
        $want = @{}
        foreach ($k in @($formBefore.Keys)) { $want[$k] = $formBefore[$k] }
        $want.OldDomainBox = 'keep.example.com'; $want.NewDomainBox = 'kept.example.org'; $want.SyncServerBox = 'sync01.demo.local'
        $want.IdentityListBox = "first@keep.example.com`r`nsecond@keep.example.com"
        $want.BatchSizeBox = '25'; $want.FirstNBox = '3'
        $want.UseListRadio = 'True'; $want.UseCsvRadio = 'False'; $want.UpdateUpnBox = 'True'
        $want.NewLocalPartBox = [string]$ui.NewLocalPartBox.Items[1].Tag
        $want.UpnModeBox = [string]$ui.UpnModeBox.Items[1].Tag
        $want.NoticeOldMode = 'Until'; $want.NoticeOldCount = '6'; $want.NoticeOldUnit = 'Weeks'; $want.NoticeOldUntil = '2027-03-31'
        Set-FormSnapshot $want
        $keepRoot = Join-Path ([IO.Path]::GetTempPath()) ("smoke-settings-{0}" -f [Guid]::NewGuid().ToString('N'))
        $keep = Get-AppSettings -DataRoot $keepRoot
        $keep.Form = Get-FormSnapshot
        $keep.Layout = @{ SideWidth = '250' }
        Save-AppSettings -DataRoot $keepRoot -Settings $keep
        # A newer version's file has a setting this one does not know; it must be kept too.
        $keepFile = Join-Path $keepRoot 'settings.json'
        [IO.File]::WriteAllText($keepFile, ([IO.File]::ReadAllText($keepFile) -replace '^\s*\{', '{ "FromANewerVersion": "kept",'))
        $blank = @{}
        foreach ($k in @($want.Keys)) { $blank[$k] = $formBefore[$k] }
        $blank.UpdateUpnBox = 'False'; $blank.NoticeOldMode = 'None'
        Set-FormSnapshot $blank
        $ui.BatchSizeBox.Text = '100'; $ui.FirstNBox.Text = '5'; $ui.IdentityListBox.Text = ''
        $loaded = Get-AppSettings -DataRoot $keepRoot
        Save-AppSettings -DataRoot $keepRoot -Settings $loaded
        $unknownKept = ([IO.File]::ReadAllText($keepFile) -match 'FromANewerVersion')
        Set-FormSnapshot $loaded.Form
        $after = Get-FormSnapshot
        $lost = @($want.Keys | Where-Object { [string]$after[$_] -ne [string]$want[$_] } | Sort-Object)
        $untilBack = ($null -ne $script:NoticeOldAddress.Until -and ([datetime]$script:NoticeOldAddress.Until).ToString('yyyy-MM-dd') -eq '2027-03-31')
        Remove-Item -LiteralPath $keepRoot -Recurse -Force -ErrorAction SilentlyContinue
        $script:NoticeOldAddress = @{ Mode = 'None'; Count = '3'; Unit = 'Months'; Until = $null }
        $log.Add("Settings kept: $($want.Count) entries and choices saved and read back, lost: '$($lost -join ', ')', layout kept $([string]$loaded.Layout.SideWidth -eq '250'), a newer version's setting kept $unknownKept, old-address date back $untilBack")
        if ($lost.Count -or [string]$loaded.Layout.SideWidth -ne '250' -or -not $unknownKept -or -not $untilBack -or $want.Count -lt 25) { $ok = $false; $log.Add('Not every entry and choice survived saving and reading the settings back.') }
    }
    catch { $ok = $false; $log.Add("Settings kept failed: $($_.Exception.Message) $($_.ScriptStackTrace)") }
    $log.Insert(0, $(if ($ok) { 'SMOKE PASS' } else { 'SMOKE FAIL' }))
    [IO.File]::WriteAllLines($SmokeTest, $log.ToArray())
    $state.Closing = $true
    $window.Close()
}

function Find-NamedElement {
    param($Root, [string]$Name)
    if ($null -eq $Root) { return $null }
    if ($Root -is [System.Windows.FrameworkElement] -and $Root.Name -eq $Name) { return $Root }
    $count = 0
    try { $count = [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($Root) } catch { return $null }
    for ($i = 0; $i -lt $count; $i++) {
        $r = Find-NamedElement ([System.Windows.Media.VisualTreeHelper]::GetChild($Root, $i)) $Name
        if ($r) { return $r }
    }
    return $null
}

function Get-LogicalText {
    # Text of every TextBlock under an element (or, with -Images, every Image).
    param($Root, [switch]$Images)
    if ($null -eq $Root -or -not ($Root -is [System.Windows.DependencyObject])) { return }
    if ($Images) { if ($Root -is [System.Windows.Controls.Image]) { $Root } }
    elseif ($Root -is [System.Windows.Controls.TextBlock]) {
        # Text built from Run inlines is not reflected in .Text; read the runs.
        $runs = @($Root.Inlines | Where-Object { $_ -is [System.Windows.Documents.Run] } | ForEach-Object { $_.Text })
        if ($runs.Count) { $runs -join '' } else { $Root.Text }
    }
    foreach ($c in [System.Windows.LogicalTreeHelper]::GetChildren($Root)) { Get-LogicalText $c -Images:$Images }
}

function Get-LinkStyleButtons {
    # Buttons drawn as bare text (no fill and no border). The rule is that every clickable action
    # looks like a button; the entries of a menu are the one exception. Returns their captions.
    param($Root)
    if ($null -eq $Root -or -not ($Root -is [System.Windows.DependencyObject])) { return }
    if ($Root -is [System.Windows.Controls.Button]) {
        $clear = { param($brush) ($null -eq $brush) -or (($brush -is [System.Windows.Media.SolidColorBrush]) -and $brush.Color.A -eq 0) }
        if ($Root.Style -ne $window.FindResource('MenuItem') -and (& $clear $Root.Background) -and (& $clear $Root.BorderBrush)) {
            $caption = [string]$Root.Content
            if ($Root.Name) { $caption = [string]$Root.Name }
            $caption
        }
        return
    }
    foreach ($c in [System.Windows.LogicalTreeHelper]::GetChildren($Root)) { Get-LinkStyleButtons $c }
}

function Get-LogicalButtons {
    # The caption of every button under an element.
    param($Root)
    if ($null -eq $Root -or -not ($Root -is [System.Windows.DependencyObject])) { return }
    if ($Root -is [System.Windows.Controls.Button]) { [string]$Root.Content; return }
    foreach ($c in [System.Windows.LogicalTreeHelper]::GetChildren($Root)) { Get-LogicalButtons $c }
}

function Get-AllText {
    param($Root)
    if ($null -eq $Root) { return }
    if ($Root -is [System.Windows.Controls.TextBlock]) { $Root.Text }
    $count = 0
    try { $count = [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($Root) } catch { return }
    for ($i = 0; $i -lt $count; $i++) { Get-AllText ([System.Windows.Media.VisualTreeHelper]::GetChild($Root, $i)) }
}

# -----------------------------------------------------------------------------
# UI helpers
# -----------------------------------------------------------------------------

function Update-Ui {
    # Let WPF repaint during long synchronous work.
    [void]$window.Dispatcher.Invoke([System.Windows.Threading.DispatcherPriority]::Background, [action] {})
}

function Write-Log {
    param([string]$Text)
    $ui.LogBox.AppendText(("[{0}] {1}`r`n" -f (Get-Date -Format 'HH:mm:ss'), $Text))
    $ui.LogBox.ScrollToEnd()
    Update-Ui
}

function Set-Status {
    param([string]$Text, [int]$Percent = -1)
    $ui.StatusText.Text = $Text
    if ($Percent -ge 0) { $ui.Progress.Value = $Percent }
    Update-Ui
}

function Show-Message {
    param([string]$Text, [string]$Title = 'SMTP Migration Utility', [string]$Icon = 'Information')
    if ($SmokeTest) { Write-Log "[message] $Text"; return }
    $kind = $(if (@('Information', 'Warning', 'Error', 'Question') -contains $Icon) { $Icon } else { 'Information' })
    if ($Title -eq 'SMTP Migration Utility') { $Title = @{ Information = 'Done'; Warning = 'Please check'; Error = 'Something went wrong'; Question = 'Question' }[$kind] }
    # The app's own window; the plain Windows box only if that cannot be shown.
    try { if ($window.IsVisible) { [void](Show-AppDialog -Title $Title -Text $Text -Kind $kind); return } } catch { Write-Log "Message window: $($_.Exception.Message)" }
    [void][System.Windows.MessageBox]::Show($window, $Text, $Title, 'OK', $Icon)
}

function Show-Error {
    param([string]$Text)
    Write-Log "ERROR: $Text"
    Show-Message -Text $Text -Icon 'Error'
}

$script:SmokeConfirm = $false

function Confirm-Action {
    # A question in the app's own window. -OkText names the action ("Change 7 accounts").
    param([string]$Text, [string]$Title, [string]$OkText = 'Yes', [string]$CancelText = 'Cancel', [string]$Kind = 'Warning',
        [switch]$Danger, [object[]]$Rows, [string]$Path, [string]$PathLabel = 'Backup saved to', [string]$Badge, $Owner)
    if ($SmokeTest) { return [bool]$script:SmokeConfirm }    # the window test answers the pop-up itself
    try {
        return [bool](Show-AppDialog -Title $Title -Text $Text -Kind $Kind -OkText $OkText -CancelText $CancelText -Danger:$Danger -Rows $Rows -Path $Path -PathLabel $PathLabel -Badge $Badge -Owner $Owner)
    }
    catch { Write-Log "Confirmation window: $($_.Exception.Message)" }
    return ([System.Windows.MessageBox]::Show($window, $Text, $Title, 'YesNo', 'Warning') -eq 'Yes')
}

$progressCallback = {
    param($Index, $Total, $Text)
    $percent = if ($Total -gt 0) { [int](($Index / [double]$Total) * 100) } else { 100 }
    Set-Status -Text "$Index/$Total  $Text" -Percent $percent
}

function Get-Change {
    if ($ui.ChangeUpnRadio.IsChecked) { return 'UpnOnly' }
    if ($ui.ChangeRoutingRadio.IsChecked) { return (Get-ComboTag $ui.RoutingActionBox 'RoutingAddress') }
    return 'Smtp'
}

function Test-RoutingChange {
    return [bool]$ui.ChangeRoutingRadio.IsChecked
}

function Get-Directory {
    if ($ui.TargetCloudRadio.IsChecked) { return 'EXO' }
    return 'AD'
}

function Get-ComboTag($Combo, [string]$Default) {
    $item = $Combo.SelectedItem
    if ($item -and $item.Tag) { return [string]$item.Tag }
    return $Default
}

function Get-SettingsKey {
    # Fingerprint of everything that affects the plan. Apply is disabled if it changes after preflight.
    $source = if ($ui.UseCsvRadio.IsChecked) { 'csv:' + $ui.CsvBox.Text } else { 'list:' + $ui.IdentityListBox.Text }
    return @((Get-Directory), (Get-Change), $ui.OldDomainBox.Text.Trim(), $ui.NewDomainBox.Text.Trim(), [string]$ui.UpdateUpnBox.IsChecked,
        (Get-ComboTag $ui.UpnModeBox 'KeepUpnPrefix'), (Get-ComboTag $ui.NewLocalPartBox 'Current'), $ui.RoutingDomainBox.Text.Trim(), $source, [string]$state.Demo) -join '|'
}

function Update-ConnectionText {
    $x = Get-SmtpMigrationExchangeServerConnection
    $ui.ExchStatus.Text = if ($x.Connected) { "Connected to $($x.Server)$(if ($x.Organization) { " ($($x.Organization))" })." } else { 'Not connected (optional). Needed only for Exchange server reports and mailbox conversion there.' }
    $c = Get-SmtpMigrationConnection
    $ui.AdStatus.Text = if ($c.AdConnected) { "Connected to $($c.AdServer)$(if ($c.AdMode -eq 'Demo') { ' (demo)' })." } else { 'Not connected. Click Connect (or just run the check; it connects automatically).' }
    $parts = @()
    $parts += $(if ($c.AdConnected) { "Active Directory: $($c.AdServer)$(if ($c.AdMode -eq 'Demo') { ' (demo)' })" } else { 'Active Directory: not connected' })
    $parts += $(if ($c.CloudConnected) { "Exchange Online: $($c.Organization)" } else { 'Exchange Online: not connected' })
    if ($x.Connected) { $parts += "Exchange server: $($x.Server)" }
    $ui.HeaderConnText.Text = $parts -join '   |   '
    $ui.CloudStatus.Text = if ($c.CloudConnected) { "Connected to $($c.Organization)$(if ($c.CloudMode -eq 'Demo') { ' (demo)' }). AD checks now also look for clashes with cloud-only objects." } else { 'Not connected (optional). Needed only for cloud-only mailboxes and groups, and to check for clashes with them.' }
}

function Update-ApplyState {
    $readyCount = 0
    if ($state.Preflight) { $readyCount = @($state.Preflight.Plan | Where-Object { $_.Status -eq 'READY' }).Count }

    $stale = $state.Preflight -and ($state.SettingsKey -ne (Get-SettingsKey))
    $applied = $null -ne $state.Results
    $canConfirm = (-not $state.Busy) -and $state.Preflight -and (-not $stale) -and ($readyCount -gt 0) -and (-not $applied)

    $ui.ApplyConfirmBox.IsEnabled = [bool]$canConfirm
    $ui.ApplyButton.IsEnabled = [bool]($canConfirm -and $ui.ApplyConfirmBox.Text -ceq 'APPLY')
    foreach ($n in @('SelectAllBox', 'SelectReadyButton', 'SelectExcludedButton', 'SelectInvertButton')) { $ui[$n].IsEnabled = [bool]$state.Preflight }
    $ui.OpenNoticeButton.IsEnabled = [bool]($state.NoticePath -and (Test-Path -LiteralPath $state.NoticePath))
    $ui.OutlookDraftsButton.IsEnabled = [bool]((-not $state.Busy) -and $state.Preflight)
    $ui.SendNoticesButton.IsEnabled = $ui.OutlookDraftsButton.IsEnabled
    foreach ($n in @('ExcludeButton', 'IncludeButton', 'FirstNButton', 'BatchButton', 'NoticeButton')) {
        $ui[$n].IsEnabled = [bool]((-not $state.Busy) -and $state.Preflight -and (-not $applied))
    }
    $ui.NoticeButton.IsEnabled = [bool]((-not $state.Busy) -and $state.Preflight -and -not (Test-RoutingChange))
    $ui.AnnounceButton.IsEnabled = [bool]((-not $state.Busy) -and $state.Preflight -and (Get-Change) -eq 'Smtp')
    $ui.OpenFolderButton.IsEnabled = [bool]$state.Paths

    if (-not $state.Preflight) { $ui.ApplyHint.Text = 'Run the check first.' }
    elseif ($applied) { $ui.ApplyHint.Text = 'Done. Run a new check to make more changes.' }
    elseif ($stale) { $ui.ApplyHint.Text = 'Settings changed since the check. Run the check again.' }
    elseif ($readyCount -eq 0) { $ui.ApplyHint.Text = 'Nothing is READY, so there is nothing to apply.' }
    else { $ui.ApplyHint.Text = "Will change $readyCount account(s). A backup has been saved." }
}

function Update-RollbackState {
    $restoreCount = 0
    if ($state.RollbackPlan) { $restoreCount = @($state.RollbackPlan | Where-Object { $_.Status -eq 'RESTORE' }).Count }
    $canConfirm = (-not $state.Busy) -and ($restoreCount -gt 0)
    $ui.RollbackConfirmBox.IsEnabled = [bool]$canConfirm
    $ui.RollbackButton.IsEnabled = [bool]($canConfirm -and $ui.RollbackConfirmBox.Text -ceq 'ROLLBACK')
    if (-not $state.RollbackPlan) { $ui.RollbackHint.Text = 'Preview a backup first.' }
    elseif ($restoreCount -eq 0) { $ui.RollbackHint.Text = 'Nothing to undo: everything already matches the backup.' }
    else { $ui.RollbackHint.Text = "Will restore $restoreCount account(s)." }
}

function Set-Busy {
    param([bool]$Busy)
    $state.Busy = $Busy
    foreach ($name in @('PreflightButton', 'FindAllButton', 'BrowseCsvButton', 'WorkbookButton', 'BrowseOutputButton', 'RollbackPreviewButton', 'BrowseBackupButton',
            'ConnectAdButton', 'ConnectCloudButton', 'CloudCheckButton', 'CloudInstallButton', 'SelfTestButton', 'SyncButton', 'DemoModeBox',
            'ExchConnectButton', 'RunReportButton', 'MbxPreviewButton', 'MovesPreviewButton', 'PickOuButton', 'PickGroupButton', 'RefreshDomainsButton')) {
        $ui[$name].IsEnabled = -not $Busy
    }
    if (-not $state.DomainInfo) { $ui.RefreshDomainsButton.IsEnabled = $false }
    Update-UpnSuffixNote
    $window.Cursor = if ($Busy) { [System.Windows.Input.Cursors]::Wait } else { $null }
    Update-ApplyState
    Update-RollbackState
    Update-ToolsState
}

function Update-ToolsState {
    $mbxReady = 0
    if ($state.MbxPlan -and -not $state.MbxDone) { $mbxReady = @($state.MbxPlan | Where-Object { $_.Status -eq 'READY' }).Count }
    $ui.MbxConfirmBox.IsEnabled = [bool]((-not $state.Busy) -and $mbxReady -gt 0)
    $ui.MbxApplyButton.IsEnabled = [bool]((-not $state.Busy) -and $mbxReady -gt 0 -and $ui.MbxConfirmBox.Text -ceq 'APPLY')
    $movesReady = 0
    if ($state.Moves) { $movesReady = @($state.Moves | Where-Object { $_.Status -eq 'READY' }).Count }
    $ui.ApproveConfirmBox.IsEnabled = [bool]((-not $state.Busy) -and $movesReady -gt 0)
    $ui.ApproveButton.IsEnabled = [bool]((-not $state.Busy) -and $movesReady -gt 0 -and $ui.ApproveConfirmBox.Text -ceq 'APPROVE')
    $ui.OpenReportButton.IsEnabled = [bool]($state.Report -and $state.Report.Folder)
}

function Show-ToolsRows {
    param([AllowEmptyCollection()][object[]]$Rows, [string]$Summary)
    $ui.ToolsGrid.ItemsSource = $null
    $ui.ToolsGrid.ItemsSource = @($Rows)
    $ui.ToolsSummaryText.Text = $Summary
}

function Get-ToolsList {
    return @($ui.ToolsListBox.Text -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ -and -not $_.StartsWith('#') })
}

function Show-Plan {
    if (-not $state.Preflight) { $ui.PlanGrid.ItemsSource = $null; $ui.SummaryChips.Children.Clear(); return }
    $filter = [string]$ui.FilterBox.SelectedItem.Content
    $rows = @($state.Preflight.Plan)
    if ($filter -ne 'All') { $rows = @($rows | Where-Object { $_.Status -eq $filter }) }
    $ui.PlanGrid.ItemsSource = $null
    $ui.PlanGrid.ItemsSource = $rows
    $s = Get-SmtpMigrationSummary -Preflight $state.Preflight
    $ui.SummaryText.Text = ''
    Show-SummaryChips @(
        @{ Text = "Will change: $($s.Ready)"; Brush = 'B.Green'; Soft = 'B.GreenSoft'; Filter = 'READY'; Tip = 'Accounts that Apply will change. Click to show only these.' },
        @{ Text = "Left out: $($s.Excluded)"; Brush = 'B.Muted'; Soft = 'B.Surface2'; Filter = 'EXCLUDED'; Tip = 'Accounts you left out of this run. Click to show only these.' },
        @{ Text = "No change (skipped): $($s.Skip)"; Brush = 'B.Amber'; Soft = 'B.AmberSoft'; Filter = 'SKIP'; Tip = 'Accounts that are skipped, with the reason in the last column. Click to show only these.' },
        @{ Text = "Errors: $($s.Errors)"; Brush = 'B.Red'; Soft = 'B.RedSoft'; Filter = 'ERROR'; Tip = 'Accounts that could not be checked. Click to show only these.' },
        @{ Text = "All: $($s.Total)"; Brush = 'B.Accent'; Soft = 'B.AccentSoft'; Filter = 'All'; Tip = 'Show every account.' }
    )
    Update-SelectionText
}

function Show-SummaryChips([object[]]$Chips) {
    # Coloured count chips above the list; clicking one filters the list to that group.
    $ui.SummaryChips.Children.Clear()
    foreach ($c in @($Chips)) {
        $btn = New-Object System.Windows.Controls.Button
        $btn.Style = $window.FindResource('Quiet')
        $btn.Margin = New-Object System.Windows.Thickness 0, 0, 6, 0
        $btn.Padding = New-Object System.Windows.Thickness 10, 3, 10, 3
        $btn.ToolTip = $c.Tip
        $btn.Tag = [string]$c.Filter
        $btn.SetResourceReference([System.Windows.Controls.Control]::BackgroundProperty, [string]$c.Soft)
        $btn.SetResourceReference([System.Windows.Controls.Control]::BorderBrushProperty, [string]$c.Soft)
        $panel = New-Object System.Windows.Controls.StackPanel
        $panel.Orientation = 'Horizontal'
        $dot = New-Object System.Windows.Shapes.Ellipse
        $dot.Width = 8; $dot.Height = 8
        $dot.Margin = New-Object System.Windows.Thickness 0, 0, 7, 0
        $dot.VerticalAlignment = 'Center'
        $dot.SetResourceReference([System.Windows.Shapes.Shape]::FillProperty, [string]$c.Brush)
        $text = New-Object System.Windows.Controls.TextBlock
        $text.Text = [string]$c.Text
        $text.FontWeight = 'SemiBold'
        $text.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'B.Text')
        [void]$panel.Children.Add($dot)
        [void]$panel.Children.Add($text)
        $btn.Content = $panel
        $btn.Add_Click({
                param($src, $e)
                $want = [string]$src.Tag
                foreach ($item in $ui.FilterBox.Items) { if ([string]$item.Content -eq $want) { $ui.FilterBox.SelectedItem = $item } }
            })
        [void]$ui.SummaryChips.Children.Add($btn)
    }
}

function Clear-Plan {
    $state.Preflight = $null
    $state.Results = $null
    $state.Reconciliation = $null
    $state.NoticeOptions = $null
    $state.Paths = $null
    $state.SignInWarnings = @()
    $state.Batch = $null
    $ui.ApplyConfirmBox.Text = ''
    $ui.SummaryText.Text = ''
    Show-Plan
    Set-MigrateLayout
}

function Connect-Ad {
    param([switch]$IfNeeded)
    $c = Get-SmtpMigrationConnection
    if ($IfNeeded -and $c.AdConnected) { return }

    if ($state.Demo) {
        $info = Connect-SmtpMigrationDemo
    }
    else {
        $cred = $null
        if ($ui.AltCredBox.IsChecked) {
            if (-not $state.Credential) { $state.Credential = Get-Credential -Message 'Account with rights to change these AD objects (DOMAIN\user)' }
            $cred = $state.Credential
            if (-not $cred) { throw 'No credentials were entered.' }
        }
        Set-Status 'Connecting to Active Directory...'
        $info = Connect-SmtpMigrationDirectory -Server $ui.ServerBox.Text.Trim() -Credential $cred
    }
    Write-Log "Active Directory: connected to $($info.Server) ($($info.Domain)) as $($info.User)."
    Update-ConnectionText
    Set-Status 'Reading the domains in use...'
    Update-DomainInfo
}

function Select-File {
    param([string]$Filter, [string]$Title, [string]$Current)
    $dialog = New-Object Microsoft.Win32.OpenFileDialog
    $dialog.Filter = $Filter
    $dialog.Title = $Title
    try {
        if ($Current) {
            $dir = Split-Path -Parent $Current
            if ($dir -and (Test-Path -LiteralPath $dir)) { $dialog.InitialDirectory = $dir }
        }
    }
    catch { }
    if ($dialog.ShowDialog($window)) { return $dialog.FileName }
    return $null
}

function Invoke-Guarded {
    # Runs a UI action with the busy cursor and friendly error handling.
    param([string]$FailureText, [scriptblock]$Action)
    if ($state.Busy) { return }
    Set-Busy $true
    try { & $Action }
    catch {
        Set-Status $FailureText 0
        Show-Error $_.Exception.Message
    }
    finally { Set-Busy $false }
}

function Set-DemoMode {
    param([bool]$On)
    $state.Demo = $On
    Clear-Plan
    $state.RollbackPlan = $null
    $ui.RollbackGrid.ItemsSource = $null
    try { Disconnect-SmtpMigrationExchangeOnline } catch { }
    try { Disconnect-SmtpMigrationExchangeServer } catch { }
    $state.Report = $null; $state.MbxPlan = $null; $state.Moves = $null
    Show-ToolsRows -Rows @() -Summary ''
    if ($On) {
        Connect-SmtpMigrationDemo | Out-Null
        $window.Title = 'SMTP Migration Utility (DEMO MODE)'
        $ui.DemoBanner.Visibility = 'Visible'
        $ui.OldDomainBox.Text = 'old.example.com'
        $ui.NewDomainBox.Text = 'new.example.gov'
        $ui.UseListRadio.IsChecked = $true
        $ui.IdentityListBox.Text = if ($ui.TargetCloudRadio.IsChecked) { $SmtpMigrationDemoCloudIdentifiers } else { $SmtpMigrationDemoIdentifiers }
        $ui.RoutingDomainBox.Text = 'tenant.mail.onmicrosoft.com'
        $ui.ToolsListBox.Text = "Jane Smith`r`nadoe`r`ncontractor1@old.example.com"
        Update-DomainInfo
        Write-Log 'Demo mode ON. Sample accounts loaded. Try Step 4, then Apply, then Undo. Connect Exchange Online to see cloud-only accounts.'
    }
    else {
        # Forget the demo connection; the next action connects to the real directory.
        InModuleScopeReset
        $window.Title = 'SMTP Migration Utility'
        $ui.DemoBanner.Visibility = 'Collapsed'
        $ui.OldDomainBox.Text = ''
        $ui.NewDomainBox.Text = ''
        $ui.IdentityListBox.Text = ''
        $ui.RoutingDomainBox.Text = ''
        $ui.ToolsListBox.Text = ''
        $state.DomainInfo = $null
        Clear-DomainInfoCard 'Connect to Active Directory to see the domain, its sign-in suffixes and the email domains your accounts use.'
        Set-PickItems $ui.OldDomainPick @(); Set-PickItems $ui.NewDomainPick @()
        Update-UpnSuffixNote
        Write-Log 'Demo mode OFF. Connect to Active Directory to work with real accounts.'
    }
    Update-ConnectionText
    Update-ApplyState
}

function InModuleScopeReset {
    $m = Get-Module SmtpMigration
    & $m { $script:Fake = $null; $script:Ad.Connected = $false; $script:Ad.Mode = $null; $script:Cloud.Connected = $false; $script:Cloud.Mode = $null }
}

# -----------------------------------------------------------------------------
# Initial values
# -----------------------------------------------------------------------------

$ui.OutputBox.Text = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'SMTP-Migration'
if ($Server) { $ui.ServerBox.Text = $Server }

# -----------------------------------------------------------------------------
# Event handlers
# -----------------------------------------------------------------------------

$settingsChanged = { Update-ApplyState }
foreach ($name in @('OldDomainBox', 'NewDomainBox', 'CsvBox', 'IdentityListBox', 'RoutingDomainBox')) { $ui[$name].Add_TextChanged($settingsChanged) }
$ui.NewLocalPartBox.Add_SelectionChanged($settingsChanged)
$ui.UpdateUpnBox.Add_Click({ $ui.UpnModeBox.IsEnabled = [bool]$ui.UpdateUpnBox.IsChecked; Update-ApplyState })
$changeChanged = {
    $smtp = [bool]$ui.ChangeSmtpRadio.IsChecked
    $routing = [bool]$ui.ChangeRoutingRadio.IsChecked
    $ui.UpdateUpnBox.Visibility = if ($smtp) { 'Visible' } else { 'Collapsed' }
    $ui.UpnModeBox.Visibility = if ($smtp) { 'Visible' } else { 'Collapsed' }
    $ui.NewLocalPartBox.Visibility = if ($smtp) { 'Visible' } else { 'Collapsed' }
    $ui.RoutingPanel.Visibility = if ($routing) { 'Visible' } else { 'Collapsed' }
    $ui.NewLocalPartLabel.Visibility = $ui.NewLocalPartBox.Visibility
    $ui.UpnLabel.Visibility = $ui.UpdateUpnBox.Visibility
    $ui.UpnRow.Visibility = $ui.UpdateUpnBox.Visibility
    $ui.RoutingLabel.Visibility = $ui.RoutingPanel.Visibility
    Set-MigrateLayout
    $ui.OldDomainBox.IsEnabled = -not $routing
    $ui.NewDomainBox.IsEnabled = -not $routing
    $ui.RoutingDomainBox.IsEnabled = $routing -and ((Get-ComboTag $ui.RoutingActionBox 'RoutingAddress') -ne 'ClearTargetAddress')
    if ($routing) { $ui.TargetAdRadio.IsChecked = $true }
    $ui.TargetCloudRadio.IsEnabled = -not $routing
    $ui.FindAllButton.Content = if ($routing) { 'Find accounts for this change' } else { 'Find all on the old domain' }
    foreach ($col in $ui.PlanGrid.Columns) {
        $h = [string]$col.Header
        if ($h -eq 'targetAddress now' -or $h -eq 'New targetAddress') { $col.Visibility = if ($routing) { 'Visible' } else { 'Collapsed' } }
        if ($h -eq 'New address' -or $h -eq 'New sign-in') { $col.Visibility = if ($routing) { 'Collapsed' } else { 'Visible' } }
        if ($h -eq 'Extra new aliases') { $col.Header = if ($routing) { 'Routing address to add' } else { 'Extra new aliases' } }
        if ($h -eq 'Routing address to add' -and -not $routing) { $col.Header = 'Extra new aliases' }
    }
    Update-ApplyState
}
$ui.ChangeSmtpRadio.Add_Checked($changeChanged)
$ui.ChangeUpnRadio.Add_Checked($changeChanged)
$ui.ChangeRoutingRadio.Add_Checked($changeChanged)
$ui.RoutingActionBox.Add_SelectionChanged($changeChanged)
$ui.UpnModeBox.Add_SelectionChanged($settingsChanged)
$ui.ApplyConfirmBox.Add_TextChanged({ Update-ApplyState })
$ui.RollbackConfirmBox.Add_TextChanged({ Update-RollbackState })
$ui.FilterBox.Add_SelectionChanged({ Show-Plan })
$ui.ServerBox.Add_TextChanged({ InModuleScopeResetAd })
$ui.AltCredBox.Add_Click({ $state.Credential = $null })

function InModuleScopeResetAd {
    if ($state.Demo) { return }
    $m = Get-Module SmtpMigration
    & $m { $script:Ad.Connected = $false }
    Update-ConnectionText
}

$targetChanged = {
    if ($state.Demo) {
        $ui.IdentityListBox.Text = if ($ui.TargetCloudRadio.IsChecked) { $SmtpMigrationDemoCloudIdentifiers } else { $SmtpMigrationDemoIdentifiers }
    }
    Update-ApplyState
}
$ui.TargetAdRadio.Add_Checked($targetChanged)
$ui.TargetCloudRadio.Add_Checked($targetChanged)

$toggleSource = {
    $csv = [bool]$ui.UseCsvRadio.IsChecked
    $ui.CsvPanel.Visibility = if ($csv) { 'Visible' } else { 'Collapsed' }
    $ui.IdentityListBox.Visibility = if ($csv) { 'Collapsed' } else { 'Visible' }
    $ui.NamesSizer.Visibility = $ui.IdentityListBox.Visibility
    $ui.NamesExpandButton.Visibility = $ui.IdentityListBox.Visibility
    Set-MigrateLayout
    Update-ApplyState
}
$ui.UseCsvRadio.Add_Checked($toggleSource)
$ui.UseListRadio.Add_Checked($toggleSource)
& $toggleSource

$ui.DemoModeBox.Add_Click({
        try { Set-DemoMode ([bool]$ui.DemoModeBox.IsChecked) } catch { Show-Error $_.Exception.Message }
    })

# --- Connect page extras -------------------------------------------------------
$ui.GoMigrateButton.Add_Click({ $ui.Tabs.SelectedIndex = 1 })
$ui.RefreshDomainsButton.Add_Click({
        Invoke-Guarded 'Could not read the domains.' { Update-DomainInfo; Set-Status 'Domains refreshed.' 100 }
    })
$ui.OldDomainPick.Add_SelectionChanged({
        if ($ui.OldDomainPick.SelectedItem) { $ui.OldDomainBox.Text = [string]$ui.OldDomainPick.SelectedItem; $ui.OldDomainPick.SelectedIndex = -1 }
    })
$ui.NewDomainPick.Add_SelectionChanged({
        if ($ui.NewDomainPick.SelectedItem) { $ui.NewDomainBox.Text = [string]$ui.NewDomainPick.SelectedItem; $ui.NewDomainPick.SelectedIndex = -1 }
    })
$ui.NewDomainBox.Add_TextChanged({ Update-UpnSuffixNote })
$ui.UpdateUpnBox.Add_Click({ Update-UpnSuffixNote })
foreach ($n in @('ChangeSmtpRadio', 'ChangeUpnRadio', 'ChangeRoutingRadio', 'TargetAdRadio', 'TargetCloudRadio')) { $ui[$n].Add_Checked({ Update-UpnSuffixNote }) }

$ui.AddUpnSuffixButton.Add_Click({
        $suffix = $ui.NewDomainBox.Text.Trim().ToLowerInvariant()
        if (-not $state.DomainInfo) { return }
        if (-not $state.DomainInfo.CanAddUpnSuffix) {
            Show-Message ("This account cannot add sign-in (UPN) suffixes to the forest. That needs a member of Enterprise Admins (or rights delegated on the forest's Partitions container).`n`n" +
                "Either tick 'Use other credentials' on the Connect page and connect as an Enterprise Admin, or ask one to add '$suffix' in Active Directory Domains and Trusts (right-click the top item > Properties > UPN Suffixes).") -Icon 'Warning'
            return
        }
        $ok = Show-TypedConfirm -Title 'Add a sign-in suffix' -Word 'ADD' -ActionText 'Add suffix' -Text ("Add '$suffix' as a sign-in (UPN) suffix for the whole forest?`n`n" +
            "This lets accounts sign in as name@$suffix. It changes no accounts by itself. A backup is saved first, and you can remove the suffix again on the 'Undo a run' page as long as no account uses it.")
        if (-not $ok) { return }
        Invoke-Guarded 'The sign-in suffix was not added.' {
            $r = Add-SmtpMigrationUpnSuffix -Suffix $suffix -Confirmation 'ADD' -OutputRoot $ui.OutputBox.Text.Trim()
            Write-Log "Added sign-in suffix $($r.Suffix). Undo file: $($r.BackupJson)"
            $ui.BackupBox.Text = $r.BackupJson
            Update-DomainInfo
            Set-Status "Sign-in suffix $($r.Suffix) added." 100
            Show-Message "'$($r.Suffix)' is now a sign-in suffix.`n`nTo remove it again, use 'Undo a run' with:`n$($r.BackupJson)"
        }
    })

# --- Step 3 extras: sample CSV, OU tree, group search ---------------------------
$ui.SampleCsvButton.Add_Click({
        $dialog = New-Object Microsoft.Win32.SaveFileDialog
        $dialog.Filter = 'CSV file (*.csv)|*.csv'
        $dialog.FileName = 'Accounts-to-change.csv'
        $dialog.Title = 'Save a sample CSV to fill in'
        try { $dialog.InitialDirectory = $(if (Test-Path -LiteralPath $ui.OutputBox.Text.Trim()) { $ui.OutputBox.Text.Trim() } else { [Environment]::GetFolderPath('MyDocuments') }) } catch { }
        if (-not $dialog.ShowDialog($window)) { return }
        try {
            [IO.File]::WriteAllText($dialog.FileName, $script:SampleCsv.Replace("`r`n", "`n").Replace("`n", "`r`n") + "`r`n", (New-Object System.Text.UTF8Encoding($true)))
            $ui.UseCsvRadio.IsChecked = $true
            $ui.CsvBox.Text = $dialog.FileName
            Write-Log "Sample CSV saved: $($dialog.FileName). Replace the example rows with your accounts (the Notes column is ignored)."
            if (Confirm-Action -Title 'Sample CSV saved' -Text 'It has an example row for each way to pick an account. Open it now (Excel or Notepad) to fill it in?' -OkText 'Open it' -CancelText 'Close' -Kind 'Information' -Path $dialog.FileName -PathLabel 'Saved to') {
                Start-Process -FilePath $dialog.FileName
            }
        }
        catch { Show-Error "Could not save the sample: $($_.Exception.Message)" }
    })

$ui.PickOuButton.Add_Click({
        if ($state.Busy) { return }
        try {
            Set-Busy $true
            Connect-Ad -IfNeeded
            Set-Status 'Reading OUs...'
            $ous = @(Get-SmtpMigrationOrganizationalUnits)
            Set-Status "$($ous.Count) OU(s) found." 100
        }
        catch { Set-Busy $false; Show-Error $_.Exception.Message; return }
        Set-Busy $false
        if ($ous.Count -eq 0) { Show-Message 'No OUs were found in this domain.'; return }
        $dn = Show-OuPicker -Ous $ous -Current $ui.LimitOuBox.Text.Trim()
        if ($dn) { $ui.LimitOuBox.Text = $dn }
    })

$ui.PickGroupButton.Add_Click({
        if ($state.Busy) { return }
        try { Set-Busy $true; Connect-Ad -IfNeeded }
        catch { Set-Busy $false; Show-Error $_.Exception.Message; return }
        Set-Busy $false
        $g = Show-GroupPicker -Initial $ui.LimitGroupBox.Text.Trim()
        if ($g) { $ui.LimitGroupBox.Text = $g }
    })

# --- Settings, updates, log ---------------------------------------------------
$ui.LogToggle.Add_Click({
        $show = $ui.LogBox.Visibility -ne 'Visible'
        if ($show) { Set-LogHeight }
        $ui.LogBox.Visibility = $(if ($show) { 'Visible' } else { 'Collapsed' })
        $ui.LogSizer.Visibility = $ui.LogBox.Visibility
        $ui.LogToggle.Content = $(if ($show) { 'Hide activity log' } else { 'Show activity log' })
        if ($show) { $ui.LogBox.ScrollToEnd() }
    })
$ui.ThemeToggleButton.Add_Click({ Select-AppTheme $(if ($state.ThemeName -eq 'Dark') { 'Light' } else { 'Dark' }) })
# Sections: fold, unfold and drag to resize. Sizes are remembered (Settings file, "Layout").
# The menus of the bar under the list: a click opens one above its button, and choosing
# something in it (or clicking anywhere else) closes it. Handlers read only the sender and its Tag.
foreach ($menuName in @('Select', 'Pilot', 'Notify', 'Export')) {
    $menuButton = $ui["${menuName}MenuButton"]
    $menuPopup = $ui["${menuName}Menu"]
    $menuButton.Tag = $menuPopup
    $menuPopup.Tag = $menuButton
    $menuPopup.Child.Tag = $menuPopup
    $menuButton.Add_Click({ param($src, $e) $src.Tag.IsOpen = $true })
    # While it is open the button ignores the mouse, so a click on it closes the menu instead of reopening it.
    $menuPopup.Add_Opened({ param($src, $e) $src.Tag.IsHitTestVisible = $false })
    $menuPopup.Add_Closed({ param($src, $e) $src.Tag.IsHitTestVisible = $true })
    $menuPopup.Child.AddHandler([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent, [System.Windows.RoutedEventHandler] { param($src, $e) $src.Tag.IsOpen = $false })
}
$ui.SetupShowButton.Add_Click({ $state.SetupCollapsed = $false; $state.SetupFolded = $false; Set-MigrateLayout })
$ui.SetupHideButton.Add_Click({ $state.SetupCollapsed = $true; $state.SetupFolded = $true; Set-MigrateLayout })
function Set-Step5Folded {
    param([bool]$Folded)
    if ($Folded) { Set-LayoutNumber 'Step5Folded' 1 -Save }
    else { if ($script:AppSettings.Layout) { $script:AppSettings.Layout.Remove('Step5Folded') }; if (-not $SmokeTest) { Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings } }
    Set-MigrateLayout
}
$ui.Step5Sizer.Add_DragCompleted({
        param($src, $e)
        if ($e.VerticalChange -gt 6) { Set-Step5Folded $true } elseif ($e.VerticalChange -lt -6) { Set-Step5Folded $false }
    })
$ui.Step5Sizer.Add_MouseDoubleClick({ Set-Step5Folded (-not ((Get-LayoutNumber 'Step5Folded' 0) -gt 0)) })
function Set-PageSplits {
    # Reports and Undo pages: the remembered height of the top part of each.
    $h = $window.ActualHeight
    $tools = Get-LayoutNumber 'ToolsHeight' 0
    if ($tools -gt 0) { $ui.ToolsScroll.MaxHeight = [double]::PositiveInfinity; $ui.ToolsScroll.Height = [Math]::Max(80, [Math]::Min($tools, [Math]::Max(120, $h - 320))) }
    else { $ui.ToolsScroll.Height = [double]::NaN; $ui.ToolsScroll.MaxHeight = [Math]::Max(200, $h * 0.5) }
    $ui.RunsGrid.Height = [Math]::Max(70, [Math]::Min((Get-LayoutNumber 'RunsHeight' 158), [Math]::Max(100, $h - 420)))
}
$ui.ToolsSizer.Add_DragDelta({ param($src, $e) Set-LayoutNumber 'ToolsHeight' ([Math]::Max(80, $ui.ToolsScroll.ActualHeight + $e.VerticalChange)); Set-PageSplits })
$ui.ToolsSizer.Add_DragCompleted({ Set-LayoutNumber 'ToolsHeight' ([Math]::Max(80, $ui.ToolsScroll.ActualHeight)) -Save })
$ui.ToolsSizer.Add_MouseDoubleClick({ $script:AppSettings.Layout.Remove('ToolsHeight'); if (-not $SmokeTest) { Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings }; Set-PageSplits })
$ui.RunsSizer.Add_DragDelta({ param($src, $e) Set-LayoutNumber 'RunsHeight' ([Math]::Max(70, $ui.RunsGrid.ActualHeight + $e.VerticalChange)); Set-PageSplits })
$ui.RunsSizer.Add_DragCompleted({ Set-LayoutNumber 'RunsHeight' ([Math]::Max(70, $ui.RunsGrid.ActualHeight)) -Save })
$ui.RunsSizer.Add_MouseDoubleClick({ $script:AppSettings.Layout.Remove('RunsHeight'); if (-not $SmokeTest) { Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings }; Set-PageSplits })
$ui.ResetLayoutButton.Add_Click({
        # Every dragged size and fold goes back to how the app first opens.
        $script:AppSettings.Layout = @{}
        $state.SetupFolded = $false
        if (-not $state.Preflight) { $state.SetupCollapsed = $false }
        if (-not $SmokeTest) { Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings }
        Set-ResponsiveLayout; Set-LogHeight
        Set-Status 'The layout is back to how it first opens.' 0
    })
$ui.MigrateScroll.Add_SizeChanged({ Set-MigrateLayout })
$ui.SetupSizer.Add_DragDelta({
        param($src, $e)
        Set-LayoutNumber 'SetupHeight' ([Math]::Max(120, $ui.StepsScroll.ActualHeight + $e.VerticalChange))
        Set-MigrateLayout
    })
$ui.SetupSizer.Add_DragCompleted({ Set-LayoutNumber 'SetupHeight' ([Math]::Max(120, $ui.StepsScroll.ActualHeight)) -Save })
$ui.SetupSizer.Add_MouseDoubleClick({ $script:AppSettings.Layout.Remove('SetupHeight'); if (-not $SmokeTest) { Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings }; Set-MigrateLayout })
$ui.PlanGrid.Add_SizeChanged({ Set-ReasonWidth })
$ui.StepsGap.Add_DragDelta({
        param($src, $e)
        Set-LayoutNumber 'Step2Width' ([Math]::Max(380, $ui.Step2Card.ActualWidth + $e.HorizontalChange))
        Set-StepsSplit; Set-MigrateLayout
    })
$ui.StepsGap.Add_DragCompleted({ Set-LayoutNumber 'Step2Width' ([Math]::Max(380, $ui.Step2Card.ActualWidth)) -Save })
$ui.StepsGap.Add_MouseDoubleClick({ $script:AppSettings.Layout.Remove('Step2Width'); if (-not $SmokeTest) { Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings }; Set-StepsSplit; Set-MigrateLayout })
$ui.NamesSizer.Add_DragDelta({
        param($src, $e)
        Set-LayoutNumber 'NamesHeight' ([Math]::Max(48, [Math]::Min(700, $ui.IdentityListBox.ActualHeight + $e.VerticalChange)))
        Set-MigrateLayout
    })
$ui.NamesSizer.Add_DragCompleted({ Set-LayoutNumber 'NamesHeight' (Get-NamesHeight) -Save })
$ui.NamesSizer.Add_MouseDoubleClick({ $script:AppSettings.Layout.Remove('NamesHeight'); if (-not $SmokeTest) { Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings }; Set-MigrateLayout })
$ui.NamesExpandButton.Add_Click({
        $text = Show-NamesEditor -Text $ui.IdentityListBox.Text
        if ($null -ne $text) { $ui.IdentityListBox.Text = $text }
    })
$ui.LogSizer.Add_DragDelta({
        param($src, $e)
        Set-LayoutNumber 'LogHeight' ([Math]::Max(80, $ui.LogBox.ActualHeight - $e.VerticalChange))
        Set-LogHeight
    })
$ui.LogSizer.Add_DragCompleted({ Set-LayoutNumber 'LogHeight' ([Math]::Max(80, $ui.LogBox.ActualHeight)) -Save })
$ui.LogSizer.Add_MouseDoubleClick({ $script:AppSettings.Layout.Remove('LogHeight'); if (-not $SmokeTest) { Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings }; Set-LogHeight })
$ui.ThemeBox.Add_SelectionChanged({
        $t = Get-ComboTag $ui.ThemeBox 'System'
        $script:AppSettings.Theme = $t
        Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings
        Set-AppTheme $t
    })
$ui.AutoCheckBox.Add_Click({
        $script:AppSettings.AutoCheck = [bool]$ui.AutoCheckBox.IsChecked
        Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings
        Update-AppUpdateViews
    })
$ui.CheckUpdatesButton.Add_Click({ Start-AppUpdateCheck -Reason Manual })
$ui.ReleaseHistoryButton.Add_Click({ try { Start-Process $script:AppReleasesUrl } catch { } })
$ui.OpenDataFolderButton.Add_Click({ try { Start-Process explorer.exe -ArgumentList "`"$DataRoot`"" } catch { } })

$ui.SelfTestButton.Add_Click({
        Invoke-Guarded 'Self-test could not run.' {
            Write-Log 'Self-test: running against built-in sample data (nothing real is touched)...'
            Clear-Plan
            $results = @(Invoke-SmtpMigrationSelfTest -OnResult {
                    param($r)
                    Write-Log ("  {0}  {1}{2}" -f $r.Result, $r.Test, $(if ($r.Detail) { " - $($r.Detail)" } else { '' }))
                })
            $failed = @($results | Where-Object { $_.Result -ne 'PASS' }).Count
            $ui.PlanGrid.ItemsSource = $null
            $ui.PlanGrid.ItemsSource = $results
            # The self-test used the demo store; reset so real work starts clean.
            if ($state.Demo) { Connect-SmtpMigrationDemo | Out-Null } else { InModuleScopeReset }
            Update-ConnectionText
            if ($failed -eq 0) {
                Set-Status "Self-test passed: all $($results.Count) checks." 100
                Show-Message "All $($results.Count) self-test checks passed on PowerShell $($PSVersionTable.PSVersion)."
            }
            else {
                Set-Status "Self-test: $failed of $($results.Count) checks FAILED." 0
                Show-Message "$failed of $($results.Count) self-test checks failed. Details are in the log at the bottom of the window. Please send them to whoever supports this tool." -Icon 'Warning'
            }
        }
    })

$ui.ConnectAdButton.Add_Click({
        Invoke-Guarded 'Could not connect to Active Directory.' { Connect-Ad; Set-Status 'Connected to Active Directory.' 100 }
    })

$ui.CloudCheckButton.Add_Click({
        Invoke-Guarded 'Check failed.' {
            $rows = @(Get-SmtpMigrationCloudPrerequisites)
            foreach ($r in $rows) { Write-Log ("  {0}  {1}: {2}" -f $(if ($r.Ok) { 'OK  ' } else { 'MISSING' }), $r.Check, $r.Detail) }
            $missing = @($rows | Where-Object { -not $_.Ok })
            if ($missing.Count -eq 0) { Show-Message 'This computer has everything needed for Exchange Online.' }
            else { Show-Message ("This computer needs the following for Exchange Online (the Active Directory part works without them):`n`n" + (($missing | ForEach-Object { "- $($_.Check): $($_.Detail)" }) -join "`n")) -Icon 'Warning' }
        }
    })

$ui.CloudInstallButton.Add_Click({
        Invoke-Guarded 'Could not install the Exchange Online module.' {
            if (-not (Confirm-Action 'Download and install Microsoft''s Exchange Online PowerShell module for your account? This needs internet access.' 'Install module' -OkText 'Download and install' -Kind 'Question')) { return }
            Set-Status 'Installing the Exchange Online module (this can take a minute)...'
            Install-SmtpMigrationExchangeModule
            Write-Log 'Exchange Online module installed.'
            Set-Status 'Exchange Online module installed.' 100
            Show-Message 'Installed. Click Connect next to Exchange Online to sign in.'
        }
    })

$ui.ConnectCloudButton.Add_Click({
        Invoke-Guarded 'Could not connect to Exchange Online.' {
            if ($state.Demo) {
                $info = Connect-SmtpMigrationDemoCloud
            }
            else {
                Set-Status 'Signing in to Exchange Online (a Microsoft sign-in window will open)...'
                $info = Connect-SmtpMigrationExchangeOnline -UserPrincipalName $ui.CloudAdminBox.Text.Trim() -Environment (Get-ComboTag $ui.CloudEnvBox 'O365Default')
            }
            Write-Log "Exchange Online: connected to $($info.Organization). Accepted domains: $(@($info.AcceptedDomains) -join ', ')"
            Update-ConnectionText
            Set-Status 'Connected to Exchange Online.' 100
            Clear-Plan
        }
    })

$ui.BrowseCsvButton.Add_Click({
        $file = Select-File -Filter 'Lists and review workbooks (*.csv;*.xlsx)|*.csv;*.xlsx|CSV files (*.csv)|*.csv|Excel workbooks (*.xlsx)|*.xlsx|All files (*.*)|*.*' -Title 'Select the list of accounts to change, or a review workbook' -Current $ui.CsvBox.Text
        if ($file -and [System.IO.Path]::GetExtension($file) -ieq '.xlsx') { Import-WorkbookFile -Path $file }
        elseif ($file) { $ui.CsvBox.Text = $file }
    })

$ui.WorkbookButton.Add_Click({
        $file = Select-File -Filter 'Excel review workbooks (*.xlsx)|*.xlsx|All files (*.*)|*.*' -Title 'Select the review workbook' -Current ''
        if ($file) { Import-WorkbookFile -Path $file }
    })

$ui.BrowseOutputButton.Add_Click({
        $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
        $dialog.Description = 'Folder for backups, plans and results'
        if ($ui.OutputBox.Text -and (Test-Path -LiteralPath $ui.OutputBox.Text)) { $dialog.SelectedPath = $ui.OutputBox.Text }
        if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $ui.OutputBox.Text = $dialog.SelectedPath }
    })

$ui.OpenFolderButton.Add_Click({
        if ($state.Paths -and (Test-Path -LiteralPath $state.Paths.Folder)) { Start-Process explorer.exe -ArgumentList "`"$($state.Paths.Folder)`"" }
    })

$ui.FindAllButton.Add_Click({
        Invoke-Guarded 'Search failed.' {
            $dir = Get-Directory
            $change = Get-Change
            $routing = Test-RoutingChange
            $old = ''
            $routingDomain = ''
            if ($routing) {
                if ($change -eq 'RoutingAddress') { $routingDomain = ConvertTo-SmtpMigrationDomain $ui.RoutingDomainBox.Text }
            }
            else { $old = ConvertTo-SmtpMigrationDomain $ui.OldDomainBox.Text }
            if ($dir -eq 'AD') { Connect-Ad -IfNeeded } else { Assert-CloudConnected }
            Set-Status 'Searching...'
            $found = @(Find-SmtpMigrationCandidates -OldDomain $old -Directory $dir -Change $change -SearchBase $ui.LimitOuBox.Text -MemberOfGroup $ui.LimitGroupBox.Text -RoutingDomain $routingDomain)
            $ui.UseListRadio.IsChecked = $true
            $what = switch ($change) {
                'UpnOnly' { "whose sign-in name is @$old" }
                'RoutingAddress' { "without an @$routingDomain routing address" }
                'ClearTargetAddress' { 'with an on-premises mailbox but a Microsoft 365 targetAddress' }
                default { "whose main address is @$old" }
            }
            $ui.IdentityListBox.Text = "# $($found.Count) account(s) $what. Delete lines you do not want.`r`n" + (($found | ForEach-Object { if ($_.PSObject.Properties['EmailAddress']) { $_.EmailAddress } else { $_.Username } }) -join "`r`n")
            Write-Log "Found $($found.Count) account(s) $what in $(if ($dir -eq 'EXO') { 'Exchange Online (cloud-only)' } else { 'Active Directory' })."
            Set-Status "Found $($found.Count) account(s). Review the list, then run the check." 100
        }
    })

function Assert-CloudConnected {
    if (-not (Get-SmtpMigrationConnection).CloudConnected) {
        throw 'Connect to Exchange Online first (Step 1, right-hand side).'
    }
}

function Start-PlanCheck {
    # The check (Step 4), also run again by How to fix after a fix. Reads the form, changes nothing.
    Invoke-Guarded 'Check failed.' {
        Clear-Plan

        $routing = Test-RoutingChange
        $old = ''; $new = ''; $routingDomain = ''
        if ($routing) {
            if ((Get-Change) -ne 'ClearTargetAddress') { $routingDomain = ConvertTo-SmtpMigrationDomain $ui.RoutingDomainBox.Text }
        }
        else {
            $old = ConvertTo-SmtpMigrationDomain $ui.OldDomainBox.Text
            $new = ConvertTo-SmtpMigrationDomain $ui.NewDomainBox.Text
            if ($old -eq $new) { throw 'The old and new domains are the same.' }
        }

        if ($ui.UseCsvRadio.IsChecked) {
            $targets = @(Import-SmtpMigrationTargets -CsvPath $ui.CsvBox.Text.Trim().Trim('"'))
        }
        else {
            $targets = @(Import-SmtpMigrationTargets -Identity @($ui.IdentityListBox.Text))
        }
        if ($targets.Count -eq 0) { throw 'The list of accounts is empty.' }

        $dir = Get-Directory
        if ($dir -eq 'AD') { Connect-Ad -IfNeeded } else { Assert-CloudConnected }

        $key = Get-SettingsKey
        $change = Get-Change
        $upn = ($change -eq 'Smtp') -and [bool]$ui.UpdateUpnBox.IsChecked
        $mode = Get-ComboTag $ui.UpnModeBox 'KeepUpnPrefix'
        $localPart = Get-ComboTag $ui.NewLocalPartBox 'Current'
        # Addresses chosen in How to fix (Use a different address) for this list, these domains
        # and this directory go in as the row's NewEmailAddress.
        if (-not $routing -and $change -eq 'Smtp') {
            $chosen = Get-SmtpMigrationAddressChoiceMap -Text ([string]$script:AppSettings.AddressChoices) -OldDomain $old -NewDomain $new -Directory $dir
            if ($chosen.Count) {
                $targets = @(Add-SmtpMigrationAddressChoices -Targets $targets -Choices $chosen)
                $used = @($targets | Where-Object { [string](Get-RowValue $_ 'AddressChosenInApp') -eq 'Yes' } | ForEach-Object { [string]$_.NewEmailAddress })
                if ($used.Count) { Write-Log "Addresses chosen in How to fix: $($used -join ', ')." }
            }
        }
        if ($routing) {
            Write-Log "Check: $($targets.Count) account(s) in AD, hybrid routing change '$change'$(if ($routingDomain) { " using $routingDomain" })."
        }
        else {
            $what = if ($change -eq 'UpnOnly') { 'sign-in names only' } elseif ($upn) { "email addresses + sign-in names ($mode)" } else { 'email addresses (sign-in names unchanged)' }
            Write-Log "Check: $($targets.Count) account(s) in $dir, $old -> $new, changing $what$(if ($change -eq 'Smtp' -and $localPart -eq 'Username') { ', new address = logon name' })."
        }

        $preflight = Invoke-SmtpMigrationPreflight -Directory $dir -Change $change -Targets $targets -OldDomain $old -NewDomain $new -UpdateUpn:$upn -UpnMode $mode -RoutingDomain $routingDomain -NewLocalPart $localPart -OnProgress $progressCallback

        $folder = New-SmtpMigrationOutputFolder -Root $ui.OutputBox.Text.Trim() -Label $(if ($dir -eq 'EXO') { 'Cloud' } else { 'AD' })
        $paths = Save-SmtpMigrationPreflight -Preflight $preflight -OutputFolder $folder

        $state.Preflight = $preflight
        $state.Paths = $paths
        $state.SettingsKey = $key
        # A batch file being checked: note the run on the batch, so its status and undo can be found.
        $state.Batch = $(if ($ui.UseCsvRadio.IsChecked) { Find-BatchForFile ($ui.CsvBox.Text.Trim().Trim('"')) } else { $null })
        if ($state.Batch) {
            try { Add-SmtpMigrationBatchRun -SetPath $state.Batch.SetPath -Name $state.Batch.Name -RunFolder $paths.Folder; Write-Log "This is batch $($state.Batch.Name). Its status is kept in the Batches window." }
            catch { Write-Log "Batches: could not note this run. $($_.Exception.Message)"; $state.Batch = $null }
        }
        $ui.BackupBox.Text = $paths.BackupJson
        Show-Plan
        # The list is what matters now: fold steps 2 and 3 to one line ("Edit settings" brings them back).
        $state.SetupCollapsed = $true
        Set-MigrateLayout

        $s = Get-SmtpMigrationSummary -Preflight $preflight
        Write-Log "Check done: ready $($s.Ready), left out $($s.Excluded), skipped $($s.Skip), errors $($s.Errors). Nothing was changed."
        Write-Log "Backup and plan saved in $($paths.Folder)"
        Set-Status 'Check complete. Review the list (leave out any you do not want), then type APPLY.' 100

        # Sign-in safety: is the new (or old) domain federated, or not verified in Microsoft 365?
        $state.SignInWarnings = @()
        if (-not $routing) {
            try { $state.SignInWarnings = @(Get-SmtpMigrationSignInWarnings -OldDomain $old -NewDomain $new -Directory $dir -ChangesUpn ($upn -or $change -eq 'UpnOnly')) }
            catch { Write-Log "Sign-in check: $($_.Exception.Message)" }
            foreach ($w in @($state.SignInWarnings)) { Write-Log "$(([string]$w.Level).ToUpperInvariant()): $($w.Title). $($w.Text)" }
            $serious = @($state.SignInWarnings | Where-Object { $_.Level -eq 'Warning' })
            if ($serious.Count -gt 0) {
                Show-Message -Title 'Check sign-in before you apply' -Icon 'Warning' -Text ((@($serious | ForEach-Object { "$($_.Title)`n$($_.Text)" }) -join "`n`n") + "`n`nNothing was changed. This is also shown again when you apply.")
            }
        }
    }
}

$ui.PreflightButton.Add_Click({ Start-PlanCheck })

function Get-SelectedGuids {
    # Note: a function's empty array reaches the caller as $null. Callers wrap it in @().
    @($ui.PlanGrid.SelectedItems | ForEach-Object { if ($_.PSObject.Properties['ObjectGUID'] -and $_.ObjectGUID) { [string]$_.ObjectGUID } })
}

function Update-SelectionText {
    $n = $ui.PlanGrid.SelectedItems.Count
    $total = $ui.PlanGrid.Items.Count
    $ui.SelectionText.Text = "$n of $total selected"
    # Heading box: ticked = all, empty = none, filled = some.
    if ($n -eq 0 -or $total -eq 0) { $ui.SelectAllBox.IsChecked = $false }
    elseif ($n -ge $total) { $ui.SelectAllBox.IsChecked = $true }
    else { $ui.SelectAllBox.IsChecked = $null }
}

function Select-PlanRows([scriptblock]$Where) {
    # Selects the shown rows for which $Where returns true ($_ is the row).
    $grid = $ui.PlanGrid
    $grid.UnselectAll()
    foreach ($row in @($grid.Items | Where-Object $Where)) { [void]$grid.SelectedItems.Add($row) }
    Update-SelectionText
}

function Set-SelectedInclusion([bool]$Include) {
    if (-not $state.Preflight) { return }
    $guids = @(Get-SelectedGuids)
    if (-not $guids.Count) {
        $what = $(if ($Include) { 'rows you left out' } else { 'READY rows' })
        Set-Status "Select one or more $what first (use Select > $(if ($Include) { 'Left out' } else { 'Ready' }))." 0
        return
    }
    $n = Set-SmtpMigrationPlanInclusion -Preflight $state.Preflight -ObjectGUID $guids -Include $Include
    Save-PlanCsv; Show-Plan; Update-ApplyState
    # Keep the same rows selected after the list is redrawn.
    Select-PlanRows { $_.PSObject.Properties['ObjectGUID'] -and $guids -contains [string]$_.ObjectGUID }
    if ($Include) { Write-Log "Put back $n account(s)." } else { Write-Log "Left out $n account(s) from this run." }
    if ($n -eq 0) {
        Set-Status $(if ($Include) { 'None of the selected rows were left out, so nothing was put back.' } else { 'None of the selected rows were READY, so nothing was left out.' }) 0
    }
}

function Save-PlanCsv {
    Save-SmtpMigrationPreflight -Preflight $state.Preflight -OutputFolder $state.Paths.Folder | Out-Null
}

$ui.ExcludeButton.Add_Click({ Invoke-Guarded 'Could not leave out the selected rows.' { Set-SelectedInclusion $false } })
$ui.IncludeButton.Add_Click({ Invoke-Guarded 'Could not put back the selected rows.' { Set-SelectedInclusion $true } })
$ui.SelectAllBox.Add_Click({
        # The box in the list's heading: ticked selects every row shown, unticked selects none.
        if ($ui.SelectAllBox.IsChecked) { $ui.PlanGrid.SelectAll() } else { $ui.PlanGrid.UnselectAll() }
        Update-SelectionText
    })
$ui.SelectReadyButton.Add_Click({ Select-PlanRows { $_.Status -eq 'READY' } })
$ui.SelectExcludedButton.Add_Click({ Select-PlanRows { $_.Status -eq 'EXCLUDED' } })
$ui.SelectInvertButton.Add_Click({
        $was = @($ui.PlanGrid.SelectedItems)
        Select-PlanRows { $was -notcontains $_ }
    })
$ui.PlanGrid.Add_SelectionChanged({ Update-SelectionText })
$ui.CopyDomainsButton.Add_Click({ if ($script:DomainCopyText) { Copy-TextToClipboard $script:DomainCopyText 'the domain details' } })

$ui.FirstNButton.Add_Click({
        if (-not $state.Preflight) { return }
        $first = 0
        if (-not [int]::TryParse($ui.FirstNBox.Text.Trim(), [ref]$first) -or $first -lt 1) { Show-Error 'Enter a number of 1 or more.'; return }
        $n = Limit-SmtpMigrationPlan -Preflight $state.Preflight -First $first
        Save-PlanCsv; Show-Plan; Update-ApplyState
        Write-Log "Keeping only the first $first READY account(s); left out $n."
    })

$ui.BatchButton.Add_Click({
        if (-not $state.Preflight) { return }
        $size = 0
        if (-not [int]::TryParse($ui.BatchSizeBox.Text.Trim(), [ref]$size) -or $size -lt 1) { Show-Error 'Enter a batch size of 1 or more.'; return }
        $folder = Join-Path $state.Paths.Folder 'Batches'
        $setPath = Join-Path $folder 'Batches.json'
        if (Test-Path -LiteralPath $setPath) {
            $used = @()
            try { $used = @(Get-SmtpMigrationBatches -SetPath $setPath | Where-Object { $_.Run -or $_.Mark }) } catch { }
            if ($used.Count -gt 0 -and -not (Confirm-Action -Text "This check already has saved batches, and $($used.Count) of them have been run or marked. Saving again replaces the list and forgets that.`n`nThe runs themselves and their backups are kept." -Title 'Replace the saved batches?' -OkText 'Replace them')) { return }
        }
        $files = @(Export-SmtpMigrationBatches -Preflight $state.Preflight -BatchSize $size -OutputFolder $folder)
        if ($files.Count -eq 0) { Show-Message 'No account is marked "Will change", so there is nothing to put in a batch.'; return }
        Write-Log "Saved $($files.Count) batch file(s) in $folder. Choose 'Batches...' to check and apply them one at a time."
        if (Confirm-Action -Text "Saved $($files.Count) batch file(s). Nothing was changed.`n`nOpen the list of batches to check the first one? You then review it and apply it as usual, and come back for the next." -Title 'Batches saved' -OkText 'Open the batches' -CancelText 'Close' -Kind 'Information' -Path $folder -PathLabel 'Saved in') { Show-BatchManager -SetPath $setPath }
    })
$ui.BatchesButton.Add_Click({ Show-BatchManager })
$ui.BatchListButton.Add_Click({ Show-BatchManager -SetPath $(if ($state.Batch) { [string]$state.Batch.SetPath } else { '' }) })

$ui.NoticeButton.Add_Click({
        if (-not $state.Preflight) { return }
        $rows = if ($state.Results) { $state.Results } else { $state.Preflight.Plan }
        $opts = Show-NoticeOptions -Rows $rows
        if ($null -eq $opts) { return }
        $notice = Export-SmtpMigrationUserNotice -Rows $rows -OutputFolder $state.Paths.Folder -ChangeDate $opts.ChangeDate -Organization $opts.Organization -Contact $opts.Contact
        Write-Log "User notice: $($notice.Count) person/people. Filled notices: $($notice.Filled)  List: $($notice.ListCsv)  Template: $($notice.Template)"
        $state.NoticePath = [string]$notice.Filled
        $state.NoticeOptions = $opts
        Update-ApplyState
        $text = "Saved a filled-in notice for each of $($notice.Count) account(s). To send them, choose 'Send notices...' (through Microsoft 365, best for many people) or 'Create Outlook drafts...' (review and send yourself).`n`nAll in one file:`n$($notice.Filled)`n`nOne .txt and one .eml (opens as an email draft) per person:`n$($notice.Folder)`n`nList for a mail merge and the template:`n$($notice.ListCsv)`n$($notice.Template)`n`nOpen the filled-in notices now?"
        if (Confirm-Action -Text $text -Title 'Notices saved' -OkText 'Open the notices' -CancelText 'Close' -Kind 'Information') { Open-NoticeFile }
    })

function Get-AnnouncementDomains {
    # The domains and the sign-in wording of the announcement, from the form.
    $old = ''; $new = ''
    try { $old = ConvertTo-SmtpMigrationDomain $ui.OldDomainBox.Text; $new = ConvertTo-SmtpMigrationDomain $ui.NewDomainBox.Text } catch { }
    return @{ OldDomain = $old; NewDomain = $new; SignIn = $(if ([bool]$ui.UpdateUpnBox.IsChecked) { 'Changes' } else { 'Same' }) }
}

$ui.AnnounceButton.Add_Click({
        if (-not $state.Preflight) { return }
        $about = Get-AnnouncementDomains
        if (-not $about.OldDomain -or -not $about.NewDomain) { Show-Message 'The announcement names the old and the new domain. Fill in both in step 2 first.' -Icon 'Warning'; return }
        $rows = if ($state.Results) { $state.Results } else { $state.Preflight.Plan }
        $opts = Show-NoticeOptions -Rows $rows -Announcement $about
        if ($null -eq $opts) { return }
        $state.NoticeOptions = $opts
        Update-ApplyState
        Show-SendNotices -Rows $rows -Options $opts -About $about -Mode 'Announcement'
    })

$ui.BannerButton.Add_Click({
        if (-not (Get-AnnouncementDomains).NewDomain) { Show-Message 'The notice names the new domain. Fill it in in step 2 first.' -Icon 'Warning'; return }
        Show-BannerRule
    })

$ui.OutlookDraftsButton.Add_Click({
        if (-not $state.Preflight) { return }
        $rows = if ($state.Results) { $state.Results } else { $state.Preflight.Plan }
        $count = @(Get-SmtpMigrationUserNoticeList -Rows $rows).Count
        if ($count -eq 0) { Show-Message 'No account is marked to change, so there is nobody to notify.'; return }
        if (-not $state.NoticeOptions) {
            $opts = Show-NoticeOptions -Rows $rows
            if ($null -eq $opts) { return }
            $state.NoticeOptions = $opts
            Update-ApplyState
        }
        if ($state.Demo) { Write-Log "Demo mode: $count Outlook draft(s) would be created now."; Show-Message "Demo mode: no drafts were created. With real accounts this puts $count notice(s) in your Outlook Drafts folder."; return }
        if (-not (Confirm-Action "Create $count draft(s) in the Drafts folder of Outlook on this computer?`n`nNothing is sent. You review the drafts in Outlook and send them yourself." 'Create Outlook drafts' -OkText "Create $count draft(s)" -Kind 'Question')) { return }
        Invoke-Guarded 'Could not create the Outlook drafts.' {
            $o = $state.NoticeOptions
            $made = @(New-SmtpMigrationOutlookDrafts -Rows $rows -ChangeDate $o.ChangeDate -Organization $o.Organization -Contact $o.Contact -OnProgress $progressCallback)
            $good = @($made | Where-Object { $_.Result -eq 'DRAFT' }).Count
            foreach ($m in @($made | Where-Object { $_.Result -ne 'DRAFT' })) { Write-Log "  FAILED draft for $($m.Name): $($m.Error)" }
            Write-Log "Outlook drafts: $good created, $($made.Count - $good) failed."
            Set-Status "Outlook drafts: $good created, $($made.Count - $good) failed." 100
            Show-Message "$good draft(s) are in your Outlook Drafts folder, $($made.Count - $good) failed. Open Outlook to review and send them." -Icon $(if ($made.Count - $good) { 'Warning' } else { 'Information' })
        }
    })

function Open-NoticeFile {
    if (-not $state.NoticePath -or -not (Test-Path -LiteralPath $state.NoticePath)) { Set-Status 'Save the user notice first.' 0; return }
    try { Start-Process -FilePath $state.NoticePath }
    catch {
        # No app is associated with .txt files: fall back to Notepad.
        try { Start-Process -FilePath 'notepad.exe' -ArgumentList ('"{0}"' -f $state.NoticePath) } catch { Show-Error "Could not open the notice: $($_.Exception.Message)" }
    }
}

$ui.OpenNoticeButton.Add_Click({ Open-NoticeFile })

function Get-ChangePreviewRows {
    # The accounts that Apply will change, as Name / Before / After rows for the confirmation.
    $ready = @($state.Preflight.Plan | Where-Object { $_.Status -eq 'READY' })
    foreach ($r in $ready) {
        $before = @(); $after = @()
        $from = [string]$r.CurrentPrimarySMTP; $to = [string]$r.ProposedPrimarySMTP
        if ($to -and $to -ne $from) { $before += $from; $after += $to }
        if ([string]$r.ProposedUPN) { $after += "sign-in: $($r.ProposedUPN)" }
        if ($r.PSObject.Properties['ProposedTargetAddress'] -and [string]$r.ProposedTargetAddress) { $after += "targetAddress: $($r.ProposedTargetAddress)" }
        if (-not $after.Count) { $after += 'see the list' }
        if (-not $before.Count) { $before += $from }
        [pscustomobject]@{ Name = [string]$r.Name; Before = ($before -join '; '); After = ($after -join '; ') }
    }
}

$ui.ApplyButton.Add_Click({
        if ($state.Busy -or -not $state.Preflight -or $ui.ApplyConfirmBox.Text -cne 'APPLY') { return }
        # Read the word now: while the work runs the box is disabled.
        $confirmWord = [string]$ui.ApplyConfirmBox.Text
        $readyCount = @($state.Preflight.Plan | Where-Object { $_.Status -eq 'READY' }).Count
        $where = if ($state.Demo) { 'the DEMO data' } elseif ((Get-Directory) -eq 'EXO') { "Exchange Online ($((Get-SmtpMigrationConnection).Organization))" } else { "Active Directory ($((Get-SmtpMigrationConnection).AdServer))" }
        $ask = "These $readyCount account(s) will be changed in $where. Each one is checked again just before it is changed and verified afterwards. You can undo the run from the backup."
        $signIn = @($state.SignInWarnings | Where-Object { $_ -and $_.Level -eq 'Warning' })
        if ($signIn.Count -gt 0) { $ask += "`n`nSIGN-IN WARNING: " + (@($signIn | ForEach-Object { $_.Text }) -join "`n`n") }
        if (-not (Confirm-Action -Text $ask -Title "Change $readyCount account(s)?" -OkText "Change $readyCount account(s)" -Rows @(Get-ChangePreviewRows) -Path $state.Paths.BackupJson -Badge $(if ($state.Demo) { 'DEMO' } else { '' }))) {
            Write-Log 'Apply cancelled. Nothing was changed.'
            return
        }

        Invoke-Guarded 'Apply failed.' {
            Write-Log "Applying $readyCount change(s)..."
            $results = @(Invoke-SmtpMigrationApply -Preflight $state.Preflight -Confirmation $confirmWord -OnProgress $progressCallback)
            Save-SmtpMigrationResults -Results $results -Path $state.Paths.ResultsCsv
            $state.Results = $results

            foreach ($r in $results) {
                if ($r.Result -eq 'SUCCESS' -and (Test-RoutingChange)) { Write-Log "  OK    $($r.Name): targetAddress now '$($r.TargetAddress)'" }
                elseif ($r.Result -eq 'SUCCESS') { Write-Log "  OK    $($r.Name): $($r.OldPrimarySMTP) -> $($r.NewPrimarySMTP) (sign-in: $($r.UPNResult))" }
                else { Write-Log "  FAIL  $($r.Name): $($r.Error)  Partial change: $($r.PartialChange)" }
            }

            $ok = @($results | Where-Object { $_.Result -eq 'SUCCESS' }).Count
            $bad = $results.Count - $ok
            $ui.PlanGrid.ItemsSource = $null
            $ui.PlanGrid.ItemsSource = $results
            $ui.SummaryChips.Children.Clear()
            $ui.SummaryText.Text = "Applied: $ok succeeded, $bad failed."
            $ui.ApplyConfirmBox.Text = ''
            Write-Log "Results saved: $($state.Paths.ResultsCsv)"
            Set-Status "Apply complete: $ok succeeded, $bad failed." 100

            if ($state.Batch) { Write-Log "Batch $($state.Batch.Name) applied. Choose 'Batches...' for the next one." }
            $next = if ((Get-Directory) -eq 'AD') { "`n`nNext: click 'Run delta sync now' (or wait for the next automatic sync) so Microsoft 365 picks up the change." } else { '' }
            Show-Message "$ok account(s) changed and verified, $bad failed.$next`n`nTo undo, use the 'Undo a run' tab with:`n$($state.Paths.BackupJson)" -Icon $(if ($bad) { 'Warning' } else { 'Information' })
        }
    })

$ui.SyncButton.Add_Click({
        Invoke-Guarded 'Delta sync failed.' {
            if ($state.Demo) { Write-Log 'Demo mode: a delta sync would start now on the Entra Connect server.'; Show-Message 'Demo mode: no sync was started.'; return }
            $server = $ui.SyncServerBox.Text.Trim()
            Set-Status "Starting delta sync on $(if ($server) { $server } else { 'this computer' })..."
            $r = Invoke-SmtpMigrationDeltaSync -SyncServer $server -Credential $(if ($ui.AltCredBox.IsChecked) { $state.Credential } else { $null })
            Write-Log "Delta sync started on $($r.Server): $($r.Result)"
            Set-Status 'Delta sync started.' 100
            Show-Message "Delta sync started on $($r.Server) ($($r.Result)). Changes usually appear in Microsoft 365 within a few minutes."
        }
    })

$ui.BrowseBackupButton.Add_Click({
        $file = Select-File -Filter 'Backup (PreChange-Backup.json)|PreChange-Backup.json|JSON files (*.json)|*.json' -Title 'Select a PreChange-Backup.json' -Current $ui.BackupBox.Text
        if ($file) { $ui.BackupBox.Text = $file }
    })

function Update-RunHistory {
    # Fills the list of past runs on the Undo page from the reports folder (reads files only).
    $root = $ui.OutputBox.Text.Trim()
    $runs = @()
    try { $runs = @(Get-SmtpMigrationRunHistory -Root $root) } catch { Write-Log "Past runs: $($_.Exception.Message)" }
    $state.Runs = $runs
    $ui.RunsGrid.ItemsSource = $runs
    $ui.RunsDeleteAllButton.IsEnabled = ($runs.Count -gt 0)
    $ui.RunsDeleteButton.IsEnabled = $false
    $ui.RunsText.Text = $(if ($runs.Count) { "Past runs in $root (newest first): choose one, then Preview" } else { "No past runs found in $root. Use Browse... to pick a PreChange-Backup.json from somewhere else." })
    # Show which run the backup box points at.
    $now = $ui.BackupBox.Text.Trim().Trim('"')
    foreach ($r in $runs) { if ($now -and [string]$r.BackupPath -eq $now) { $ui.RunsGrid.SelectedItem = $r } }
}

function Remove-PastRuns {
    # Deletes past runs (their folders go to the Recycle Bin). Asks first unless Settings says otherwise.
    param([object[]]$Runs, [switch]$All)
    $picked = @($Runs | Where-Object { $_ })
    # The run that is open on the Migrate page stays: Apply still needs its folder.
    $open = ''
    if ($state.Paths -and $state.Paths.Folder) { $open = [string](Split-Path -Leaf ([string]$state.Paths.Folder)) }
    $kept = @($picked | Where-Object { $open -and [string]$_.Folder -eq $open })
    $picked = @($picked | Where-Object { -not $open -or [string]$_.Folder -ne $open })
    if ($picked.Count -eq 0) {
        if ($kept.Count) { Set-Status 'The run that is open on the Migrate page was kept. Run a new check or restart the app to delete it.' 0 }
        return
    }
    $n = $picked.Count
    $mode = [string]$script:AppSettings.RunDeleteConfirm
    $ask = ($mode -eq 'Always') -or ($mode -eq 'Multiple' -and ($All -or $n -gt 1))
    if ($ask) {
        $live = @($picked | Where-Object { [string]$_.State -eq 'Applied' -and [string]$_.Where -ne 'Demo' }).Count
        $lines = @($picked | Select-Object -First 8 | ForEach-Object { "$($_.When)   $($_.Type), $($_.Where): $($_.State)" })
        if ($n -gt 8) { $lines += "... and $($n - 8) more" }
        $text = "Each run's folder, with its reports and its backup, goes to the Recycle Bin. A deleted run can no longer be undone from the app."
        if ($live) { $text += "`n`n$live of these changed real accounts and has not been undone. Without its backup the app cannot put those accounts back." }
        $text += "`n`n" + ($lines -join "`n")
        if ($kept.Count) { $text += "`n`nThe run that is open on the Migrate page is kept." }
        if (-not (Confirm-Action -Text $text -Title $(if ($n -eq 1) { 'Delete this past run?' } else { "Delete $n past runs?" }) -OkText $(if ($n -eq 1) { 'Delete run' } else { "Delete $n runs" }) -Danger)) {
            Write-Log 'Delete cancelled. No run was deleted.'
            return
        }
    }
    $done = @(Remove-SmtpMigrationRun -Root $ui.OutputBox.Text.Trim() -Folder @($picked | ForEach-Object { [string]$_.Folder }))
    $removed = @($done | Where-Object { $_.Removed })
    $failed = @($done | Where-Object { -not $_.Removed })
    foreach ($d in $removed) { Write-Log "Past run deleted (Recycle Bin): $($d.Folder)" }
    foreach ($d in $failed) { Write-Log "Past run NOT deleted: $($d.Folder): $($d.Error)" }
    $box = $ui.BackupBox.Text.Trim().Trim('"')
    if ($box -and -not (Test-Path -LiteralPath $box)) { $ui.BackupBox.Text = '' }
    Update-RunHistory
    Set-Status "$($removed.Count) past run(s) deleted$(if ($failed.Count) { ", $($failed.Count) could not be deleted" })." 100
    if ($failed.Count) { Show-Message -Icon 'Warning' -Text ("$($failed.Count) run(s) could not be deleted:`n`n" + (@($failed | ForEach-Object { "$($_.Folder): $($_.Error)" }) -join "`n")) }
}

$ui.RunsRefreshButton.Add_Click({ Update-RunHistory })
$ui.RunsDeleteButton.Add_Click({ if (-not $state.Busy) { Remove-PastRuns -Runs @($ui.RunsGrid.SelectedItems) } })
$ui.RunsDeleteAllButton.Add_Click({ if (-not $state.Busy) { Remove-PastRuns -Runs @($state.Runs) -All } })
$ui.RunsGrid.Add_SelectionChanged({
        $count = $ui.RunsGrid.SelectedItems.Count
        $ui.RunsDeleteButton.IsEnabled = ($count -gt 0)
        $ui.RunsDeleteButton.Content = $(if ($count -gt 1) { "Delete $count selected..." } else { 'Delete selected...' })
        $run = $ui.RunsGrid.SelectedItem
        if ($count -eq 1 -and $run -and $ui.BackupBox.Text.Trim().Trim('"') -ne [string]$run.BackupPath) { $ui.BackupBox.Text = [string]$run.BackupPath }
    })
$ui.RunDeleteConfirmBox.Add_SelectionChanged({
        $choice = Get-ComboTag $ui.RunDeleteConfirmBox 'Always'
        if ([string]$script:AppSettings.RunDeleteConfirm -ne $choice) {
            $script:AppSettings.RunDeleteConfirm = $choice
            if (-not $SmokeTest) { Save-AppSettings -DataRoot $DataRoot -Settings $script:AppSettings }
        }
    })
$ui.RunsGrid.Add_MouseDoubleClick({
        if ($ui.RunsGrid.SelectedItem -and $ui.RollbackPreviewButton.IsEnabled) {
            $ui.RollbackPreviewButton.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
        }
    })

$ui.BackupBox.Add_TextChanged({ $state.RollbackPlan = $null; $ui.RollbackGrid.ItemsSource = $null; Update-RollbackState })

$ui.RollbackPreviewButton.Add_Click({
        Invoke-Guarded 'Preview failed.' {
            $state.RollbackPlan = $null
            $ui.RollbackConfirmBox.Text = ''
            $path = $ui.BackupBox.Text.Trim().Trim('"')
            $kind = ''
            try {
                $doc = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json
                if ($doc.PSObject.Properties['Kind']) { $kind = [string]$doc.Kind }
                $needsAd = ($kind -ne 'MailboxType') -and (@($doc.Objects | Where-Object { $_ -and (-not $_.PSObject.Properties['Directory'] -or [string]$_.Directory -eq 'AD') }).Count -gt 0)
            }
            catch { $needsAd = $true }
            if ($needsAd -and -not (Get-SmtpMigrationConnection).AdConnected) { Connect-Ad -IfNeeded }
            Write-Log "Undo preview from $path"
            $plan = @(Get-SmtpMigrationRollbackPlan -BackupPath $path -OnProgress $progressCallback)
            $state.RollbackPlan = $plan
            $ui.RollbackGrid.ItemsSource = $plan
            $restore = @($plan | Where-Object { $_.Status -eq 'RESTORE' }).Count
            Write-Log "Undo preview: $restore of $($plan.Count) account(s) differ from the backup. Nothing was changed."
            Set-Status 'Preview complete.' 100
        }
    })

$ui.RollbackButton.Add_Click({
        if ($state.Busy -or -not $state.RollbackPlan -or $ui.RollbackConfirmBox.Text -cne 'ROLLBACK') { return }
        # Read the word now: while the work runs the box is disabled.
        $confirmWord = [string]$ui.RollbackConfirmBox.Text
        $count = @($state.RollbackPlan | Where-Object { $_.Status -eq 'RESTORE' }).Count
        if (-not (Confirm-Action "Put $count account(s) back exactly as they were in the backup?" 'Undo this run?' -OkText "Put $count account(s) back" -Badge $(if ($state.Demo) { 'DEMO' } else { '' }))) { Write-Log 'Undo cancelled.'; return }

        Invoke-Guarded 'Undo failed.' {
            $results = @(Invoke-SmtpMigrationRollback -RollbackPlan $state.RollbackPlan -Confirmation $confirmWord -OnProgress $progressCallback)
            $folder = Split-Path -Parent $ui.BackupBox.Text.Trim().Trim('"')
            $csv = Join-Path $folder ('Rollback-Results-{0}.csv' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
            Save-SmtpMigrationResults -Results $results -Path $csv
            foreach ($r in $results) { Write-Log ("  {0,-8} {1} {2}" -f $r.Result, $r.Name, $r.Error) }
            $ok = @($results | Where-Object { $_.Result -eq 'RESTORED' }).Count
            $state.RollbackPlan = $null
            $state.RollbackResults = $results
            Update-RunHistory
            $ui.RollbackConfirmBox.Text = ''
            $ui.RollbackGrid.ItemsSource = $results
            Write-Log "Undo results: $csv"
            Set-Status "Undo complete: $ok restored, $($results.Count - $ok) failed." 100
            Clear-Plan    # the directory changed, so any earlier check is out of date
            Show-Message "$ok account(s) restored, $($results.Count - $ok) failed. Run a delta sync so Microsoft 365 picks up the change."
        }
    })

# -----------------------------------------------------------------------------
# Reports and tools tab
# -----------------------------------------------------------------------------

function Get-OptionalDomain {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return '' }
    try { return (ConvertTo-SmtpMigrationDomain $Text) } catch { return '' }
}

$ui.MbxConfirmBox.Add_TextChanged({ Update-ToolsState })
$ui.ApproveConfirmBox.Add_TextChanged({ Update-ToolsState })

$ui.ExchConnectButton.Add_Click({
        Invoke-Guarded 'Could not connect to the Exchange server.' {
            if ($state.Demo) { throw 'Demo mode has no Exchange server. Use Exchange Online (connect the demo Exchange Online in Step 1).' }
            $cred = $null
            if ($ui.AltCredBox.IsChecked) {
                if (-not $state.Credential) { $state.Credential = Get-Credential -Message 'Exchange / AD admin account (DOMAIN\user)' }
                $cred = $state.Credential
            }
            Set-Status "Connecting to $($ui.ExchServerBox.Text.Trim())..."
            $info = Connect-SmtpMigrationExchangeServer -Server $ui.ExchServerBox.Text -Credential $cred
            Write-Log "Exchange server: connected to $($info.Server)$(if ($info.Organization) { " ($($info.Organization))" })."
            Update-ConnectionText
            Set-Status 'Connected to the Exchange server.' 100
        }
    })

$ui.RunReportButton.Add_Click({
        Invoke-Guarded 'Report failed.' {
            $report = Get-ComboTag $ui.ReportBox 'AdMailAccounts'
            $source = Get-ComboTag $ui.ReportSourceBox 'EXO'
            if (@('AdMailAccounts', 'AdGroupMembers', 'NameLookup') -contains $report) { $source = 'AD'; Connect-Ad -IfNeeded }
            if (@('SyncStatus', 'MailboxMoves') -contains $report) { $source = 'EXO' }
            if ($report -eq 'NameLookup' -and @(Get-ToolsList).Count -eq 0) { throw 'Type the names to look up in the list box first (one per line).' }
            Write-Log "Report: $report ($source)..."
            $result = Export-SmtpMigrationReport -Report $report -Source $source -OutputRoot $ui.OutputBox.Text.Trim() -OldDomain (Get-OptionalDomain $ui.OldDomainBox.Text) -NewDomain (Get-OptionalDomain $ui.NewDomainBox.Text) `
                -SearchBase $ui.LimitOuBox.Text.Trim() -Identities @(Get-ToolsList) -IncludeStatistics:([bool]$ui.IncludeStatsBox.IsChecked) -OnProgress $progressCallback
            $state.Report = $result
            Show-ToolsRows -Rows $result.Rows -Summary $result.Summary
            Write-Log "Report saved in $($result.Folder): $($result.Summary)"
            Set-Status 'Report complete. Nothing was changed.' 100
        }
    })

$ui.OpenReportButton.Add_Click({
        if ($state.Report -and (Test-Path -LiteralPath $state.Report.Folder)) { Start-Process explorer.exe -ArgumentList "`"$($state.Report.Folder)`"" }
    })

$ui.MbxPreviewButton.Add_Click({
        Invoke-Guarded 'Preview failed.' {
            $state.MbxPlan = $null; $state.MbxDone = $false; $ui.MbxConfirmBox.Text = ''
            $ids = @(Get-ToolsList)    # one line would otherwise arrive as a bare string with no Count
            if ($ids.Count -eq 0) { throw 'Type the mailboxes to convert in the list box (one per line).' }
            $source = Get-ComboTag $ui.MbxSourceBox 'EXO'
            $target = Get-ComboTag $ui.MbxTargetBox 'Shared'
            $plan = @(Get-SmtpMigrationMailboxTypePlan -Identities $ids -Source $source -TargetType $target -OnProgress $progressCallback)
            $state.MbxPlan = $plan
            $ready = @($plan | Where-Object { $_.Status -eq 'READY' }).Count
            Show-ToolsRows -Rows $plan -Summary "Convert to $($target.ToLowerInvariant()): $ready READY, $($plan.Count - $ready) skipped. Nothing was changed. Type APPLY to convert the READY ones."
            Write-Log "Mailbox conversion preview: $ready of $($plan.Count) ready."
            Set-Status 'Preview complete.' 100
        }
    })

$ui.MbxApplyButton.Add_Click({
        if ($state.Busy -or -not $state.MbxPlan -or $ui.MbxConfirmBox.Text -cne 'APPLY') { return }
        # Read the word now: while the work runs the box is disabled.
        $confirmWord = [string]$ui.MbxConfirmBox.Text
        $ready = @($state.MbxPlan | Where-Object { $_.Status -eq 'READY' }).Count
        if (-not (Confirm-Action "Convert $ready mailbox(es) now? A backup is saved first so you can undo it on the 'Undo a run' tab." 'Convert the mailboxes?' -OkText "Convert $ready mailbox(es)")) { return }
        Invoke-Guarded 'Conversion failed.' {
            $out = Invoke-SmtpMigrationMailboxTypeChange -Plan $state.MbxPlan -Confirmation $confirmWord -OutputRoot $ui.OutputBox.Text.Trim() -OnProgress $progressCallback
            $state.MbxDone = $true
            $ui.MbxConfirmBox.Text = ''
            $ok = @($out.Results | Where-Object { $_.Result -eq 'SUCCESS' }).Count
            Show-ToolsRows -Rows $out.Results -Summary "Converted $ok, failed $($out.Results.Count - $ok). Undo: 'Undo a run' tab with $($out.Paths.BackupJson)"
            foreach ($r in $out.Results) { Write-Log ("  {0,-8} {1} {2} -> {3} {4}" -f $r.Result, $r.Name, $r.OldType, $r.NewType, $r.Error) }
            $ui.BackupBox.Text = $out.Paths.BackupJson
            Set-Status "Conversion complete: $ok succeeded." 100
            Show-Message "$ok mailbox(es) converted, $($out.Results.Count - $ok) failed.`n`nTo undo, use the 'Undo a run' tab with:`n$($out.Paths.BackupJson)"
        }
    })

$ui.MovesPreviewButton.Add_Click({
        Invoke-Guarded 'Could not read mailbox moves.' {
            $state.Moves = $null; $ui.ApproveConfirmBox.Text = ''
            $moves = @(Get-SmtpMigrationMovesNeedingApproval)
            $state.Moves = $moves
            Show-ToolsRows -Rows $moves -Summary "$($moves.Count) mailbox move(s) need approval. Type APPROVE to accept their skipped items."
            Write-Log "Mailbox moves needing approval: $($moves.Count)."
            Set-Status 'Done.' 100
        }
    })

$ui.ApproveButton.Add_Click({
        if ($state.Busy -or -not $state.Moves -or $ui.ApproveConfirmBox.Text -cne 'APPROVE') { return }
        # Read the word now: while the work runs the box is disabled.
        $confirmWord = [string]$ui.ApproveConfirmBox.Text
        $count = @($state.Moves | Where-Object { $_.Status -eq 'READY' }).Count
        if (-not (Confirm-Action "Approve the skipped items of $count mailbox move(s)? Those items will not be copied. This cannot be undone." 'Approve the skipped items?' -OkText 'Approve' -Danger)) { return }
        Invoke-Guarded 'Approval failed.' {
            $results = @(Approve-SmtpMigrationSkippedItems -Moves $state.Moves -Confirmation $confirmWord)
            $state.Moves = $null
            $ui.ApproveConfirmBox.Text = ''
            $folder = New-SmtpMigrationOutputFolder -Root $ui.OutputBox.Text.Trim() -Label 'MoveApproval'
            Save-SmtpMigrationResults -Results $results -Path (Join-Path $folder 'Approval-Results.csv')
            $ok = @($results | Where-Object { $_.Result -eq 'SUCCESS' }).Count
            Show-ToolsRows -Rows $results -Summary "Approved $ok, failed $($results.Count - $ok). Results saved in $folder"
            Write-Log "Approved skipped items for $ok move(s). Results: $folder"
            Set-Status 'Approval complete.' 100
        }
    })

# -----------------------------------------------------------------------------
# Start
# -----------------------------------------------------------------------------

$window.Add_Loaded({ Set-ConsoleVisible $false })

# Settings, theme and remembered entries.
$script:AppSettings = Get-AppSettings -DataRoot $DataRoot
Restore-NoticeLogo
foreach ($item in $ui.RunDeleteConfirmBox.Items) { if ([string]$item.Tag -eq [string]$script:AppSettings.RunDeleteConfirm) { $ui.RunDeleteConfirmBox.SelectedItem = $item } }
$ui.AppVersionText.Text = $(if ($AppVersion -eq 'dev') { 'dev' } else { "v$AppVersion" })
$ui.DataFolderText.Text = "Settings, update downloads and the previous version (for recovery) are kept in $DataRoot. Reports and backups are saved where 'Save reports to' points (by default Documents\SMTP-Migration)."
$ui.AutoCheckBox.IsChecked = [bool]$script:AppSettings.AutoCheck
foreach ($item in $ui.ThemeBox.Items) { if ([string]$item.Tag -eq $script:AppSettings.Theme) { $ui.ThemeBox.SelectedItem = $item } }
Set-AppTheme $script:AppSettings.Theme
Restore-WindowPlacement
if (-not $DemoMode -and -not $SmokeTest) {
    try { Set-FormSnapshot $script:AppSettings.Form } catch { Write-Log "Saved entries: $($_.Exception.Message)" }
}

Initialize-GuiExtras

$window.Add_SizeChanged({ Set-ResponsiveLayout })
$ui.Tabs.Add_SelectionChanged({
        param($sender, $e)
        if ($e.OriginalSource -eq $ui.Tabs) {
            Update-AppUpdateViews
            if ($ui.UndoTab.IsSelected) { Update-RunHistory }
        }
    })
$window.Add_Closing({ Save-WindowPlacement; Save-FormSettings })
$window.Add_Deactivated({ try { Save-FormSettings -IfChanged } catch { } })
$window.Add_Activated({ if ($script:AppStarted) { Start-AppUpdateCheck -Reason Focus } })

# One timer collects background update work; another runs the 5-minute check.
$pump = New-Object System.Windows.Threading.DispatcherTimer
$pump.Interval = [TimeSpan]::FromMilliseconds(400)
$pump.Add_Tick({ try { Invoke-AppUpdatePump } catch { Write-Log "Update: $($_.Exception.Message)" } })
$schedule = New-Object System.Windows.Threading.DispatcherTimer
$schedule.Interval = [TimeSpan]::FromSeconds(60)
$schedule.Add_Tick({ Start-AppUpdateCheck -Reason Timer })

$window.Add_ContentRendered({
        Set-ResponsiveLayout
        Show-WindowInFront
        # Tell an update helper that this version opened its window.
        try {
            $dir = Join-Path $DataRoot 'update'
            if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
            [IO.File]::WriteAllText((Join-Path $dir "healthy-$AppVersion.txt"), [string]$PID)
            Get-ChildItem -LiteralPath $dir -Filter 'SmtpMigrationUtility-*.exe' -ErrorAction SilentlyContinue | Where-Object {
                $v = $_.BaseName -replace '^SmtpMigrationUtility-', ''; (Compare-AppVersion $v $AppVersion) -le 0 } | Remove-Item -Force -ErrorAction SilentlyContinue
        }
        catch { }
        if ($SmokeTest) {
            $script:SmokeRendered = $true
            if (-not $script:SmokeStarted) { $script:SmokeStarted = $true; Invoke-SmokeAndScreenshots }
            return
        }
        if ($UpdatePreview) { Set-AppUpdatePreview $UpdatePreview }
        $pump.Start()
        $schedule.Start()
        $script:AppStarted = $true
        # The startup check runs in the background and never delays the window.
        Start-AppUpdateCheck -Reason Startup
        # First use: open the built-in guide once, after the window has settled.
        if (-not $DemoMode -and -not $UpdatePreview -and $env:SMTPMIGRATION_NO_DIALOGS -ne '1') {
            [void]$window.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::ApplicationIdle, [action] { try { Show-FirstRunGuide } catch { Write-Log "Guide: $($_.Exception.Message)" } })
        }
    })

Update-ConnectionText
Update-ApplyState
Update-RollbackState
Update-ToolsState
Write-Log "Ready. PowerShell $($PSVersionTable.PSVersion) on $([Environment]::OSVersion.VersionString)."

if ($DemoMode) {
    $ui.DemoModeBox.IsChecked = $true
    Set-DemoMode $true
    $ui.Tabs.SelectedIndex = 1
}
else {
    Write-Log 'Step 1: connect. Step 2-3: say what to change and for whom. Step 4: check. Step 5: apply. Nothing changes until you confirm on Step 5.'
    Write-Log 'New here? Tick "Demo mode" at the top right to practise with sample accounts.'
}
$script:AppStarted = $false

if ($SmokeTest) {
    # A smoke run must always end with a result file, even if something blocks
    # (a dialog, a hang). Dispatcher timers keep running inside modal loops.
    $watchdog = New-Object System.Windows.Threading.DispatcherTimer
    $watchdog.Interval = [TimeSpan]::FromSeconds(150)
    $watchdog.Add_Tick({
            $watchdog.Stop()
            $tail = ''
            try { $tail = $ui.LogBox.Text } catch { }
            try { [IO.File]::WriteAllText($SmokeTest, "SMOKE FAIL`r`nTimed out after 150 s. Window rendered: $script:SmokeRendered`r`nApp log:`r`n$tail") } catch { }
            [Environment]::Exit(3)
        })
    $watchdog.Start()
    # If the desktop never reports the first render (some service sessions),
    # run the checks anyway once the window has loaded; they render off-screen.
    $script:SmokeStarted = $false
    $window.Add_Loaded({
            $fallback = New-Object System.Windows.Threading.DispatcherTimer
            $fallback.Interval = [TimeSpan]::FromSeconds(20)
            $fallback.Add_Tick({
                    param($src, $e)
                    $src.Stop()
                    if (-not $script:SmokeStarted) {
                        $script:SmokeStarted = $true
                        Write-Log 'The window loaded but did not report a first render within 20 s; running the checks off-screen.'
                        Invoke-SmokeAndScreenshots
                    }
                })
            $fallback.Start()
        })
}

# A failing button handler must not close the whole app: log it, tell the user, carry on.
$window.Dispatcher.Add_UnhandledException({
        param($source, $e)
        $e.Handled = $true
        $message = $e.Exception.Message
        if ($e.Exception.InnerException) { $message = $e.Exception.InnerException.Message }
        try { Add-Content -LiteralPath $startupLog -Value ("[{0}] Handled: {1}`r`n{2}" -f (Get-Date), $message, $e.Exception.ToString()) } catch { }
        try { Write-Log "ERROR: $message" } catch { }
        try { Set-Busy $false } catch { }
        if ($SmokeTest -or $env:SMTPMIGRATION_NO_DIALOGS -eq '1') { return }
        try { Show-Error "Something went wrong, but your work is still open:`n`n$message`n`nDetails: $startupLog" } catch { }
    })

[void]$window.ShowDialog()

}
catch {
    $message = $_.Exception.Message
    try { Add-Content -LiteralPath $startupLog -Value ("[{0}] {1}`r`n{2}" -f (Get-Date), $message, $_.ScriptStackTrace) } catch { }
    if ($SmokeTest) {
        try { [IO.File]::WriteAllText($SmokeTest, "SMOKE FAIL`r`nStartup error: $message`r`n$($_.ScriptStackTrace)") } catch { }
        exit 1
    }
    if ($env:SMTPMIGRATION_NO_DIALOGS -eq '1') { exit 1 }
    try { [void][System.Windows.MessageBox]::Show("The SMTP Migration Utility stopped because of an error:`n`n$message`n`nDetails: $startupLog", 'SMTP Migration Utility', 'OK', 'Error') } catch { }
    exit 1
}
