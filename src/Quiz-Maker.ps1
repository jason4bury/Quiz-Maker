<#
.SYNOPSIS
    Quiz Maker - Write pub-quiz style quizzes, print the sheets in Word and run quiz night on the TV.

.DESCRIPTION
    PowerShell/WPF tool for writing quizzes, printing question and answer sheets in Word and running a quiz night.

    Project layout (house style):
        <project>\Source\               the git repo (this script is in Source\src\)
        <project>\Source\assets\        icon (.ico) and logo (.png)
        <project>\Builds\               "Quiz Maker v<version>\" release folders, their zips and
                                        "Quiz Maker.lnk", made by Build.cmd (no exe)
    Settings and data: %APPDATA%\Quiz Maker

.NOTES
    Author:    Jason Rhodes
    Copyright: (c) 2026 Jason Rhodes - MIT licence (see LICENSE)
    Version:   see $script:AppVersion below and CHANGELOG.md
    Runs in Windows PowerShell 5.1 on an STA thread (WPF needs it).
#>

#Requires -Version 5.1

$ErrorActionPreference = 'Stop'

# The version lives here and in CHANGELOG.md; Build.cmd stops if they disagree.
# Two-digit minor: 1.00, 1.01 ... 1.10. The release folder is "Quiz Maker v<version>".
$script:AppName     = 'Quiz Maker'
$script:AppVersion  = '1.05'
$script:Description = 'PowerShell/WPF tool for writing quizzes, printing question and answer sheets in Word and running a quiz night'
$script:Copyright   = 'Copyright (c) 2026 Jason Rhodes'
$script:RepoUrl     = 'https://github.com/jason4bury/Quiz-Maker'
$script:IsPrivate   = $false   # private tools keep their data in <project>\Data, inside the vault
$script:AppId       = 'jason4bury.Quiz-Maker'   # taskbar ID; the shortcut made by New-QuizMakerShortcut.ps1 uses the same one

# ---------------------------------------------------------------------------
#  Where is everything? No exe: this script runs from Source\src\ (while
#  developing) or from a release folder, Builds\Quiz Maker v<version>\ (or
#  wherever the release zip was unpacked), with assets\ beside it.
# ---------------------------------------------------------------------------
# WPF needs an STA thread. Started any other way, restart in Windows PowerShell with -STA.
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    Start-Process -FilePath $ps -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-WindowStyle', 'Hidden', '-File', "`"$PSCommandPath`"")
    return
}

# One taskbar button with the tool's own icon (not PowerShell's), and pinning it pins the tool.
try {
    Add-Type -Namespace 'HomeTool' -Name 'Shell' -MemberDefinition '[DllImport("shell32.dll", CharSet = CharSet.Unicode)] public static extern int SetCurrentProcessExplicitAppUserModelID(string appId);'
    [void][HomeTool.Shell]::SetCurrentProcessExplicitAppUserModelID($script:AppId)
} catch { Write-Verbose "No taskbar ID: $($_.Exception.Message)" }

$script:ProgramDir = Split-Path -Parent $PSCommandPath
$script:AssetsDir  = @((Join-Path $script:ProgramDir 'assets'), (Join-Path (Split-Path -Parent $script:ProgramDir) 'assets')) |
    Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
if (-not $script:AssetsDir) { $script:AssetsDir = Join-Path $script:ProgramDir 'assets' }

function Get-DataDir {
    <# Public tools: %APPDATA%\<App Name>. Private tools: <project>\Data, beside Source\ and
       Builds\, so nothing is written to the unencrypted drive. Never inside Source\ (keeps
       personal data out of git) or a release folder (each version has its own, so data kept
       there would be left behind by the next version). #>
    if (-not $script:IsPrivate) { return (Join-Path $env:APPDATA $script:AppName) }
    $up = Split-Path -Parent $script:ProgramDir
    # Source\src\<script> or Builds\<App> v<x.yy>\<script>: <project> is two levels up.
    if (@('Source', 'Builds') -contains (Split-Path -Leaf $up)) { return (Join-Path (Split-Path -Parent $up) 'Data') }
    return (Join-Path $script:ProgramDir 'Data')   # an unpacked release zip somewhere else
}
$script:DataDir      = Get-DataDir
$script:SettingsPath = Join-Path $script:DataDir 'settings.json'
$script:LogPath      = Join-Path $script:DataDir "$($script:AppName).log"
if (-not (Test-Path -LiteralPath $script:DataDir)) { New-Item -ItemType Directory -Path $script:DataDir -Force | Out-Null }


Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms, Microsoft.VisualBasic, System.IO.Compression, System.Drawing

# ---------------------------------------------------------------------------
#  Home Tools folder picker (shared helper, v1.00)
#
#  Windows' own Explorer-style "Select Folder" box (IFileOpenDialog with
#  FOS_PICKFOLDERS) in place of the old "Browse For Folder" tree.
#
#  HomeTools.FolderDialog has the same members as
#  System.Windows.Forms.FolderBrowserDialog, so a tool swaps
#      New-Object System.Windows.Forms.FolderBrowserDialog
#  for
#      New-Object HomeTools.FolderDialog
#  and keeps the rest of its code (Description, SelectedPath, ShowDialog,
#  Dispose, the "-eq 'OK'" checks).
#
#  - Description becomes the box's title; SelectedPath is where it opens
#    (or the nearest folder above it that still exists).
#  - ShowDialog() / ShowDialog($owner): $owner can be a WinForms form, a WPF
#    window, a window handle or nothing (then the active window owns it).
#  - Returns [System.Windows.Forms.DialogResult] OK / Cancel when WinForms is
#    loaded, or the text 'OK' / 'Cancel' when it isn't (compares the same).
#  - No generic collections, so it compiles in Windows PowerShell 5.1 and
#    PowerShell 7 alike.
#
#  Canonical copy: E:\Created\_shared\Folder-Picker\Folder-Picker.ps1.
#  Tools are single-file builds, so each tool carries its own copy of this block.
# ---------------------------------------------------------------------------
if (-not ('HomeTools.FolderDialog' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
namespace HomeTools {
    [ComImport, Guid("DC1C5A9C-E88A-4dde-A5A1-60F82A20AEF7")] internal class FileOpenDialogCom { }
    [ComImport, Guid("43826D1E-E718-42EE-BC55-A1E261C37BFE"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IShellItem {
        void BindToHandler(IntPtr pbc, ref Guid bhid, ref Guid riid, out IntPtr ppv);
        void GetParent(out IShellItem ppsi);
        void GetDisplayName(uint sigdnName, [MarshalAs(UnmanagedType.LPWStr)] out string ppszName);
        void GetAttributes(uint sfgaoMask, out uint psfgaoAttribs);
        void Compare(IShellItem psi, uint hint, out int piOrder);
    }
    [ComImport, Guid("42f85136-db7e-439c-85f1-e4075d135fc8"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IFileOpenDialog {
        [PreserveSig] int Show(IntPtr parent);
        void SetFileTypes(uint cFileTypes, IntPtr rgFilterSpec);
        void SetFileTypeIndex(uint iFileType);
        void GetFileTypeIndex(out uint piFileType);
        void Advise(IntPtr pfde, out uint pdwCookie);
        void Unadvise(uint dwCookie);
        void SetOptions(uint fos);
        void GetOptions(out uint pfos);
        void SetDefaultFolder(IShellItem psi);
        void SetFolder(IShellItem psi);
        void GetFolder(out IShellItem ppsi);
        void GetCurrentSelection(out IShellItem ppsi);
        void SetFileName([MarshalAs(UnmanagedType.LPWStr)] string pszName);
        void GetFileName([MarshalAs(UnmanagedType.LPWStr)] out string pszName);
        void SetTitle([MarshalAs(UnmanagedType.LPWStr)] string pszTitle);
        void SetOkButtonLabel([MarshalAs(UnmanagedType.LPWStr)] string pszText);
        void SetFileNameLabel([MarshalAs(UnmanagedType.LPWStr)] string pszLabel);
        void GetResult(out IShellItem ppsi);
    }
    public class FolderDialog : IDisposable {
        [DllImport("shell32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
        private static extern void SHCreateItemFromParsingName(string pszPath, IntPtr pbc, ref Guid riid, out IShellItem ppv);
        [DllImport("user32.dll")] private static extern IntPtr GetActiveWindow();

        public string Description = "";
        public string SelectedPath = "";
        public string InitialDirectory = "";
        public string OkButtonLabel = "";
        public bool ShowNewFolderButton = true;      // kept for FolderBrowserDialog code; the new box always has New folder
        public bool UseDescriptionForTitle = true;
        public bool AutoUpgradeEnabled = true;      // kept for FolderBrowserDialog code; always the new box
        public object RootFolder;                    // kept for FolderBrowserDialog code; not used
        public object Tag;

        public object ShowDialog() { return ShowDialog(null); }

        public object ShowDialog(object owner) {
            IFileOpenDialog dlg = (IFileOpenDialog)new FileOpenDialogCom();
            try {
                uint options;
                dlg.GetOptions(out options);
                dlg.SetOptions(options | 0x20 | 0x40 | 0x800);   // pick folders, file system only, must exist
                if (!string.IsNullOrEmpty(Description)) { dlg.SetTitle(Description.Replace("\r", " ").Replace("\n", " ")); }
                if (!string.IsNullOrEmpty(OkButtonLabel)) { dlg.SetOkButtonLabel(OkButtonLabel); }
                string start = NearestFolder(string.IsNullOrEmpty(SelectedPath) ? InitialDirectory : SelectedPath);
                if (start != null) {
                    try { Guid g = typeof(IShellItem).GUID; IShellItem item; SHCreateItemFromParsingName(start, IntPtr.Zero, ref g, out item); dlg.SetFolder(item); }
                    catch (Exception) { }
                }
                if (dlg.Show(OwnerHandle(owner)) != 0) { return Result("Cancel"); }
                IShellItem result;
                dlg.GetResult(out result);
                string path;
                result.GetDisplayName(0x80058000, out path);   // SIGDN_FILESYSPATH
                SelectedPath = path;
                return Result("OK");
            } finally { Marshal.ReleaseComObject(dlg); }
        }

        public void Reset() { Description = ""; SelectedPath = ""; InitialDirectory = ""; OkButtonLabel = ""; }
        public void Dispose() { }

        private static string NearestFolder(string path) {
            try {
                string p = string.IsNullOrEmpty(path) ? null : path.Trim().Trim('"');
                while (!string.IsNullOrEmpty(p)) {
                    if (Directory.Exists(p)) { return p; }
                    p = Path.GetDirectoryName(p);
                }
            } catch (Exception) { }
            return null;
        }

        private static IntPtr OwnerHandle(object owner) {
            try {
                if (owner is IntPtr) { return (IntPtr)owner; }
                if (owner != null) {
                    PropertyInfo h = owner.GetType().GetProperty("Handle");
                    if (h != null && h.PropertyType == typeof(IntPtr)) { return (IntPtr)h.GetValue(owner, null); }
                    Type helper = FindType("System.Windows.Interop.WindowInteropHelper");   // WPF window
                    if (helper != null) {
                        object w = Activator.CreateInstance(helper, new object[] { owner });
                        return (IntPtr)helper.GetProperty("Handle").GetValue(w, null);
                    }
                }
            } catch (Exception) { }
            return GetActiveWindow();
        }

        private static object Result(string name) {
            Type t = FindType("System.Windows.Forms.DialogResult");
            if (t != null) { return Enum.Parse(t, name); }
            return name;
        }

        private static Type FindType(string fullName) {
            foreach (Assembly a in AppDomain.CurrentDomain.GetAssemblies()) {
                Type t = a.GetType(fullName, false);
                if (t != null) { return t; }
            }
            return null;
        }
    }
}
'@
}


# ---------------------------------------------------------------------------
#  Small helpers
# ---------------------------------------------------------------------------
function Write-AppLog {
    param([string]$Message)
    try { Add-Content -LiteralPath $script:LogPath -Value ('{0}  {1}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'), $Message) -Encoding UTF8 }
    catch { Write-Verbose "Couldn't write the log: $($_.Exception.Message)" }
}

function Get-AssetImage {
    <# A frozen BitmapImage for a WPF Image or window Icon, or $null if the asset is missing. #>
    param([string]$Name)
    $path = Join-Path $script:AssetsDir $Name
    if (-not (Test-Path -LiteralPath $path)) { return $null }
    if ($Name -like '*.ico') { return [Windows.Media.Imaging.BitmapFrame]::Create((New-Object IO.MemoryStream (, [IO.File]::ReadAllBytes($path))), 'None', 'OnLoad') }   # every size of the .ico, so the taskbar and title bar get a sharp, full-size icon
    return (Get-PictureImage $path)
}

function Get-PictureImage {
    <# A picture file as a frozen image that doesn't keep the file open, or $null. #>
    param([string]$Path, [int]$DecodeWidth = 0)
    if (-not $Path -or -not (Test-Path -LiteralPath $Path)) { return $null }
    try {
        $img = New-Object Windows.Media.Imaging.BitmapImage
        $img.BeginInit()
        $img.StreamSource = New-Object IO.MemoryStream (, [IO.File]::ReadAllBytes($Path))
        $img.CacheOption  = 'OnLoad'
        if ($DecodeWidth -gt 0) { $img.DecodePixelWidth = $DecodeWidth }
        $img.EndInit(); $img.Freeze()
        return $img
    } catch { return $null }
}

function Get-AppSetting {
    <# Settings from settings.json in the data folder, with the defaults for anything unset. #>
    $s = [ordered]@{
        Look = 'Light'
        RecentMonths = 12                    # warn about questions asked in another quiz within this many months
        SheetFolder = ''                     # where the Word sheets go (Documents\Quizzes until chosen)
        MakeQuestions = $true; MakeAnswers = $true; MakeTeam = $false; MakeScores = $true
        NewPagePerRound = $true; AnswerLines = $true; ShowPoints = $true; AnswersWithQuestions = $true
        Paper = 'A4'; TextSize = 12
        NightScreen = ''; NightAnswers = 'Round'; NightScores = $true; NightTimer = 0; NightAutoPlay = $true
    }
    if (Test-Path -LiteralPath $script:SettingsPath) {
        try {
            $j = Get-Content -LiteralPath $script:SettingsPath -Raw -Encoding UTF8 | ConvertFrom-Json
            foreach ($p in $j.PSObject.Properties) {
                if (-not $s.Contains($p.Name)) { continue }
                $s[$p.Name] = switch ($p.Name) {
                    { $_ -in 'RecentMonths', 'TextSize', 'NightTimer' } { [int]$p.Value }
                    { $s[$_] -is [bool] } { [bool]$p.Value }
                    default { [string]$p.Value }
                }
            }
        } catch { Write-AppLog "settings.json couldn't be read: $($_.Exception.Message)" }
    }
    return $s
}

function Save-AppSetting {
    try { [pscustomobject]$script:Settings | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $script:SettingsPath -Encoding UTF8 }
    catch { Write-AppLog "settings.json couldn't be saved: $($_.Exception.Message)" }
}

# ---------------------------------------------------------------------------
#  Look: Light, Dark or System (follow Windows). Used from the next start.
# ---------------------------------------------------------------------------
$script:Settings = Get-AppSetting
function Test-DarkLook {
    switch ($script:Settings.Look) {
        'Dark' { return $true }
        'System' {
            try { return ([int](Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize' -Name AppsUseLightTheme -ErrorAction Stop).AppsUseLightTheme -eq 0) }
            catch { return $false }
        }
        default { return $false }
    }
}
$script:Dark = Test-DarkLook
$script:Palette = if ($script:Dark) {
    @{ Page = '#12141D'; Card = '#1A1D29'; Line = '#2C3142'; Ink = '#E7E9F3'; Soft = '#9AA0B8'; Accent = '#6573D6'; AccentInk = '#FFFFFF'
       Field = '#11131B'; Hover = '#232738'; Select = '#2B3260'; Good = '#4CC38A'; Warn = '#E8A93E'; Bad = '#F07178'; Gold = '#F2B33D'; Band = '#161926' }
} else {
    @{ Page = '#F4F5FA'; Card = '#FFFFFF'; Line = '#DADDEB'; Ink = '#1B1E2E'; Soft = '#5D6380'; Accent = '#3949AB'; AccentInk = '#FFFFFF'
       Field = '#FFFFFF'; Hover = '#EEF0FA'; Select = '#DCE1F7'; Good = '#1E8A57'; Warn = '#9A5B00'; Bad = '#B3261E'; Gold = '#B7791F'; Band = '#EAECF6' }
}
$script:BrushConv = New-Object Windows.Media.BrushConverter
function Get-Brush([string]$Key) { return $script:BrushConv.ConvertFromString($script:Palette[$Key]) }

function Set-TitleBar([Windows.Window]$Window) {
    <# A dark title bar in the dark look (Windows 10 20H1 and later; older Windows ignores it). #>
    if (-not $script:Dark) { return }
    try {
        if (-not ('QmDwm' -as [type])) { Add-Type -Namespace '' -Name 'QmDwm' -MemberDefinition '[DllImport("dwmapi.dll")] public static extern int DwmSetWindowAttribute(System.IntPtr h, int a, ref int v, int s);' }
        $h = (New-Object Windows.Interop.WindowInteropHelper $Window).EnsureHandle()
        $on = 1; [void][QmDwm]::DwmSetWindowAttribute($h, 20, [ref]$on, 4)
    } catch { Write-Verbose 'no dark title bar' }
}

function Expand-Xaml([string]$Xaml) {
    <# Puts the look's colours into a window's XAML ({Page}, {Ink} ...). #>
    foreach ($k in $script:Palette.Keys) { $Xaml = $Xaml.Replace("{$k}", $script:Palette[$k]) }
    return $Xaml
}

function New-XamlWindow {
    param([Parameter(Mandatory)][string]$Xaml, [Windows.Window]$Owner)
    $w = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader ([xml](Expand-Xaml $Xaml))))
    if ($Owner) { $w.Owner = $Owner; $w.Icon = $Owner.Icon }
    $w.Add_SourceInitialized({ Set-TitleBar $this })
    return $w
}

# Shared styles: rounded buttons (normal and accent), slim scroll bars, text boxes, tick boxes,
# drop-down lists and list rows.
$script:Styles = @'
    <Style TargetType="Button">
      <Setter Property="Foreground" Value="{Ink}"/><Setter Property="Background" Value="{Card}"/><Setter Property="BorderBrush" Value="{Line}"/>
      <Setter Property="Padding" Value="14,6"/><Setter Property="Margin" Value="0,0,8,0"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <Border x:Name="B" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="6" Padding="{TemplateBinding Padding}" RenderTransformOrigin="0.5,0.5">
          <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{Hover}"/></Trigger>
          <Trigger Property="IsPressed" Value="True">
            <Setter TargetName="B" Property="Background" Value="{Select}"/><Setter TargetName="B" Property="BorderBrush" Value="{Accent}"/>
            <Setter TargetName="B" Property="RenderTransform"><Setter.Value><ScaleTransform ScaleX="0.96" ScaleY="0.96"/></Setter.Value></Setter>
          </Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="B" Property="Opacity" Value="0.5"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="Accent" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Setter Property="Background" Value="{Accent}"/><Setter Property="Foreground" Value="{AccentInk}"/><Setter Property="BorderBrush" Value="{Accent}"/><Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <Border x:Name="B" Background="{TemplateBinding Background}" BorderThickness="0" CornerRadius="6" Padding="{TemplateBinding Padding}" RenderTransformOrigin="0.5,0.5">
          <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Opacity" Value="0.88"/></Trigger>
          <Trigger Property="IsPressed" Value="True">
            <Setter TargetName="B" Property="Opacity" Value="0.7"/>
            <Setter TargetName="B" Property="RenderTransform"><Setter.Value><ScaleTransform ScaleX="0.96" ScaleY="0.96"/></Setter.Value></Setter>
          </Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="B" Property="Opacity" Value="0.45"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="Small" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Setter Property="Padding" Value="9,4"/><Setter Property="Margin" Value="0,0,6,0"/><Setter Property="FontSize" Value="13"/>
    </Style>
    <Style x:Key="Icon" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Setter Property="Padding" Value="8,5"/><Setter Property="Margin" Value="0,0,4,0"/><Setter Property="FontFamily" Value="Segoe MDL2 Assets"/><Setter Property="FontSize" Value="13"/>
    </Style>
    <Style x:Key="BuThumb" TargetType="Thumb">
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Thumb">
        <Border x:Name="T" CornerRadius="4" Background="{Line}"/>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="T" Property="Background" Value="{Soft}"/></Trigger>
          <Trigger Property="IsDragging" Value="True"><Setter TargetName="T" Property="Background" Value="{Accent}"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="BuPage" TargetType="RepeatButton">
      <Setter Property="Focusable" Value="False"/><Setter Property="IsTabStop" Value="False"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RepeatButton"><Border Background="Transparent"/></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="ScrollBar">
      <Setter Property="Background" Value="Transparent"/>
      <Style.Triggers>
        <Trigger Property="Orientation" Value="Vertical">
          <Setter Property="Width" Value="12"/><Setter Property="MinWidth" Value="12"/>
          <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ScrollBar">
            <Grid Background="Transparent">
              <Track x:Name="PART_Track" IsDirectionReversed="True" Width="6" HorizontalAlignment="Center" Margin="0,3">
                <Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource BuPage}" Command="ScrollBar.PageUpCommand"/></Track.DecreaseRepeatButton>
                <Track.Thumb><Thumb Style="{StaticResource BuThumb}"/></Track.Thumb>
                <Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource BuPage}" Command="ScrollBar.PageDownCommand"/></Track.IncreaseRepeatButton>
              </Track>
            </Grid>
            <ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="PART_Track" Property="Width" Value="9"/></Trigger></ControlTemplate.Triggers>
          </ControlTemplate></Setter.Value></Setter>
        </Trigger>
        <Trigger Property="Orientation" Value="Horizontal">
          <Setter Property="Height" Value="12"/><Setter Property="MinHeight" Value="12"/>
          <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ScrollBar">
            <Grid Background="Transparent">
              <Track x:Name="PART_Track" Height="6" VerticalAlignment="Center" Margin="3,0">
                <Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource BuPage}" Command="ScrollBar.PageLeftCommand"/></Track.DecreaseRepeatButton>
                <Track.Thumb><Thumb Style="{StaticResource BuThumb}"/></Track.Thumb>
                <Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource BuPage}" Command="ScrollBar.PageRightCommand"/></Track.IncreaseRepeatButton>
              </Track>
            </Grid>
            <ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="PART_Track" Property="Height" Value="9"/></Trigger></ControlTemplate.Triggers>
          </ControlTemplate></Setter.Value></Setter>
        </Trigger>
      </Style.Triggers>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Background" Value="{Field}"/><Setter Property="Foreground" Value="{Ink}"/><Setter Property="BorderBrush" Value="{Line}"/>
      <Setter Property="CaretBrush" Value="{Ink}"/><Setter Property="Padding" Value="8,0"/><Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TextBox">
        <Border x:Name="B" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="6">
          <ScrollViewer x:Name="PART_ContentHost" Margin="{TemplateBinding Padding}" VerticalAlignment="{TemplateBinding VerticalContentAlignment}"/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="B" Property="BorderBrush" Value="{Accent}"/></Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="B" Property="Opacity" Value="0.5"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="CheckBox">
      <Setter Property="Foreground" Value="{Ink}"/><Setter Property="Margin" Value="0,8,0,0"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CheckBox">
        <StackPanel Orientation="Horizontal" Background="Transparent">
          <Border x:Name="Box" Width="18" Height="18" CornerRadius="4" Background="{Field}" BorderBrush="{Line}" BorderThickness="1" VerticalAlignment="Center">
            <TextBlock x:Name="Tick" Text="&#xE73E;" FontFamily="Segoe MDL2 Assets" FontSize="11" Foreground="{AccentInk}" HorizontalAlignment="Center" VerticalAlignment="Center" Visibility="Collapsed"/>
          </Border>
          <ContentPresenter Margin="10,0,0,0" VerticalAlignment="Center"/>
        </StackPanel>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Box" Property="BorderBrush" Value="{Accent}"/></Trigger>
          <Trigger Property="IsChecked" Value="True">
            <Setter TargetName="Box" Property="Background" Value="{Accent}"/><Setter TargetName="Box" Property="BorderBrush" Value="{Accent}"/>
            <Setter TargetName="Tick" Property="Visibility" Value="Visible"/>
          </Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.5"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="ComboToggle" TargetType="ToggleButton">
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ToggleButton">
        <Border x:Name="B" Background="{Field}" BorderBrush="{Line}" BorderThickness="1" CornerRadius="6">
          <TextBlock Text="&#xE70D;" FontFamily="Segoe MDL2 Assets" FontSize="10" Foreground="{Soft}" HorizontalAlignment="Right" VerticalAlignment="Center" Margin="0,0,12,0"/>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="BorderBrush" Value="{Accent}"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="ComboBox">
      <Setter Property="Foreground" Value="{Ink}"/><Setter Property="Height" Value="32"/><Setter Property="Cursor" Value="Hand"/><Setter Property="Margin" Value="0,4,0,0"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ComboBox">
        <Grid>
          <ToggleButton Style="{StaticResource ComboToggle}" Focusable="False" ClickMode="Press"
                        IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}"/>
          <ContentPresenter Content="{TemplateBinding SelectionBoxItem}" Margin="10,0,32,0" VerticalAlignment="Center" IsHitTestVisible="False"/>
          <Popup IsOpen="{TemplateBinding IsDropDownOpen}" Placement="Bottom" AllowsTransparency="True" Focusable="False" PopupAnimation="Fade">
            <Border Background="{Card}" BorderBrush="{Line}" BorderThickness="1" CornerRadius="6" Padding="4" Margin="0,4,0,0"
                    MinWidth="{Binding ActualWidth, RelativeSource={RelativeSource TemplatedParent}}">
              <ScrollViewer MaxHeight="360" VerticalScrollBarVisibility="Auto"><ItemsPresenter/></ScrollViewer>
            </Border>
          </Popup>
        </Grid>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="ComboBoxItem">
      <Setter Property="Foreground" Value="{Ink}"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ComboBoxItem">
        <Border x:Name="B" Background="Transparent" Padding="10,7" CornerRadius="4"><ContentPresenter/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsHighlighted" Value="True"><Setter TargetName="B" Property="Background" Value="{Hover}"/></Trigger>
          <Trigger Property="IsSelected" Value="True"><Setter TargetName="B" Property="Background" Value="{Select}"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="ListBoxItem">
      <Setter Property="Padding" Value="0"/><Setter Property="HorizontalContentAlignment" Value="Stretch"/><Setter Property="Foreground" Value="{Ink}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem">
        <Border x:Name="B" Background="Transparent" Padding="10,7" CornerRadius="6" Margin="0,0,0,2"><ContentPresenter/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{Hover}"/></Trigger>
          <Trigger Property="IsSelected" Value="True"><Setter TargetName="B" Property="Background" Value="{Select}"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="ContextMenu">
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ContextMenu">
        <Border Background="{Card}" BorderBrush="{Line}" BorderThickness="1" CornerRadius="6" Padding="4"><StackPanel IsItemsHost="True"/></Border>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="MenuItem">
      <Setter Property="Foreground" Value="{Ink}"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="MenuItem">
        <Border x:Name="B" Background="Transparent" Padding="12,7" CornerRadius="4"><ContentPresenter ContentSource="Header"/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsHighlighted" Value="True"><Setter TargetName="B" Property="Background" Value="{Hover}"/></Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.5"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="Head" TargetType="TextBlock">
      <Setter Property="FontSize" Value="15"/><Setter Property="FontWeight" Value="SemiBold"/>
    </Style>
    <Style x:Key="Label" TargetType="TextBlock">
      <Setter Property="Foreground" Value="{Soft}"/><Setter Property="Margin" Value="0,10,0,4"/>
    </Style>
    <Style x:Key="Card" TargetType="Border">
      <Setter Property="Background" Value="{Card}"/><Setter Property="BorderBrush" Value="{Line}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="8"/>
    </Style>
    <!-- The date calendar, in the app's own look (Windows' one stays light in the dark look) -->
    <Style x:Key="CalNav" TargetType="Button">
      <Setter Property="Foreground" Value="{Ink}"/><Setter Property="Cursor" Value="Hand"/><Setter Property="Focusable" Value="False"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <Border x:Name="B" Background="Transparent" CornerRadius="4" Padding="8,5"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{Hover}"/></Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="B" Property="Opacity" Value="0.4"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="CalDay" TargetType="CalendarDayButton">
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CalendarDayButton">
        <Border x:Name="B" Background="Transparent" BorderBrush="Transparent" BorderThickness="1" CornerRadius="4" Margin="1" MinWidth="32" MinHeight="30">
          <TextBlock x:Name="T" Text="{TemplateBinding Content}" Foreground="{Ink}" HorizontalAlignment="Center" VerticalAlignment="Center"/>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsInactive" Value="True"><Setter TargetName="T" Property="Foreground" Value="{Soft}"/><Setter TargetName="T" Property="Opacity" Value="0.55"/></Trigger>
          <Trigger Property="IsToday" Value="True"><Setter TargetName="B" Property="BorderBrush" Value="{Accent}"/></Trigger>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{Hover}"/></Trigger>
          <Trigger Property="IsSelected" Value="True"><Setter TargetName="B" Property="Background" Value="{Accent}"/><Setter TargetName="T" Property="Foreground" Value="{AccentInk}"/><Setter TargetName="T" Property="Opacity" Value="1"/></Trigger>
          <Trigger Property="IsBlackedOut" Value="True"><Setter TargetName="T" Property="Opacity" Value="0.3"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="CalMonth" TargetType="CalendarButton">
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CalendarButton">
        <Border x:Name="B" Background="Transparent" CornerRadius="4" Margin="2" MinWidth="54" MinHeight="44">
          <TextBlock x:Name="T" Text="{TemplateBinding Content}" Foreground="{Ink}" HorizontalAlignment="Center" VerticalAlignment="Center"/>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsInactive" Value="True"><Setter TargetName="T" Property="Foreground" Value="{Soft}"/></Trigger>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{Hover}"/></Trigger>
          <Trigger Property="HasSelectedDays" Value="True"><Setter TargetName="B" Property="Background" Value="{Select}"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="CalItem" TargetType="CalendarItem">
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CalendarItem">
        <ControlTemplate.Resources>
          <DataTemplate x:Key="{x:Static CalendarItem.DayTitleTemplateResourceKey}">
            <TextBlock Text="{Binding}" Foreground="{Soft}" FontSize="12" HorizontalAlignment="Center" Margin="0,4,0,4"/>
          </DataTemplate>
        </ControlTemplate.Resources>
        <Grid x:Name="PART_Root">
          <StackPanel>
            <DockPanel Margin="0,0,0,4">
              <Button x:Name="PART_PreviousButton" DockPanel.Dock="Left" Style="{StaticResource CalNav}" Content="&#xE76B;" FontFamily="Segoe MDL2 Assets" FontSize="11"/>
              <Button x:Name="PART_NextButton" DockPanel.Dock="Right" Style="{StaticResource CalNav}" Content="&#xE76C;" FontFamily="Segoe MDL2 Assets" FontSize="11"/>
              <Button x:Name="PART_HeaderButton" Style="{StaticResource CalNav}" FontWeight="SemiBold"/>
            </DockPanel>
            <Grid>
            <Grid x:Name="PART_MonthView" Visibility="Visible">
              <Grid.RowDefinitions><RowDefinition/><RowDefinition/><RowDefinition/><RowDefinition/><RowDefinition/><RowDefinition/><RowDefinition/></Grid.RowDefinitions>
              <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition/><ColumnDefinition/><ColumnDefinition/><ColumnDefinition/><ColumnDefinition/><ColumnDefinition/></Grid.ColumnDefinitions>
            </Grid>
            <Grid x:Name="PART_YearView" Visibility="Hidden">
              <Grid.RowDefinitions><RowDefinition/><RowDefinition/><RowDefinition/></Grid.RowDefinitions>
              <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition/><ColumnDefinition/><ColumnDefinition/></Grid.ColumnDefinitions>
            </Grid>
            </Grid>
          </StackPanel>
          <Rectangle x:Name="PART_DisabledVisual" Visibility="Collapsed"/>
        </Grid>
        <ControlTemplate.Triggers>
          <DataTrigger Binding="{Binding DisplayMode, RelativeSource={RelativeSource FindAncestor, AncestorType={x:Type Calendar}}}" Value="Year">
            <Setter TargetName="PART_MonthView" Property="Visibility" Value="Collapsed"/><Setter TargetName="PART_YearView" Property="Visibility" Value="Visible"/>
          </DataTrigger>
          <DataTrigger Binding="{Binding DisplayMode, RelativeSource={RelativeSource FindAncestor, AncestorType={x:Type Calendar}}}" Value="Decade">
            <Setter TargetName="PART_MonthView" Property="Visibility" Value="Collapsed"/><Setter TargetName="PART_YearView" Property="Visibility" Value="Visible"/>
          </DataTrigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="Calendar">
      <Setter Property="CalendarItemStyle" Value="{StaticResource CalItem}"/>
      <Setter Property="CalendarDayButtonStyle" Value="{StaticResource CalDay}"/>
      <Setter Property="CalendarButtonStyle" Value="{StaticResource CalMonth}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Calendar">
        <StackPanel x:Name="PART_Root" Margin="4"><CalendarItem x:Name="PART_CalendarItem" Style="{TemplateBinding CalendarItemStyle}"/></StackPanel>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
'@

#region MESSAGES
# ---------------------------------------------------------------------------
#  Messages and questions in the app's own look (not Windows' grey MessageBox)
# ---------------------------------------------------------------------------
$script:MessageXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        SizeToContent="Height" Width="500" ResizeMode="NoResize" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        FontFamily="Segoe UI" FontSize="14" Background="{Card}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <StackPanel Margin="22,18,22,16">
    <TextBlock x:Name="MsgText" TextWrapping="Wrap" LineHeight="21"/>
    <TextBox x:Name="MsgInput" Height="34" Margin="0,12,0,0" Visibility="Collapsed"/>
    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,18,0,0">
      <Button x:Name="MsgYes" Style="{StaticResource Accent}" MinWidth="84" IsDefault="True"/>
      <Button x:Name="MsgNo" MinWidth="84" Margin="0" IsCancel="True"/>
    </StackPanel>
  </StackPanel>
</Window>
'@.Replace('STYLES', $script:Styles)

function Show-AppMessage {
    <# A message, or a question (with -NoText: $true for the first button). #>
    param([Parameter(Mandatory)][string]$Text, [string]$Title = $script:AppName, [string]$YesText = 'OK', [string]$NoText,
          [Windows.Window]$Owner = $script:Window)
    $w = New-XamlWindow $script:MessageXaml $Owner
    $w.Title = $Title
    $w.FindName('MsgText').Text = $Text
    $yes = $w.FindName('MsgYes'); $no = $w.FindName('MsgNo')
    $yes.Content = $YesText
    if ($NoText) { $no.Content = $NoText } else { $no.Visibility = 'Collapsed'; $yes.Margin = '0'; $yes.IsCancel = $true }
    $script:MsgAnswer = $false
    $yes.Add_Click({ $script:MsgAnswer = $true; $w.Close() })
    $no.Add_Click({ $w.Close() })
    [void]$w.ShowDialog()
    return $script:MsgAnswer
}

function Read-AppText {
    <# Asks for a line of text. Returns it, or $null when cancelled. #>
    param([string]$Text, [string]$Title = $script:AppName, [string]$Value = '', [string]$YesText = 'OK', [Windows.Window]$Owner = $script:Window)
    $w = New-XamlWindow $script:MessageXaml $Owner
    $w.Title = $Title
    $w.FindName('MsgText').Text = $Text
    $box = $w.FindName('MsgInput'); $box.Visibility = 'Visible'; $box.Text = $Value
    $yes = $w.FindName('MsgYes'); $no = $w.FindName('MsgNo')
    $yes.Content = $YesText; $no.Content = 'Cancel'
    $script:MsgAnswer = $null
    $yes.Add_Click({ $script:MsgAnswer = $box.Text; $w.Close() })
    $no.Add_Click({ $w.Close() })
    $w.Add_ContentRendered({ $box.Focus(); $box.SelectAll() })
    [void]$w.ShowDialog()
    return $script:MsgAnswer
}
#endregion MESSAGES

#region ABOUT-BOX
# ---------------------------------------------------------------------------
#  About box (house style): logo, name, version, the one-line description,
#  the copyright and MIT licence, the repo link and where settings live.
# ---------------------------------------------------------------------------
$script:AboutXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        SizeToContent="WidthAndHeight" ResizeMode="NoResize" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        FontFamily="Segoe UI" FontSize="13" Background="{Card}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <StackPanel Margin="22" MaxWidth="440">
    <StackPanel Orientation="Horizontal">
      <Image x:Name="AboutLogo" Width="64" Height="64" Margin="0,0,16,0" RenderOptions.BitmapScalingMode="HighQuality"/>
      <StackPanel VerticalAlignment="Center">
        <TextBlock x:Name="AboutName" FontSize="20" FontWeight="SemiBold"/>
        <TextBlock x:Name="AboutVersion" Foreground="{Soft}"/>
      </StackPanel>
    </StackPanel>
    <TextBlock x:Name="AboutDescription" TextWrapping="Wrap" Margin="0,14,0,0"/>
    <TextBlock x:Name="AboutData" TextWrapping="Wrap" Margin="0,10,0,0" Foreground="{Soft}"/>
    <TextBlock Margin="0,10,0,0"><Hyperlink x:Name="AboutRepo" Foreground="{Accent}"><Run x:Name="AboutRepoText"/></Hyperlink></TextBlock>
    <TextBlock x:Name="AboutCopyright" Margin="0,4,0,0" Foreground="{Soft}"/>
    <Button x:Name="AboutClose" Content="Close" HorizontalAlignment="Right" MinWidth="80" Margin="0,16,0,0" IsDefault="True" IsCancel="True"/>
  </StackPanel>
</Window>
'@.Replace('STYLES', $script:Styles)

function Show-About {
    param([Windows.Window]$Owner)
    $w = New-XamlWindow $script:AboutXaml $Owner
    $w.Title = "About $script:AppName"
    $w.FindName('AboutLogo').Source       = Get-AssetImage 'Quiz-Maker.png'
    $w.FindName('AboutName').Text         = $script:AppName
    $w.FindName('AboutVersion').Text      = "Version $script:AppVersion"
    $w.FindName('AboutDescription').Text  = $script:Description
    $w.FindName('AboutData').Text         = "Settings and data: $script:DataDir"
    $w.FindName('AboutRepoText').Text     = $script:RepoUrl
    $w.FindName('AboutRepo').NavigateUri  = [Uri]$script:RepoUrl
    $w.FindName('AboutRepo').Add_RequestNavigate({ param($s, $e) Start-Process $e.Uri.AbsoluteUri; $e.Handled = $true })
    $w.FindName('AboutCopyright').Text    = "$script:Copyright  ·  MIT licence"
    $w.FindName('AboutClose').Add_Click({ [Windows.Window]::GetWindow($this).Close() })
    [void]$w.ShowDialog()
}
#endregion ABOUT-BOX

#region CORE
# ---------------------------------------------------------------------------
#  The quiz itself, saving, the Word sheets and reading Word quizzes (C#)
# ---------------------------------------------------------------------------
if (-not ('QuizMakerCore.Quiz' -as [type])) {
    Add-Type -ReferencedAssemblies System.Runtime.Serialization, System.Xml, System.Xml.Linq, System.IO.Compression, System.Drawing, System.Core -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace QuizMakerCore {

// ---------------------------------------------------------------------------
//  The quiz: rounds of questions. Saved as one JSON file per quiz.
// ---------------------------------------------------------------------------
[DataContract]
public abstract class Bindable : INotifyPropertyChanged {
    public event PropertyChangedEventHandler PropertyChanged;
    protected void Raise(string name) {
        PropertyChangedEventHandler h = PropertyChanged;
        if (h != null) h(this, new PropertyChangedEventArgs(name));
    }
}

[DataContract]
public class Question : Bindable {
    string id, text, answer, picture, notes, warning;
    int points = 1, number;

    public Question() { id = Store.NewId(); }
    [OnDeserializing] void Init(StreamingContext c) { points = 1; soundLength = 15; }
    static readonly string[] VideoTypes = { ".mp4", ".m4v", ".mov", ".wmv", ".avi", ".mkv", ".webm" };
    public static bool IsVideoFile(string path) { return VideoTypes.Contains((Path.GetExtension(path ?? "") ?? "").ToLowerInvariant()); }

    [DataMember(Order = 1)] public string Id { get { return id; } set { id = value; } }
    [DataMember(Order = 2)] public string Text {
        get { return text ?? ""; }
        set { if (value == text) return; text = value; Raise("Text"); Raise("Line"); }
    }
    [DataMember(Order = 3)] public string Answer {
        get { return answer ?? ""; }
        set { if (value == answer) return; answer = value; Raise("Answer"); Raise("AnswerLine"); Raise("NoAnswer"); }
    }
    [DataMember(Order = 4)] public int Points {
        get { return points; }
        set { int v = Math.Max(0, Math.Min(100, value)); if (v == points) return; points = v; Raise("Points"); Raise("PointsLabel"); }
    }
    [DataMember(Order = 5, EmitDefaultValue = false)] public string Picture {
        get { return picture; }
        set { if (value == picture) return; picture = string.IsNullOrEmpty(value) ? null : value; Raise("Picture"); Raise("PicturePath"); Raise("HasPicture"); }
    }
    [DataMember(Order = 6, EmitDefaultValue = false)] public string Notes {
        get { return notes; }
        set { if (value == notes) return; notes = string.IsNullOrEmpty(value) ? null : value; Raise("Notes"); }
    }
    string sound, soundName;
    double soundStart;
    int soundLength = 15;
    /// <summary>A sound clip (in the app's sounds folder), played on quiz night from SoundStart for SoundLength seconds.</summary>
    [DataMember(Order = 7, EmitDefaultValue = false)] public string Sound {
        get { return sound; }
        set { if (value == sound) return; sound = string.IsNullOrEmpty(value) ? null : value; Raise("Sound"); Raise("SoundPath"); Raise("HasSound"); Raise("HasVideo"); Raise("HasAudio"); Raise("SoundLabel"); Raise("Line"); }
    }
    /// <summary>The clip's original file name, to show.</summary>
    [DataMember(Order = 8, EmitDefaultValue = false)] public string SoundName {
        get { return soundName; }
        set { if (value == soundName) return; soundName = value; Raise("SoundName"); Raise("SoundLabel"); }
    }
    [DataMember(Order = 9, EmitDefaultValue = false)] public double SoundStart {
        get { return soundStart; }
        set { double v = Math.Max(0, value); if (v == soundStart) return; soundStart = v; Raise("SoundStart"); Raise("SoundLabel"); }
    }
    [DataMember(Order = 10)] public int SoundLength {
        get { return soundLength; }
        set { int v = Math.Max(0, Math.Min(600, value)); if (v == soundLength) return; soundLength = v; Raise("SoundLength"); Raise("SoundLabel"); }
    }
    string videoStill;
    /// <summary>A still picture from a video clip (in the pictures folder), for the Word sheets.</summary>
    [DataMember(Order = 11, EmitDefaultValue = false)] public string VideoStill {
        get { return videoStill; }
        set { if (value == videoStill) return; videoStill = string.IsNullOrEmpty(value) ? null : value; Raise("VideoStill"); }
    }
    public string VideoStillPath {
        get {
            if (string.IsNullOrEmpty(videoStill) || Store.PictureDir == null) return null;
            string p = Path.Combine(Store.PictureDir, videoStill);
            return File.Exists(p) ? p : null;
        }
    }
    public bool HasSound { get { return !string.IsNullOrEmpty(sound); } }
    /// <summary>The clip is a video (shown full screen on quiz night), not just a sound.</summary>
    public bool HasVideo { get { return HasSound && IsVideoFile(sound); } }
    public bool HasAudio { get { return HasSound && !HasVideo; } }
    public string SoundPath {
        get {
            if (string.IsNullOrEmpty(sound) || Store.SoundDir == null) return null;
            string p = Path.Combine(Store.SoundDir, sound);
            return File.Exists(p) ? p : null;
        }
    }
    public static string Clock(double seconds) {
        int s = (int)Math.Round(seconds);
        return (s / 60) + ":" + (s % 60).ToString("00");
    }
    public string SoundLabel {
        get {
            if (!HasSound) return "";
            return (soundName ?? (HasVideo ? "Video clip" : "Sound clip")) + ", from " + Clock(soundStart) + (soundLength > 0 ? " for " + soundLength + " seconds" : " to the end");
        }
    }

    // Shown in the lists, not saved.
    public int Number { get { return number; } set { if (value == number) return; number = value; Raise("Number"); } }
    public string Warning {
        get { return warning; }
        set { if (value == warning) return; warning = value; Raise("Warning"); Raise("HasWarning"); }
    }
    public bool HasWarning { get { return !string.IsNullOrEmpty(warning); } }
    public bool HasPicture { get { return !string.IsNullOrEmpty(picture); } }
    public bool NoAnswer { get { return string.IsNullOrWhiteSpace(answer); } }
    public string PicturePath {
        get {
            if (string.IsNullOrEmpty(picture) || Store.PictureDir == null) return null;
            string p = Path.Combine(Store.PictureDir, picture);
            return File.Exists(p) ? p : null;
        }
    }
    public string Line {
        get {
            string t = (text ?? "").Trim();
            if (t.Length == 0) return HasPicture ? "(picture question)" : HasVideo ? "(video question)" : HasSound ? "(sound question)" : "(new question)";
            return Regex.Replace(t, @"\s*\r?\n\s*", "  ");
        }
    }
    public string AnswerLine { get { return NoAnswer ? "No answer yet" : Regex.Replace(answer.Trim(), @"\s*\r?\n\s*", "  "); } }
    public string PointsLabel { get { return points == 1 ? "" : (points + " pts"); } }
    public object Tag { get; set; }     // used while importing

    public Question Copy() {
        Question q = new Question();
        q.Text = Text; q.Answer = Answer; q.Points = Points; q.Picture = Picture; q.Notes = Notes;
        q.Sound = Sound; q.SoundName = SoundName; q.SoundStart = SoundStart; q.SoundLength = SoundLength; q.VideoStill = VideoStill;
        return q;
    }
}

[DataContract]
public class Round : Bindable {
    string id, name;
    int number;
    ObservableCollection<Question> questions;

    public Round() { id = Store.NewId(); questions = new ObservableCollection<Question>(); }

    [DataMember(Order = 1)] public string Id { get { return id; } set { id = value; } }
    [DataMember(Order = 2)] public string Name {
        get { return name ?? ""; }
        set { if (value == name) return; name = value; Raise("Name"); Raise("Title"); }
    }
    [DataMember(Order = 3)] public ObservableCollection<Question> Questions {
        get { if (questions == null) questions = new ObservableCollection<Question>(); return questions; }
        set { questions = value; }
    }

    public int Number { get { return number; } set { if (value == number) return; number = value; Raise("Number"); Raise("Title"); } }
    public string Title { get { return "Round " + number + (string.IsNullOrWhiteSpace(name) ? "" : ": " + name.Trim()); } }
    public int MaxPoints { get { return Questions.Sum(q => q.Points); } }
    public int PictureCount { get { return Questions.Count(q => q.HasPicture); } }
    public bool AllPictures { get { return Questions.Count > 0 && Questions.All(q => q.HasPicture); } }
    public string Summary {
        get {
            int n = Questions.Count;
            string s = n + (n == 1 ? " question" : " questions");
            int p = PictureCount;
            if (p > 0) s += (p == n ? ", all pictures" : ", " + p + (p == 1 ? " picture" : " pictures"));
            int so = Questions.Count(q => q.HasAudio);
            if (so > 0) s += (so == n ? ", all songs" : ", " + so + (so == 1 ? " song" : " songs"));
            int vi = Questions.Count(q => q.HasVideo);
            if (vi > 0) s += (vi == n ? ", all videos" : ", " + vi + (vi == 1 ? " video" : " videos"));
            int pts = MaxPoints;
            if (pts != n) s += ", " + pts + " points";
            return s;
        }
    }
    public void Refresh() {
        for (int i = 0; i < Questions.Count; i++) Questions[i].Number = i + 1;
        Raise("Summary");
    }
}

[DataContract]
public class Score {
    [DataMember(Order = 1)] public string Team { get; set; }
    [DataMember(Order = 2)] public string RoundId { get; set; }
    [DataMember(Order = 3)] public double Points { get; set; }
}

[DataContract]
public class Quiz : Bindable {
    string id, title, date, teams, notes, modified;
    ObservableCollection<Round> rounds;
    List<Score> scores;
    bool quiet;

    public Quiz() { id = Store.NewId(); rounds = new ObservableCollection<Round>(); scores = new List<Score>(); }

    [DataMember(Order = 1)] public string Id { get { return id; } set { id = value; } }
    [DataMember(Order = 2)] public string Title {
        get { return title ?? ""; }
        set { if (value == title) return; title = value; Raise("Title"); Raise("Name"); }
    }
    /// <summary>The night it is (or was) held, yyyy-MM-dd, or empty.</summary>
    [DataMember(Order = 3)] public string Date {
        get { return date ?? ""; }
        set { if (value == date) return; date = value; Raise("Date"); Raise("Info"); }
    }
    /// <summary>Team names, one per line.</summary>
    [DataMember(Order = 4)] public string Teams {
        get { return teams ?? ""; }
        set { if (value == teams) return; teams = value; Raise("Teams"); }
    }
    [DataMember(Order = 5, EmitDefaultValue = false)] public string Notes {
        get { return notes; }
        set { if (value == notes) return; notes = value; Raise("Notes"); }
    }
    [DataMember(Order = 6)] public ObservableCollection<Round> Rounds {
        get { if (rounds == null) rounds = new ObservableCollection<Round>(); return rounds; }
        set { rounds = value; }
    }
    [DataMember(Order = 7)] public List<Score> Scores {
        get { if (scores == null) scores = new List<Score>(); return scores; }
        set { scores = value; }
    }
    [DataMember(Order = 8)] public string Modified { get { return modified ?? ""; } set { modified = value; } }

    public string FilePath { get; set; }
    public string Name { get { return string.IsNullOrWhiteSpace(title) ? "(no title yet)" : title.Trim(); } }
    public DateTime? When {
        get {
            DateTime d;
            if (DateTime.TryParseExact(Date, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out d)) return d;
            return null;
        }
    }
    public string DateLabel { get { DateTime? d = When; return d.HasValue ? d.Value.ToString("d MMMM yyyy", CultureInfo.CurrentCulture) : ""; } }
    public string LongDate { get { DateTime? d = When; return d.HasValue ? d.Value.ToString("dddd d MMMM yyyy", CultureInfo.CurrentCulture) : ""; } }
    public int QuestionCount { get { return Rounds.Sum(r => r.Questions.Count); } }
    public string Info {
        get {
            int r = Rounds.Count, q = QuestionCount;
            string s = r + (r == 1 ? " round, " : " rounds, ") + q + (q == 1 ? " question" : " questions");
            string d = DateLabel;
            return d.Length > 0 ? d + "  \u00B7  " + s : s;
        }
    }
    public List<string> TeamList {
        get {
            List<string> l = new List<string>();
            foreach (string t in Regex.Split(Teams, @"\r?\n|,"))
                if (t.Trim().Length > 0 && !l.Contains(t.Trim(), StringComparer.OrdinalIgnoreCase)) l.Add(t.Trim());
            return l;
        }
    }

    public double GetScore(string team, string roundId) {
        foreach (Score s in Scores) if (string.Equals(s.Team, team, StringComparison.OrdinalIgnoreCase) && s.RoundId == roundId) return s.Points;
        return 0;
    }
    public bool HasScore(string team, string roundId) {
        foreach (Score s in Scores) if (string.Equals(s.Team, team, StringComparison.OrdinalIgnoreCase) && s.RoundId == roundId) return true;
        return false;
    }
    public void SetScore(string team, string roundId, double? points) {
        Scores.RemoveAll(s => string.Equals(s.Team, team, StringComparison.OrdinalIgnoreCase) && s.RoundId == roundId);
        if (points.HasValue) Scores.Add(new Score { Team = team, RoundId = roundId, Points = points.Value });
    }
    /// <summary>A team's total up to and including the given round (all rounds when null).</summary>
    public double Total(string team, string uptoRoundId) {
        double t = 0;
        foreach (Round r in Rounds) {
            t += GetScore(team, r.Id);
            if (r.Id == uptoRoundId) break;
        }
        return t;
    }

    // ---- Change tracking: anything that is saved raises Changed, so the app can save it ----
    public event EventHandler Changed;
    static readonly HashSet<string> Shown = new HashSet<string> {
        "Number", "Warning", "HasWarning", "Title", "Summary", "Line", "AnswerLine", "NoAnswer", "PointsLabel", "PicturePath", "HasPicture", "Name", "Info"
    };
    public void Touch() { if (quiet) return; EventHandler h = Changed; if (h != null) h(this, EventArgs.Empty); }
    void OnQuestion(object s, PropertyChangedEventArgs e) {
        if (Shown.Contains(e.PropertyName)) return;
        foreach (Round r in Rounds) if (r.Questions.Contains((Question)s)) { r.Refresh(); break; }
        Touch();
    }
    void OnRound(object s, PropertyChangedEventArgs e) { if (!Shown.Contains(e.PropertyName)) Touch(); }
    void OnSelf(object s, PropertyChangedEventArgs e) {
        if (e.PropertyName == "Title" || e.PropertyName == "Date" || e.PropertyName == "Teams" || e.PropertyName == "Notes") Touch();
    }
    void OnQuestions(object s, NotifyCollectionChangedEventArgs e) {
        if (e.OldItems != null) foreach (Question q in e.OldItems) q.PropertyChanged -= OnQuestion;
        if (e.NewItems != null) foreach (Question q in e.NewItems) { q.PropertyChanged -= OnQuestion; q.PropertyChanged += OnQuestion; }
        Renumber();
        Touch();
    }
    void OnRounds(object s, NotifyCollectionChangedEventArgs e) {
        if (e.OldItems != null) foreach (Round r in e.OldItems) Unhook(r);
        if (e.NewItems != null) foreach (Round r in e.NewItems) Hook(r);
        Renumber();
        Touch();
    }
    void Hook(Round r) {
        Unhook(r);
        r.PropertyChanged += OnRound;
        r.Questions.CollectionChanged += OnQuestions;
        foreach (Question q in r.Questions) { q.PropertyChanged -= OnQuestion; q.PropertyChanged += OnQuestion; }
    }
    void Unhook(Round r) {
        r.PropertyChanged -= OnRound;
        r.Questions.CollectionChanged -= OnQuestions;
        foreach (Question q in r.Questions) q.PropertyChanged -= OnQuestion;
    }
    public void Track() {
        PropertyChanged -= OnSelf; PropertyChanged += OnSelf;
        Rounds.CollectionChanged -= OnRounds; Rounds.CollectionChanged += OnRounds;
        foreach (Round r in Rounds) Hook(r);
        Renumber();
    }
    public void Renumber() {
        for (int i = 0; i < Rounds.Count; i++) { Rounds[i].Number = i + 1; Rounds[i].Refresh(); }
        Raise("Info");
    }
    /// <summary>Runs an action without raising Changed for each step (one Changed at the end).</summary>
    public void Batch(Action a) {
        quiet = true;
        try { a(); } finally { quiet = false; }
        Renumber();
        Touch();
    }
    public void Fix() {
        if (string.IsNullOrEmpty(id)) id = Store.NewId();
        foreach (Round r in Rounds) {
            if (string.IsNullOrEmpty(r.Id)) r.Id = Store.NewId();
            foreach (Question q in r.Questions) if (string.IsNullOrEmpty(q.Id)) q.Id = Store.NewId();
        }
    }

    public Quiz Copy(string newTitle) {
        Quiz c = new Quiz();
        c.Title = newTitle; c.Teams = Teams; c.Notes = Notes;
        foreach (Round r in Rounds) {
            Round nr = new Round(); nr.Name = r.Name;
            foreach (Question q in r.Questions) nr.Questions.Add(q.Copy());
            c.Rounds.Add(nr);
        }
        return c;
    }
}

// ---------------------------------------------------------------------------
//  Saving and loading, pictures, and questions used before
// ---------------------------------------------------------------------------
public static class Store {
    public static string QuizDir;
    public static string PictureDir;
    public static string SoundDir;
    static readonly string[] PictureTypes = { ".jpg", ".jpeg", ".png", ".gif", ".bmp" };
    static readonly string[] SoundTypes = { ".mp3", ".m4a", ".wav", ".wma", ".aac", ".flac" };

    public static bool IsSound(string path) {
        return SoundTypes.Contains((Path.GetExtension(path) ?? "").ToLowerInvariant());
    }
    public static bool IsVideo(string path) { return Question.IsVideoFile(path); }
    /// <summary>A sound or a video: anything that can be a question's clip.</summary>
    public static bool IsClip(string path) { return IsSound(path) || IsVideo(path); }
    /// <summary>Videos a Chromecast plays as they are (others need converting to MP4 first).</summary>
    public static bool IsCastableVideo(string path) {
        string e = (Path.GetExtension(path) ?? "").ToLowerInvariant();
        return e == ".mp4" || e == ".m4v" || e == ".webm";
    }

    [System.Runtime.InteropServices.ComImport, System.Runtime.InteropServices.Guid("bcc18b79-ba16-442f-80c4-8a59c30c463b"),
     System.Runtime.InteropServices.InterfaceType(System.Runtime.InteropServices.ComInterfaceType.InterfaceIsIUnknown)]
    interface IShellItemImageFactory { [System.Runtime.InteropServices.PreserveSig] int GetImage(ThumbSize size, int flags, out IntPtr bitmap); }
    [System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)] struct ThumbSize { public int cx, cy; }
    [System.Runtime.InteropServices.DllImport("shell32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode, PreserveSig = false)]
    static extern void SHCreateItemFromParsingName(string path, IntPtr bindCtx, [System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.LPStruct)] Guid riid,
        [System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.Interface)] out IShellItemImageFactory item);
    [System.Runtime.InteropServices.DllImport("gdi32.dll")] static extern bool DeleteObject(IntPtr h);

    /// <summary>A still from a video (Windows' own thumbnail of it) saved in the pictures folder, or null.</summary>
    public static string AddVideoStill(string videoPath) {
        IntPtr hbm = IntPtr.Zero;
        try {
            IShellItemImageFactory f;
            SHCreateItemFromParsingName(Path.GetFullPath(videoPath), IntPtr.Zero, new Guid("bcc18b79-ba16-442f-80c4-8a59c30c463b"), out f);
            ThumbSize size = new ThumbSize { cx = 640, cy = 640 };
            if (f.GetImage(size, 0x8 | 0x1, out hbm) != 0 || hbm == IntPtr.Zero) return null;   // thumbnail only, bigger size is fine
            using (System.Drawing.Bitmap b = System.Drawing.Image.FromHbitmap(hbm))
            using (MemoryStream ms = new MemoryStream()) {
                if (b.Width < 16 || b.Height < 16) return null;
                b.Save(ms, System.Drawing.Imaging.ImageFormat.Jpeg);
                return AddPicture(ms.ToArray(), ".jpg");
            }
        } catch { return null; }
        finally { if (hbm != IntPtr.Zero) DeleteObject(hbm); }
    }

    /// <summary>Copies a song, sound or video into the app's sounds folder (named by its contents, so it's kept once).</summary>
    public static string AddSound(string sourcePath) {
        string ext = (Path.GetExtension(sourcePath) ?? "").ToLowerInvariant();
        if (!IsClip(sourcePath)) throw new InvalidOperationException("Only .mp3, .m4a, .wav, .wma, .aac and .flac sounds, or .mp4, .m4v, .mov, .wmv, .avi, .mkv and .webm videos, can be used.");
        string hash;
        using (FileStream fs = File.OpenRead(sourcePath))
        using (SHA1 sha = SHA1.Create()) hash = BitConverter.ToString(sha.ComputeHash(fs)).Replace("-", "").Substring(0, 20).ToLowerInvariant();
        Directory.CreateDirectory(SoundDir);
        string dest = Path.Combine(SoundDir, hash + ext);
        if (!File.Exists(dest)) File.Copy(sourcePath, dest);
        return hash + ext;
    }

    /// <summary>A song's artist and title from its tags (ID3v2.2 to 2.4, then ID3v1), or nulls.</summary>
    public static string[] SongTags(string path) {
        string artist = null, title = null;
        try {
            using (FileStream fs = File.OpenRead(path)) {
                byte[] h = new byte[10];
                if (fs.Read(h, 0, 10) == 10 && h[0] == (byte)'I' && h[1] == (byte)'D' && h[2] == (byte)'3') {
                    int ver = h[3];
                    int size = (h[6] << 21) | (h[7] << 14) | (h[8] << 7) | h[9];
                    byte[] tag = new byte[Math.Min(size, 4 * 1024 * 1024)];
                    int got = fs.Read(tag, 0, tag.Length);
                    int pos = 0;
                    if ((h[5] & 0x40) != 0 && ver >= 3 && got > 4) {   // extended header
                        int ext = ver == 4 ? ((tag[0] << 21) | (tag[1] << 14) | (tag[2] << 7) | tag[3]) : ((tag[0] << 24) | (tag[1] << 16) | (tag[2] << 8) | tag[3]) + 4;
                        pos = Math.Max(0, ext);
                    }
                    int idLen = ver == 2 ? 3 : 4, hdr = ver == 2 ? 6 : 10;
                    while (pos + hdr < got && (artist == null || title == null)) {
                        string id = Encoding.ASCII.GetString(tag, pos, idLen);
                        if (id[0] == '\0') break;
                        int fsz = ver == 2 ? (tag[pos + 3] << 16) | (tag[pos + 4] << 8) | tag[pos + 5]
                                : ver == 4 ? (tag[pos + 4] << 21) | (tag[pos + 5] << 14) | (tag[pos + 6] << 7) | tag[pos + 7]
                                : (tag[pos + 4] << 24) | (tag[pos + 5] << 16) | (tag[pos + 6] << 8) | tag[pos + 7];
                        if (fsz <= 0 || pos + hdr + fsz > got) break;
                        if (id == "TIT2" || id == "TT2") title = Text(tag, pos + hdr, fsz);
                        else if (id == "TPE1" || id == "TP1") artist = Text(tag, pos + hdr, fsz);
                        pos += hdr + fsz;
                    }
                }
                if ((artist == null || title == null) && fs.Length > 128) {
                    byte[] v1 = new byte[128];
                    fs.Seek(-128, SeekOrigin.End);
                    if (fs.Read(v1, 0, 128) == 128 && v1[0] == (byte)'T' && v1[1] == (byte)'A' && v1[2] == (byte)'G') {
                        Encoding latin = Encoding.GetEncoding(28591);
                        if (title == null) title = latin.GetString(v1, 3, 30).TrimEnd('\0', ' ');
                        if (artist == null) artist = latin.GetString(v1, 33, 30).TrimEnd('\0', ' ');
                    }
                }
            }
        } catch { }
        if (artist != null && artist.Trim().Length == 0) artist = null;
        if (title != null && title.Trim().Length == 0) title = null;
        return new[] { artist == null ? null : artist.Trim(), title == null ? null : title.Trim() };
    }

    static string Text(byte[] b, int at, int len) {
        if (len < 2) return null;
        int enc = b[at];
        Encoding e = enc == 0 ? Encoding.GetEncoding(28591) : enc == 1 ? Encoding.Unicode : enc == 2 ? Encoding.BigEndianUnicode : Encoding.UTF8;
        int start = at + 1, n = len - 1;
        if (enc == 1 && n >= 2) {
            if (b[start] == 0xFE && b[start + 1] == 0xFF) e = Encoding.BigEndianUnicode;
            if ((b[start] == 0xFF && b[start + 1] == 0xFE) || (b[start] == 0xFE && b[start + 1] == 0xFF)) { start += 2; n -= 2; }
        }
        string s = e.GetString(b, start, Math.Max(0, n));
        int z = s.IndexOf('\0');
        if (z >= 0) s = s.Substring(0, z);
        return s.Trim();
    }

    public static string NewId() { return Guid.NewGuid().ToString("N").Substring(0, 12); }

    public static Quiz Load(string path) {
        using (FileStream fs = File.OpenRead(path)) {
            DataContractJsonSerializer ser = new DataContractJsonSerializer(typeof(Quiz));
            Quiz q = (Quiz)ser.ReadObject(fs);
            q.FilePath = path;
            q.Fix();
            q.Track();
            return q;
        }
    }

    public static List<Quiz> LoadAll(List<string> problems) {
        List<Quiz> list = new List<Quiz>();
        if (QuizDir == null || !Directory.Exists(QuizDir)) return list;
        foreach (string f in Directory.GetFiles(QuizDir, "*.json")) {
            try { list.Add(Load(f)); }
            catch (Exception e) { if (problems != null) problems.Add(Path.GetFileName(f) + ": " + e.Message); }
        }
        return list.OrderByDescending(q => q.Date).ThenBy(q => q.Name, StringComparer.CurrentCultureIgnoreCase).ToList();
    }

    public static void Save(Quiz q) {
        if (string.IsNullOrEmpty(q.FilePath)) q.FilePath = Path.Combine(QuizDir, q.Id + ".json");
        q.Modified = DateTime.Now.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture);
        string tmp = q.FilePath + ".tmp";
        using (FileStream fs = File.Create(tmp)) {
            using (var w = JsonReaderWriterFactory.CreateJsonWriter(fs, new UTF8Encoding(false), false, true, "  ")) {
                new DataContractJsonSerializer(typeof(Quiz)).WriteObject(w, q);
                w.Flush();
            }
        }
        if (File.Exists(q.FilePath)) File.Replace(tmp, q.FilePath, null);
        else File.Move(tmp, q.FilePath);
    }

    public static bool IsPicture(string path) {
        return PictureTypes.Contains((Path.GetExtension(path) ?? "").ToLowerInvariant());
    }

    /// <summary>Copies a picture into the app's pictures folder (named by its contents, so the same picture is kept once).</summary>
    public static string AddPicture(string sourcePath) {
        return AddPicture(File.ReadAllBytes(sourcePath), Path.GetExtension(sourcePath));
    }
    public static string AddPicture(byte[] bytes, string ext) {
        ext = (ext ?? ".png").ToLowerInvariant();
        if (ext == ".jpeg") ext = ".jpg";
        if (!PictureTypes.Contains(ext)) throw new InvalidOperationException("Only .jpg, .png, .gif and .bmp pictures can be used.");
        string hash;
        using (SHA1 sha = SHA1.Create()) hash = BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-", "").Substring(0, 20).ToLowerInvariant();
        string name = hash + ext;
        Directory.CreateDirectory(PictureDir);
        string dest = Path.Combine(PictureDir, name);
        if (!File.Exists(dest)) File.WriteAllBytes(dest, bytes);
        return name;
    }

    /// <summary>What makes two questions the same: their words (and their picture, if they have one).</summary>
    public static string Key(Question q) {
        string k = Normal(q.Text);
        if (q.HasSound) k += "|s:" + q.Sound;
        if (q.HasPicture) return k + "|" + q.Picture;
        if (q.HasSound) return k;
        return k.Length < 4 ? "" : k;
    }

    /// <summary>A question's words for comparing: small letters and digits only.</summary>
    public static string Normal(string s) {
        if (string.IsNullOrEmpty(s)) return "";
        StringBuilder b = new StringBuilder();
        bool space = false;
        foreach (char ch in s.ToLowerInvariant().Normalize(NormalizationForm.FormD)) {
            if (CharUnicodeInfo.GetUnicodeCategory(ch) == UnicodeCategory.NonSpacingMark) continue;
            if (char.IsLetterOrDigit(ch)) { if (space && b.Length > 0) b.Append(' '); b.Append(ch); space = false; }
            else space = true;
        }
        return b.ToString();
    }

    /// <summary>
    /// Marks the questions of a quiz that are asked twice in it, or were asked in another quiz
    /// within the last so many months of this quiz's night (today when it has no date).
    /// </summary>
    public static void MarkRepeats(Quiz quiz, IEnumerable<Quiz> all, int months) {
        DateTime when = quiz.When ?? DateTime.Today;
        Dictionary<string, List<string>> inThis = new Dictionary<string, List<string>>();
        foreach (Round r in quiz.Rounds)
            foreach (Question q in r.Questions) {
                string k = Key(q);
                if (k.Length == 0) continue;
                List<string> l;
                if (!inThis.TryGetValue(k, out l)) { l = new List<string>(); inThis[k] = l; }
                l.Add("round " + r.Number + " question " + q.Number);
            }
        Dictionary<string, string> elsewhere = new Dictionary<string, string>();
        Dictionary<string, DateTime> elsewhereWhen = new Dictionary<string, DateTime>();
        foreach (Quiz other in all) {
            if (other == quiz || other.Id == quiz.Id) continue;
            DateTime? ow = other.When;
            DateTime o = ow ?? DateTime.MinValue;
            bool recent = months <= 0 || (ow.HasValue && Math.Abs((when - o).TotalDays) <= months * 30.44);
            if (!recent) continue;
            foreach (Round r in other.Rounds)
                foreach (Question q in r.Questions) {
                    string k = Key(q);
                    if (k.Length == 0 || !inThis.ContainsKey(k)) continue;
                    DateTime seen;
                    if (elsewhereWhen.TryGetValue(k, out seen) && seen >= o) continue;
                    elsewhereWhen[k] = o;
                    elsewhere[k] = "Also in \"" + other.Name + "\"" + (ow.HasValue ? " (" + o.ToString("MMM yyyy", CultureInfo.CurrentCulture) + ")" : "");
                }
        }
        foreach (Round r in quiz.Rounds)
            foreach (Question q in r.Questions) {
                string k = Key(q);
                string w = null;
                List<string> l;
                if (k.Length > 0 && inThis.TryGetValue(k, out l) && l.Count > 1) {
                    string me = "round " + r.Number + " question " + q.Number;
                    w = "Asked twice in this quiz (" + string.Join(", ", l.Where(x => x != me)) + ")";
                }
                string e;
                if (w == null && k.Length > 0 && elsewhere.TryGetValue(k, out e)) w = e;
                q.Warning = w;
            }
    }

    /// <summary>The most recent night each question was asked, across all quizzes (by its words).</summary>
    public static Dictionary<string, DateTime> LastAsked(IEnumerable<Quiz> all) {
        Dictionary<string, DateTime> d = new Dictionary<string, DateTime>();
        foreach (Quiz qz in all) {
            DateTime w = qz.When ?? DateTime.MinValue;
            foreach (Round r in qz.Rounds)
                foreach (Question q in r.Questions) {
                    string k = Key(q);
                    if (k.Length == 0) continue;
                    DateTime old;
                    if (!d.TryGetValue(k, out old) || w > old) d[k] = w;
                }
        }
        return d;
    }
}

// ---------------------------------------------------------------------------
//  A row in the question bank
// ---------------------------------------------------------------------------
public class BankItem {
    public Question Question { get; set; }
    public Quiz Quiz { get; set; }
    public Round Round { get; set; }
    public string Key { get; set; }
    public DateTime LastAsked { get; set; }
    public string Line { get { return Question.Line; } }
    public string AnswerLine { get { return Question.AnswerLine; } }
    public string From {
        get {
            string s = Quiz.Name + "  \u00B7  " + Round.Title;
            if (Quiz.When.HasValue) s += "  \u00B7  " + Quiz.When.Value.ToString("MMM yyyy", CultureInfo.CurrentCulture);
            return s;
        }
    }
    public string Search { get; set; }
    public bool HasPicture { get { return Question.HasPicture; } }
    public string PicturePath { get { return Question.PicturePath; } }

    public static List<BankItem> Build(IEnumerable<Quiz> all) {
        Dictionary<string, DateTime> last = Store.LastAsked(all);
        List<BankItem> list = new List<BankItem>();
        HashSet<string> seen = new HashSet<string>();
        // Newest quizzes first, and each question once (the newest copy of it).
        foreach (Quiz qz in all.OrderByDescending(q => q.Date))
            foreach (Round r in qz.Rounds)
                foreach (Question q in r.Questions) {
                    string k = Store.Key(q);
                    if (k.Length == 0 && Store.Normal(q.Text).Length == 0) continue;
                    if (k.Length == 0) k = Store.Normal(q.Text);
                    if (!seen.Add(k)) continue;
                    DateTime l;
                    last.TryGetValue(k, out l);
                    list.Add(new BankItem {
                        Question = q, Quiz = qz, Round = r, Key = k, LastAsked = l,
                        Search = Store.Normal(q.Text + " " + q.Answer + " " + qz.Title + " " + r.Name)
                    });
                }
        return list;
    }
}

// ---------------------------------------------------------------------------
//  Word documents (.docx), written directly, so Word isn't needed to make them
// ---------------------------------------------------------------------------
public class Docx {
    const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    readonly StringBuilder body = new StringBuilder();
    readonly List<KeyValuePair<string, byte[]>> media = new List<KeyValuePair<string, byte[]>>();
    readonly Dictionary<string, string> mediaByFile = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    int nextId = 1;

    public string Accent = "2E3F8F";
    public string Soft = "6B7280";
    public int FontSize = 12;          // points
    public bool Landscape;
    public bool Letter;                // US Letter instead of A4
    public string Footer = "";

    public int PageWidth { get { int w = Letter ? 12240 : 11906, h = Letter ? 15840 : 16838; return Landscape ? h : w; } }
    public int PageHeight { get { int w = Letter ? 12240 : 11906, h = Letter ? 15840 : 16838; return Landscape ? w : h; } }
    public const int Margin = 1134;    // 2 cm
    public int TextWidth { get { return PageWidth - 2 * Margin; } }

    public static string Esc(string s) {
        if (s == null) return "";
        StringBuilder b = new StringBuilder(s.Length);
        foreach (char c in s) {
            if (c == '&') b.Append("&amp;"); else if (c == '<') b.Append("&lt;"); else if (c == '>') b.Append("&gt;");
            else if (c == '"') b.Append("&quot;");
            else if (c < 0x20 && c != '\t' && c != '\n' && c != '\r') continue;
            else b.Append(c);
        }
        return b.ToString();
    }

    /// <summary>A run of text. Line breaks in the text become line breaks in Word.</summary>
    public string Run(string text, bool bold = false, bool italic = false, double size = 0, string color = null) {
        StringBuilder rpr = new StringBuilder();
        if (bold) rpr.Append("<w:b/>");
        if (italic) rpr.Append("<w:i/>");
        if (color != null) rpr.Append("<w:color w:val=\"" + color + "\"/>");
        if (size > 0) { int hp = (int)Math.Round(size * 2); rpr.Append("<w:sz w:val=\"" + hp + "\"/><w:szCs w:val=\"" + hp + "\"/>"); }
        string pr = rpr.Length > 0 ? "<w:rPr>" + rpr + "</w:rPr>" : "";
        StringBuilder r = new StringBuilder();
        string[] lines = (text ?? "").Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
        for (int i = 0; i < lines.Length; i++) {
            if (i > 0) r.Append("<w:br/>");
            string[] tabs = lines[i].Split('\t');
            for (int j = 0; j < tabs.Length; j++) {
                if (j > 0) r.Append("<w:tab/>");
                if (tabs[j].Length > 0) r.Append("<w:t xml:space=\"preserve\">" + Esc(tabs[j]) + "</w:t>");
            }
        }
        return "<w:r>" + pr + r + "</w:r>";
    }
    public string Tab() { return "<w:r><w:tab/></w:r>"; }

    /// <summary>A paragraph. style: a style id (Title, Subtitle, Heading1, Heading2) or null.</summary>
    public string Para(string runs, string style = null, string align = null, bool keepNext = false, bool pageBreakBefore = false,
                       int indentLeft = 0, int hanging = 0, int before = -1, int after = -1, string tabs = null, bool keepLines = false) {
        StringBuilder p = new StringBuilder();
        if (style != null) p.Append("<w:pStyle w:val=\"" + style + "\"/>");
        if (keepNext) p.Append("<w:keepNext/>");
        if (keepLines) p.Append("<w:keepLines/>");
        if (pageBreakBefore) p.Append("<w:pageBreakBefore/>");
        if (tabs != null) p.Append("<w:tabs>" + tabs + "</w:tabs>");
        if (before >= 0 || after >= 0)
            p.Append("<w:spacing" + (before >= 0 ? " w:before=\"" + before + "\"" : "") + (after >= 0 ? " w:after=\"" + after + "\"" : "") + "/>");
        if (indentLeft > 0 || hanging > 0)
            p.Append("<w:ind w:left=\"" + indentLeft + "\"" + (hanging > 0 ? " w:hanging=\"" + hanging + "\"" : "") + "/>");
        if (align != null) p.Append("<w:jc w:val=\"" + align + "\"/>");
        return "<w:p>" + (p.Length > 0 ? "<w:pPr>" + p + "</w:pPr>" : "") + runs + "</w:p>";
    }

    /// <summary>A right-aligned tab stop at the given place with a line of underscores up to it (for writing on).</summary>
    public string LineTab(int pos) { return "<w:tab w:val=\"right\" w:leader=\"underscore\" w:pos=\"" + pos + "\"/>"; }

    public void Add(string xml) { body.Append(xml); }
    public void PageBreak() { body.Append("<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>"); }

    /// <summary>A picture run, fitted inside maxW x maxH (twips). Empty when the file isn't there.</summary>
    public string Picture(string path, int maxW, int maxH) {
        if (string.IsNullOrEmpty(path) || !File.Exists(path)) return "";
        int pw, ph;
        try {
            using (FileStream fs = File.OpenRead(path))
            using (System.Drawing.Image img = System.Drawing.Image.FromStream(fs, false, false)) { pw = img.Width; ph = img.Height; }
        } catch { return ""; }
        if (pw <= 0 || ph <= 0) return "";
        double scale = Math.Min((double)maxW / pw, (double)maxH / ph);
        long cx = (long)(pw * scale * 635), cy = (long)(ph * scale * 635);   // twips to EMU
        string rid;
        if (!mediaByFile.TryGetValue(path, out rid)) {
            string ext = Path.GetExtension(path).ToLowerInvariant();
            if (ext == ".jpeg") ext = ".jpg";
            rid = "rIdImg" + (media.Count + 1);
            media.Add(new KeyValuePair<string, byte[]>("image" + (media.Count + 1) + ext, File.ReadAllBytes(path)));
            mediaByFile[path] = rid;
        }
        int id = nextId++;
        return "<w:r><w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"" + cx + "\" cy=\"" + cy + "\"/>" +
               "<wp:docPr id=\"" + id + "\" name=\"Picture " + id + "\"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect=\"1\"/></wp:cNvGraphicFramePr>" +
               "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic>" +
               "<pic:nvPicPr><pic:cNvPr id=\"" + id + "\" name=\"Picture " + id + "\"/><pic:cNvPicPr/></pic:nvPicPr>" +
               "<pic:blipFill><a:blip r:embed=\"" + rid + "\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>" +
               "<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"" + cx + "\" cy=\"" + cy + "\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:ln w=\"6350\"><a:solidFill><a:srgbClr val=\"BFBFBF\"/></a:solidFill></a:ln></pic:spPr>" +
               "</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";
    }

    /// <summary>A table. cells[row][col] hold paragraph XML. widths in twips.</summary>
    public string Table(List<string[]> cells, int[] widths, bool borders, bool headerRow = false, int rowHeight = 0, string headerFill = null, string valign = "center") {
        // The order of the elements matters to Word.
        StringBuilder t = new StringBuilder("<w:tbl><w:tblPr><w:tblW w:w=\"" + widths.Sum() + "\" w:type=\"dxa\"/>");
        string b = borders ? "single" : "nil";
        string col = borders ? " w:sz=\"6\" w:space=\"0\" w:color=\"9CA3AF\"" : "";
        t.Append("<w:tblBorders><w:top w:val=\"" + b + "\"" + col + "/><w:left w:val=\"" + b + "\"" + col + "/><w:bottom w:val=\"" + b + "\"" + col +
                 "/><w:right w:val=\"" + b + "\"" + col + "/><w:insideH w:val=\"" + b + "\"" + col + "/><w:insideV w:val=\"" + b + "\"" + col + "/></w:tblBorders>");
        t.Append("<w:tblLayout w:type=\"fixed\"/><w:tblCellMar><w:top w:w=\"60\" w:type=\"dxa\"/><w:left w:w=\"100\" w:type=\"dxa\"/><w:bottom w:w=\"60\" w:type=\"dxa\"/><w:right w:w=\"100\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr><w:tblGrid>");
        foreach (int w in widths) t.Append("<w:gridCol w:w=\"" + w + "\"/>");
        t.Append("</w:tblGrid>");
        for (int r = 0; r < cells.Count; r++) {
            t.Append("<w:tr><w:trPr><w:cantSplit/>");
            if (headerRow && r == 0) t.Append("<w:tblHeader/>");
            if (rowHeight > 0 && !(headerRow && r == 0)) t.Append("<w:trHeight w:val=\"" + rowHeight + "\" w:hRule=\"atLeast\"/>");
            t.Append("</w:trPr>");
            for (int c = 0; c < widths.Length; c++) {
                string x = c < cells[r].Length && !string.IsNullOrEmpty(cells[r][c]) ? cells[r][c] : "<w:p/>";
                t.Append("<w:tc><w:tcPr><w:tcW w:w=\"" + widths[c] + "\" w:type=\"dxa\"/>");
                if (headerRow && r == 0 && headerFill != null) t.Append("<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"" + headerFill + "\"/>");
                t.Append("<w:vAlign w:val=\"" + (headerRow && r == 0 ? "bottom" : valign) + "\"/></w:tcPr>" + x + "</w:tc>");
            }
            t.Append("</w:tr>");
        }
        t.Append("</w:tbl>");
        return t.ToString();
    }

    string Styles() {
        int hp = FontSize * 2;
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<w:styles xmlns:w=\"" + W + "\">" +
            "<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Calibri\" w:hAnsi=\"Calibri\" w:eastAsia=\"Calibri\" w:cs=\"Calibri\"/>" +
            "<w:sz w:val=\"" + hp + "\"/><w:szCs w:val=\"" + hp + "\"/><w:lang w:val=\"en-GB\"/></w:rPr></w:rPrDefault>" +
            "<w:pPrDefault><w:pPr><w:spacing w:after=\"80\" w:line=\"264\" w:lineRule=\"auto\"/></w:pPr></w:pPrDefault></w:docDefaults>" +
            "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/><w:qFormat/></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Title\"><w:name w:val=\"Title\"/><w:basedOn w:val=\"Normal\"/><w:next w:val=\"Normal\"/><w:qFormat/>" +
            "<w:pPr><w:spacing w:after=\"40\"/></w:pPr><w:rPr><w:b/><w:color w:val=\"" + Accent + "\"/><w:sz w:val=\"56\"/><w:szCs w:val=\"56\"/></w:rPr></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Subtitle\"><w:name w:val=\"Subtitle\"/><w:basedOn w:val=\"Normal\"/><w:next w:val=\"Normal\"/><w:qFormat/>" +
            "<w:pPr><w:spacing w:after=\"240\"/></w:pPr><w:rPr><w:color w:val=\"" + Soft + "\"/><w:sz w:val=\"28\"/><w:szCs w:val=\"28\"/></w:rPr></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:basedOn w:val=\"Normal\"/><w:next w:val=\"Normal\"/><w:qFormat/>" +
            "<w:pPr><w:keepNext/><w:pBdr><w:bottom w:val=\"single\" w:sz=\"8\" w:space=\"4\" w:color=\"" + Accent + "\"/></w:pBdr><w:spacing w:before=\"360\" w:after=\"60\"/><w:outlineLvl w:val=\"0\"/></w:pPr>" +
            "<w:rPr><w:b/><w:color w:val=\"" + Accent + "\"/><w:sz w:val=\"36\"/><w:szCs w:val=\"36\"/></w:rPr></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Heading2\"><w:name w:val=\"heading 2\"/><w:basedOn w:val=\"Normal\"/><w:next w:val=\"Normal\"/><w:qFormat/>" +
            "<w:pPr><w:keepNext/><w:spacing w:before=\"200\" w:after=\"60\"/><w:outlineLvl w:val=\"1\"/></w:pPr>" +
            "<w:rPr><w:b/><w:color w:val=\"" + Accent + "\"/><w:sz w:val=\"28\"/><w:szCs w:val=\"28\"/></w:rPr></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Footer\"><w:name w:val=\"footer\"/><w:basedOn w:val=\"Normal\"/>" +
            "<w:rPr><w:color w:val=\"" + Soft + "\"/><w:sz w:val=\"18\"/><w:szCs w:val=\"18\"/></w:rPr></w:style>" +
            "</w:styles>";
    }

    public void Save(string path) {
        string ns = "xmlns:w=\"" + W + "\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" " +
                    "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" " +
                    "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
                    "xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"";
        string sect = "<w:sectPr><w:footerReference w:type=\"default\" r:id=\"rIdFooter\"/><w:pgSz w:w=\"" + PageWidth + "\" w:h=\"" + PageHeight + "\"" +
                      (Landscape ? " w:orient=\"landscape\"" : "") + "/><w:pgMar w:top=\"" + Margin + "\" w:right=\"" + Margin + "\" w:bottom=\"" + Margin +
                      "\" w:left=\"" + Margin + "\" w:header=\"567\" w:footer=\"567\" w:gutter=\"0\"/></w:sectPr>";
        string doc = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:document " + ns + "><w:body>" + body + sect + "</w:body></w:document>";
        string footer = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:ftr " + ns + "><w:p><w:pPr><w:pStyle w:val=\"Footer\"/><w:jc w:val=\"center\"/></w:pPr>" +
                        Run((Footer.Length > 0 ? Footer + "   \u00B7   " : "") + "Page ") +
                        "<w:fldSimple w:instr=\" PAGE \"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p></w:ftr>";
        StringBuilder rels = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
        rels.Append("<Relationship Id=\"rIdStyles\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>");
        rels.Append("<Relationship Id=\"rIdFooter\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer\" Target=\"footer1.xml\"/>");
        for (int i = 0; i < media.Count; i++)
            rels.Append("<Relationship Id=\"rIdImg" + (i + 1) + "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"media/" + media[i].Key + "\"/>");
        rels.Append("</Relationships>");
        string types = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
            "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
            "<Default Extension=\"png\" ContentType=\"image/png\"/><Default Extension=\"jpg\" ContentType=\"image/jpeg\"/><Default Extension=\"gif\" ContentType=\"image/gif\"/><Default Extension=\"bmp\" ContentType=\"image/bmp\"/>" +
            "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>" +
            "<Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>" +
            "<Override PartName=\"/word/footer1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml\"/>" +
            "<Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/></Types>";
        string root = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>" +
            "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties\" Target=\"docProps/core.xml\"/></Relationships>";
        string now = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture);
        string core = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" " +
            "xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">" +
            "<dc:title>" + Esc(Footer) + "</dc:title><dc:creator>Quiz Maker</dc:creator>" +
            "<dcterms:created xsi:type=\"dcterms:W3CDTF\">" + now + "</dcterms:created><dcterms:modified xsi:type=\"dcterms:W3CDTF\">" + now + "</dcterms:modified></cp:coreProperties>";

        string tmp = path + ".tmp";
        using (FileStream fs = File.Create(tmp))
        using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Create)) {
            Put(zip, "[Content_Types].xml", types);
            Put(zip, "_rels/.rels", root);
            Put(zip, "docProps/core.xml", core);
            Put(zip, "word/document.xml", doc);
            Put(zip, "word/styles.xml", Styles());
            Put(zip, "word/footer1.xml", footer);
            Put(zip, "word/_rels/document.xml.rels", rels.ToString());
            foreach (var m in media) {
                ZipArchiveEntry e = zip.CreateEntry("word/media/" + m.Key, CompressionLevel.NoCompression);
                using (Stream s = e.Open()) s.Write(m.Value, 0, m.Value.Length);
            }
        }
        if (File.Exists(path)) File.Delete(path);
        File.Move(tmp, path);
    }

    static void Put(ZipArchive zip, string name, string text) {
        ZipArchiveEntry e = zip.CreateEntry(name, CompressionLevel.Optimal);
        using (Stream s = e.Open()) { byte[] b = new UTF8Encoding(false).GetBytes(text); s.Write(b, 0, b.Length); }
    }
}

// ---------------------------------------------------------------------------
//  The sheets: questions (for reading out or handing round), answers (for the
//  quizmaster), team answer sheets and the score sheet
// ---------------------------------------------------------------------------
public class SheetOptions {
    public bool NewPagePerRound = true;
    public bool AnswerLines = true;
    public bool ShowPoints = true;
    public bool AnswersWithQuestions = true;
    public bool Letter;
    public int FontSize = 12;
}

public static class Sheets {
    static Docx New(Quiz q, SheetOptions o, string what) {
        Docx d = new Docx();
        d.FontSize = o.FontSize; d.Letter = o.Letter;
        d.Footer = q.Name + (what.Length > 0 ? "  \u00B7  " + what : "");
        return d;
    }

    static void Top(Docx d, Quiz q, string what, bool teamLine) {
        d.Add(d.Para(d.Run(q.Name), "Title"));
        string sub = what;
        if (q.LongDate.Length > 0) sub = (sub.Length > 0 ? sub + "  \u00B7  " : "") + q.LongDate;
        if (sub.Length > 0) d.Add(d.Para(d.Run(sub), "Subtitle"));
        if (teamLine) d.Add(d.Para(d.Run("Team name", true) + d.Tab(), null, null, false, false, 0, 0, 120, 240, d.LineTab(d.TextWidth)));
    }

    static void RoundHead(Docx d, Round r, bool newPage, bool first) {
        d.Add(d.Para(d.Run(r.Title), "Heading1", null, true, newPage && !first));
        d.Add(d.Para(d.Run(r.Summary, false, true, 0, d.Soft), null, null, true, false, 0, 0, 0, 160));
    }

    static string Pts(Docx d, Question q, SheetOptions o) {
        if (!o.ShowPoints || q.Points == 1) return "";
        return d.Run("   (" + q.Points + (q.Points == 1 ? " point)" : " points)"), false, true, 0, d.Soft);
    }

    /// <summary>The pictures of a round, two to a row, each with its number and (if wanted) a line to write on.</summary>
    static void PictureGrid(Docx d, Round r, SheetOptions o, bool showText, bool showAnswers) {
        int half = d.TextWidth / 2;
        List<string[]> rows = new List<string[]>();
        string[] row = null;
        foreach (Question q in r.Questions) {
            StringBuilder c = new StringBuilder();
            c.Append(d.Para(d.Picture(q.PicturePath, half - 400, 3800), null, "center", true, false, 0, 0, 60, 60));
            string label = d.Run(q.Number + ".", true) + (showText && q.Text.Trim().Length > 0 ? d.Run("  " + q.Text.Trim()) : "") + Pts(d, q, o);
            c.Append(d.Para(label, null, null, showAnswers || o.AnswerLines, false, 0, 0, 0, 40));
            if (showAnswers) c.Append(d.Para(d.Run(q.AnswerLine, true, false, 0, q.NoAnswer ? d.Soft : null), null, null, false, false, 0, 0, 0, 160));
            else if (o.AnswerLines) c.Append(d.Para(d.Tab(), null, null, false, false, 0, 0, 120, 200, d.LineTab(half - 200)));
            if (row == null) { row = new string[2]; row[0] = c.ToString(); }
            else { row[1] = c.ToString(); rows.Add(row); row = null; }
        }
        if (row != null) rows.Add(row);
        d.Add(d.Table(rows, new[] { half, half }, false, false, 0, null, "bottom"));
        d.Add(d.Para(""));
    }

    public static void QuestionSheet(Quiz quiz, SheetOptions o, string path) {
        Docx d = New(quiz, o, "Questions");
        Top(d, quiz, "Questions", o.AnswerLines);
        bool first = true;
        foreach (Round r in quiz.Rounds) {
            RoundHead(d, r, o.NewPagePerRound, first); first = false;
            if (r.AllPictures) { PictureGrid(d, r, o, true, false); continue; }
            foreach (Question q in r.Questions) {
                string still = !q.HasPicture && q.HasVideo ? q.VideoStillPath : null;
                bool more = q.HasPicture || still != null || o.AnswerLines;
                string cue = q.HasVideo ? "   (watch)" : q.HasSound ? "   (listen)" : "";
                d.Add(d.Para(d.Run(q.Number + ".", true) + d.Tab() + d.Run(q.Text.Trim()) + Pts(d, q, o) + (cue.Length > 0 ? d.Run(cue, false, true, 0, d.Soft) : ""), null, null, more, false, 567, 567, 120, 40, null, true));
                if (q.HasPicture) d.Add(d.Para(d.Picture(q.PicturePath, 5400, 3400), null, null, o.AnswerLines, false, 567, 0, 40, 40));
                else if (still != null) d.Add(d.Para(d.Picture(still, 3600, 2400), null, null, o.AnswerLines, false, 567, 0, 40, 40));
                if (o.AnswerLines) d.Add(d.Para(d.Run("Answer", false, false, 0, d.Soft) + d.Tab(), null, null, false, false, 567, 0, 160, 120, d.LineTab(d.TextWidth)));
            }
        }
        d.Save(path);
    }

    public static void AnswerSheet(Quiz quiz, SheetOptions o, string path) {
        Docx d = New(quiz, o, "Answers");
        Top(d, quiz, "Answers", false);
        bool first = true;
        foreach (Round r in quiz.Rounds) {
            RoundHead(d, r, o.NewPagePerRound, first); first = false;
            foreach (Question q in r.Questions) {
                string ans = d.Run(q.AnswerLine, true, false, 0, q.NoAnswer ? d.Soft : null);
                if (o.AnswersWithQuestions) {
                    string qText = q.Text.Trim().Length > 0 ? q.Text.Trim() : "(picture)";
                    d.Add(d.Para(d.Run(q.Number + ".", true) + d.Tab() + d.Run(qText, false, false, 0, d.Soft) + Pts(d, q, o), null, null, true, false, 567, 567, 100, 20, null, true));
                    string pic = q.HasPicture ? d.Picture(q.PicturePath, 1700, 1100) + d.Run("   ") : "";
                    d.Add(d.Para(pic + ans, null, null, q.Notes != null, false, 567, 0, 0, q.Notes != null ? 0 : 60));
                } else {
                    d.Add(d.Para(d.Run(q.Number + ".", true) + d.Tab() + ans + Pts(d, q, o), null, null, q.Notes != null, false, 567, 567, 60, q.Notes != null ? 0 : 40));
                }
                if (q.Notes != null) d.Add(d.Para(d.Run(q.Notes.Trim(), false, true, 0, d.Soft), null, null, false, false, 567, 0, 0, 60));
                if (q.HasSound) d.Add(d.Para(d.Run((q.HasVideo ? "Video clip: " : "Sound clip: ") + q.SoundLabel, false, true, 0, d.Soft), null, null, false, false, 567, 0, 0, 60));
            }
            d.Add(d.Para(d.Run("Round total: " + r.MaxPoints + (r.MaxPoints == 1 ? " point" : " points"), false, true, 0, d.Soft), null, "right", false, false, 0, 0, 120, 0));
        }
        d.Save(path);
    }

    /// <summary>What each team writes its answers on: numbered lines, with the pictures where there are any.</summary>
    public static void TeamSheet(Quiz quiz, SheetOptions o, string path) {
        Docx d = New(quiz, o, "Answer sheet");
        Top(d, quiz, "Answer sheet", true);
        SheetOptions lines = new SheetOptions { AnswerLines = true, ShowPoints = o.ShowPoints, FontSize = o.FontSize, Letter = o.Letter };
        bool first = true;
        foreach (Round r in quiz.Rounds) {
            RoundHead(d, r, o.NewPagePerRound, first); first = false;
            if (r.AllPictures) { PictureGrid(d, r, lines, false, false); continue; }
            foreach (Question q in r.Questions) {
                if (q.HasPicture) {
                    d.Add(d.Para(d.Run(q.Number + ".", true) + Pts(d, q, o), null, null, true, false, 567, 567, 160, 20));
                    d.Add(d.Para(d.Picture(q.PicturePath, 4200, 2600), null, null, true, false, 567, 0, 0, 0));
                    d.Add(d.Para(d.Tab(), null, null, false, false, 567, 0, 160, 120, d.LineTab(d.TextWidth)));
                } else {
                    // The first tab goes to the hanging indent, the second draws the line.
                    d.Add(d.Para(d.Run(q.Number + ".", true) + d.Tab() + Pts(d, q, o) + d.Tab(), null, null, false, false, 567, 567, 220, 120, d.LineTab(d.TextWidth)));
                }
            }
            int from = Math.Max(0, d.TextWidth - 4200);
            d.Add(d.Para(d.Run("Round score", true) + d.Tab(), null, null, false, false, from, 0, 280, 0, d.LineTab(d.TextWidth)));
        }
        d.Save(path);
    }

    public static void ScoreSheet(Quiz quiz, SheetOptions o, string path) {
        Docx d = New(quiz, o, "Scores");
        int n = quiz.Rounds.Count;
        d.Landscape = n > 6;
        Top(d, quiz, "Scores", false);
        int teamW = Math.Min(3600, d.TextWidth / 3);
        int totalW = 1100;
        int each = n > 0 ? Math.Max(700, (d.TextWidth - teamW - totalW) / n) : 0;
        List<int> widths = new List<int> { teamW };
        for (int i = 0; i < n; i++) widths.Add(each);
        widths.Add(totalW);
        List<string[]> rows = new List<string[]>();
        string[] head = new string[n + 2];
        head[0] = d.Para(d.Run("Team", true));
        for (int i = 0; i < n; i++)
            head[i + 1] = d.Para(d.Run("Round " + (i + 1), true, false, 10) + d.Run("\n(" + quiz.Rounds[i].MaxPoints + ")", false, false, 9, d.Soft), null, "center");
        head[n + 1] = d.Para(d.Run("Total", true), null, "center");
        rows.Add(head);
        List<string> teams = quiz.TeamList;
        int blank = Math.Max(0, (teams.Count == 0 ? 12 : 2));
        foreach (string t in teams) {
            string[] row = new string[n + 2];
            row[0] = d.Para(d.Run(t));
            bool any = false;
            for (int i = 0; i < n; i++)
                if (quiz.HasScore(t, quiz.Rounds[i].Id)) { row[i + 1] = d.Para(d.Run(Num(quiz.GetScore(t, quiz.Rounds[i].Id))), null, "center"); any = true; }
            if (any) row[n + 1] = d.Para(d.Run(Num(quiz.Total(t, null)), true), null, "center");
            rows.Add(row);
        }
        for (int i = 0; i < blank; i++) rows.Add(new string[n + 2]);
        d.Add(d.Table(rows, widths.ToArray(), true, true, 620, "E8EBF7"));
        d.Save(path);
    }

    static string Num(double v) { return v.ToString(v == Math.Floor(v) ? "0" : "0.#", CultureInfo.CurrentCulture); }
}

// ---------------------------------------------------------------------------
//  Reading quizzes from Word files (.docx)
// ---------------------------------------------------------------------------
public class DocPara {
    public string Text = "";
    public string Emphasis = "";        // the bold/coloured/highlighted part, when only part of it is
    public bool Numbered;               // Word's own numbering
    public bool Heading;
    public bool Bold;                   // all of it bold
    public List<string> Cells;          // a table row's cells
    public List<KeyValuePair<byte[], string>> Images = new List<KeyValuePair<byte[], string>>();
}

public class ImportResult {
    public Quiz Quiz;
    public int Answers;
    public int Pictures;
    public List<string> Notes = new List<string>();
    public string Summary {
        get {
            int r = Quiz.Rounds.Count, q = Quiz.QuestionCount;
            string s = r + (r == 1 ? " round, " : " rounds, ") + q + (q == 1 ? " question, " : " questions, ") + Answers + (Answers == 1 ? " answer" : " answers");
            if (Pictures > 0) s += ", " + Pictures + (Pictures == 1 ? " picture" : " pictures");
            return s;
        }
    }
}

public static class Importer {
    static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    static readonly XNamespace V = "urn:schemas-microsoft-com:vml";

    static readonly Regex NumRx = new Regex(@"^\s*(?:Q(?:uestion)?\s*)?(\d{1,3})\s*[\.\):\-\u2013\u2014]\s*(.*)$", RegexOptions.IgnoreCase | RegexOptions.Singleline);
    static readonly Regex RoundRx = new Regex(@"^\s*(round|part|section|category)\s*(\d{1,2}|one|two|three|four|five|six|seven|eight|nine|ten)?\s*[\.:\-\u2013\u2014]?\s*(.*)$", RegexOptions.IgnoreCase | RegexOptions.Singleline);
    static readonly Regex AnsRx = new Regex(@"^\s*(?:answer|ans|a)\s*[:\-\u2013\u2014]\s*(.+)$", RegexOptions.IgnoreCase | RegexOptions.Singleline);
    static readonly Regex InlineAnsRx = new Regex(@"^(.*?)[\s\(\[]*\b(?:answer|ans)\s*[:\-\u2013\u2014]\s*(.+?)[\)\]]?\s*$", RegexOptions.IgnoreCase | RegexOptions.Singleline);

    public static List<DocPara> ReadDocx(string path) {
        List<DocPara> list = new List<DocPara>();
        using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read)) {
            ZipArchiveEntry docE = zip.GetEntry("word/document.xml");
            if (docE == null) throw new InvalidDataException("This isn't a Word document.");
            XDocument doc;
            using (Stream s = docE.Open()) doc = XDocument.Load(s);
            Dictionary<string, string> rels = new Dictionary<string, string>();
            ZipArchiveEntry relE = zip.GetEntry("word/_rels/document.xml.rels");
            if (relE != null) {
                XDocument rd;
                using (Stream s = relE.Open()) rd = XDocument.Load(s);
                foreach (XElement r in rd.Root.Elements()) {
                    string id = (string)r.Attribute("Id"), t = (string)r.Attribute("Target");
                    if (id != null && t != null) rels[id] = t;
                }
            }
            XElement body = doc.Root.Element(W + "body");
            if (body == null) return list;
            foreach (XElement el in body.Elements()) {
                if (el.Name == W + "p") list.Add(ReadPara(el, zip, rels));
                else if (el.Name == W + "tbl") {
                    foreach (XElement tr in el.Elements(W + "tr")) {
                        DocPara row = new DocPara { Cells = new List<string>() };
                        foreach (XElement tc in tr.Elements(W + "tc")) {
                            List<string> parts = new List<string>();
                            foreach (XElement p in tc.Descendants(W + "p")) {
                                DocPara dp = ReadPara(p, zip, rels);
                                if (dp.Text.Length > 0) parts.Add(dp.Text);
                                row.Images.AddRange(dp.Images);
                            }
                            row.Cells.Add(string.Join("\n", parts));
                        }
                        row.Text = string.Join(" ", row.Cells.Where(c => c.Length > 0));
                        list.Add(row);
                    }
                }
            }
        }
        return list;
    }

    static DocPara ReadPara(XElement p, ZipArchive zip, Dictionary<string, string> rels) {
        DocPara d = new DocPara();
        XElement ppr = p.Element(W + "pPr");
        if (ppr != null) {
            d.Numbered = ppr.Element(W + "numPr") != null;
            XElement st = ppr.Element(W + "pStyle");
            string style = st != null ? ((string)st.Attribute(W + "val") ?? "") : "";
            if (style.StartsWith("Heading", StringComparison.OrdinalIgnoreCase) || style.Equals("Title", StringComparison.OrdinalIgnoreCase)) d.Heading = true;
            if (style.IndexOf("ListNumber", StringComparison.OrdinalIgnoreCase) >= 0) d.Numbered = true;
        }
        StringBuilder text = new StringBuilder(), emph = new StringBuilder();
        int runs = 0, emphRuns = 0, boldRuns = 0;
        foreach (XElement r in p.Descendants(W + "r")) {
            StringBuilder rt = new StringBuilder();
            foreach (XElement c in r.Elements()) {
                if (c.Name == W + "t") rt.Append(c.Value);
                else if (c.Name == W + "tab") rt.Append(' ');
                else if (c.Name == W + "br" || c.Name == W + "cr") rt.Append('\n');
            }
            string s = rt.ToString();
            if (s.Trim().Length > 0) {
                runs++;
                XElement rpr = r.Element(W + "rPr");
                bool bold = false, emphasis = false;
                if (rpr != null) {
                    XElement b = rpr.Element(W + "b");
                    bold = b != null && (string)b.Attribute(W + "val") != "0" && (string)b.Attribute(W + "val") != "false";
                    XElement col = rpr.Element(W + "color");
                    string cv = col != null ? ((string)col.Attribute(W + "val") ?? "auto") : "auto";
                    bool coloured = cv != "auto" && cv != "000000";
                    bool lit = rpr.Element(W + "highlight") != null || (rpr.Element(W + "shd") != null && (string)rpr.Element(W + "shd").Attribute(W + "fill") != "auto");
                    bool under = rpr.Element(W + "u") != null && (string)rpr.Element(W + "u").Attribute(W + "val") != "none";
                    emphasis = bold || coloured || lit || under;
                }
                if (bold) boldRuns++;
                if (emphasis) { emphRuns++; emph.Append(s); } else emph.Append('\u0001');
            }
            text.Append(s);
            foreach (XElement blip in r.Descendants(A + "blip")) AddImage(d, (string)blip.Attribute(R + "embed"), zip, rels);
            foreach (XElement im in r.Descendants(V + "imagedata")) AddImage(d, (string)im.Attribute(R + "id"), zip, rels);
        }
        d.Text = Regex.Replace(text.ToString().Replace('\u00A0', ' '), @"[ \t]+", " ").Trim();
        d.Bold = runs > 0 && boldRuns == runs;
        if (emphRuns > 0 && emphRuns < runs) {
            // The longest stretch of emphasised text (an answer in bold after the question, say).
            string best = "";
            foreach (string part in emph.ToString().Split('\u0001')) if (part.Trim().Length > best.Length) best = part.Trim();
            d.Emphasis = best;
        }
        return d;
    }

    static void AddImage(DocPara d, string rid, ZipArchive zip, Dictionary<string, string> rels) {
        string target;
        if (rid == null || !rels.TryGetValue(rid, out target)) return;
        string name = target.StartsWith("/") ? target.TrimStart('/') : "word/" + target;
        name = name.Replace("word/../", "");
        ZipArchiveEntry e = zip.GetEntry(name);
        if (e == null) return;
        string ext = Path.GetExtension(name).ToLowerInvariant();
        if (ext != ".png" && ext != ".jpg" && ext != ".jpeg" && ext != ".gif" && ext != ".bmp") return;
        using (Stream s = e.Open())
        using (MemoryStream ms = new MemoryStream()) { s.CopyTo(ms); d.Images.Add(new KeyValuePair<byte[], string>(ms.ToArray(), ext)); }
    }

    static int WordNumber(string w) {
        int n;
        if (int.TryParse(w, out n)) return n;
        string[] words = { "one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten" };
        int i = Array.IndexOf(words, (w ?? "").ToLowerInvariant());
        return i >= 0 ? i + 1 : 0;
    }

    static bool IsRoundHeading(DocPara p, DocPara next, bool haveItems) {
        if (p.Numbered || p.Cells != null) return false;
        Match m = RoundRx.Match(p.Text);
        if (m.Success && p.Text.Length <= 80 && (m.Groups[2].Success || m.Groups[3].Value.Length < 60)) {
            // "Round 2: Music", "Part One", "Category - Films". Not "Round which planet ...?"
            if (m.Groups[2].Success && m.Groups[2].Value.Length > 0) return true;
            if (!p.Text.TrimEnd().EndsWith("?")) return true;
        }
        if (p.Text.EndsWith("?") || p.Text.Length > 60) return false;
        if (p.Heading) return true;
        // A short line in bold with numbered questions after it.
        bool nextIsItem = next != null && (next.Numbered || NumRx.IsMatch(next.Text) || (next.Cells != null));
        return p.Bold && nextIsItem && (haveItems || p.Text.Length > 0);
    }

    static string StripPrefix(string t) {
        Match m = RoundRx.Match(t);
        if (m.Success) {
            string rest = m.Groups[3].Value.Trim();
            return rest;
        }
        return t.Trim();
    }

    /// <summary>Reads a quiz from its paragraphs: a title, rounds and numbered questions, with answers if they are there.</summary>
    public static ImportResult Parse(List<DocPara> paras, string fallbackTitle) {
        ImportResult res = new ImportResult();
        Quiz quiz = new Quiz();
        res.Quiz = quiz;
        Round round = null;
        Question last = null;
        List<KeyValuePair<byte[], string>> waiting = new List<KeyValuePair<byte[], string>>();
        bool haveItems = false;
        string title = null;
        Question fromTop = null;   // the first question, when it got a picture from above it
        List<DocPara> ps = paras.Where(p => p.Text.Length > 0 || p.Images.Count > 0).ToList();
        Func<Round> cur = () => {
            if (round == null) { round = new Round(); quiz.Rounds.Add(round); }
            return round;
        };
        Action<Question, List<KeyValuePair<byte[], string>>> givePicture = (q, imgs) => {
            if (imgs.Count == 0 || q.HasPicture) return;
            try { q.Picture = Store.AddPicture(imgs[0].Key, imgs[0].Value); res.Pictures++; } catch { }
        };

        for (int i = 0; i < ps.Count; i++) {
            DocPara p = ps[i];
            DocPara next = i + 1 < ps.Count ? ps[i + 1] : null;

            // A table row: number | question | answer, or question | answer
            if (p.Cells != null && p.Cells.Count >= 2) {
                List<string> c = p.Cells.Select(x => x.Trim()).ToList();
                string lower = string.Join(" ", c).ToLowerInvariant();
                if (lower.Contains("question") && (lower.Contains("answer") || c.Count == 2) && c.All(x => x.Length < 20)) continue;   // a header row
                int k = 0;
                int dummy;
                if (int.TryParse(c[0].TrimEnd('.', ')'), out dummy)) k = 1;
                if (k >= c.Count) continue;
                string qt = c[k], at = k + 1 < c.Count ? c[k + 1] : "";
                if (qt.Length == 0 && at.Length == 0 && p.Images.Count == 0) continue;
                Question tq = new Question { Text = qt, Answer = at };
                cur().Questions.Add(tq);
                givePicture(tq, p.Images);
                last = tq; haveItems = true;
                continue;
            }

            string t = p.Text;
            if (t.Length == 0) {
                // A picture on its own: for the question before it if that has none yet, else for the next one.
                // A picture before the first question (a logo or clip art by the title) is left out.
                if (last != null && !last.HasPicture) givePicture(last, p.Images);
                else if (waitingNext(ps, i)) waiting.AddRange(p.Images);
                continue;
            }

            if (IsRoundHeading(p, next, haveItems)) {
                Match m = RoundRx.Match(t);
                round = new Round { Name = m.Success ? StripPrefix(t) : t.Trim().TrimEnd(':') };
                quiz.Rounds.Add(round);
                last = null;
                continue;
            }

            Match num = NumRx.Match(t);
            if (p.Numbered || num.Success) {
                string qt = p.Numbered && !num.Success ? t : num.Groups[2].Value.Trim();
                if (p.Numbered && num.Success && num.Groups[2].Value.Trim().Length == 0) qt = t;
                Question q = new Question();
                Match ia = InlineAnsRx.Match(qt);
                if (ia.Success && ia.Groups[1].Value.Trim().Length > 0) { q.Text = ia.Groups[1].Value.Trim().TrimEnd('(', '[', '-', ' '); q.Answer = ia.Groups[2].Value.Trim(); }
                else q.Text = qt;
                q.Tag = p.Emphasis;
                cur().Questions.Add(q);
                if (p.Images.Count > 0) givePicture(q, p.Images);
                else if (waiting.Count > 0) { if (!haveItems) fromTop = q; givePicture(q, waiting); }
                waiting.Clear();
                last = q; haveItems = true;
                continue;
            }

            Match an = AnsRx.Match(t);
            if (an.Success && last != null && last.NoAnswer) { last.Answer = an.Groups[1].Value.Trim(); continue; }

            if (!haveItems && quiz.Rounds.Count == 0) {
                if (title == null) title = t;
                continue;   // the title, or instructions before the first question
            }
            if (last != null) {
                // A second line of the question (choices a, b, c ...) or of its answer.
                if (last.NoAnswer) last.Text = (last.Text + "\n" + t).Trim();
                else last.Answer = (last.Answer + "\n" + t).Trim();
                if (p.Images.Count > 0) givePicture(last, p.Images);
            }
        }

        // A picture above the first question that is the round's only picture is a decoration (clip art by the title), not a question's.
        if (fromTop != null) {
            foreach (Round r in quiz.Rounds)
                if (r.Questions.Contains(fromTop) && r.Questions.Count(x => x.HasPicture) == 1 && r.Questions.Count > 1) { fromTop.Picture = null; res.Pictures--; }
        }
        // Rounds that ended up empty (a heading with no questions after it) are dropped.
        foreach (Round r in quiz.Rounds.Where(r => r.Questions.Count == 0).ToList()) quiz.Rounds.Remove(r);
        string clean = Regex.Replace(fallbackTitle ?? "", @"\s*[\(\[]?\s*(questions?|answers?|answer sheet)\s*[\)\]]?\s*$", "", RegexOptions.IgnoreCase).Trim();
        quiz.Title = clean.Length > 0 ? clean : (title ?? "Imported quiz");
        if (title != null && clean.Length == 0) quiz.Title = title;
        foreach (Round r in quiz.Rounds) foreach (Question q in r.Questions) if (!q.NoAnswer) res.Answers++;
        quiz.Track();
        return res;
    }

    static bool waitingNext(List<DocPara> ps, int i) {
        // True when the picture sits just before a numbered question with no picture of its own.
        if (i + 1 >= ps.Count) return false;
        DocPara n = ps[i + 1];
        return (n.Numbered || NumRx.IsMatch(n.Text)) && n.Images.Count == 0;
    }

    /// <summary>Puts the answers from an answers file onto the questions, matched round by round and number by number.</summary>
    public static void MergeAnswers(ImportResult into, ImportResult answers) {
        List<Round> qr = into.Quiz.Rounds.ToList(), ar = answers.Quiz.Rounds.ToList();
        List<KeyValuePair<Question, Question>> pairs = new List<KeyValuePair<Question, Question>>();
        int qTotal = into.Quiz.QuestionCount, aTotal = answers.Quiz.QuestionCount;
        if (qr.Count == ar.Count && qr.Zip(ar, (a, b) => a.Questions.Count == b.Questions.Count).All(x => x)) {
            for (int i = 0; i < qr.Count; i++)
                for (int j = 0; j < qr[i].Questions.Count; j++) pairs.Add(new KeyValuePair<Question, Question>(qr[i].Questions[j], ar[i].Questions[j]));
        } else {
            List<Question> qa = qr.SelectMany(r => r.Questions).ToList(), aa = ar.SelectMany(r => r.Questions).ToList();
            for (int i = 0; i < Math.Min(qa.Count, aa.Count); i++) pairs.Add(new KeyValuePair<Question, Question>(qa[i], aa[i]));
            if (qTotal != aTotal) into.Notes.Add("The questions file has " + qTotal + " questions and the answers file " + aTotal + ": check the answers line up.");
        }
        foreach (var pr in pairs) {
            Question q = pr.Key, a = pr.Value;
            if (!q.NoAnswer) continue;
            string ans = AnswerFrom(q.Text, a);
            if (!string.IsNullOrWhiteSpace(ans)) q.Answer = ans;
            if (!q.HasPicture && a.HasPicture) q.Picture = a.Picture;
        }
        into.Answers = into.Quiz.Rounds.Sum(r => r.Questions.Count(q => !q.NoAnswer));
        // Round names from the answers file when the questions file has none.
        if (qr.Count == ar.Count) for (int i = 0; i < qr.Count; i++) if (qr[i].Name.Length == 0 && ar[i].Name.Length > 0) qr[i].Name = ar[i].Name;
    }

    static string AnswerFrom(string question, Question a) {
        if (!a.NoAnswer) return a.Answer;                          // "Answer: ..." in the answers file
        string text = a.Text.Trim();
        string em = a.Tag as string;
        if (!string.IsNullOrEmpty(em) && em.Length < text.Length) return em.Trim();   // the answer in bold or colour after the question
        string q = question.Trim();
        if (q.Length > 0) {
            if (text.StartsWith(q, StringComparison.OrdinalIgnoreCase)) return Clean(text.Substring(q.Length));
            string nq = Store.Normal(q), nt = Store.Normal(text);
            if (nq.Length > 0 && nt.StartsWith(nq)) {
                int at = text.LastIndexOf('?');
                if (at >= 0 && at < text.Length - 1) return Clean(text.Substring(at + 1));
            }
        }
        if (text.Contains("\n")) {
            // Question on one line, answer on the next.
            string[] lines = text.Split('\n');
            if (q.Length > 0 && Store.Normal(lines[0]) == Store.Normal(q)) return Clean(string.Join("\n", lines.Skip(1)));
        }
        foreach (string sep in new[] { " = ", " \u2013 ", " - ", ": " }) {
            int at = text.LastIndexOf(sep, StringComparison.Ordinal);
            if (at > 0 && q.Length > 0 && Store.Normal(text.Substring(0, at)).StartsWith(Store.Normal(q).Substring(0, Math.Min(12, Store.Normal(q).Length))))
                return Clean(text.Substring(at + sep.Length));
        }
        return text;
    }

    static string Clean(string s) {
        s = s.Trim();
        s = Regex.Replace(s, @"^[\?\s:\-\u2013\u2014=\(\[]+", "");
        s = Regex.Replace(s, @"^(?:answer|ans|a)\s*[:\-\u2013\u2014]\s*", "", RegexOptions.IgnoreCase);
        s = s.TrimEnd(')', ']').Trim();
        return s;
    }
}

// ---------------------------------------------------------------------------
//  Casting quiz night to a Chromecast: a small web server on this PC that the
//  TV loads (the slide as a picture, plus the sound clips), and a Chromecast
//  client that tells the TV to open it (through the DashCast receiver app).
// ---------------------------------------------------------------------------
public static class CastServer {
    static System.Net.Sockets.TcpListener listener;
    static readonly object gate = new object();
    static byte[] slide = new byte[0];
    static int version;
    static string soundJson = "null";
    public static int Port;
    public static string Page = "";
    public static string LastError;
    public static int Requests;

    public static bool Running { get { return listener != null; } }

    /// <summary>Starts listening on the first free port from 8754. Returns the port.</summary>
    public static int Start() {
        if (listener != null) return Port;
        for (int p = 8754; p < 8800; p++) {
            try {
                System.Net.Sockets.TcpListener l = new System.Net.Sockets.TcpListener(System.Net.IPAddress.Any, p);
                l.Start();
                listener = l; Port = p;
                System.Threading.Thread t = new System.Threading.Thread(Loop);
                t.IsBackground = true; t.Start();
                return p;
            } catch (System.Net.Sockets.SocketException) { }
        }
        throw new InvalidOperationException("No free network port was found for casting.");
    }

    public static void Stop() {
        System.Net.Sockets.TcpListener l = listener;
        listener = null;
        if (l != null) try { l.Stop(); } catch { }
    }

    public static void SetSlide(byte[] jpeg) { lock (gate) { slide = jpeg; version++; } }
    /// <summary>The clip to play on the TV (json: {"url","start","len","id"}), or "null" for silence.</summary>
    public static void SetSound(string json) { lock (gate) { soundJson = string.IsNullOrEmpty(json) ? "null" : json; } }

    static void Loop() {
        while (true) {
            System.Net.Sockets.TcpListener l = listener;
            if (l == null) return;
            System.Net.Sockets.TcpClient c;
            try { c = l.AcceptTcpClient(); } catch { return; }
            System.Threading.ThreadPool.QueueUserWorkItem(o => { try { Serve((System.Net.Sockets.TcpClient)o); } catch (Exception e) { LastError = e.Message; } }, c);
        }
    }

    static void Serve(System.Net.Sockets.TcpClient c) {
        using (c) {
            c.ReceiveTimeout = 10000; c.SendTimeout = 30000;
            System.Net.Sockets.NetworkStream ns = c.GetStream();
            // Read the request head.
            StringBuilder head = new StringBuilder();
            byte[] one = new byte[1];
            while (head.Length < 16384) {
                int n = ns.Read(one, 0, 1);
                if (n <= 0) return;
                head.Append((char)one[0]);
                if (head.Length >= 4 && head.ToString(head.Length - 4, 4) == "\r\n\r\n") break;
            }
            string[] lines = head.ToString().Split(new[] { "\r\n" }, StringSplitOptions.None);
            string[] first = lines[0].Split(' ');
            if (first.Length < 2) return;
            string path = Uri.UnescapeDataString(first[1].Split('?')[0]);
            string range = null;
            foreach (string h in lines) if (h.StartsWith("Range:", StringComparison.OrdinalIgnoreCase)) range = h.Substring(6).Trim();
            System.Threading.Interlocked.Increment(ref Requests);

            if (path == "/" || path == "/index.html") { Send(ns, 200, "text/html; charset=utf-8", Encoding.UTF8.GetBytes(Page)); return; }
            if (path == "/state") {
                string json;
                lock (gate) json = "{\"v\":" + version + ",\"sound\":" + soundJson + "}";
                Send(ns, 200, "application/json", Encoding.UTF8.GetBytes(json)); return;
            }
            if (path.StartsWith("/slide")) { byte[] b; lock (gate) b = slide; Send(ns, 200, "image/jpeg", b); return; }
            if (path.StartsWith("/sound/")) {
                string name = Path.GetFileName(path.Substring(7));
                string file = Store.SoundDir == null ? null : Path.Combine(Store.SoundDir, name);
                if (file == null || !File.Exists(file)) { Send(ns, 404, "text/plain", Encoding.UTF8.GetBytes("not found")); return; }
                SendFile(ns, file, range); return;
            }
            Send(ns, 404, "text/plain", Encoding.UTF8.GetBytes("not found"));
        }
    }

    static string Mime(string file) {
        switch (Path.GetExtension(file).ToLowerInvariant()) {
            case ".mp3": return "audio/mpeg";
            case ".m4a": case ".aac": return "audio/mp4";
            case ".wav": return "audio/wav";
            case ".flac": return "audio/flac";
            case ".wma": return "audio/x-ms-wma";
            case ".mp4": case ".m4v": return "video/mp4";
            case ".webm": return "video/webm";
            case ".mkv": return "video/x-matroska";
            case ".mov": return "video/quicktime";
            case ".avi": return "video/x-msvideo";
            case ".wmv": return "video/x-ms-wmv";
        }
        return "application/octet-stream";
    }

    static void Send(System.Net.Sockets.NetworkStream ns, int code, string type, byte[] body) {
        string status = code == 200 ? "200 OK" : code == 206 ? "206 Partial Content" : "404 Not Found";
        string h = "HTTP/1.1 " + status + "\r\nContent-Type: " + type + "\r\nContent-Length: " + body.Length +
                   "\r\nCache-Control: no-store\r\nAccess-Control-Allow-Origin: *\r\nConnection: close\r\n\r\n";
        byte[] hb = Encoding.ASCII.GetBytes(h);
        ns.Write(hb, 0, hb.Length);
        ns.Write(body, 0, body.Length);
    }

    static void SendFile(System.Net.Sockets.NetworkStream ns, string file, string range) {
        using (FileStream fs = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite)) {
            long len = fs.Length, from = 0, to = len - 1;
            bool partial = false;
            if (range != null && range.StartsWith("bytes=")) {
                string[] p = range.Substring(6).Split(',')[0].Split('-');
                long a, b;
                if (p[0].Length > 0 && long.TryParse(p[0], out a)) { from = Math.Min(a, len - 1); partial = true; }
                if (p.Length > 1 && p[1].Length > 0 && long.TryParse(p[1], out b)) { to = Math.Min(b, len - 1); partial = true; }
                if (p[0].Length == 0 && p.Length > 1 && long.TryParse(p[1], out b)) { from = Math.Max(0, len - b); to = len - 1; }
            }
            long count = to - from + 1;
            string h = "HTTP/1.1 " + (partial ? "206 Partial Content" : "200 OK") + "\r\nContent-Type: " + Mime(file) +
                       "\r\nAccept-Ranges: bytes\r\nContent-Length: " + count +
                       (partial ? "\r\nContent-Range: bytes " + from + "-" + to + "/" + len : "") +
                       "\r\nAccess-Control-Allow-Origin: *\r\nConnection: close\r\n\r\n";
            byte[] hb = Encoding.ASCII.GetBytes(h);
            ns.Write(hb, 0, hb.Length);
            fs.Seek(from, SeekOrigin.Begin);
            byte[] buf = new byte[65536];
            while (count > 0) {
                int n = fs.Read(buf, 0, (int)Math.Min(buf.Length, count));
                if (n <= 0) break;
                ns.Write(buf, 0, n);
                count -= n;
            }
        }
    }

    /// <summary>This PC's address as the given device would reach it (the one on the same network).</summary>
    public static string LocalAddressFor(string deviceIp) {
        System.Net.IPAddress dev;
        System.Net.IPAddress.TryParse(deviceIp ?? "", out dev);
        string fallback = null;
        foreach (System.Net.NetworkInformation.NetworkInterface ni in System.Net.NetworkInformation.NetworkInterface.GetAllNetworkInterfaces()) {
            if (ni.OperationalStatus != System.Net.NetworkInformation.OperationalStatus.Up) continue;
            if (ni.NetworkInterfaceType == System.Net.NetworkInformation.NetworkInterfaceType.Loopback) continue;
            foreach (System.Net.NetworkInformation.UnicastIPAddressInformation ua in ni.GetIPProperties().UnicastAddresses) {
                if (ua.Address.AddressFamily != System.Net.Sockets.AddressFamily.InterNetwork) continue;
                // With no match, the one with a gateway (the home network), not a virtual adapter.
                bool gw = ni.GetIPProperties().GatewayAddresses.Any(g => g.Address.AddressFamily == System.Net.Sockets.AddressFamily.InterNetwork && !g.Address.Equals(System.Net.IPAddress.Any));
                if (fallback == null && gw) fallback = ua.Address.ToString();
                if (dev == null || ua.IPv4Mask == null) continue;
                byte[] a = ua.Address.GetAddressBytes(), m = ua.IPv4Mask.GetAddressBytes(), d = dev.GetAddressBytes();
                bool same = true;
                for (int i = 0; i < 4; i++) if ((a[i] & m[i]) != (d[i] & m[i])) same = false;
                if (same) return ua.Address.ToString();
            }
        }
        return fallback ?? "127.0.0.1";
    }
}

public class CastDevice {
    public string Name { get; set; }
    public string Address { get; set; }
    public int Port { get; set; }
    public string Model { get; set; }
    public override string ToString() { return Name; }
}

public static class CastClient {
    public const string DashCastApp = "84912283";
    public const string DashCastNs = "urn:x-cast:com.madmod.dashcast";
    const string ConnNs = "urn:x-cast:com.google.cast.tp.connection";
    const string HeartNs = "urn:x-cast:com.google.cast.tp.heartbeat";
    const string RecvNs = "urn:x-cast:com.google.cast.receiver";

    static System.Net.Security.SslStream ssl;
    static System.Net.Sockets.TcpClient tcp;
    static readonly object writeLock = new object();
    static int requestId = 1;
    static string appSession, appTransport;
    static System.Threading.Timer heart;
    public static string Status = "";

    public static List<CastDevice> Found;
    public static bool Searching;
    /// <summary>Looks for Chromecasts in the background; Found is filled (and Searching cleared) when done.</summary>
    public static void BeginDiscover(int ms) {
        Searching = true; Found = null;
        System.Threading.Thread t = new System.Threading.Thread(() => {
            List<CastDevice> r;
            try { r = Discover(ms); } catch { r = new List<CastDevice>(); }
            Found = r; Searching = false;
        });
        t.IsBackground = true; t.Start();
    }

    // ---- Finding Chromecasts (mDNS, _googlecast._tcp) ----
    public static List<CastDevice> Discover(int ms) {
        Dictionary<string, CastDevice> found = new Dictionary<string, CastDevice>();
        Dictionary<string, string> hostIp = new Dictionary<string, string>();
        Dictionary<string, string> instHost = new Dictionary<string, string>();
        Dictionary<string, int> instPort = new Dictionary<string, int>();
        Dictionary<string, Dictionary<string, string>> instTxt = new Dictionary<string, Dictionary<string, string>>();
        List<System.Net.Sockets.UdpClient> sockets = new List<System.Net.Sockets.UdpClient>();
        // One query from each network the PC is on.
        foreach (System.Net.NetworkInformation.NetworkInterface ni in System.Net.NetworkInformation.NetworkInterface.GetAllNetworkInterfaces()) {
            if (ni.OperationalStatus != System.Net.NetworkInformation.OperationalStatus.Up || ni.NetworkInterfaceType == System.Net.NetworkInformation.NetworkInterfaceType.Loopback) continue;
            foreach (System.Net.NetworkInformation.UnicastIPAddressInformation ua in ni.GetIPProperties().UnicastAddresses) {
                if (ua.Address.AddressFamily != System.Net.Sockets.AddressFamily.InterNetwork) continue;
                try {
                    System.Net.Sockets.UdpClient u = new System.Net.Sockets.UdpClient(new System.Net.IPEndPoint(ua.Address, 0));
                    u.Client.ReceiveTimeout = 200;
                    byte[] q = Query("_googlecast._tcp.local");
                    u.Send(q, q.Length, new System.Net.IPEndPoint(System.Net.IPAddress.Parse("224.0.0.251"), 5353));
                    sockets.Add(u);
                } catch { }
            }
        }
        DateTime end = DateTime.Now.AddMilliseconds(ms);
        while (DateTime.Now < end && sockets.Count > 0) {
            foreach (System.Net.Sockets.UdpClient u in sockets) {
                try {
                    if (u.Available == 0) continue;
                    System.Net.IPEndPoint from = new System.Net.IPEndPoint(System.Net.IPAddress.Any, 0);
                    byte[] b = u.Receive(ref from);
                    Parse(b, from.Address.ToString(), hostIp, instHost, instPort, instTxt);
                } catch { }
            }
            System.Threading.Thread.Sleep(30);
        }
        foreach (System.Net.Sockets.UdpClient u in sockets) try { u.Close(); } catch { }
        foreach (KeyValuePair<string, string> kv in instHost) {
            string inst = kv.Key, ip;
            if (!hostIp.TryGetValue(kv.Value.ToLowerInvariant(), out ip)) { if (!hostIp.TryGetValue("from:" + inst, out ip)) continue; }
            Dictionary<string, string> t;
            instTxt.TryGetValue(inst, out t);
            string fn = t != null && t.ContainsKey("fn") ? t["fn"] : inst.Split('.')[0];
            string md = t != null && t.ContainsKey("md") ? t["md"] : "";
            int port = instPort.ContainsKey(inst) ? instPort[inst] : 8009;
            if (!found.ContainsKey(ip + ":" + port)) found[ip + ":" + port] = new CastDevice { Name = fn, Address = ip, Port = port, Model = md };
        }
        return found.Values.OrderBy(d => d.Name).ToList();
    }

    static byte[] Query(string name) {
        List<byte> b = new List<byte> { 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0 };
        foreach (string part in name.Split('.')) { b.Add((byte)part.Length); b.AddRange(Encoding.ASCII.GetBytes(part)); }
        b.Add(0); b.Add(0); b.Add(12); b.Add(0); b.Add(1);   // PTR, IN
        return b.ToArray();
    }

    static string ReadName(byte[] b, ref int pos) {
        StringBuilder s = new StringBuilder();
        int p = pos; bool jumped = false; int guard = 0;
        while (p < b.Length && guard++ < 64) {
            int len = b[p];
            if (len == 0) { p++; break; }
            if ((len & 0xC0) == 0xC0) {
                int ptr = ((len & 0x3F) << 8) | b[p + 1];
                if (!jumped) pos = p + 2;
                jumped = true; p = ptr; continue;
            }
            if (s.Length > 0) s.Append('.');
            s.Append(Encoding.UTF8.GetString(b, p + 1, len));
            p += len + 1;
        }
        if (!jumped) pos = p;
        return s.ToString();
    }

    static void Parse(byte[] b, string fromIp, Dictionary<string, string> hostIp, Dictionary<string, string> instHost,
                      Dictionary<string, int> instPort, Dictionary<string, Dictionary<string, string>> instTxt) {
        if (b.Length < 12) return;
        int qd = (b[4] << 8) | b[5], an = (b[6] << 8) | b[7], ns = (b[8] << 8) | b[9], ar = (b[10] << 8) | b[11];
        int pos = 12;
        for (int i = 0; i < qd; i++) { ReadName(b, ref pos); pos += 4; }
        for (int i = 0; i < an + ns + ar && pos < b.Length; i++) {
            string name = ReadName(b, ref pos);
            if (pos + 10 > b.Length) return;
            int type = (b[pos] << 8) | b[pos + 1];
            int rdlen = (b[pos + 8] << 8) | b[pos + 9];
            int rd = pos + 10;
            if (rd + rdlen > b.Length) return;
            if (type == 12) {          // PTR: service -> instance
                int p2 = rd; string inst = ReadName(b, ref p2);
                if (name.ToLowerInvariant().StartsWith("_googlecast") && !instHost.ContainsKey(inst)) { instHost[inst] = ""; hostIp["from:" + inst] = fromIp; }
            } else if (type == 33) {   // SRV
                int p2 = rd + 6; string target = ReadName(b, ref p2);
                instHost[name] = target; instPort[name] = (b[rd + 4] << 8) | b[rd + 5];
                if (!hostIp.ContainsKey("from:" + name)) hostIp["from:" + name] = fromIp;
            } else if (type == 16) {   // TXT
                Dictionary<string, string> t = new Dictionary<string, string>();
                int p2 = rd;
                while (p2 < rd + rdlen) {
                    int l = b[p2];
                    string kv = Encoding.UTF8.GetString(b, p2 + 1, Math.Min(l, rd + rdlen - p2 - 1));
                    int eq = kv.IndexOf('=');
                    if (eq > 0) t[kv.Substring(0, eq)] = kv.Substring(eq + 1);
                    p2 += l + 1;
                }
                instTxt[name] = t;
            } else if (type == 1 && rdlen == 4) {   // A
                hostIp[name.ToLowerInvariant()] = b[rd] + "." + b[rd + 1] + "." + b[rd + 2] + "." + b[rd + 3];
            }
            pos = rd + rdlen;
        }
    }

    // ---- The Cast channel (TLS on port 8009, length-prefixed protobuf CastMessage) ----
    static void Varint(List<byte> o, ulong v) { while (v >= 0x80) { o.Add((byte)(v | 0x80)); v >>= 7; } o.Add((byte)v); }
    static void Field(List<byte> o, int no, string s) { byte[] b = Encoding.UTF8.GetBytes(s); Varint(o, (ulong)((no << 3) | 2)); Varint(o, (ulong)b.Length); o.AddRange(b); }

    static void Send(string source, string dest, string ns, string json) {
        List<byte> m = new List<byte>();
        Varint(m, (1 << 3) | 0); Varint(m, 0);          // protocol_version CASTV2_1_0
        Field(m, 2, source); Field(m, 3, dest); Field(m, 4, ns);
        Varint(m, (5 << 3) | 0); Varint(m, 0);          // payload_type STRING
        Field(m, 6, json);
        byte[] body = m.ToArray();
        byte[] len = { (byte)(body.Length >> 24), (byte)(body.Length >> 16), (byte)(body.Length >> 8), (byte)body.Length };
        lock (writeLock) { ssl.Write(len); ssl.Write(body); ssl.Flush(); }
    }

    static bool ReadExact(byte[] buf, int n) {
        int got = 0;
        while (got < n) { int r = ssl.Read(buf, got, n - got); if (r <= 0) return false; got += r; }
        return true;
    }

    /// <summary>Reads one message: (namespace, source, payload json), or null when the connection ended.</summary>
    static string[] Read() {
        byte[] lb = new byte[4];
        if (!ReadExact(lb, 4)) return null;
        int len = (lb[0] << 24) | (lb[1] << 16) | (lb[2] << 8) | lb[3];
        if (len <= 0 || len > 1 << 20) return null;
        byte[] b = new byte[len];
        if (!ReadExact(b, len)) return null;
        string src = "", ns = "", payload = "";
        int p = 0;
        while (p < b.Length) {
            ulong key = 0; int shift = 0;
            while (true) { byte x = b[p++]; key |= (ulong)(x & 0x7F) << shift; if ((x & 0x80) == 0) break; shift += 7; }
            int no = (int)(key >> 3), wt = (int)(key & 7);
            if (wt == 0) { while ((b[p++] & 0x80) != 0) { } continue; }
            if (wt != 2) break;
            ulong l = 0; shift = 0;
            while (true) { byte x = b[p++]; l |= (ulong)(x & 0x7F) << shift; if ((x & 0x80) == 0) break; shift += 7; }
            string s = Encoding.UTF8.GetString(b, p, (int)l);
            p += (int)l;
            if (no == 2) src = s; else if (no == 4) ns = s; else if (no == 6) payload = s;
        }
        return new[] { ns, src, payload };
    }

    /// <summary>Opens the URL on the Chromecast (full screen, through DashCast). Throws with a plain message on failure.</summary>
    public static void Cast(string ip, int port, string url) {
        Close();
        Status = "Connecting";
        tcp = new System.Net.Sockets.TcpClient();
        IAsyncResult ar = tcp.BeginConnect(ip, port, null, null);
        if (!ar.AsyncWaitHandle.WaitOne(5000)) { Close(); throw new InvalidOperationException("The Chromecast at " + ip + " didn't answer."); }
        tcp.EndConnect(ar);
        ssl = new System.Net.Security.SslStream(tcp.GetStream(), false, (s, c, ch, e) => true);
        ssl.AuthenticateAsClient(ip);
        ssl.ReadTimeout = 10000;
        Send("sender-0", "receiver-0", ConnNs, "{\"type\":\"CONNECT\"}");
        Send("sender-0", "receiver-0", RecvNs, "{\"type\":\"LAUNCH\",\"appId\":\"" + DashCastApp + "\",\"requestId\":" + (requestId++) + "}");
        // Wait for the receiver to say the app is running, and get its transport id.
        DateTime end = DateTime.Now.AddSeconds(20);
        appTransport = null;
        while (DateTime.Now < end && appTransport == null) {
            string[] m = Read();
            if (m == null) break;
            if (m[0] == HeartNs && m[2].Contains("\"PING\"")) { Send("sender-0", "receiver-0", HeartNs, "{\"type\":\"PONG\"}"); continue; }
            if (m[0] != RecvNs) continue;
            if (m[2].Contains("LAUNCH_ERROR")) { Close(); throw new InvalidOperationException("The Chromecast wouldn't start the page viewer (DashCast): " + m[2]); }
            // The app's entry holds a list of namespaces ({...} inside it), so it is found by its appId,
            // and only used once DashCast has said it is listening (its namespace is listed): a message
            // sent before then is dropped and the TV just shows "Waiting for address".
            if (!Regex.IsMatch(m[2], "\"appId\"\\s*:\\s*\"" + DashCastApp + "\"")) continue;
            if (!m[2].Contains(DashCastNs)) continue;
            Match t = Regex.Match(m[2], "\"transportId\"\\s*:\\s*\"([^\"]+)\"");
            Match sid = Regex.Match(m[2], "\"sessionId\"\\s*:\\s*\"([^\"]+)\"");
            if (t.Success) { appTransport = t.Groups[1].Value; appSession = sid.Success ? sid.Groups[1].Value : null; }
        }
        if (appTransport == null) { Close(); throw new InvalidOperationException("The Chromecast didn't start the page viewer in time."); }
        Send("sender-0", appTransport, ConnNs, "{\"type\":\"CONNECT\"}");
        System.Threading.Thread.Sleep(500);
        Send("sender-0", appTransport, DashCastNs, "{\"url\":\"" + url.Replace("\"", "") + "\",\"force\":true,\"reload\":false,\"reload_time\":0}");
        Status = "Casting";
        // Keep the connection alive (answer pings, send our own) until Close().
        ssl.ReadTimeout = System.Threading.Timeout.Infinite;
        System.Threading.Thread rt = new System.Threading.Thread(() => {
            try {
                while (ssl != null) {
                    string[] m = Read();
                    if (m == null) break;
                    if (m[0] == HeartNs && m[2].Contains("\"PING\"")) Send("sender-0", "receiver-0", HeartNs, "{\"type\":\"PONG\"}");
                }
            } catch { }
            Status = "Disconnected";
        });
        rt.IsBackground = true; rt.Start();
        heart = new System.Threading.Timer(o => { try { Send("sender-0", "receiver-0", HeartNs, "{\"type\":\"PING\"}"); } catch { } }, null, 5000, 5000);
    }

    /// <summary>Stops the page on the TV (back to its usual screen) and closes the connection.</summary>
    public static void StopCasting() {
        try {
            if (ssl != null && appSession != null)
                Send("sender-0", "receiver-0", RecvNs, "{\"type\":\"STOP\",\"sessionId\":\"" + appSession + "\",\"requestId\":" + (requestId++) + "}");
        } catch { }
        Close();
    }

    public static void Close() {
        if (heart != null) { heart.Dispose(); heart = null; }
        System.Net.Security.SslStream s = ssl; ssl = null;
        if (s != null) try { s.Close(); } catch { }
        if (tcp != null) try { tcp.Close(); } catch { }
        tcp = null;
        Status = "";
    }
}
}
'@
}
#endregion CORE

$script:QuizDir = Join-Path $script:DataDir 'quizzes'
$script:PictureDir = Join-Path $script:DataDir 'pictures'
foreach ($d in $script:QuizDir, $script:PictureDir) { if (-not (Test-Path -LiteralPath $d)) { New-Item -ItemType Directory -Path $d -Force | Out-Null } }
[QuizMakerCore.Store]::QuizDir = $script:QuizDir
[QuizMakerCore.Store]::PictureDir = $script:PictureDir
[QuizMakerCore.Store]::SoundDir = Join-Path $script:DataDir 'sounds'

# ---------------------------------------------------------------------------
#  Help
# ---------------------------------------------------------------------------
$script:HelpText = @'
WHAT IT DOES
Quiz Maker is for writing quizzes, the pub-quiz kind: rounds of questions with their answers. It makes the Word documents you print (the questions, the answers for the quizmaster, answer sheets for the teams and a score sheet) and shows the quiz on a TV or second screen on the night.

1. MAKE A QUIZ
New quiz... then Normal quiz starts one. Give it a title and the date of the night: type it, or press the calendar button beside it and click the day (Today and No date are there too). The date can stay empty. Team names are optional: one per line, or separated by commas. They go on the score sheet and the scores screen. Find a quiz, above the list of quizzes, finds one by its title; Clear (or Esc) empties it.

2. ROUNDS
Add round makes a round. Give it a name (General Knowledge, Music, Picture Round ...) in the box above its questions. The arrows move a round up or down; Delete round takes it out (Undo in the status bar puts it back).

3. QUESTIONS
Add question adds one to the round you picked, after the question you picked. Type the question and its answer on the right; everything is saved as you type. Points is what the question is worth (1 unless you change it). Notes for the quizmaster are only shown on the answer sheet and the quizmaster's screen, such as "accept Holland".
- Move a question with the arrows (or Alt + Up and Alt + Down), or to another round with Move to round.
- Shuffle mixes up the order of the round you picked.
- Delete (or the Delete key) takes a question out. Undo in the status bar puts it back.

MUSIC QUESTIONS
Choose sound... adds a song or sound to a question (.mp3, .m4a, .wav, .wma, .aac or .flac), or drag one onto the sound box. Start at is how far into the song the clip begins (such as 1:05, for the chorus) and Play for is how many seconds it plays (0 plays to the end); it fades out at the end. The play and stop buttons let you hear it. On quiz night the clip plays when its question comes up, and P plays it again.
Music round... makes a whole round from a folder of songs: one question per song, a clip of each from the same point for the same number of seconds, and each song's artist and title (from its tags, or else its file name) as the answer. New quiz..., then Music quiz, makes a whole quiz the same way, a round for each folder of songs. Songs are copied into Quiz Maker's own folder, so the quiz still plays if the originals move.

VIDEO QUESTIONS
A clip can be a video too (.mp4, .m4v, .mov, .wmv, .avi, .mkv or .webm): press Choose sound or video..., or drag one onto the clip box, and set where it starts and how long it plays, the same as a song. Play shows it in the box. On quiz night the video fills the screen when its question comes up, then the question comes back when it ends (P plays it again). Good for name the film or TV show, what happens next, or a music video round.
Video round... makes a whole round from a folder of videos, and New quiz..., then Video quiz, makes a whole quiz, a round for each folder of videos. The answers are the file names (Jaws (1975).mp4 gives Jaws (1975)). The question sheet shows a still from each video with (watch).
For a Chromecast, use .mp4 (H.264) videos: the TV plays the video straight from this PC, and it can't play most .mkv, .avi, .mov or .wmv files. A video converter (such as HandBrake) turns them into .mp4.

PICTURE QUESTIONS
Choose picture... adds a picture to a question (.jpg, .png, .gif or .bmp). You can also drag a picture file onto the picture box, or copy a picture and press Paste picture. A round where every question has a picture is a picture round: its pictures are printed two to a row, each with its number and a line to write on. Pictures are copied into Quiz Maker's own folder, so moving or deleting the original later doesn't matter.
Picture round... makes a whole round from a folder of pictures: one question per picture, with the picture's file name as its answer (Beagle.jpg gives Beagle), all asking the same question (What is this? unless you change it). The order is mixed up unless you untick it. Check the answers afterwards: a file name like chestercathedral.jpg needs a tidy-up.
New quiz..., then Picture quiz, makes a whole quiz the same way. Pick a folder: each folder of pictures inside it becomes a round, named after that folder, and pictures loose in the folder itself make a round called Pictures. The quiz is named after the folder unless you change it.

WARNINGS
A question in amber was asked before: twice in the same quiz, or in another quiz within the last 12 months of this one (by its date; the number of months is in Settings). Capitals, spaces and punctuation don't matter when comparing.

QUESTION BANK
Question bank lists every question in all your quizzes. Search it by any words in the question, the answer, the quiz or the round. Pick one or more (Ctrl or Shift + click) and press Add to round, or double-click one, to copy them into the round you picked. Pick at random adds so many questions at random from the ones shown, leaving out any asked in the last 12 months. "Hide this quiz's questions" and "Hide recently asked" narrow the list. Clear empties the search box.

4. WORD SHEETS
Word sheets... makes the Word documents (.docx). Each quiz gets a folder of its own, named after the quiz, inside the folder you choose (Documents\Quizzes at first), so quizzes never mix. Pick which:
- Questions: the questions, with a line under each to write the answer on (untick "Lines to write answers on" for a sheet to read from).
- Answers: for the quizmaster, with each question and its answer (or only the answers), notes and round totals.
- Team answer sheets: numbered lines to write on, with the pictures for picture questions, and a round score box.
- Score sheet: a table of teams and rounds, with the scores filled in where you've entered them.
Each round can start on a new page. The paper (A4 or US Letter) and text size are up to you. Open in Word opens them all; nothing needs Word to make them, so you can also open them in LibreOffice or Google Docs.

IMPORTING WORD QUIZZES
Import... reads quizzes you typed in Word (.docx, or .doc if Word is installed). Pick one or more files. It finds the title, rounds ("Round 2: Music", a heading, or a short line in bold), numbered questions (1. or 1) or Word's own numbering), pictures, and answers written as "Answer: ...", in the same line, or in a table (number, question, answer). When a quiz has its answers in another file, such as "Dog Breeds.docx" and "Dog Breeds (Answers).docx", the two are put together; it finds the answers file by itself when it's in the same folder. In an answers file the answer can come after the question, on the next line, or in bold or a different colour. Check the list it shows, untick any you don't want and press Import. Look through the questions afterwards: the Word file is only read, never changed, and any mistakes are easy to fix here. An imported quiz takes its date from the file, so the "asked before" warnings work.

5. QUIZ NIGHT
Quiz night shows the quiz full screen on the TV or second screen: the title, each round, each question (with its picture), then the answers and the scores. Choose the screen, when to show the answers (after each round or all at the end), whether to show the scores, and an optional countdown for each question.
- Next: Right arrow, Space, Page Down or a click. Back: Left arrow or Page Up. A presentation clicker works too.
- S: enter the scores. B: blank the screen (press again to bring it back). Home: the start. Esc: finish.
- With two screens, a control window on your own screen shows each question's answer and notes, the list of slides (click one to jump to it) and the buttons.
- P: play the question's sound or video clip again (clips play by themselves when their question comes up, unless you untick that). B also stops a video.
- Chromecast (or a TV with Chromecast built in): pick it under Show it on. Quiz Maker finds the ones on your network; if yours isn't listed, type its address (in the Google Home app: the device, Settings, Device information) and press Add. The TV shows the quiz and plays the sound and video clips, and you run it from the control window on this PC (the keys work there too). The first time, Windows may ask whether PowerShell may use the network: allow it on private networks, or the TV can't load the quiz. Finish (or Esc) puts the TV back to its usual screen.

SCORES
Scores... (or S on quiz night) is a table of teams and rounds. Type each team's score for each round (halves are fine: 4.5). Add team adds one. Scores are saved with the quiz, shown on quiz night and filled in on the score sheet.

YOUR QUIZZES
Everything is saved as you go, in Quiz Maker's folder (see About). Copy makes a copy of the quiz you picked, for next time's quiz in the same shape. Delete quiz sends it to the Recycle Bin.

LOOK
The Look button switches between Light, Dark and the same as Windows, from the next start.
'@

function Show-Help {
    $x = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="700" Height="640" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        FontFamily="Segoe UI" FontSize="13.5" Background="{Card}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <DockPanel Margin="22,18,22,16">
    <Button x:Name="HelpClose" DockPanel.Dock="Bottom" Content="Close" HorizontalAlignment="Right" MinWidth="80" Margin="0,14,0,0" IsCancel="True" IsDefault="True"/>
    <ScrollViewer VerticalScrollBarVisibility="Auto"><TextBlock x:Name="HelpText" TextWrapping="Wrap" LineHeight="21" Margin="0,0,10,0"/></ScrollViewer>
  </DockPanel>
</Window>
'@.Replace('STYLES', $script:Styles)
    $w = New-XamlWindow $x $script:Window
    $w.Title = "$script:AppName Help"
    # Headings in bold: the lines written in capitals.
    $tb = $w.FindName('HelpText')
    foreach ($line in ($script:HelpText -split "`r?`n")) {
        if ($tb.Inlines.Count) { $tb.Inlines.Add((New-Object Windows.Documents.LineBreak)) }
        $run = New-Object Windows.Documents.Run $line
        if ($line -cmatch '^[0-9. ]*[A-Z][A-Z ]+$') { $run.FontWeight = 'SemiBold'; $run.Foreground = Get-Brush 'Accent' }
        $tb.Inlines.Add($run)
    }
    $w.FindName('HelpClose').Add_Click({ [Windows.Window]::GetWindow($this).Close() })
    [void]$w.ShowDialog()
}

# ---------------------------------------------------------------------------
#  Quizzes: loading, saving as you type, warnings
# ---------------------------------------------------------------------------
$script:Quizzes = New-Object 'System.Collections.ObjectModel.ObservableCollection[QuizMakerCore.Quiz]'
$script:Dirty = New-Object 'System.Collections.Generic.HashSet[QuizMakerCore.Quiz]'
$script:Quiz = $null        # the quiz on screen
$script:Undo = $null        # what Undo in the status bar puts back

function Register-Quiz([QuizMakerCore.Quiz]$Quiz) {
    <# Saves the quiz a moment after each change (typing pauses). #>
    $Quiz.add_Changed({
        param($s, $e)
        [void]$script:Dirty.Add($s)
        $script:SaveTimer.Stop(); $script:SaveTimer.Start()
    })
}

function Save-Dirty {
    foreach ($q in @($script:Dirty)) {
        try { [QuizMakerCore.Store]::Save($q) }
        catch {
            Write-AppLog "Couldn't save $($q.Name): $($_.Exception.Message)"
            Set-Status "Couldn't save $($q.Name): $($_.Exception.Message)" 'Bad'
            continue
        }
        [void]$script:Dirty.Remove($q)
    }
    if ($script:Quiz) { Update-Warnings }
}

function Update-Warnings {
    if (-not $script:Quiz) { return }
    [QuizMakerCore.Store]::MarkRepeats($script:Quiz, $script:Quizzes, [int]$script:Settings.RecentMonths)
}

function Import-AllQuizzes {
    $problems = New-Object 'System.Collections.Generic.List[string]'
    foreach ($q in [QuizMakerCore.Store]::LoadAll($problems)) { Register-Quiz $q; $script:Quizzes.Add($q) }
    foreach ($p in $problems) { Write-AppLog "Couldn't read $p" }
    if ($problems.Count) { Set-Status "$($problems.Count) quiz file(s) couldn't be read; see the log." 'Warn' }
}

# ---------------------------------------------------------------------------
#  Main window
# ---------------------------------------------------------------------------
$mainXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="1320" Height="800" MinWidth="1080" MinHeight="620" WindowStartupLocation="CenterScreen"
        FontFamily="Segoe UI" FontSize="14" Background="{Page}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <DockPanel x:Name="Root">
    <!-- Top bar -->
    <Border DockPanel.Dock="Top" Background="{Card}" BorderBrush="{Line}" BorderThickness="0,0,0,1" Padding="18,12">
      <DockPanel>
        <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center">
          <Button x:Name="BtnBank" Content="Question bank" ToolTip="Every question in all your quizzes: search them and copy them into this quiz"/>
          <Button x:Name="BtnScores" Content="Scores..." ToolTip="Type each team's score for each round"/>
          <Button x:Name="BtnSheets" Content="Word sheets..." Style="{StaticResource Accent}" ToolTip="Make the question, answer, team and score sheets as Word documents"/>
          <Button x:Name="BtnNight" Style="{StaticResource Accent}" Margin="0" ToolTip="Show the quiz full screen on the TV or a second screen">
            <StackPanel Orientation="Horizontal"><TextBlock Text="&#xE7F4;" FontFamily="Segoe MDL2 Assets" VerticalAlignment="Center" Margin="0,1,8,0"/><TextBlock Text="Quiz night"/></StackPanel>
          </Button>
        </StackPanel>
        <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
          <Image x:Name="ImgLogo" Width="34" Height="34" Margin="0,0,12,0" RenderOptions.BitmapScalingMode="HighQuality"/>
          <TextBlock Text="Quiz Maker" FontSize="20" FontWeight="SemiBold" VerticalAlignment="Center"/>
        </StackPanel>
      </DockPanel>
    </Border>
    <!-- Status bar -->
    <Border DockPanel.Dock="Bottom" Background="{Card}" BorderBrush="{Line}" BorderThickness="0,1,0,0" Padding="18,10">
      <DockPanel VerticalAlignment="Center">
        <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center">
          <Button x:Name="BtnSettings" Content="Settings" Style="{StaticResource Small}"/>
          <Button x:Name="BtnLook" Style="{StaticResource Small}"/>
          <Button x:Name="BtnHelp" Content="Help" Style="{StaticResource Small}"/>
          <Button x:Name="BtnAbout" Content="About" Style="{StaticResource Small}" Margin="0"/>
        </StackPanel>
        <TextBlock x:Name="TxtStatus" VerticalAlignment="Center" TextWrapping="Wrap" Foreground="{Soft}" Margin="0,0,16,0"/>
      </DockPanel>
    </Border>

    <Grid Margin="16,14,16,14">
      <Grid.ColumnDefinitions>
        <ColumnDefinition Width="270"/><ColumnDefinition Width="14"/>
        <ColumnDefinition Width="260"/><ColumnDefinition Width="14"/>
        <ColumnDefinition Width="*" MinWidth="300"/><ColumnDefinition Width="14"/>
        <ColumnDefinition Width="400"/>
      </Grid.ColumnDefinitions>

      <!-- 1. Quizzes -->
      <Border Style="{StaticResource Card}">
        <DockPanel Margin="12">
          <TextBlock DockPanel.Dock="Top" Text="Quizzes" Style="{StaticResource Head}" Margin="4,2,0,10"/>
          <Grid DockPanel.Dock="Top" Margin="0,0,0,8">
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <TextBox x:Name="TxtFind" Height="32" ToolTip="Find a quiz by its title"/>
            <StackPanel x:Name="TxtFindHint" Orientation="Horizontal" Margin="11,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False">
              <TextBlock Text="&#xE721;" FontFamily="Segoe MDL2 Assets" FontSize="12" Foreground="{Soft}" VerticalAlignment="Center" Margin="0,1,8,0"/>
              <TextBlock Text="Find a quiz" Foreground="{Soft}" VerticalAlignment="Center"/>
            </StackPanel>
            <Button x:Name="BtnClearFind" Grid.Column="1" Content="Clear" Style="{StaticResource Small}" Height="32" Margin="8,0,0,0" IsEnabled="False" ToolTip="Empty the find box"/>
          </Grid>
          <WrapPanel DockPanel.Dock="Bottom" Margin="0,8,0,0">
            <Button x:Name="BtnNew" Content="New quiz..." Style="{StaticResource Small}" Margin="0,0,6,6" ToolTip="A normal quiz, or a picture or music quiz made from a folder of pictures or songs"/>
            <Button x:Name="BtnImport" Content="Import..." Style="{StaticResource Small}" Margin="0,0,6,6" ToolTip="Read quizzes you typed in Word (.docx or .doc)"/>
            <Button x:Name="BtnCopy" Content="Copy" Style="{StaticResource Small}" Margin="0,0,6,6" ToolTip="A copy of this quiz (for next time's quiz in the same shape)"/>
            <Button x:Name="BtnDelete" Content="Delete quiz" Style="{StaticResource Small}" Margin="0,0,0,6" ToolTip="Send this quiz to the Recycle Bin"/>
          </WrapPanel>
          <Grid>
            <TextBlock x:Name="TxtNoQuizzes" Text="No quizzes yet. Press New quiz... to start one (normal, or a picture quiz from a folder of pictures), or Import... to read one you typed in Word." Foreground="{Soft}" TextWrapping="Wrap" Margin="6,8"/>
            <ListBox x:Name="LstQuizzes" BorderThickness="0" Background="Transparent" ScrollViewer.HorizontalScrollBarVisibility="Disabled">
              <ListBox.ItemTemplate><DataTemplate>
                <StackPanel>
                  <TextBlock Text="{Binding Name}" FontWeight="SemiBold" TextTrimming="CharacterEllipsis"/>
                  <TextBlock Text="{Binding Info}" Foreground="{Soft}" FontSize="12" TextTrimming="CharacterEllipsis" Margin="0,2,0,0"/>
                </StackPanel>
              </DataTemplate></ListBox.ItemTemplate>
            </ListBox>
          </Grid>
        </DockPanel>
      </Border>

      <!-- 2. The quiz and its rounds -->
      <Border Grid.Column="2" Style="{StaticResource Card}">
        <Grid>
          <TextBlock x:Name="TxtPickQuiz" Text="Pick a quiz on the left, or start a new one." Foreground="{Soft}" TextWrapping="Wrap" Margin="18" />
          <DockPanel x:Name="PanelQuiz" Margin="14,12,14,12" Visibility="Collapsed">
            <StackPanel DockPanel.Dock="Top">
              <TextBlock Text="Title" Style="{StaticResource Label}" Margin="0,0,0,4"/>
              <TextBox x:Name="TxtTitle" Height="34" FontSize="15" FontWeight="SemiBold" Text="{Binding Title, UpdateSourceTrigger=PropertyChanged}"/>
              <TextBlock Text="Date of the quiz night" Style="{StaticResource Label}"/>
              <DockPanel>
                <Button x:Name="BtnCalendar" DockPanel.Dock="Right" Content="&#xE787;" Style="{StaticResource Icon}" Margin="6,0,0,0" Height="32" ToolTip="Pick the date from a calendar"/>
                <TextBox x:Name="TxtDate" Height="32" ToolTip="Type the date, such as 12/12/2026 or 12 Dec 2026, or pick it from the calendar. Leave it empty if it isn't set yet."/>
              </DockPanel>
              <Popup x:Name="PopCalendar" PlacementTarget="{Binding ElementName=BtnCalendar}" Placement="Bottom" StaysOpen="False" AllowsTransparency="True" PopupAnimation="Fade">
                <Border Background="{Card}" BorderBrush="{Line}" BorderThickness="1" CornerRadius="8" Padding="6" Margin="0,4,0,0">
                  <StackPanel>
                    <Calendar x:Name="CalDate" Background="{Card}" Foreground="{Ink}" BorderThickness="0"/>
                    <DockPanel Margin="4,2,4,2">
                      <Button x:Name="BtnNoDate" DockPanel.Dock="Right" Content="No date" Style="{StaticResource Small}" Margin="0"/>
                      <Button x:Name="BtnToday" Content="Today" Style="{StaticResource Small}" HorizontalAlignment="Left"/>
                    </DockPanel>
                  </StackPanel>
                </Border>
              </Popup>
              <TextBlock x:Name="TxtDateNote" FontSize="12" Foreground="{Soft}" Margin="2,3,0,0"/>
              <TextBlock Text="Teams (optional)" Style="{StaticResource Label}"/>
              <TextBox x:Name="TxtTeams" Height="112" AcceptsReturn="True" TextWrapping="Wrap" VerticalContentAlignment="Top" Padding="8,6" VerticalScrollBarVisibility="Auto"
                       Text="{Binding Teams, UpdateSourceTrigger=PropertyChanged}" ToolTip="One team per line (or separated by commas). They go on the score sheet and the scores screen."/>
              <DockPanel Margin="0,16,0,6">
                <TextBlock Text="Rounds" Style="{StaticResource Head}" VerticalAlignment="Center"/>
              </DockPanel>
            </StackPanel>
            <WrapPanel DockPanel.Dock="Bottom" Margin="0,8,0,0">
              <Button x:Name="BtnAddRound" Content="Add round" Style="{StaticResource Small}" Margin="0,0,6,6"/>
              <Button x:Name="BtnPicRound" Content="Picture round..." Style="{StaticResource Small}" Margin="0,0,6,6" ToolTip="Make a round from a folder of pictures: one question per picture, its file name as the answer"/>
              <Button x:Name="BtnMusicRound" Content="Music round..." Style="{StaticResource Small}" Margin="0,0,6,6" ToolTip="Make a round from a folder of songs: one question per song, a clip of it played on quiz night, its artist and title as the answer"/>
              <Button x:Name="BtnVideoRound" Content="Video round..." Style="{StaticResource Small}" Margin="0,0,6,6" ToolTip="Make a round from a folder of videos: one question per video, a clip of it shown on quiz night, its file name as the answer"/>
              <Button x:Name="BtnRoundUp" Content="&#xE74A;" Style="{StaticResource Icon}" Margin="0,0,4,6" ToolTip="Move the round up"/>
              <Button x:Name="BtnRoundDown" Content="&#xE74B;" Style="{StaticResource Icon}" Margin="0,0,4,6" ToolTip="Move the round down"/>
              <Button x:Name="BtnDelRound" Content="&#xE74D;" Style="{StaticResource Icon}" Margin="0,0,4,6" ToolTip="Delete the round"/>
            </WrapPanel>
            <ListBox x:Name="LstRounds" BorderThickness="0" Background="Transparent" ScrollViewer.HorizontalScrollBarVisibility="Disabled">
              <ListBox.ItemTemplate><DataTemplate>
                <StackPanel>
                  <TextBlock Text="{Binding Title}" FontWeight="SemiBold" TextTrimming="CharacterEllipsis"/>
                  <TextBlock Text="{Binding Summary}" Foreground="{Soft}" FontSize="12" TextTrimming="CharacterEllipsis" Margin="0,2,0,0"/>
                </StackPanel>
              </DataTemplate></ListBox.ItemTemplate>
            </ListBox>
          </DockPanel>
        </Grid>
      </Border>

      <!-- 3. The round's questions -->
      <Border Grid.Column="4" Style="{StaticResource Card}">
        <Grid>
          <TextBlock x:Name="TxtPickRound" Foreground="{Soft}" TextWrapping="Wrap" Margin="18"/>
          <DockPanel x:Name="PanelRound" Margin="14,12,14,12" Visibility="Collapsed">
            <DockPanel DockPanel.Dock="Top">
              <TextBlock x:Name="TxtRoundNo" DockPanel.Dock="Left" Style="{StaticResource Head}" VerticalAlignment="Center" Margin="0,0,10,0"/>
              <TextBox x:Name="TxtRoundName" Height="34" FontSize="15" Text="{Binding Name, UpdateSourceTrigger=PropertyChanged}" ToolTip="The round's name, such as General Knowledge or Music"/>
            </DockPanel>
            <TextBlock x:Name="TxtRoundSummary" DockPanel.Dock="Top" Text="{Binding Summary}" Foreground="{Soft}" FontSize="12" Margin="2,6,0,8"/>
            <WrapPanel DockPanel.Dock="Bottom" Margin="0,8,0,0">
              <Button x:Name="BtnAddQ" Content="Add question" Style="{StaticResource Small}" Margin="0,0,6,6"/>
              <Button x:Name="BtnFromBank" Content="From the bank..." Style="{StaticResource Small}" Margin="0,0,6,6" ToolTip="Copy questions from your other quizzes into this round"/>
              <Button x:Name="BtnQUp" Content="&#xE74A;" Style="{StaticResource Icon}" Margin="0,0,4,6" ToolTip="Move the question up (Alt + Up)"/>
              <Button x:Name="BtnQDown" Content="&#xE74B;" Style="{StaticResource Icon}" Margin="0,0,4,6" ToolTip="Move the question down (Alt + Down)"/>
              <Button x:Name="BtnMoveTo" Content="Move to round" Style="{StaticResource Small}" Margin="0,0,6,6" ToolTip="Move the question to another round"/>
              <Button x:Name="BtnShuffle" Content="Shuffle" Style="{StaticResource Small}" Margin="0,0,6,6" ToolTip="Mix up the order of this round's questions"/>
              <Button x:Name="BtnDelQ" Content="&#xE74D;" Style="{StaticResource Icon}" Margin="0,0,0,6" ToolTip="Delete the question (Delete key)"/>
            </WrapPanel>
            <Grid>
              <TextBlock x:Name="TxtNoQuestions" Text="No questions in this round yet: press Add question." Foreground="{Soft}" TextWrapping="Wrap" Margin="6,8"/>
              <ListBox x:Name="LstQuestions" BorderThickness="0" Background="Transparent" ScrollViewer.HorizontalScrollBarVisibility="Disabled">
                <ListBox.ItemTemplate><DataTemplate>
                  <DockPanel>
                    <TextBlock DockPanel.Dock="Left" Text="{Binding Number}" FontWeight="SemiBold" Foreground="{Accent}" Width="28" Margin="0,0,4,0"/>
                    <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Top" Margin="8,1,0,0">
                      <TextBlock Text="&#xEB9F;" FontFamily="Segoe MDL2 Assets" Foreground="{Soft}" Margin="0,2,6,0" ToolTip="Has a picture">
                        <TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Visibility" Value="Collapsed"/>
                          <Style.Triggers><DataTrigger Binding="{Binding HasPicture}" Value="True"><Setter Property="Visibility" Value="Visible"/></DataTrigger></Style.Triggers></Style></TextBlock.Style>
                      </TextBlock>
                      <TextBlock Text="&#xE8D6;" FontFamily="Segoe MDL2 Assets" Foreground="{Soft}" Margin="0,2,6,0" ToolTip="Has a sound clip">
                        <TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Visibility" Value="Collapsed"/>
                          <Style.Triggers><DataTrigger Binding="{Binding HasAudio}" Value="True"><Setter Property="Visibility" Value="Visible"/></DataTrigger></Style.Triggers></Style></TextBlock.Style>
                      </TextBlock>
                      <TextBlock Text="&#xE714;" FontFamily="Segoe MDL2 Assets" Foreground="{Soft}" Margin="0,2,6,0" ToolTip="Has a video clip">
                        <TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Visibility" Value="Collapsed"/>
                          <Style.Triggers><DataTrigger Binding="{Binding HasVideo}" Value="True"><Setter Property="Visibility" Value="Visible"/></DataTrigger></Style.Triggers></Style></TextBlock.Style>
                      </TextBlock>                      <TextBlock Text="{Binding PointsLabel}" Foreground="{Soft}" FontSize="12"/>
                    </StackPanel>
                    <StackPanel>
                      <TextBlock Text="{Binding Line}" TextTrimming="CharacterEllipsis"/>
                      <TextBlock Text="{Binding AnswerLine}" FontSize="12" TextTrimming="CharacterEllipsis" Margin="0,2,0,0">
                        <TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Foreground" Value="{Good}"/>
                          <Style.Triggers><DataTrigger Binding="{Binding NoAnswer}" Value="True"><Setter Property="Foreground" Value="{Soft}"/><Setter Property="FontStyle" Value="Italic"/></DataTrigger></Style.Triggers></Style></TextBlock.Style>
                      </TextBlock>
                      <TextBlock Text="{Binding Warning}" FontSize="12" Foreground="{Warn}" TextWrapping="Wrap" Margin="0,2,0,0">
                        <TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Visibility" Value="Visible"/>
                          <Style.Triggers><DataTrigger Binding="{Binding HasWarning}" Value="False"><Setter Property="Visibility" Value="Collapsed"/></DataTrigger></Style.Triggers></Style></TextBlock.Style>
                      </TextBlock>
                    </StackPanel>
                  </DockPanel>
                </DataTemplate></ListBox.ItemTemplate>
              </ListBox>
            </Grid>
          </DockPanel>
        </Grid>
      </Border>

      <!-- 4. The question -->
      <Border Grid.Column="6" Style="{StaticResource Card}">
        <Grid>
          <TextBlock x:Name="TxtPickQuestion" Foreground="{Soft}" TextWrapping="Wrap" Margin="18"/>
          <ScrollViewer x:Name="PanelQuestion" VerticalScrollBarVisibility="Auto" Visibility="Collapsed">
            <StackPanel Margin="16,12,16,16">
              <TextBlock x:Name="TxtQNo" Style="{StaticResource Head}"/>
              <TextBlock Text="Question" Style="{StaticResource Label}"/>
              <TextBox x:Name="TxtQ" MinHeight="96" AcceptsReturn="True" TextWrapping="Wrap" VerticalContentAlignment="Top" Padding="8,6"
                       Text="{Binding Text, UpdateSourceTrigger=PropertyChanged}"/>
              <TextBlock Text="Answer" Style="{StaticResource Label}"/>
              <TextBox x:Name="TxtA" MinHeight="34" AcceptsReturn="True" TextWrapping="Wrap" VerticalContentAlignment="Top" Padding="8,6"
                       Text="{Binding Answer, UpdateSourceTrigger=PropertyChanged}"/>
              <DockPanel Margin="0,12,0,0">
                <TextBox x:Name="TxtPoints" DockPanel.Dock="Right" Width="64" Height="32" TextAlignment="Center" MaxLength="3"
                         Text="{Binding Points, UpdateSourceTrigger=PropertyChanged}"/>
                <TextBlock Text="Points" VerticalAlignment="Center"/>
              </DockPanel>
              <TextBlock Text="Notes for the quizmaster (optional)" Style="{StaticResource Label}"/>
              <TextBox x:Name="TxtNotes" MinHeight="34" AcceptsReturn="True" TextWrapping="Wrap" VerticalContentAlignment="Top" Padding="8,6"
                       Text="{Binding Notes, UpdateSourceTrigger=PropertyChanged}" ToolTip="Only on the answer sheet and the quizmaster's screen, such as: accept Holland"/>
              <TextBlock Text="Picture (optional)" Style="{StaticResource Label}"/>
              <Border x:Name="PicDrop" Background="{Band}" BorderBrush="{Line}" BorderThickness="1" CornerRadius="6" MinHeight="150" AllowDrop="True">
                <Grid>
                  <TextBlock x:Name="TxtNoPic" Text="No picture. Drag a picture file here, or use the buttons below." Foreground="{Soft}" TextWrapping="Wrap" TextAlignment="Center"
                             HorizontalAlignment="Center" VerticalAlignment="Center" Margin="20"/>
                  <Image x:Name="ImgPic" MaxHeight="260" Margin="8" Stretch="Uniform" RenderOptions.BitmapScalingMode="HighQuality"/>
                </Grid>
              </Border>
              <WrapPanel Margin="0,8,0,0">
                <Button x:Name="BtnPic" Content="Choose picture..." Style="{StaticResource Small}" Margin="0,0,6,6"/>
                <Button x:Name="BtnPaste" Content="Paste picture" Style="{StaticResource Small}" Margin="0,0,6,6" ToolTip="Use a picture you copied (Ctrl + C) in another app or a web browser"/>
                <Button x:Name="BtnNoPic" Content="Remove picture" Style="{StaticResource Small}" Margin="0,0,0,6"/>
              </WrapPanel>
              <TextBlock Text="Sound or video clip (optional)" Style="{StaticResource Label}"/>
              <Border Background="{Band}" BorderBrush="{Line}" BorderThickness="1" CornerRadius="6" Padding="12,10" AllowDrop="True" x:Name="SoundDrop">
                <StackPanel>
                  <TextBlock x:Name="TxtSound" Foreground="{Soft}" TextWrapping="Wrap"/>
                  <Border x:Name="VidBox" Background="#000000" Height="190" CornerRadius="4" Margin="0,10,0,0" Visibility="Collapsed">
                    <Rectangle x:Name="VidRect"/>
                  </Border>
                  <Grid x:Name="PanelClip" Margin="0,10,0,0">
                    <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="70"/><ColumnDefinition Width="16"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="60"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                    <TextBlock Text="Start at" VerticalAlignment="Center" Margin="0,0,8,0"/>
                    <TextBox x:Name="TxtClipStart" Grid.Column="1" Height="30" TextAlignment="Center" ToolTip="Minutes and seconds into the song or video, such as 1:05 (0:00 is the start)"/>
                    <TextBlock Grid.Column="3" Text="Play for" VerticalAlignment="Center" Margin="0,0,8,0"/>
                    <TextBox x:Name="TxtClipLen" Grid.Column="4" Height="30" TextAlignment="Center" MaxLength="3" Text="{Binding SoundLength, UpdateSourceTrigger=PropertyChanged}" ToolTip="Seconds (0 plays to the end)"/>
                    <TextBlock Grid.Column="5" Text="seconds" VerticalAlignment="Center" Margin="8,0,0,0"/>
                  </Grid>
                </StackPanel>
              </Border>
              <WrapPanel Margin="0,8,0,0">
                <Button x:Name="BtnSound" Content="Choose sound or video..." Style="{StaticResource Small}" Margin="0,0,6,6" ToolTip="A song, sound or video to play with this question on quiz night (.mp3, .m4a, .wav, .wma, .aac, .flac; .mp4, .m4v, .mov, .wmv, .avi, .mkv, .webm)"/>
                <Button x:Name="BtnPlayClip" Content="&#xE768;" Style="{StaticResource Icon}" Margin="0,0,4,6" ToolTip="Play the clip"/>
                <Button x:Name="BtnStopClip" Content="&#xE71A;" Style="{StaticResource Icon}" Margin="0,0,6,6" ToolTip="Stop"/>
                <Button x:Name="BtnNoSound" Content="Remove clip" Style="{StaticResource Small}" Margin="0,0,0,6"/>
              </WrapPanel>
            </StackPanel>
          </ScrollViewer>
        </Grid>
      </Border>
    </Grid>
  </DockPanel>
</Window>
'@.Replace('STYLES', $script:Styles)

function Set-Status([string]$Text, [string]$Tone = 'Soft', [scriptblock]$OnClick) {
    $ui = $script:UI
    if (-not $ui) { return }
    $ui.TxtStatus.Text = $Text
    $ui.TxtStatus.Foreground = Get-Brush $Tone
    $script:StatusClick = $OnClick
    $ui.TxtStatus.Cursor = if ($OnClick) { [Windows.Input.Cursors]::Hand } else { $null }
    # Assigned directly: an if-expression would unroll the decoration collection.
    if ($OnClick) { $ui.TxtStatus.TextDecorations = [Windows.TextDecorations]::Underline } else { $ui.TxtStatus.TextDecorations = $null }
}

function Invoke-Safely([scriptblock]$Action) {
    try { & $Action }
    catch {
        Write-AppLog "Error: $($_.Exception.Message) $($_.InvocationInfo.PositionMessage)"
        [void](Show-AppMessage "Something went wrong:`n`n$($_.Exception.Message)")
    }
}

function Get-SelectedRound { if ($script:UI) { return $script:UI.LstRounds.SelectedItem } }
function Get-SelectedQuestion { if ($script:UI) { return $script:UI.LstQuestions.SelectedItem } }

function Show-Quiz([QuizMakerCore.Quiz]$Quiz) {
    <# Puts a quiz on screen (or none). #>
    $ui = $script:UI
    $script:Quiz = $Quiz
    if (-not $Quiz) {
        $ui.PanelQuiz.Visibility = 'Collapsed'; $ui.TxtPickQuiz.Visibility = 'Visible'
        $ui.PanelQuiz.DataContext = $null
        $ui.LstRounds.ItemsSource = $null
        Show-Round $null
        Update-Buttons
        return
    }
    $ui.PanelQuiz.DataContext = $Quiz
    $ui.PanelQuiz.Visibility = 'Visible'; $ui.TxtPickQuiz.Visibility = 'Collapsed'
    $script:SettingDate = $true
    $ui.TxtDate.Text = $Quiz.DateLabel
    $script:SettingDate = $false
    $ui.TxtDateNote.Text = ''
    $ui.LstRounds.ItemsSource = $Quiz.Rounds
    Update-Warnings
    if ($Quiz.Rounds.Count) { $ui.LstRounds.SelectedIndex = 0 } else { Show-Round $null }
    Update-Buttons
}

function Show-Round([QuizMakerCore.Round]$Round) {
    $ui = $script:UI
    if (-not $Round) {
        $ui.PanelRound.Visibility = 'Collapsed'; $ui.TxtPickRound.Visibility = 'Visible'
        $ui.TxtPickRound.Text = if ($script:Quiz) { 'No rounds yet. Press Add round (under the rounds) to make the first one.' } else { '' }
        $ui.PanelRound.DataContext = $null
        $ui.LstQuestions.ItemsSource = $null
        Show-Question $null
        Update-Buttons
        return
    }
    $ui.PanelRound.DataContext = $Round
    $ui.PanelRound.Visibility = 'Visible'; $ui.TxtPickRound.Visibility = 'Collapsed'
    $ui.TxtRoundNo.Text = "Round $($Round.Number)"
    $ui.LstQuestions.ItemsSource = $Round.Questions
    if ($Round.Questions.Count) { $ui.LstQuestions.SelectedIndex = 0 } else { Show-Question $null }
    Update-Buttons
}

function Show-Question([QuizMakerCore.Question]$Question) {
    $ui = $script:UI
    if (-not $script:Night) { Stop-Clip }
    if (-not $Question) {
        $ui.PanelQuestion.Visibility = 'Collapsed'; $ui.TxtPickQuestion.Visibility = 'Visible'
        $ui.TxtPickQuestion.Text = if (Get-SelectedRound) { 'Pick a question, or press Add question.' } else { '' }
        $ui.PanelQuestion.DataContext = $null
        Update-Buttons
        return
    }
    $ui.PanelQuestion.DataContext = $Question
    $ui.PanelQuestion.Visibility = 'Visible'; $ui.TxtPickQuestion.Visibility = 'Collapsed'
    $r = Get-SelectedRound
    $ui.TxtQNo.Text = if ($r) { "Round $($r.Number), question $($Question.Number)" } else { "Question $($Question.Number)" }
    Show-Picture
    Show-Sound
    Update-Buttons
}

#region SOUND
# ---------------------------------------------------------------------------
#  Sound clips: one player, used by the question editor and quiz night
# ---------------------------------------------------------------------------
$script:Player = $null
$script:ClipTimer = New-Object Windows.Threading.DispatcherTimer
$script:ClipTimer.Add_Tick({
    # Time's up: fade out over a second, then stop.
    $p = $script:Player
    if (-not $p) { $this.Stop(); return }
    if ($this.Interval.TotalMilliseconds -gt 200) { $this.Interval = [TimeSpan]::FromMilliseconds(100) }
    $p.Volume = [Math]::Max([double]0, [double]$p.Volume - 0.1)
    if ($p.Volume -le 0.01) { Stop-Clip }
})

function Start-Clip($Question) {
    <# Plays a question's clip from its start for its length. $false if it has none (or the file is gone).
       A video is shown in $script:VideoTarget (@{ Box; Rect }): the editor's box, or the quiz night screen. #>
    Stop-Clip
    if (-not $Question -or -not $Question.HasSound) { return $false }
    $path = $Question.SoundPath
    if (-not $path) { Set-Status "The $(if ($Question.HasVideo) { 'video' } else { 'sound' }) file for this question is missing from $([QuizMakerCore.Store]::SoundDir). Choose it again." 'Warn'; return $false }
    $script:ClipStart = [double]$Question.SoundStart
    $script:ClipLen = [int]$Question.SoundLength
    $p = New-Object Windows.Media.MediaPlayer
    $script:Player = $p
    $script:ClipVideo = $null
    if ($Question.HasVideo -and $script:VideoTarget) {
        $vd = New-Object Windows.Media.VideoDrawing
        $vd.Player = $p
        $vd.Rect = New-Object Windows.Rect 0, 0, 16, 9
        $br = New-Object Windows.Media.DrawingBrush $vd
        $br.Stretch = 'Uniform'
        $script:VideoTarget.Rect.Fill = $br
        $script:ClipVideo = $vd
    }
    $p.Add_MediaOpened({
        if ($this -ne $script:Player) { return }
        if ($script:ClipVideo -and $script:VideoTarget) {
            if ($this.NaturalVideoWidth -gt 0 -and $this.NaturalVideoHeight -gt 0) { $script:ClipVideo.Rect = New-Object Windows.Rect 0, 0, $this.NaturalVideoWidth, $this.NaturalVideoHeight }
            $script:VideoTarget.Box.Visibility = 'Visible'
        }
        $this.Position = [TimeSpan]::FromSeconds($script:ClipStart)
        $this.Volume = 1.0
        $this.Play()
        if ($script:ClipLen -gt 0) { $script:ClipTimer.Interval = [TimeSpan]::FromSeconds($script:ClipLen); $script:ClipTimer.Start() }
    })
    $p.Add_MediaFailed({ param($s, $e) Write-AppLog "Clip couldn't play: $($e.ErrorException.Message)"; Set-Status "That clip couldn't be played: $($e.ErrorException.Message)" 'Warn'; Stop-Clip })
    $p.Add_MediaEnded({ Stop-Clip })
    $p.Open([Uri]$path)
    return $true
}

function Stop-Clip {
    $script:ClipTimer.Stop()
    $p = $script:Player
    $script:Player = $null
    $script:ClipVideo = $null
    if ($script:VideoTarget) { $script:VideoTarget.Box.Visibility = 'Collapsed'; $script:VideoTarget.Rect.Fill = $null }
    if ($p) { try { $p.Stop(); $p.Close() } catch { Write-Verbose 'player already closed' } }
}

function ConvertFrom-Clock([string]$Text) {
    <# "1:05" or "65" (seconds) to seconds; $null if it isn't either. #>
    $t = $Text.Trim()
    if (-not $t) { return 0.0 }
    if ($t -match '^(\d{1,3}):(\d{1,2})$') { return [double]([int]$Matches[1] * 60 + [int]$Matches[2]) }
    if ($t -match '^\d{1,4}$') { return [double]$t }
    return $null
}

function Show-Sound {
    $ui = $script:UI
    $q = Get-SelectedQuestion
    $has = [bool]($q -and $q.HasSound)
    $ui.TxtSound.Text = if ($has) { [string][char]$(if ($q.HasVideo) { 0x25B6 } else { 0x266A }) + '  ' + $q.SoundName } else { 'No clip. Drag a song or a video here, or press Choose sound or video...' }
    $ui.TxtSound.Foreground = Get-Brush $(if ($has) { 'Ink' } else { 'Soft' })
    $ui.PanelClip.Visibility = if ($has) { 'Visible' } else { 'Collapsed' }
    foreach ($b in 'BtnPlayClip', 'BtnStopClip', 'BtnNoSound') { $ui[$b].IsEnabled = $has }
    $script:SettingClip = $true
    $ui.TxtClipStart.Text = if ($has) { [QuizMakerCore.Question]::Clock($q.SoundStart) } else { '' }
    $script:SettingClip = $false
}

function Set-QuestionSound([string]$Path) {
    $q = Get-SelectedQuestion
    if (-not $q) { return }
    if (-not [QuizMakerCore.Store]::IsClip($Path)) { Set-Status 'Only sounds (.mp3, .m4a, .wav, .wma, .aac, .flac) and videos (.mp4, .m4v, .mov, .wmv, .avi, .mkv, .webm) can be used.' 'Warn'; return }
    Stop-Clip
    $script:Window.Cursor = [Windows.Input.Cursors]::Wait
    try {
        $q.Sound = [QuizMakerCore.Store]::AddSound($Path)
        $q.SoundName = [IO.Path]::GetFileName($Path)
        $q.VideoStill = if ([QuizMakerCore.Store]::IsVideo($Path)) { [QuizMakerCore.Store]::AddVideoStill($Path) } else { $null }
    } finally { $script:Window.Cursor = $null }
    Show-Sound
    if (-not [QuizMakerCore.Store]::IsVideo($Path)) { Set-Status 'Sound clip added. Set where it starts and how long it plays, and press Play to hear it.' }
    elseif ([QuizMakerCore.Store]::IsCastableVideo($Path)) { Set-Status 'Video clip added. Set where it starts and how long it plays, and press Play to see it.' }
    else { Set-Status 'Video clip added. It plays on this PC; for a Chromecast, make it an .mp4 first (a video converter such as HandBrake can).' 'Warn' }
}

function Select-QuestionSound {
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Title = 'Choose a song, sound or video for this question'
    $dlg.Filter = 'Sounds and videos|*.mp3;*.m4a;*.wav;*.wma;*.aac;*.flac;*.mp4;*.m4v;*.mov;*.wmv;*.avi;*.mkv;*.webm|Sounds (*.mp3, *.m4a, *.wav, *.wma, *.aac, *.flac)|*.mp3;*.m4a;*.wav;*.wma;*.aac;*.flac|Videos (*.mp4, *.m4v, *.mov, *.wmv, *.avi, *.mkv, *.webm)|*.mp4;*.m4v;*.mov;*.wmv;*.avi;*.mkv;*.webm'
    if ($dlg.ShowDialog($script:Window)) { Set-QuestionSound $dlg.FileName }
}
#endregion SOUND

function Show-Picture {
    $ui = $script:UI
    $q = Get-SelectedQuestion
    $img = if ($q -and $q.PicturePath) { Get-PictureImage $q.PicturePath 800 } else { $null }
    $ui.ImgPic.Source = $img
    $ui.TxtNoPic.Visibility = if ($img) { 'Collapsed' } else { 'Visible' }
    $ui.BtnNoPic.IsEnabled = [bool]($q -and $q.HasPicture)
}

function Update-Buttons {
    $ui = $script:UI
    $quiz = $script:Quiz; $r = Get-SelectedRound; $q = Get-SelectedQuestion
    $has = [bool]$quiz
    foreach ($b in 'BtnCopy', 'BtnDelete', 'BtnSheets', 'BtnNight', 'BtnScores', 'BtnBank') { $ui[$b].IsEnabled = $has }
    $ui.BtnNight.IsEnabled = $has -and $quiz.QuestionCount -gt 0
    $ui.BtnSheets.IsEnabled = $has -and $quiz.QuestionCount -gt 0
    $ui.BtnScores.IsEnabled = $has -and $quiz.Rounds.Count -gt 0
    $ri = if ($r -and $quiz) { $quiz.Rounds.IndexOf($r) } else { -1 }
    $ui.BtnRoundUp.IsEnabled = $ri -gt 0
    $ui.BtnRoundDown.IsEnabled = $ri -ge 0 -and $ri -lt $quiz.Rounds.Count - 1
    $ui.BtnDelRound.IsEnabled = $ri -ge 0
    $qi = if ($q -and $r) { $r.Questions.IndexOf($q) } else { -1 }
    $ui.BtnQUp.IsEnabled = $qi -gt 0
    $ui.BtnQDown.IsEnabled = $qi -ge 0 -and $qi -lt $r.Questions.Count - 1
    $ui.BtnDelQ.IsEnabled = $qi -ge 0
    $ui.BtnMoveTo.IsEnabled = $qi -ge 0 -and $quiz.Rounds.Count -gt 1
    $ui.BtnShuffle.IsEnabled = [bool]$r -and $r.Questions.Count -gt 1
    $ui.TxtNoQuestions.Visibility = if ($r -and $r.Questions.Count -eq 0) { 'Visible' } else { 'Collapsed' }
    $ui.TxtNoQuizzes.Visibility = if ($script:Quizzes.Count -eq 0) { 'Visible' } else { 'Collapsed' }
}

function Select-Item($List, $Item) {
    $List.SelectedItem = $Item
    if ($Item) { $List.ScrollIntoView($Item) }
}

# ---- Quizzes ----
function New-Quiz {
    $q = New-Object QuizMakerCore.Quiz
    $q.Title = 'New quiz'
    $r = New-Object QuizMakerCore.Round
    $r.Name = 'General Knowledge'
    $q.Rounds.Add($r)
    $q.Track()
    Register-Quiz $q
    [QuizMakerCore.Store]::Save($q)
    $script:Quizzes.Insert(0, $q)
    Select-Item $script:UI.LstQuizzes $q
    $script:UI.TxtTitle.Focus() | Out-Null
    $script:UI.TxtTitle.SelectAll()
    Set-Status 'New quiz made. Give it a title, then add its rounds and questions.'
}

function Show-NewQuizMenu {
    <# New quiz: a normal one, a picture quiz from a folder of pictures or a music quiz from a folder of songs. #>
    $menu = New-Object Windows.Controls.ContextMenu
    $menu.Resources = $script:Window.Resources
    foreach ($pair in @(@('Normal quiz', 'Normal'), @('Picture quiz (from a folder of pictures)...', 'Picture'), @('Music quiz (from a folder of songs)...', 'Music'), @('Video quiz (from a folder of videos)...', 'Video'))) {
        $mi = New-Object Windows.Controls.MenuItem
        $mi.Header = $pair[0]; $mi.Tag = $pair[1]
        $mi.Add_Click({ $k = $this.Tag; if ($k -eq 'Normal') { Invoke-Safely { New-Quiz } } else { Invoke-Safely { Add-PictureQuiz -Kind $k } } })
        [void]$menu.Items.Add($mi)
    }
    $menu.PlacementTarget = $script:UI.BtnNew
    $menu.Placement = 'Top'
    $menu.IsOpen = $true
    $script:NewQuizMenu = $menu
}

function Copy-Quiz {
    $src = $script:Quiz
    if (-not $src) { return }
    $c = $src.Copy("$($src.Name) (copy)")
    $c.Track()
    Register-Quiz $c
    [QuizMakerCore.Store]::Save($c)
    $script:Quizzes.Insert(0, $c)
    Select-Item $script:UI.LstQuizzes $c
    Set-Status "Made a copy of $($src.Name). It has no date and no scores yet."
}

function Remove-Quiz {
    $q = $script:Quiz
    if (-not $q) { return }
    if (-not (Show-AppMessage "Delete the quiz `"$($q.Name)`" ($($q.QuestionCount) questions)?`n`nIt goes to the Recycle Bin, so it can be brought back from there." 'Delete quiz' 'Delete' 'Cancel')) { return }
    [void]$script:Dirty.Remove($q)
    if ($q.FilePath -and (Test-Path -LiteralPath $q.FilePath)) {
        [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($q.FilePath, 'OnlyErrorDialogs', 'SendToRecycleBin')
    }
    $script:Quizzes.Remove($q) | Out-Null
    Show-Quiz $null
    if ($script:Quizzes.Count) { $script:UI.LstQuizzes.SelectedIndex = 0 }
    Update-Buttons
    Set-Status "Deleted $($q.Name). It's in the Recycle Bin."
}

function Set-QuizDate {
    <# Reads the date box: a date in any usual form, or empty. #>
    $ui = $script:UI
    $q = $script:Quiz
    if (-not $q -or $script:SettingDate) { return }
    $t = $ui.TxtDate.Text.Trim()
    if (-not $t) { $q.Date = ''; $ui.TxtDateNote.Text = 'No date set.'; return }
    $d = [datetime]::MinValue
    $styles = [Globalization.DateTimeStyles]::AllowWhiteSpaces
    if ([datetime]::TryParse($t, [Globalization.CultureInfo]::CurrentCulture, $styles, [ref]$d) -or
        [datetime]::TryParse($t, [Globalization.CultureInfo]::InvariantCulture, $styles, [ref]$d)) {
        $q.Date = $d.ToString('yyyy-MM-dd')
        $ui.TxtDateNote.Text = $q.LongDate
        $ui.TxtDateNote.Foreground = Get-Brush 'Soft'
    } else {
        $ui.TxtDateNote.Text = "That isn't a date I know. Try $((Get-Date).ToString('d')) or $((Get-Date).ToString('d MMM yyyy'))."
        $ui.TxtDateNote.Foreground = Get-Brush 'Warn'
    }
}

# ---- Rounds ----
function Add-Round {
    $quiz = $script:Quiz
    if (-not $quiz) { return }
    $r = New-Object QuizMakerCore.Round
    $quiz.Rounds.Add($r)
    Select-Item $script:UI.LstRounds $r
    $script:UI.TxtRoundName.Focus() | Out-Null
    Set-Status "Round $($r.Number) added. Give it a name, then add its questions."
}

function ConvertTo-AnswerName([string]$FileName) {
    <# A picture's file name as an answer: "Border_Collie-2.jpg" -> "Border Collie 2". #>
    $n = [IO.Path]::GetFileNameWithoutExtension($FileName) -replace '[_]+', ' ' -replace '\s+-\s+|(?<=\D)-(?=\D)', ' ' -replace '\s{2,}', ' '
    return $n.Trim()
}

function Select-PictureFolder([string]$Text) {
    $dlg = New-Object HomeTools.FolderDialog
    $dlg.Description = $Text
    if ($script:LastPictureFolder) { $dlg.SelectedPath = $script:LastPictureFolder }
    if ($dlg.ShowDialog() -ne 'OK') { return $null }
    $script:LastPictureFolder = $dlg.SelectedPath
    return $dlg.SelectedPath
}

function Get-FolderPictures([string]$Folder, [string]$Kind = 'Picture') {
    <# The pictures (or, for Music, the songs) in a folder, A to Z. #>
    $files = @(Get-ChildItem -LiteralPath $Folder -File -ErrorAction SilentlyContinue | Sort-Object Name)
    if ($Kind -eq 'Music') { return @($files | Where-Object { [QuizMakerCore.Store]::IsSound($_.Name) }) }
    if ($Kind -eq 'Video') { return @($files | Where-Object { [QuizMakerCore.Store]::IsVideo($_.Name) }) }
    return @($files | Where-Object { [QuizMakerCore.Store]::IsPicture($_.Name) })
}

function Get-SongAnswer([IO.FileInfo]$File) {
    <# "Artist - Title" from a song's tags, or its file name when it has none. #>
    $t = [QuizMakerCore.Store]::SongTags($File.FullName)
    if ($t[0] -and $t[1]) { return "$($t[0]) - $($t[1])" }
    if ($t[1]) { return $t[1] }
    return (ConvertTo-AnswerName $File.Name)
}

function Show-PictureOptions {
    <# Asks for the name, the question for every picture (or song), the answers, mixing up, and for music
       where each clip starts and how long it plays. Returns a hashtable, or $null when cancelled. #>
    param([string]$Title, [string]$Head, [string]$NameLabel, [string]$Name, [string]$Note, $Examples, [string]$GoText, [string]$Kind = 'Picture')
    $x = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        SizeToContent="Height" Width="560" ResizeMode="NoResize" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        FontFamily="Segoe UI" FontSize="14" Background="{Card}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <StackPanel Margin="24,18,24,18">
    <TextBlock x:Name="PrHead" Style="{StaticResource Head}" FontSize="17" TextWrapping="Wrap"/>
    <TextBlock x:Name="PrNote" Foreground="{Soft}" FontSize="12" TextWrapping="Wrap" Margin="0,6,0,0"/>
    <TextBlock x:Name="PrNameLabel" Style="{StaticResource Label}" Margin="0,14,0,4"/>
    <TextBox x:Name="PrName" Height="32"/>
    <TextBlock x:Name="PrQuestionLabel" Style="{StaticResource Label}"/>
    <TextBox x:Name="PrQuestion" Height="32"/>
    <StackPanel x:Name="PrClip" Orientation="Horizontal" Margin="0,14,0,0">
      <TextBlock Text="Play each song from" VerticalAlignment="Center" Margin="0,0,8,0"/>
      <TextBox x:Name="PrStart" Width="64" Height="30" TextAlignment="Center" Text="0:00" ToolTip="Minutes and seconds into each song, such as 0:30"/>
      <TextBlock Text="for" VerticalAlignment="Center" Margin="8,0,8,0"/>
      <TextBox x:Name="PrLength" Width="54" Height="30" TextAlignment="Center" Text="15" MaxLength="3"/>
      <TextBlock Text="seconds" VerticalAlignment="Center" Margin="8,0,0,0"/>
    </StackPanel>
    <CheckBox x:Name="PrAnswers" IsChecked="True" Margin="0,14,0,0"/>
    <TextBlock x:Name="PrExample" Foreground="{Soft}" FontSize="12" TextWrapping="Wrap" Margin="28,4,0,0"/>
    <CheckBox x:Name="PrShuffle" Content="Mix up the order (A to Z would give answers away)" IsChecked="True"/>
    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,20,0,0">
      <Button x:Name="PrGo" Style="{StaticResource Accent}" MinWidth="120" IsDefault="True"/>
      <Button x:Name="PrCancel" Content="Cancel" MinWidth="84" Margin="0" IsCancel="True"/>
    </StackPanel>
  </StackPanel>
</Window>
'@.Replace('STYLES', $script:Styles)
    $w = New-XamlWindow $x $script:Window
    $w.Title = $Title
    $c = @{}
    foreach ($n in 'PrHead', 'PrNote', 'PrNameLabel', 'PrName', 'PrQuestionLabel', 'PrQuestion', 'PrClip', 'PrStart', 'PrLength', 'PrAnswers', 'PrExample', 'PrShuffle', 'PrGo', 'PrCancel') { $c[$n] = $w.FindName($n) }
    $music = $Kind -eq 'Music'
    $video = $Kind -eq 'Video'
    $c.PrHead.Text = $Head
    $c.PrNote.Text = $Note
    $c.PrNote.Visibility = if ($Note) { 'Visible' } else { 'Collapsed' }
    $c.PrNameLabel.Text = $NameLabel
    $c.PrName.Text = $Name
    $c.PrQuestionLabel.Text = if ($music) { 'The question for every song (can be left empty)' } elseif ($video) { 'The question for every video (can be left empty)' } else { 'The question for every picture (can be left empty)' }
    $c.PrQuestion.Text = if ($music) { 'Name the song and the artist' } elseif ($video) { 'Name the film or TV show' } else { 'What is this?' }
    $c.PrClip.Visibility = if ($music -or $video) { 'Visible' } else { 'Collapsed' }
    if ($video) { $c.PrClip.Children[0].Text = 'Play each video from'; $c.PrStart.ToolTip = 'Minutes and seconds into each video, such as 0:30' }
    $c.PrLength.Add_PreviewTextInput({ param($s, $e) if ($e.Text -notmatch '^\d+$') { $e.Handled = $true } })
    $c.PrAnswers.Content = if ($music) { "Use each song's artist and title as its answer (from its tags, or else its file name)" } elseif ($video) { "Use each video's file name as its answer" } else { "Use each picture's file name as its answer" }
    $c.PrGo.Content = $GoText
    $ex = @($Examples | Select-Object -First 3 | ForEach-Object { "$($_.Name) gives `"$(if ($music) { Get-SongAnswer $_ } else { ConvertTo-AnswerName $_.Name })`"" })
    $c.PrExample.Text = ($ex -join "`n") + "`nYou can change any answer afterwards."
    $script:PicOptions = $null
    $c.PrGo.Add_Click({
        $start = ConvertFrom-Clock $c.PrStart.Text
        if ($null -eq $start) { $c.PrStart.BorderBrush = Get-Brush 'Warn'; return }
        $len = 15; [void][int]::TryParse($c.PrLength.Text, [ref]$len)
        $script:PicOptions = @{ Name = $c.PrName.Text.Trim(); Question = $c.PrQuestion.Text.Trim(); Answers = [bool]$c.PrAnswers.IsChecked
                                Shuffle = [bool]$c.PrShuffle.IsChecked; Start = $start; Length = $len; Kind = $Kind }
        $w.Close()
    })
    $c.PrCancel.Add_Click({ $w.Close() })
    $w.Add_ContentRendered({ $c.PrName.Focus() | Out-Null; $c.PrName.SelectAll() })
    [void]$w.ShowDialog()
    return $script:PicOptions
}

function New-PictureRound {
    <# A round of the given pictures (or songs), one question each. Files that can't be read are counted in $script:PicSkipped. #>
    param($Pictures, [string]$Name, $Options)
    $order = if ($Options.Shuffle) { $rand = New-Object Random; @($Pictures | Sort-Object { $rand.Next() }) } else { @($Pictures) }
    $round = New-Object QuizMakerCore.Round
    $round.Name = $Name
    foreach ($p in $order) {
        try {
            $q = New-Object QuizMakerCore.Question
            $q.Text = $Options.Question
            if ($Options.Kind -eq 'Music') {
                if ($Options.Answers) { $q.Answer = Get-SongAnswer $p }
                $q.Sound = [QuizMakerCore.Store]::AddSound($p.FullName)
                $q.SoundName = $p.Name
                $q.SoundStart = $Options.Start
                $q.SoundLength = $Options.Length
            } elseif ($Options.Kind -eq 'Video') {
                if ($Options.Answers) { $q.Answer = ConvertTo-AnswerName $p.Name }
                $q.Sound = [QuizMakerCore.Store]::AddSound($p.FullName)
                $q.SoundName = $p.Name
                $q.SoundStart = $Options.Start
                $q.SoundLength = $Options.Length
                $q.VideoStill = [QuizMakerCore.Store]::AddVideoStill($p.FullName)
            } else {
                if ($Options.Answers) { $q.Answer = ConvertTo-AnswerName $p.Name }
                $q.Picture = [QuizMakerCore.Store]::AddPicture($p.FullName)
            }
            $round.Questions.Add($q)
        } catch { $script:PicSkipped++; Write-AppLog "Skipped $($p.FullName): $($_.Exception.Message)" }
    }
    return $round
}

function Add-PictureRound {
    <# A round from a folder of pictures (or songs): one question per file. #>
    param([string]$Folder, [string]$Kind = 'Picture')
    $quiz = $script:Quiz
    if (-not $quiz) { return }
    $music = $Kind -eq 'Music'
    $video = $Kind -eq 'Video'
    $what = if ($music) { 'song' } elseif ($video) { 'video' } else { 'picture' }
    if (-not $Folder) { $Folder = Select-PictureFolder "Pick a folder of $($what)s for the round (each $what becomes a question)" }
    if (-not $Folder) { return }
    $pics = Get-FolderPictures $Folder $Kind
    if (-not $pics.Count) {
        $types = if ($music) { '.mp3, .m4a, .wav, .wma, .aac or .flac songs' } elseif ($video) { 'videos (.mp4, .m4v, .mov, .wmv, .avi, .mkv or .webm)' } else { 'pictures (.jpg, .png, .gif or .bmp)' }
        [void](Show-AppMessage "There are no $types in $Folder."); return
    }
    $o = Show-PictureOptions -Title $(if ($music) { 'Music round' } elseif ($video) { 'Video round' } else { 'Picture round' }) -Head "$($pics.Count) $what$(if ($pics.Count -ne 1) { 's' }) found in $(Split-Path -Leaf $Folder)" `
        -NameLabel 'Round name' -Name (Split-Path -Leaf $Folder) -Examples $pics -GoText 'Make the round' -Kind $Kind
    if (-not $o) { return }
    $script:PicSkipped = 0
    $script:Window.Cursor = [Windows.Input.Cursors]::Wait
    try { $round = New-PictureRound $pics $o.Name $o } finally { $script:Window.Cursor = $null }
    $quiz.Rounds.Add($round)
    Select-Item $script:UI.LstRounds $round
    $msg = "Made $($round.Title) with $($round.Questions.Count) $($what)s."
    if ($script:PicSkipped) { $msg += " $script:PicSkipped couldn't be read and were left out." }
    if ($video) { $msg += Get-CastVideoNote $pics }
    Set-Status "$msg Check the answers: they come from the $(if ($music) { 'tags and file names' } else { 'file names' })."
}

function Get-CastVideoNote($Files) {
    <# A note when some videos won't play on a Chromecast as they are. #>
    $bad = @($Files | Where-Object { -not [QuizMakerCore.Store]::IsCastableVideo($_.Name) }).Count
    if (-not $bad) { return '' }
    return " $bad of them $(if ($bad -eq 1) { "isn't" } else { "aren't" }) .mp4, so won't play on a Chromecast until converted."
}

function Add-PictureQuiz {
    <# A whole quiz from a folder of pictures (or songs). Each folder inside it is a round (named after
       the folder); files loose in the folder itself make a round of their own. #>
    param([string]$Folder, [string]$Kind = 'Picture')
    $music = $Kind -eq 'Music'
    $video = $Kind -eq 'Video'
    $what = if ($music) { 'song' } elseif ($video) { 'video' } else { 'picture' }
    if (-not $Folder) { $Folder = Select-PictureFolder "Pick the folder of $($what)s for the quiz. Each folder of $($what)s inside it becomes a round." }
    if (-not $Folder) { return }
    $sets = @()
    $top = Get-FolderPictures $Folder $Kind
    $loose = if ($music) { 'Songs' } elseif ($video) { 'Videos' } else { 'Pictures' }
    if ($top.Count) { $sets += , @($(if (@(Get-ChildItem -LiteralPath $Folder -Directory -ErrorAction SilentlyContinue).Count) { $loose } else { Split-Path -Leaf $Folder }), $top) }
    foreach ($sub in @(Get-ChildItem -LiteralPath $Folder -Directory -ErrorAction SilentlyContinue | Sort-Object Name)) {
        $p = Get-FolderPictures $sub.FullName $Kind
        if ($p.Count) { $sets += , @($sub.Name, $p) }
    }
    if (-not $sets.Count) { [void](Show-AppMessage "There are no $($what)s in $Folder or the folders inside it."); return }
    $total = ($sets | ForEach-Object { $_[1].Count } | Measure-Object -Sum).Sum
    $note = if ($sets.Count -gt 1) { 'Rounds: ' + (($sets | ForEach-Object { "$($_[0]) ($($_[1].Count))" }) -join ', ') } else { "One round. Folders of $($what)s inside the folder would each make a round of their own." }
    $o = Show-PictureOptions -Title $(if ($music) { 'Music quiz' } elseif ($video) { 'Video quiz' } else { 'Picture quiz' }) -Head "$total $($what)s in $($sets.Count) round$(if ($sets.Count -ne 1) { 's' }), from $(Split-Path -Leaf $Folder)" `
        -NameLabel 'Quiz title' -Name (Split-Path -Leaf $Folder) -Note $note -Examples $sets[0][1] -GoText 'Make the quiz' -Kind $Kind
    if (-not $o) { return }
    $script:PicSkipped = 0
    $q = New-Object QuizMakerCore.Quiz
    $q.Title = if ($o.Name) { $o.Name } else { Split-Path -Leaf $Folder }
    $script:Window.Cursor = [Windows.Input.Cursors]::Wait
    try { foreach ($set in $sets) { $q.Rounds.Add((New-PictureRound $set[1] $set[0] $o)) } } finally { $script:Window.Cursor = $null }
    $q.Track()
    Register-Quiz $q
    [QuizMakerCore.Store]::Save($q)
    $script:Quizzes.Insert(0, $q)
    Select-Item $script:UI.LstQuizzes $q
    $msg = "Made the $(if ($music) { 'music' } elseif ($video) { 'video' } else { 'picture' }) quiz $($q.Name): $($q.Rounds.Count) round$(if ($q.Rounds.Count -ne 1) { 's' }), $($q.QuestionCount) $($what)s."
    if ($script:PicSkipped) { $msg += " $script:PicSkipped couldn't be read and were left out." }
    if ($video) { $msg += Get-CastVideoNote @($sets | ForEach-Object { $_[1] }) }
    Set-Status "$msg Check the answers: they come from the $(if ($music) { 'tags and file names' } else { 'file names' })."
    Update-Buttons
}

function Move-Round([int]$By) {
    $quiz = $script:Quiz; $r = Get-SelectedRound
    if (-not $quiz -or -not $r) { return }
    $i = $quiz.Rounds.IndexOf($r); $j = $i + $By
    if ($j -lt 0 -or $j -ge $quiz.Rounds.Count) { return }
    $quiz.Rounds.Move($i, $j)
    Select-Item $script:UI.LstRounds $r
    $script:UI.TxtRoundNo.Text = "Round $($r.Number)"
    Update-Buttons
}

function Remove-Round {
    $quiz = $script:Quiz; $r = Get-SelectedRound
    if (-not $quiz -or -not $r) { return }
    $i = $quiz.Rounds.IndexOf($r)
    $quiz.Rounds.RemoveAt($i)
    $script:Undo = @{ Quiz = $quiz; Round = $r; Index = $i }
    if ($quiz.Rounds.Count) { $script:UI.LstRounds.SelectedIndex = [Math]::Min($i, $quiz.Rounds.Count - 1) } else { Show-Round $null }
    Update-Buttons
    Set-Status "Deleted $($r.Title) ($($r.Questions.Count) questions). Click here to undo." 'Warn' {
        $u = $script:Undo
        if (-not $u) { return }
        $u.Quiz.Rounds.Insert([Math]::Min($u.Index, $u.Quiz.Rounds.Count), $u.Round)
        $script:Undo = $null
        if ($script:Quiz -eq $u.Quiz) { Select-Item $script:UI.LstRounds $u.Round }
        Set-Status 'Round put back.'
    }
}

# ---- Questions ----
function Add-Question {
    $r = Get-SelectedRound
    if (-not $r) { return }
    $q = New-Object QuizMakerCore.Question
    $sel = Get-SelectedQuestion
    $i = if ($sel) { $r.Questions.IndexOf($sel) + 1 } else { $r.Questions.Count }
    $r.Questions.Insert($i, $q)
    Select-Item $script:UI.LstQuestions $q
    $script:UI.TxtQ.Focus() | Out-Null
}

function Move-Question([int]$By) {
    $r = Get-SelectedRound; $q = Get-SelectedQuestion
    if (-not $r -or -not $q) { return }
    $i = $r.Questions.IndexOf($q); $j = $i + $By
    if ($j -lt 0 -or $j -ge $r.Questions.Count) { return }
    $r.Questions.Move($i, $j)
    Select-Item $script:UI.LstQuestions $q
    Show-Question $q
}

function Remove-Question {
    $r = Get-SelectedRound; $q = Get-SelectedQuestion
    if (-not $r -or -not $q) { return }
    $i = $r.Questions.IndexOf($q)
    $r.Questions.RemoveAt($i)
    $script:Undo = @{ Round = $r; Question = $q; Index = $i }
    if ($r.Questions.Count) { $script:UI.LstQuestions.SelectedIndex = [Math]::Min($i, $r.Questions.Count - 1) } else { Show-Question $null }
    Update-Buttons
    $what = if ($q.Text.Trim()) { "`"$($q.Line)`"" } else { 'the question' }
    if ($what.Length -gt 60) { $what = $what.Substring(0, 57) + '..."' }
    Set-Status "Deleted $what. Click here to undo." 'Warn' {
        $u = $script:Undo
        if (-not $u) { return }
        $u.Round.Questions.Insert([Math]::Min($u.Index, $u.Round.Questions.Count), $u.Question)
        $script:Undo = $null
        if ((Get-SelectedRound) -eq $u.Round) { Select-Item $script:UI.LstQuestions $u.Question }
        Set-Status 'Question put back.'
    }
}

function Show-MoveMenu {
    $quiz = $script:Quiz; $r = Get-SelectedRound; $q = Get-SelectedQuestion
    if (-not $quiz -or -not $q) { return }
    $menu = New-Object Windows.Controls.ContextMenu
    $menu.Resources = $script:Window.Resources
    foreach ($other in $quiz.Rounds) {
        if ($other -eq $r) { continue }
        $mi = New-Object Windows.Controls.MenuItem
        $mi.Header = $other.Title
        $mi.Tag = $other
        $mi.Add_Click({
            $to = $this.Tag; $from = Get-SelectedRound; $qq = Get-SelectedQuestion
            if (-not $qq) { return }
            [void]$from.Questions.Remove($qq)
            $to.Questions.Add($qq)
            Set-Status "Moved to $($to.Title) (question $($qq.Number))."
            Update-Buttons
        })
        [void]$menu.Items.Add($mi)
    }
    $menu.PlacementTarget = $script:UI.BtnMoveTo
    $menu.Placement = 'Top'
    $menu.IsOpen = $true
}

function Invoke-Shuffle {
    $r = Get-SelectedRound
    if (-not $r -or $r.Questions.Count -lt 2) { return }
    $quiz = $script:Quiz
    $rand = New-Object Random
    $order = @(@($r.Questions) | Sort-Object { $rand.Next() })
    for ($i = 0; $i -lt $order.Count; $i++) {
        $from = $r.Questions.IndexOf($order[$i])
        if ($from -ne $i) { $r.Questions.Move($from, $i) }
    }
    if ($quiz) { $quiz.Touch() }
    $script:UI.LstQuestions.SelectedIndex = 0
    Set-Status "Shuffled $($r.Title)."
}

# ---- Pictures ----
function Set-QuestionPicture([string]$Path) {
    $q = Get-SelectedQuestion
    if (-not $q) { return }
    if (-not [QuizMakerCore.Store]::IsPicture($Path)) { Set-Status 'Only .jpg, .png, .gif and .bmp pictures can be used.' 'Warn'; return }
    $q.Picture = [QuizMakerCore.Store]::AddPicture($Path)
    Show-Picture
    Set-Status 'Picture added.'
}

function Select-QuestionPicture {
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Title = 'Choose a picture for this question'
    $dlg.Filter = 'Pictures (*.jpg, *.png, *.gif, *.bmp)|*.jpg;*.jpeg;*.png;*.gif;*.bmp'
    if ($dlg.ShowDialog($script:Window)) { Set-QuestionPicture $dlg.FileName }
}

function Copy-ClipboardPicture {
    $q = Get-SelectedQuestion
    if (-not $q) { return }
    if ([Windows.Clipboard]::ContainsFileDropList()) {
        $f = @([Windows.Clipboard]::GetFileDropList()) | Where-Object { [QuizMakerCore.Store]::IsPicture($_) } | Select-Object -First 1
        if ($f) { Set-QuestionPicture $f; return }
    }
    if (-not [Windows.Clipboard]::ContainsImage()) { Set-Status 'There is no picture to paste. Copy one first (right-click a picture, Copy image).' 'Warn'; return }
    $src = [Windows.Clipboard]::GetImage()
    $enc = New-Object Windows.Media.Imaging.PngBitmapEncoder
    $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($src))
    $ms = New-Object IO.MemoryStream
    $enc.Save($ms)
    $q.Picture = [QuizMakerCore.Store]::AddPicture($ms.ToArray(), '.png')
    $ms.Dispose()
    Show-Picture
    Set-Status 'Picture pasted.'
}

# ---------------------------------------------------------------------------
#  Settings
# ---------------------------------------------------------------------------
function Show-Settings {
    $x = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        SizeToContent="Height" Width="480" ResizeMode="NoResize" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        FontFamily="Segoe UI" FontSize="14" Background="{Card}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <StackPanel Margin="22,18,22,16">
    <TextBlock Text="Settings" Style="{StaticResource Head}" FontSize="17"/>
    <DockPanel Margin="0,16,0,0">
      <TextBox x:Name="SetMonths" DockPanel.Dock="Right" Width="64" Height="32" TextAlignment="Center" MaxLength="3"/>
      <TextBlock Text="Warn about questions asked in another quiz within this many months (0: any time)" TextWrapping="Wrap" VerticalAlignment="Center" Margin="0,0,12,0"/>
    </DockPanel>
    <TextBlock Text="Your quizzes and their pictures are kept in" Style="{StaticResource Label}" Margin="0,16,0,4"/>
    <DockPanel>
      <Button x:Name="SetOpen" DockPanel.Dock="Right" Content="Open" Style="{StaticResource Small}" Margin="8,0,0,0"/>
      <TextBox x:Name="SetData" Height="32" IsReadOnly="True"/>
    </DockPanel>
    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,20,0,0">
      <Button x:Name="SetSave" Content="Save" Style="{StaticResource Accent}" MinWidth="84" IsDefault="True"/>
      <Button x:Name="SetCancel" Content="Cancel" MinWidth="84" Margin="0" IsCancel="True"/>
    </StackPanel>
  </StackPanel>
</Window>
'@.Replace('STYLES', $script:Styles)
    $w = New-XamlWindow $x $script:Window
    $w.Title = 'Settings'
    $months = $w.FindName('SetMonths')
    $months.Text = [string]$script:Settings.RecentMonths
    $months.Add_PreviewTextInput({ param($s, $e) if ($e.Text -notmatch '^\d+$') { $e.Handled = $true } })
    $w.FindName('SetData').Text = $script:DataDir
    $w.FindName('SetOpen').Add_Click({ Start-Process -FilePath 'explorer.exe' -ArgumentList "`"$script:DataDir`"" })
    $w.FindName('SetCancel').Add_Click({ $w.Close() })
    $w.FindName('SetSave').Add_Click({
        $n = 0
        if ([int]::TryParse($months.Text, [ref]$n)) { $script:Settings.RecentMonths = $n }
        Save-AppSetting
        Update-Warnings
        $w.Close()
        Set-Status 'Settings saved.'
    })
    [void]$w.ShowDialog()
}

#region SHEETS
# ---------------------------------------------------------------------------
#  Word sheets
# ---------------------------------------------------------------------------
function Get-SafeName([string]$Name) {
    $n = ($Name -replace '[\\/:*?"<>|]', '-').Trim().TrimEnd('.')
    if (-not $n) { $n = 'Quiz' }
    if ($n.Length -gt 80) { $n = $n.Substring(0, 80).Trim() }
    return $n
}

function Get-SheetFolder {
    $f = [string]$script:Settings.SheetFolder
    if ($f -and (Test-Path -LiteralPath $f)) { return $f }
    return (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Quizzes')
}

function Show-SheetMaker {
    $quiz = $script:Quiz
    if (-not $quiz) { return }
    $x = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        SizeToContent="Height" Width="580" ResizeMode="NoResize" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        FontFamily="Segoe UI" FontSize="14" Background="{Card}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <StackPanel Margin="24,18,24,18">
    <TextBlock x:Name="ShHead" Style="{StaticResource Head}" FontSize="17" TextWrapping="Wrap"/>
    <TextBlock Text="Word documents (.docx) to make" Style="{StaticResource Label}" Margin="0,14,0,0"/>
    <CheckBox x:Name="ShQ" Content="Questions"/>
    <CheckBox x:Name="ShA" Content="Answers, for the quizmaster"/>
    <CheckBox x:Name="ShT" Content="Team answer sheets (numbered lines, with the pictures)"/>
    <CheckBox x:Name="ShS" Content="Score sheet"/>
    <TextBlock Text="Options" Style="{StaticResource Label}" Margin="0,16,0,0"/>
    <CheckBox x:Name="ShPage" Content="Each round on a new page"/>
    <CheckBox x:Name="ShLines" Content="Lines to write answers on, on the questions"/>
    <CheckBox x:Name="ShWith" Content="Show the questions on the answers too"/>
    <CheckBox x:Name="ShPts" Content="Show points when a question is worth more than 1"/>
    <Grid Margin="0,12,0,0">
      <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="16"/><ColumnDefinition/></Grid.ColumnDefinitions>
      <StackPanel>
        <TextBlock Text="Paper" Foreground="{Soft}"/>
        <ComboBox x:Name="ShPaper"><ComboBoxItem Tag="A4" Content="A4"/><ComboBoxItem Tag="Letter" Content="US Letter"/></ComboBox>
      </StackPanel>
      <StackPanel Grid.Column="2">
        <TextBlock Text="Text size" Foreground="{Soft}"/>
        <ComboBox x:Name="ShSize"><ComboBoxItem Tag="11" Content="11 point"/><ComboBoxItem Tag="12" Content="12 point"/><ComboBoxItem Tag="14" Content="14 point (larger)"/><ComboBoxItem Tag="16" Content="16 point (largest)"/></ComboBox>
      </StackPanel>
    </Grid>
    <TextBlock Text="Save them in" Style="{StaticResource Label}" Margin="0,16,0,4"/>
    <DockPanel>
      <Button x:Name="ShChoose" DockPanel.Dock="Right" Content="Choose..." Style="{StaticResource Small}" Margin="8,0,0,0"/>
      <TextBox x:Name="ShFolder" Height="32" IsReadOnly="True"/>
    </DockPanel>
    <TextBlock x:Name="ShNote" Foreground="{Soft}" FontSize="12" TextWrapping="Wrap" Margin="2,6,0,0"/>
    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,20,0,0">
      <Button x:Name="ShMake" Content="Make them" Style="{StaticResource Accent}" MinWidth="110" IsDefault="True"/>
      <Button x:Name="ShCancel" Content="Cancel" MinWidth="84" Margin="0" IsCancel="True"/>
    </StackPanel>
  </StackPanel>
</Window>
'@.Replace('STYLES', $script:Styles)
    $w = New-XamlWindow $x $script:Window
    $w.Title = 'Word sheets'
    $c = @{}
    foreach ($n in 'ShHead', 'ShQ', 'ShA', 'ShT', 'ShS', 'ShPage', 'ShLines', 'ShWith', 'ShPts', 'ShPaper', 'ShSize', 'ShChoose', 'ShFolder', 'ShNote', 'ShMake', 'ShCancel') { $c[$n] = $w.FindName($n) }
    $s = $script:Settings
    $c.ShHead.Text = "Word sheets for $($quiz.Name)"
    $c.ShQ.IsChecked = $s.MakeQuestions; $c.ShA.IsChecked = $s.MakeAnswers; $c.ShT.IsChecked = $s.MakeTeam; $c.ShS.IsChecked = $s.MakeScores
    $c.ShPage.IsChecked = $s.NewPagePerRound; $c.ShLines.IsChecked = $s.AnswerLines; $c.ShWith.IsChecked = $s.AnswersWithQuestions; $c.ShPts.IsChecked = $s.ShowPoints
    foreach ($i in $c.ShPaper.Items) { if ($i.Tag -eq $s.Paper) { $c.ShPaper.SelectedItem = $i } }
    if (-not $c.ShPaper.SelectedItem) { $c.ShPaper.SelectedIndex = 0 }
    foreach ($i in $c.ShSize.Items) { if ($i.Tag -eq [string]$s.TextSize) { $c.ShSize.SelectedItem = $i } }
    if (-not $c.ShSize.SelectedItem) { $c.ShSize.SelectedIndex = 1 }
    $script:SheetFolder = Get-SheetFolder
    $c.ShFolder.Text = $script:SheetFolder
    $base = Get-SafeName $quiz.Name
    $c.ShNote.Text = "They go in a folder of their own, `"$base`", inside this one, named `"$base - Questions.docx`" and so on. Ones made before for this quiz are replaced."
    $c.ShChoose.Add_Click({
        $dlg = New-Object HomeTools.FolderDialog
        $dlg.Description = 'Where should the Word sheets go?'
        $dlg.SelectedPath = $script:SheetFolder
        if ($dlg.ShowDialog() -eq 'OK') { $script:SheetFolder = $dlg.SelectedPath; $c.ShFolder.Text = $dlg.SelectedPath }
    })
    $c.ShCancel.Add_Click({ $w.Close() })
    $script:SheetsMade = $null
    $c.ShMake.Add_Click({
        $s.MakeQuestions = [bool]$c.ShQ.IsChecked; $s.MakeAnswers = [bool]$c.ShA.IsChecked; $s.MakeTeam = [bool]$c.ShT.IsChecked; $s.MakeScores = [bool]$c.ShS.IsChecked
        $s.NewPagePerRound = [bool]$c.ShPage.IsChecked; $s.AnswerLines = [bool]$c.ShLines.IsChecked; $s.AnswersWithQuestions = [bool]$c.ShWith.IsChecked; $s.ShowPoints = [bool]$c.ShPts.IsChecked
        $s.Paper = [string]$c.ShPaper.SelectedItem.Tag; $s.TextSize = [int]$c.ShSize.SelectedItem.Tag
        $s.SheetFolder = $script:SheetFolder
        Save-AppSetting
        if (-not ($s.MakeQuestions -or $s.MakeAnswers -or $s.MakeTeam -or $s.MakeScores)) { $c.ShNote.Text = 'Tick at least one sheet to make.'; $c.ShNote.Foreground = Get-Brush 'Warn'; return }
        $o = New-Object QuizMakerCore.SheetOptions
        $o.NewPagePerRound = $s.NewPagePerRound; $o.AnswerLines = $s.AnswerLines; $o.AnswersWithQuestions = $s.AnswersWithQuestions
        $o.ShowPoints = $s.ShowPoints; $o.Letter = ($s.Paper -eq 'Letter'); $o.FontSize = $s.TextSize
        # Each quiz gets a folder of its own inside the chosen one, so quizzes don't mix.
        $folder = Join-Path $script:SheetFolder $base
        if (-not (Test-Path -LiteralPath $folder)) { New-Item -ItemType Directory -Path $folder -Force | Out-Null }
        $made = New-Object Collections.Generic.List[string]
        $jobs = @()
        if ($s.MakeQuestions) { $jobs += , @('Questions', { param($q, $o, $p) [QuizMakerCore.Sheets]::QuestionSheet($q, $o, $p) }) }
        if ($s.MakeAnswers)   { $jobs += , @('Answers', { param($q, $o, $p) [QuizMakerCore.Sheets]::AnswerSheet($q, $o, $p) }) }
        if ($s.MakeTeam)      { $jobs += , @('Team answer sheet', { param($q, $o, $p) [QuizMakerCore.Sheets]::TeamSheet($q, $o, $p) }) }
        if ($s.MakeScores)    { $jobs += , @('Scores', { param($q, $o, $p) [QuizMakerCore.Sheets]::ScoreSheet($q, $o, $p) }) }
        $w.Cursor = [Windows.Input.Cursors]::Wait
        try {
            foreach ($j in $jobs) {
                $path = Join-Path $folder "$base - $($j[0]).docx"
                try { & $j[1] $quiz $o $path; $made.Add($path) }
                catch [IO.IOException] {
                    $w.Cursor = $null
                    [void](Show-AppMessage "`"$([IO.Path]::GetFileName($path))`" couldn't be saved. Is it open in Word? Close it there and press Make them again.`n`n($($_.Exception.Message))" 'Word sheets' 'OK' $null $w)
                    return
                }
            }
        } finally { $w.Cursor = $null }
        $script:SheetsMade = $made
        Write-AppLog "Made $($made.Count) Word sheet(s) for $($quiz.Name) in $folder"
        $w.Close()
    })
    [void]$w.ShowDialog()
    $made = $script:SheetsMade
    if (-not $made -or -not $made.Count) { return }
    $names = ($made | ForEach-Object { '  ' + [IO.Path]::GetFileName($_) }) -join "`n"
    $open = Show-AppMessage "Made $($made.Count) Word document$(if ($made.Count -ne 1) { 's' }) in $(Split-Path -Parent $made[0]):`n`n$names" 'Word sheets' 'Open them' 'Close'
    if ($open) { foreach ($p in $made) { try { Start-Process -FilePath $p } catch { Write-AppLog "Couldn't open $p : $($_.Exception.Message)" } } }
    $script:LastSheetFolder = Split-Path -Parent $made[0]
    Set-Status "Word sheets made in $(Split-Path -Parent $made[0]). Click here to open the folder." 'Soft' {
        Start-Process -FilePath 'explorer.exe' -ArgumentList "`"$script:LastSheetFolder`""
    }
}
#endregion SHEETS

#region IMPORT
# ---------------------------------------------------------------------------
#  Importing quizzes typed in Word
# ---------------------------------------------------------------------------
function Get-QuizBaseName([string]$Path) {
    $n = [IO.Path]::GetFileNameWithoutExtension($Path)
    return ($n -replace '(?i)\s*[\(\[\-]?\s*(questions?|answers?|answer sheet)\s*[\)\]]?\s*$', '').Trim()
}

function Test-AnswersFile([string]$Path) {
    return ([IO.Path]::GetFileNameWithoutExtension($Path) -match '(?i)\banswers?\b')
}

function ConvertTo-Docx {
    <# Old .doc files through Word (when it's installed), each saved as a .docx in a temporary folder.
       Word runs in a separate, hidden PowerShell, so a stuck Word can't freeze the app: it's stopped
       after a while. Returns @{ <.doc path> = <.docx path> } for the ones that worked. #>
    param([string[]]$Paths)
    $out = @{}
    if (-not $Paths) { return $out }
    $dir = Join-Path ([IO.Path]::GetTempPath()) ('QuizMaker-' + [Guid]::NewGuid().ToString('N').Substring(0, 8))
    New-Item -ItemType Directory -Path $dir -Force | Out-Null
    $pairs = @()
    $i = 0
    foreach ($p in $Paths) { $i++; $pairs += , @($p, (Join-Path $dir "$i.docx")) }
    # One line per file (a single pair in @( ) would be flattened into two strings).
    $list = ($pairs | ForEach-Object { "`$items += , @('{0}', '{1}')" -f $_[0].Replace("'", "''"), $_[1].Replace("'", "''") }) -join "`r`n"
    $code = @"
`$ErrorActionPreference = 'Stop'
`$w = New-Object -ComObject Word.Application
`$w.Visible = `$false; `$w.DisplayAlerts = 0
`$items = @()
$list
try {
    foreach (`$pr in `$items) {
        try { `$d = `$w.Documents.Open(`$pr[0], `$false, `$true, `$false); `$d.SaveAs2(`$pr[1], 16); `$d.Close(0) } catch { `$null = `$_ }
    }
} finally { if (`$w.Documents.Count -eq 0) { `$w.Quit() } }   # never closes a Word you have open
"@
    $enc = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($code))
    $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $proc = Start-Process -FilePath $ps -ArgumentList '-NoProfile', '-NonInteractive', '-EncodedCommand', $enc -WindowStyle Hidden -PassThru
    if (-not $proc.WaitForExit((30 + 15 * $Paths.Count) * 1000)) {
        try { $proc.Kill() } catch { Write-Verbose 'already ended' }
        Write-AppLog 'Word took too long to open the old .doc file(s) and was stopped.'
    }
    foreach ($pr in $pairs) { if (Test-Path -LiteralPath $pr[1]) { $out[$pr[0]] = $pr[1] } }
    if (-not $out.Count) { Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue }
    return $out
}

function Import-WordQuizzes {
    param([string[]]$Files)
    if (-not $Files) {
        $dlg = New-Object Microsoft.Win32.OpenFileDialog
        $dlg.Title = 'Pick the Word quizzes to import'
        $dlg.Filter = 'Word documents (*.docx, *.doc)|*.docx;*.doc'
        $dlg.Multiselect = $true
        if (-not $dlg.ShowDialog($script:Window)) { return }
        $Files = $dlg.FileNames
    }
    $files = @($Files)

    # Pair each questions file with its answers file (picked too, or beside it in the same folder).
    $groups = [ordered]@{}
    foreach ($f in $files) {
        $key = (Join-Path (Split-Path -Parent $f) (Get-QuizBaseName $f)).ToLowerInvariant()
        if (-not $groups.Contains($key)) { $groups[$key] = @{ Q = $null; A = $null } }
        if (Test-AnswersFile $f) { $groups[$key].A = $f } else { $groups[$key].Q = $f }
    }
    foreach ($g in $groups.Values) {
        if ($g.Q -and -not $g.A) {
            $dir = Split-Path -Parent $g.Q; $base = Get-QuizBaseName $g.Q
            $g.A = Get-ChildItem -LiteralPath $dir -File -ErrorAction SilentlyContinue |
                Where-Object { $_.Extension -in '.docx', '.doc' -and $_.FullName -ne $g.Q -and (Test-AnswersFile $_.Name) -and (Get-QuizBaseName $_.FullName) -eq $base } |
                Select-Object -First 1 -ExpandProperty FullName
        }
    }

    $rows = New-Object Collections.Generic.List[object]
    $script:Window.Cursor = [Windows.Input.Cursors]::Wait
    $docs = @($groups.Values | ForEach-Object { $_.Q; $_.A } | Where-Object { $_ -and [IO.Path]::GetExtension($_) -eq '.doc' })
    $converted = @{}
    if ($docs.Count) {
        $wordThere = $null -ne (Get-Item 'Registry::HKEY_CLASSES_ROOT\Word.Application' -ErrorAction SilentlyContinue)
        if ($wordThere) { Set-Status "Opening $($docs.Count) old .doc file(s) in Word..."; $converted = ConvertTo-Docx $docs }
    }
    try {
        foreach ($g in $groups.Values) {
            $main = if ($g.Q) { $g.Q } else { $g.A }
            $row = [pscustomobject]@{ Use = $true; Title = ''; Info = ''; Files = ''; Result = $null; Problem = $null }
            try {
                $paths = @{}
                foreach ($k in 'Q', 'A') {
                    $p = $g[$k]
                    if (-not $p) { continue }
                    if ([IO.Path]::GetExtension($p) -eq '.doc') {
                        if (-not $converted.ContainsKey($p)) {
                            throw "Old .doc files need Word to read them, and Word couldn't open this one. Open it in Word or LibreOffice, save it as .docx, then import that."
                        }
                        $p = $converted[$p]
                    }
                    $paths[$k] = $p
                }
                $res = [QuizMakerCore.Importer]::Parse([QuizMakerCore.Importer]::ReadDocx($paths[$(if ($g.Q) { 'Q' } else { 'A' })]), (Get-QuizBaseName $main))
                if ($g.Q -and $g.A) {
                    $ans = [QuizMakerCore.Importer]::Parse([QuizMakerCore.Importer]::ReadDocx($paths.A), (Get-QuizBaseName $g.A))
                    [QuizMakerCore.Importer]::MergeAnswers($res, $ans)
                }
                $res.Quiz.Date = (Get-Item -LiteralPath $main).LastWriteTime.ToString('yyyy-MM-dd')
                $row.Result = $res
                $row.Title = $res.Quiz.Title
                $row.Info = $res.Summary + $(if ($res.Notes.Count) { '. ' + ($res.Notes -join ' ') } else { '' })
                $row.Use = $res.Quiz.QuestionCount -gt 0
                if (-not $row.Use) { $row.Info = "No numbered questions were found in it." }
            } catch {
                $row.Title = [IO.Path]::GetFileNameWithoutExtension($main)
                $row.Info = "Couldn't be read: $($_.Exception.Message)"
                $row.Use = $false
                Write-AppLog "Import of $main failed: $($_.Exception.Message)"
            }
            $row.Files = ([IO.Path]::GetFileName($main)) + $(if ($g.Q -and $g.A) { "  +  " + [IO.Path]::GetFileName($g.A) } else { '' })
            $rows.Add($row)
        }
    } finally {
        $script:Window.Cursor = $null
        foreach ($t in $converted.Values) { Remove-Item -LiteralPath (Split-Path -Parent $t) -Recurse -Force -ErrorAction SilentlyContinue }
    }
    if (-not $rows.Count) { return }

    $x = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="760" Height="520" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        FontFamily="Segoe UI" FontSize="14" Background="{Card}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <DockPanel Margin="22,18,22,16">
    <TextBlock DockPanel.Dock="Top" Text="Quizzes found" Style="{StaticResource Head}" FontSize="17"/>
    <TextBlock DockPanel.Dock="Top" Foreground="{Soft}" TextWrapping="Wrap" Margin="0,6,0,10"
               Text="Untick any you don't want. Each one becomes a new quiz here; the Word files are only read, never changed."/>
    <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,14,0,0">
      <Button x:Name="ImGo" Content="Import" Style="{StaticResource Accent}" MinWidth="96" IsDefault="True"/>
      <Button x:Name="ImCancel" Content="Cancel" MinWidth="84" Margin="0" IsCancel="True"/>
    </StackPanel>
    <Border BorderBrush="{Line}" BorderThickness="1" CornerRadius="6">
      <ListBox x:Name="ImList" BorderThickness="0" Background="Transparent" ScrollViewer.HorizontalScrollBarVisibility="Disabled">
        <ListBox.ItemTemplate><DataTemplate>
          <DockPanel>
            <CheckBox DockPanel.Dock="Left" IsChecked="{Binding Use}" VerticalAlignment="Top" Margin="0,2,10,0"/>
            <StackPanel>
              <TextBlock Text="{Binding Title}" FontWeight="SemiBold" TextTrimming="CharacterEllipsis"/>
              <TextBlock Text="{Binding Info}" Foreground="{Soft}" FontSize="12" TextWrapping="Wrap" Margin="0,2,0,0"/>
              <TextBlock Text="{Binding Files}" Foreground="{Soft}" FontSize="12" TextTrimming="CharacterEllipsis" Margin="0,2,0,0"/>
            </StackPanel>
          </DockPanel>
        </DataTemplate></ListBox.ItemTemplate>
      </ListBox>
    </Border>
  </DockPanel>
</Window>
'@.Replace('STYLES', $script:Styles)
    $w = New-XamlWindow $x $script:Window
    $w.Title = 'Import Word quizzes'
    $w.FindName('ImList').ItemsSource = $rows
    $script:ImportGo = $false
    $w.FindName('ImGo').Add_Click({ $script:ImportGo = $true; $w.Close() })
    $w.FindName('ImCancel').Add_Click({ $w.Close() })
    [void]$w.ShowDialog()
    if (-not $script:ImportGo) { return }

    $added = @()
    foreach ($row in $rows) {
        if (-not $row.Use -or -not $row.Result) { continue }
        $q = $row.Result.Quiz
        Register-Quiz $q
        [QuizMakerCore.Store]::Save($q)
        $script:Quizzes.Insert(0, $q)
        $added += $q
    }
    if (-not $added.Count) { Set-Status 'Nothing was imported.'; return }
    Select-Item $script:UI.LstQuizzes $added[0]
    $n = ($added | ForEach-Object { $_.QuestionCount } | Measure-Object -Sum).Sum
    Set-Status "Imported $($added.Count) quiz$(if ($added.Count -ne 1) { 'zes' }) ($n questions). Look through them to check the answers came across right." 'Good'
    Update-Buttons
}
#endregion IMPORT

#region BANK
# ---------------------------------------------------------------------------
#  Question bank: every question in every quiz
# ---------------------------------------------------------------------------
function Show-Bank {
    $quiz = $script:Quiz; $round = Get-SelectedRound
    if (-not $quiz) { return }
    if (-not $round) {
        if (-not $quiz.Rounds.Count) { $r = New-Object QuizMakerCore.Round; $quiz.Rounds.Add($r) }
        $script:UI.LstRounds.SelectedIndex = 0
        $round = Get-SelectedRound
    }
    $x = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="900" Height="680" MinWidth="640" MinHeight="420" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        FontFamily="Segoe UI" FontSize="14" Background="{Card}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <DockPanel Margin="20,16,20,14">
    <DockPanel DockPanel.Dock="Top">
      <TextBlock x:Name="BkCount" DockPanel.Dock="Right" Foreground="{Soft}" VerticalAlignment="Center"/>
      <TextBlock Text="Question bank" Style="{StaticResource Head}" FontSize="17"/>
    </DockPanel>
    <Grid DockPanel.Dock="Top" Margin="0,12,0,0">
      <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
      <TextBox x:Name="BkFind" Height="34"/>
      <StackPanel x:Name="BkHint" Orientation="Horizontal" Margin="11,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False">
        <TextBlock Text="&#xE721;" FontFamily="Segoe MDL2 Assets" FontSize="12" Foreground="{Soft}" VerticalAlignment="Center" Margin="0,1,8,0"/>
        <TextBlock Text="Search questions, answers, quizzes and rounds" Foreground="{Soft}" VerticalAlignment="Center"/>
      </StackPanel>
      <Button x:Name="BkClearFind" Grid.Column="1" Content="Clear" Style="{StaticResource Small}" Height="34" Margin="8,0,0,0" IsEnabled="False" ToolTip="Empty the search box"/>
    </Grid>
    <WrapPanel DockPanel.Dock="Top" Margin="0,4,0,8">
      <CheckBox x:Name="BkHideThis" Content="Hide this quiz's questions" Margin="0,8,20,0"/>
      <CheckBox x:Name="BkHideRecent" Margin="0,8,0,0"/>
    </WrapPanel>
    <DockPanel DockPanel.Dock="Bottom" Margin="0,12,0,0">
      <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
        <Button x:Name="BkAdd" Style="{StaticResource Accent}" IsEnabled="False"/>
        <Button x:Name="BkClose" Content="Close" MinWidth="84" Margin="0" IsCancel="True"/>
      </StackPanel>
      <StackPanel Orientation="Horizontal">
        <Button x:Name="BkRandom" Content="Pick at random"/>
        <TextBox x:Name="BkHowMany" Width="54" Height="32" TextAlignment="Center" MaxLength="3" Text="10" ToolTip="How many questions to pick"/>
        <TextBlock x:Name="BkNote" Foreground="{Soft}" VerticalAlignment="Center" Margin="12,0,12,0" TextWrapping="Wrap"/>
      </StackPanel>
    </DockPanel>
    <Border BorderBrush="{Line}" BorderThickness="1" CornerRadius="6">
      <Grid>
        <TextBlock x:Name="BkEmpty" Foreground="{Soft}" TextWrapping="Wrap" TextAlignment="Center" HorizontalAlignment="Center" VerticalAlignment="Center" Margin="40"/>
        <ListBox x:Name="BkList" BorderThickness="0" Background="Transparent" SelectionMode="Extended" ScrollViewer.HorizontalScrollBarVisibility="Disabled"
                 VirtualizingPanel.IsVirtualizing="True" VirtualizingPanel.VirtualizationMode="Recycling">
          <ListBox.ItemTemplate><DataTemplate>
            <DockPanel>
              <TextBlock DockPanel.Dock="Right" Text="&#xEB9F;" FontFamily="Segoe MDL2 Assets" Foreground="{Soft}" Margin="10,2,0,0" VerticalAlignment="Top">
                <TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Visibility" Value="Collapsed"/>
                  <Style.Triggers><DataTrigger Binding="{Binding HasPicture}" Value="True"><Setter Property="Visibility" Value="Visible"/></DataTrigger></Style.Triggers></Style></TextBlock.Style>
              </TextBlock>
              <StackPanel>
                <TextBlock Text="{Binding Line}" TextTrimming="CharacterEllipsis"/>
                <TextBlock Text="{Binding AnswerLine}" Foreground="{Good}" FontSize="12" TextTrimming="CharacterEllipsis" Margin="0,2,0,0"/>
                <TextBlock Text="{Binding From}" Foreground="{Soft}" FontSize="12" TextTrimming="CharacterEllipsis" Margin="0,1,0,0"/>
              </StackPanel>
            </DockPanel>
          </DataTemplate></ListBox.ItemTemplate>
        </ListBox>
      </Grid>
    </Border>
  </DockPanel>
</Window>
'@.Replace('STYLES', $script:Styles)
    $w = New-XamlWindow $x $script:Window
    $w.Title = 'Question bank'
    $c = @{}
    foreach ($n in 'BkCount', 'BkFind', 'BkClearFind', 'BkHint', 'BkHideThis', 'BkHideRecent', 'BkAdd', 'BkClose', 'BkRandom', 'BkHowMany', 'BkNote', 'BkEmpty', 'BkList') { $c[$n] = $w.FindName($n) }
    $months = [int]$script:Settings.RecentMonths
    $c.BkHideRecent.Content = if ($months -gt 0) { "Hide ones asked in the last $months months" } else { 'Hide ones asked before' }
    $c.BkHideThis.IsChecked = $true
    $all = [QuizMakerCore.BankItem]::Build($script:Quizzes)
    $inThis = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($rr in $quiz.Rounds) { foreach ($qq in $rr.Questions) { [void]$inThis.Add([QuizMakerCore.Store]::Key($qq)) } }
    $since = if ($months -gt 0) { (Get-Date).AddMonths(-$months) } else { [datetime]::MaxValue }
    $c.BkAdd.Content = "Add to $($round.Title)"
    $c.BkHowMany.Add_PreviewTextInput({ param($s, $e) if ($e.Text -notmatch '^\d+$') { $e.Handled = $true } })

    $script:BankShown = @()
    $filter = {
        $words = @([QuizMakerCore.Store]::Normal($c.BkFind.Text) -split ' ' | Where-Object { $_ })
        $hideThis = [bool]$c.BkHideThis.IsChecked; $hideRecent = [bool]$c.BkHideRecent.IsChecked
        $shown = New-Object Collections.Generic.List[object]
        foreach ($b in $all) {
            if ($hideThis -and ($b.Quiz -eq $quiz -or $inThis.Contains($b.Key))) { continue }
            if ($hideRecent -and $b.LastAsked -ge $since -and $b.LastAsked -ne [datetime]::MinValue) { continue }
            $ok = $true
            foreach ($wd in $words) { if (-not $b.Search.Contains($wd)) { $ok = $false; break } }
            if ($ok) { $shown.Add($b) }
        }
        $script:BankShown = $shown
        $c.BkList.ItemsSource = $shown
        $c.BkCount.Text = "$($shown.Count) of $($all.Count) questions"
        $c.BkEmpty.Text = if ($all.Count -le $inThis.Count -and $hideThis) { 'Your other quizzes have no questions yet. Questions you write or import show up here, to use again.' }
                          elseif ($shown.Count -eq 0) { 'No questions match.' } else { '' }
        $c.BkEmpty.Visibility = if ($shown.Count) { 'Collapsed' } else { 'Visible' }
    }
    $typing = New-Object Windows.Threading.DispatcherTimer
    $typing.Interval = [TimeSpan]::FromMilliseconds(220)
    $typing.Add_Tick({ $typing.Stop(); & $filter })
    $c.BkFind.Add_TextChanged({ $c.BkHint.Visibility = if ($c.BkFind.Text) { 'Collapsed' } else { 'Visible' }; $c.BkClearFind.IsEnabled = [bool]$c.BkFind.Text; $typing.Stop(); $typing.Start() })
    $c.BkClearFind.Add_Click({ $c.BkFind.Clear(); [void]$c.BkFind.Focus() })
    $c.BkHideThis.Add_Click({ & $filter }); $c.BkHideRecent.Add_Click({ & $filter })
    $c.BkList.Add_SelectionChanged({
        $n = $c.BkList.SelectedItems.Count
        $c.BkAdd.IsEnabled = $n -gt 0
        $c.BkAdd.Content = if ($n -gt 1) { "Add $n to $($round.Title)" } else { "Add to $($round.Title)" }
    })
    $addItems = {
        param($Items)
        $list = @($Items)
        if (-not $list.Count) { return }
        foreach ($b in $list) { $round.Questions.Add($b.Question.Copy()) }
        foreach ($b in $list) { [void]$inThis.Add($b.Key) }
        $c.BkNote.Text = "Added $($list.Count) to $($round.Title)."
        & $filter
    }
    $c.BkAdd.Add_Click({ & $addItems $c.BkList.SelectedItems })
    $c.BkList.Add_MouseDoubleClick({ if ($c.BkList.SelectedItem) { & $addItems @($c.BkList.SelectedItem) } })
    $c.BkRandom.Add_Click({
        $n = 0; [void][int]::TryParse($c.BkHowMany.Text, [ref]$n)
        if ($n -le 0) { return }
        $pool = @($script:BankShown | Where-Object { $_.LastAsked -lt $since -or $_.LastAsked -eq [datetime]::MinValue })
        if (-not $pool.Count) { $c.BkNote.Text = 'None of these are old enough to ask again.'; return }
        $rand = New-Object Random
        & $addItems @($pool | Sort-Object { $rand.Next() } | Select-Object -First $n)
    })
    $c.BkClose.Add_Click({ $w.Close() })
    & $filter
    $w.Add_ContentRendered({ $c.BkFind.Focus() | Out-Null })
    [void]$w.ShowDialog()
    $typing.Stop()
    Update-Buttons
}
#endregion BANK

#region SCORES
# ---------------------------------------------------------------------------
#  Scores: a table of teams and rounds
# ---------------------------------------------------------------------------
function ConvertTo-Points([string]$Text) {
    $t = $Text.Trim()
    if (-not $t) { return $null }
    $v = 0.0
    if ([double]::TryParse($t, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::CurrentCulture, [ref]$v)) { return $v }
    if ([double]::TryParse($t.Replace(',', '.'), [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$v)) { return $v }
    return $null
}

function Format-Points([double]$Value) {
    if ($Value -eq [Math]::Floor($Value)) { return $Value.ToString('0') }
    return $Value.ToString('0.#')
}

function Show-Scores {
    param([QuizMakerCore.Quiz]$Quiz = $script:Quiz, [Windows.Window]$Owner = $script:Window)
    if (-not $Quiz -or -not $Quiz.Rounds.Count) { return $false }
    $x = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="760" Height="560" MinWidth="520" MinHeight="360" ShowInTaskbar="False" WindowStartupLocation="CenterOwner" Topmost="True"
        FontFamily="Segoe UI" FontSize="14" Background="{Card}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <DockPanel Margin="20,16,20,14">
    <TextBlock x:Name="ScHead" DockPanel.Dock="Top" Style="{StaticResource Head}" FontSize="17" TextTrimming="CharacterEllipsis"/>
    <TextBlock DockPanel.Dock="Top" Foreground="{Soft}" TextWrapping="Wrap" Margin="0,6,0,10" Text="Type each team's score for each round (halves are fine). Leave a box empty if that round hasn't been marked yet."/>
    <DockPanel DockPanel.Dock="Bottom" Margin="0,12,0,0">
      <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
        <Button x:Name="ScSave" Content="Save" Style="{StaticResource Accent}" MinWidth="84"/>
        <Button x:Name="ScCancel" Content="Cancel" MinWidth="84" Margin="0" IsCancel="True"/>
      </StackPanel>
      <StackPanel Orientation="Horizontal">
        <TextBox x:Name="ScNewTeam" Width="200" Height="32" ToolTip="A new team's name"/>
        <Button x:Name="ScAddTeam" Content="Add team" Margin="8,0,0,0"/>
      </StackPanel>
    </DockPanel>
    <Border BorderBrush="{Line}" BorderThickness="1" CornerRadius="6">
      <ScrollViewer HorizontalScrollBarVisibility="Auto" VerticalScrollBarVisibility="Auto">
        <Grid x:Name="ScGrid" Margin="10"/>
      </ScrollViewer>
    </Border>
  </DockPanel>
</Window>
'@.Replace('STYLES', $script:Styles)
    $w = New-XamlWindow $x $Owner
    $w.Title = 'Scores'
    $grid = $w.FindName('ScGrid'); $newTeam = $w.FindName('ScNewTeam')
    $w.FindName('ScHead').Text = "Scores: $($Quiz.Name)"
    $rounds = @($Quiz.Rounds)
    $script:ScoreTeams = New-Object Collections.Generic.List[string]
    foreach ($t in $Quiz.TeamList) { $script:ScoreTeams.Add($t) }
    foreach ($s in $Quiz.Scores) { if ($s.Team -and -not ($script:ScoreTeams | Where-Object { $_ -eq $s.Team })) { $script:ScoreTeams.Add($s.Team) } }
    $script:ScoreBoxes = @{}      # "team|roundId" -> TextBox
    $script:ScoreTotals = @{}     # team -> TextBlock

    $updateTotal = {
        param([string]$Team)
        $sum = 0.0
        foreach ($r in $rounds) { $v = ConvertTo-Points $script:ScoreBoxes["$Team|$($r.Id)"].Text; if ($null -ne $v) { $sum += $v } }
        $script:ScoreTotals[$Team].Text = Format-Points $sum
    }
    $build = {
        # Keep what's been typed so far.
        $typed = @{}
        foreach ($k in $script:ScoreBoxes.Keys) { $typed[$k] = $script:ScoreBoxes[$k].Text }
        $grid.Children.Clear(); $grid.RowDefinitions.Clear(); $grid.ColumnDefinitions.Clear()
        $script:ScoreBoxes = @{}; $script:ScoreTotals = @{}
        $col = New-Object Windows.Controls.ColumnDefinition; $col.Width = New-Object Windows.GridLength 200; $grid.ColumnDefinitions.Add($col)
        foreach ($r in $rounds) { $col = New-Object Windows.Controls.ColumnDefinition; $col.Width = New-Object Windows.GridLength 84; $grid.ColumnDefinitions.Add($col) }
        $col = New-Object Windows.Controls.ColumnDefinition; $col.Width = New-Object Windows.GridLength 80; $grid.ColumnDefinitions.Add($col)
        $col = New-Object Windows.Controls.ColumnDefinition; $col.Width = New-Object Windows.GridLength 40; $grid.ColumnDefinitions.Add($col)
        $grid.RowDefinitions.Add((New-Object Windows.Controls.RowDefinition))
        $add = { param($el, $row, $colI) [Windows.Controls.Grid]::SetRow($el, $row); [Windows.Controls.Grid]::SetColumn($el, $colI); [void]$grid.Children.Add($el) }
        $h = New-Object Windows.Controls.TextBlock; $h.Text = 'Team'; $h.FontWeight = 'SemiBold'; $h.Margin = '4,0,0,8'; & $add $h 0 0
        for ($i = 0; $i -lt $rounds.Count; $i++) {
            $h = New-Object Windows.Controls.TextBlock; $h.Text = "Round $($i + 1)`n($($rounds[$i].MaxPoints))"; $h.TextAlignment = 'Center'; $h.FontWeight = 'SemiBold'; $h.Margin = '0,0,0,8'
            $h.ToolTip = $rounds[$i].Title
            & $add $h 0 ($i + 1)
        }
        $h = New-Object Windows.Controls.TextBlock; $h.Text = 'Total'; $h.TextAlignment = 'Center'; $h.FontWeight = 'SemiBold'; $h.VerticalAlignment = 'Bottom'; $h.Margin = '0,0,0,8'; & $add $h 0 ($rounds.Count + 1)
        $row = 1
        foreach ($team in @($script:ScoreTeams)) {
            $grid.RowDefinitions.Add((New-Object Windows.Controls.RowDefinition))
            $n = New-Object Windows.Controls.TextBlock; $n.Text = $team; $n.VerticalAlignment = 'Center'; $n.TextTrimming = 'CharacterEllipsis'; $n.Margin = '4,0,8,0'; & $add $n $row 0
            for ($i = 0; $i -lt $rounds.Count; $i++) {
                $tb = New-Object Windows.Controls.TextBox
                $tb.Height = 32; $tb.Margin = '4,3'; $tb.TextAlignment = 'Center'; $tb.MaxLength = 6
                $key = "$team|$($rounds[$i].Id)"
                $tb.Text = if ($typed.ContainsKey($key)) { $typed[$key] } elseif ($Quiz.HasScore($team, $rounds[$i].Id)) { Format-Points $Quiz.GetScore($team, $rounds[$i].Id) } else { '' }
                $tb.Tag = $team
                $tb.Add_TextChanged({ & $updateTotal $this.Tag })
                $tb.Add_GotKeyboardFocus({ $this.SelectAll() })
                $script:ScoreBoxes[$key] = $tb
                & $add $tb $row ($i + 1)
            }
            $tot = New-Object Windows.Controls.TextBlock; $tot.FontWeight = 'SemiBold'; $tot.TextAlignment = 'Center'; $tot.VerticalAlignment = 'Center'
            $script:ScoreTotals[$team] = $tot
            & $add $tot $row ($rounds.Count + 1)
            $del = New-Object Windows.Controls.Button
            $del.Content = [string][char]0xE711; $del.FontFamily = 'Segoe MDL2 Assets'; $del.FontSize = 11; $del.Padding = '6,4'; $del.Margin = '4,3,0,3'
            $del.ToolTip = "Take $team off"; $del.Tag = $team
            $del.Add_Click({ [void]$script:ScoreTeams.Remove($this.Tag); & $build })
            & $add $del $row ($rounds.Count + 2)
            & $updateTotal $team
            $row++
        }
        if (-not $script:ScoreTeams.Count) {
            $grid.RowDefinitions.Add((New-Object Windows.Controls.RowDefinition))
            $e = New-Object Windows.Controls.TextBlock; $e.Text = 'No teams yet: type a team name below and press Add team.'; $e.Foreground = Get-Brush 'Soft'; $e.Margin = '4,10,0,0'
            [Windows.Controls.Grid]::SetColumnSpan($e, $rounds.Count + 3); & $add $e 1 0
        }
    }
    $addTeam = {
        $t = $newTeam.Text.Trim()
        if (-not $t) { return }
        if (-not ($script:ScoreTeams | Where-Object { $_ -eq $t })) { $script:ScoreTeams.Add($t) }
        $newTeam.Text = ''
        & $build
        $newTeam.Focus() | Out-Null
    }
    $w.FindName('ScAddTeam').Add_Click($addTeam)
    $newTeam.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Return') { $e.Handled = $true; & $addTeam } })
    $script:ScoresSaved = $false
    $w.FindName('ScSave').Add_Click({
        $Quiz.Scores.Clear()
        foreach ($team in $script:ScoreTeams) {
            foreach ($r in $rounds) {
                $v = ConvertTo-Points $script:ScoreBoxes["$team|$($r.Id)"].Text
                if ($null -ne $v) { $Quiz.SetScore($team, $r.Id, $v) }
            }
        }
        $Quiz.Teams = ($script:ScoreTeams -join "`r`n")
        $Quiz.Touch()
        $script:ScoresSaved = $true
        $w.Close()
    })
    $w.FindName('ScCancel').Add_Click({ $w.Close() })
    & $build
    [void]$w.ShowDialog()
    if ($script:ScoresSaved -and $Owner -eq $script:Window) { Set-Status 'Scores saved.' }
    return $script:ScoresSaved
}
#endregion SCORES

#region NIGHT
# ---------------------------------------------------------------------------
#  Quiz night: the quiz full screen on the TV or a second screen
# ---------------------------------------------------------------------------
function Get-Screens {
    $list = @()
    $i = 1
    foreach ($s in [System.Windows.Forms.Screen]::AllScreens) {
        $b = $s.Bounds
        $name = "Screen $i  ($($b.Width) x $($b.Height))" + $(if ($s.Primary) { ', the main screen' } else { '' })
        $list += [pscustomobject]@{ Name = $name; Device = $s.DeviceName; Screen = $s; Primary = $s.Primary }
        $i++
    }
    return $list
}

function Show-NightSetup {
    $quiz = $script:Quiz
    $x = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        SizeToContent="Height" Width="520" ResizeMode="NoResize" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        FontFamily="Segoe UI" FontSize="14" Background="{Card}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <StackPanel Margin="24,18,24,18">
    <TextBlock x:Name="NsHead" Style="{StaticResource Head}" FontSize="17" TextWrapping="Wrap"/>
    <TextBlock Text="Show it on" Style="{StaticResource Label}" Margin="0,14,0,0"/>
    <ComboBox x:Name="NsScreen"/>
    <TextBlock x:Name="NsScreenNote" Foreground="{Soft}" FontSize="12" TextWrapping="Wrap" Margin="2,6,0,0"/>
    <DockPanel Margin="0,8,0,0">
      <Button x:Name="NsCastAdd" DockPanel.Dock="Right" Content="Add" Style="{StaticResource Small}" Margin="8,0,0,0"/>
      <TextBlock DockPanel.Dock="Left" Text="Chromecast not listed? Its address:" Foreground="{Soft}" FontSize="12" VerticalAlignment="Center" Margin="2,0,8,0"/>
      <TextBox x:Name="NsCastIp" Height="28" ToolTip="The Chromecast's address on your network, such as 192.168.1.50 (in the Google Home app: the device, Settings, Device information)"/>
    </DockPanel>
    <TextBlock Text="Show the answers" Style="{StaticResource Label}" Margin="0,14,0,0"/>
    <ComboBox x:Name="NsAnswers">
      <ComboBoxItem Tag="Round" Content="After each round"/>
      <ComboBoxItem Tag="End" Content="All at the end"/>
      <ComboBoxItem Tag="None" Content="Not at all"/>
    </ComboBox>
    <CheckBox x:Name="NsScores" Content="Show the scores after each round's answers, and at the end" Margin="0,14,0,0"/>
    <CheckBox x:Name="NsAuto" Content="Play sound and video clips when their question comes up (P plays one again)"/>
    <TextBlock Text="Countdown for each question" Style="{StaticResource Label}" Margin="0,14,0,0"/>
    <ComboBox x:Name="NsTimer">
      <ComboBoxItem Tag="0" Content="None"/>
      <ComboBoxItem Tag="15" Content="15 seconds"/>
      <ComboBoxItem Tag="30" Content="30 seconds"/>
      <ComboBoxItem Tag="45" Content="45 seconds"/>
      <ComboBoxItem Tag="60" Content="1 minute"/>
      <ComboBoxItem Tag="90" Content="1 and a half minutes"/>
      <ComboBoxItem Tag="120" Content="2 minutes"/>
    </ComboBox>
    <Border Background="{Band}" CornerRadius="6" Padding="12,10" Margin="0,18,0,0">
      <TextBlock Foreground="{Soft}" FontSize="13" TextWrapping="Wrap" LineHeight="19"
                 Text="Next: Right arrow, Space or a click. Back: Left arrow. P: play the sound clip again. S: scores. B: blank the screen. Esc: finish. A presentation clicker works too. On a Chromecast the TV shows the quiz and plays the clips, and you run it from the control window here."/>
    </Border>
    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,20,0,0">
      <Button x:Name="NsGo" Content="Start" Style="{StaticResource Accent}" MinWidth="96" IsDefault="True"/>
      <Button x:Name="NsCancel" Content="Cancel" MinWidth="84" Margin="0" IsCancel="True"/>
    </StackPanel>
  </StackPanel>
</Window>
'@.Replace('STYLES', $script:Styles)
    $w = New-XamlWindow $x $script:Window
    $w.Title = 'Quiz night'
    $c = @{}
    foreach ($n in 'NsHead', 'NsScreen', 'NsScreenNote', 'NsCastIp', 'NsCastAdd', 'NsAnswers', 'NsScores', 'NsAuto', 'NsTimer', 'NsGo', 'NsCancel') { $c[$n] = $w.FindName($n) }
    $s = $script:Settings
    $c.NsHead.Text = "Quiz night: $($quiz.Name)"
    $screens = @(Get-Screens)
    $pick = $screens | Where-Object { $_.Device -eq $s.NightScreen } | Select-Object -First 1
    if (-not $pick) { $pick = $screens | Where-Object { -not $_.Primary } | Select-Object -First 1 }
    if (-not $pick) { $pick = $screens[0] }
    foreach ($sc in $screens) {
        $item = New-Object Windows.Controls.ComboBoxItem
        $item.Content = $sc.Name; $item.Tag = $sc.Device
        [void]$c.NsScreen.Items.Add($item)
        if ($sc -eq $pick) { $c.NsScreen.SelectedItem = $item }
    }
    $screenNote = if ($screens.Count -gt 1) { 'On the other screen you get a control window with each answer, the notes and the list of slides.' }
                  else { 'Only one screen is connected: plug in the TV (Windows key + P, Extend), or cast to a Chromecast, to keep a control window on this screen.' }
    $c.NsScreenNote.Text = "$screenNote Looking for Chromecasts..."
    # Chromecasts: the last one used straight away, then any found on the network.
    $addCast = {
        param([string]$Ip, [int]$Port, [string]$Name)
        $tag = "cast:$($Ip):$Port|$Name"
        foreach ($i in $c.NsScreen.Items) { if ([string]$i.Tag -like "cast:$($Ip):$Port|*") { return $i } }
        $item = New-Object Windows.Controls.ComboBoxItem
        $item.Content = "Chromecast: $Name"; $item.Tag = $tag
        [void]$c.NsScreen.Items.Add($item)
        return $item
    }
    if ($s.NightScreen -match '^cast:([^:]+):(\d+)\|(.*)$') { $c.NsScreen.SelectedItem = & $addCast $Matches[1] ([int]$Matches[2]) $Matches[3] }
    [QuizMakerCore.CastClient]::BeginDiscover(2500)
    $finding = New-Object Windows.Threading.DispatcherTimer
    $finding.Interval = [TimeSpan]::FromMilliseconds(300)
    $finding.Add_Tick({
        if ([QuizMakerCore.CastClient]::Searching) { return }
        $finding.Stop()
        $found = @([QuizMakerCore.CastClient]::Found)
        foreach ($d in $found) { [void](& $addCast $d.Address $d.Port $d.Name) }
        $c.NsScreenNote.Text = if ($found.Count) { "$screenNote Found $($found.Count) Chromecast$(if ($found.Count -ne 1) { 's' }) too." }
                               else { "$screenNote No Chromecast was found (it must be on the same network as this PC)." }
    })
    $finding.Start()
    $c.NsCastAdd.Add_Click({
        $ip = $c.NsCastIp.Text.Trim()
        $a = $null
        if (-not [Net.IPAddress]::TryParse($ip, [ref]$a)) { $c.NsCastIp.BorderBrush = Get-Brush 'Warn'; return }
        $c.NsScreen.SelectedItem = & $addCast $ip 8009 $ip
        $c.NsCastIp.Text = ''
    })
    foreach ($i in $c.NsAnswers.Items) { if ($i.Tag -eq $s.NightAnswers) { $c.NsAnswers.SelectedItem = $i } }
    if (-not $c.NsAnswers.SelectedItem) { $c.NsAnswers.SelectedIndex = 0 }
    foreach ($i in $c.NsTimer.Items) { if ($i.Tag -eq [string]$s.NightTimer) { $c.NsTimer.SelectedItem = $i } }
    if (-not $c.NsTimer.SelectedItem) { $c.NsTimer.SelectedIndex = 0 }
    $c.NsScores.IsChecked = $s.NightScores
    $c.NsAuto.IsChecked = $s.NightAutoPlay
    if (-not $quiz.TeamList.Count) { $c.NsScores.Content = 'Show the scores (add the teams with Scores... or S during the quiz)' }
    $script:NightGo = $false
    $c.NsGo.Add_Click({
        $s.NightScreen = [string]$c.NsScreen.SelectedItem.Tag
        $s.NightAnswers = [string]$c.NsAnswers.SelectedItem.Tag
        $s.NightScores = [bool]$c.NsScores.IsChecked
        $s.NightAutoPlay = [bool]$c.NsAuto.IsChecked
        $s.NightTimer = [int]$c.NsTimer.SelectedItem.Tag
        Save-AppSetting
        $script:NightGo = $true
        $w.Close()
    })
    $c.NsCancel.Add_Click({ $w.Close() })
    [void]$w.ShowDialog()
    $finding.Stop()
    if ($script:NightGo) { Start-QuizNight }
}

function Get-NightSlides([QuizMakerCore.Quiz]$Quiz, [string]$Answers, [bool]$Scores) {
    <# The slides of the night, in order. #>
    $slides = New-Object Collections.Generic.List[object]
    $add = { param($Kind, $Round, $Question, $Label) $slides.Add([pscustomobject]@{ Kind = $Kind; Round = $Round; Question = $Question; Label = $Label; Index = $slides.Count }) }
    & $add 'Title' $null $null "Welcome: $($Quiz.Name)"
    $rounds = @($Quiz.Rounds | Where-Object { $_.Questions.Count })
    foreach ($r in $rounds) {
        & $add 'Round' $r $null "$($r.Title)"
        foreach ($q in $r.Questions) { & $add 'Question' $r $q "   $($q.Number). $($q.Line)" }
        & $add 'RoundEnd' $r $null "   End of round $($r.Number)"
        if ($Answers -eq 'Round') {
            & $add 'AnswersIntro' $r $null "Answers: $($r.Title)"
            foreach ($q in $r.Questions) { & $add 'Answer' $r $q "   $($q.Number). $($q.AnswerLine)" }
            if ($Scores -and $r -ne $rounds[-1]) { & $add 'Scores' $r $null "   Scores after round $($r.Number)" }
        }
    }
    if ($Answers -eq 'End') {
        foreach ($r in $rounds) {
            & $add 'AnswersIntro' $r $null "Answers: $($r.Title)"
            foreach ($q in $r.Questions) { & $add 'Answer' $r $q "   $($q.Number). $($q.AnswerLine)" }
        }
    }
    if ($Scores) { & $add 'Final' $null $null 'Final scores' }
    & $add 'End' $null $null 'Thanks for playing'
    return , $slides
}

$script:NightXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        WindowStyle="None" ResizeMode="NoResize" Background="#0B0F2A" ShowInTaskbar="True" Cursor="None"
        FontFamily="Segoe UI" Foreground="#FFFFFF">
  <Grid>
    <Grid.Background>
      <LinearGradientBrush StartPoint="0,0" EndPoint="1,1">
        <GradientStop Color="#0B0F2A" Offset="0"/><GradientStop Color="#1A2370" Offset="0.65"/><GradientStop Color="#2A1A5E" Offset="1"/>
      </LinearGradientBrush>
    </Grid.Background>
    <Viewbox Stretch="Uniform">
      <Grid x:Name="NtCanvas" Width="1600" Height="900">
        <Grid.Background>
          <LinearGradientBrush StartPoint="0,0" EndPoint="1,1">
            <GradientStop Color="#0B0F2A" Offset="0"/><GradientStop Color="#1A2370" Offset="0.65"/><GradientStop Color="#2A1A5E" Offset="1"/>
          </LinearGradientBrush>
        </Grid.Background>
        <!-- Top line: quiz title, round, how far through -->
        <DockPanel VerticalAlignment="Top" Margin="70,44,70,0">
          <TextBlock x:Name="NtCount" DockPanel.Dock="Right" FontSize="30" Foreground="#AEB6E8"/>
          <TextBlock x:Name="NtTop" FontSize="30" Foreground="#AEB6E8" TextTrimming="CharacterEllipsis"/>
        </DockPanel>
        <Border x:Name="NtTimerBox" HorizontalAlignment="Right" VerticalAlignment="Top" Margin="0,110,70,0" Width="130" Height="130" CornerRadius="65"
                BorderBrush="#F2B33D" BorderThickness="6" Visibility="Collapsed">
          <TextBlock x:Name="NtTimer" FontSize="54" FontWeight="SemiBold" HorizontalAlignment="Center" VerticalAlignment="Center" Foreground="#FFFFFF"/>
        </Border>

        <!-- The slide -->
        <StackPanel x:Name="NtMain" VerticalAlignment="Center" HorizontalAlignment="Center" MaxWidth="1380" Margin="0,40,0,20">
          <Border x:Name="NtBadge" HorizontalAlignment="Center" Background="#F2B33D" CornerRadius="44" MinWidth="88" Height="88" Padding="22,0" Margin="0,0,0,26">
            <TextBlock x:Name="NtBadgeText" FontSize="50" FontWeight="Bold" Foreground="#0B0F2A" VerticalAlignment="Center" HorizontalAlignment="Center"/>
          </Border>
          <TextBlock x:Name="NtKicker" FontSize="40" Foreground="#F2B33D" FontWeight="SemiBold" TextAlignment="Center" TextWrapping="Wrap" Margin="0,0,0,10"/>
          <TextBlock x:Name="NtBig" FontSize="72" FontWeight="SemiBold" TextAlignment="Center" TextWrapping="Wrap" LineHeight="86"/>
          <TextBlock x:Name="NtNote" Text="&#xE8D6;" FontFamily="Segoe MDL2 Assets" FontSize="150" Foreground="#F2B33D" HorizontalAlignment="Center" Margin="0,30,0,0" Visibility="Collapsed"/>
          <Image x:Name="NtPic" MaxHeight="470" MaxWidth="1200" Margin="0,26,0,0" Stretch="Uniform" RenderOptions.BitmapScalingMode="HighQuality"/>
          <Border x:Name="NtAnswerBox" HorizontalAlignment="Center" Background="#26F2B33D" BorderBrush="#F2B33D" BorderThickness="3" CornerRadius="18" Padding="40,16" Margin="0,34,0,0">
            <TextBlock x:Name="NtAnswer" FontSize="62" FontWeight="Bold" Foreground="#FFD37A" TextAlignment="Center" TextWrapping="Wrap"/>
          </Border>
          <TextBlock x:Name="NtSmall" FontSize="34" Foreground="#C9CEF0" TextAlignment="Center" TextWrapping="Wrap" Margin="0,22,0,0"/>
          <ItemsControl x:Name="NtScores" Margin="0,10,0,0" Width="1100">
            <ItemsControl.ItemTemplate><DataTemplate>
              <Grid Margin="0,7">
                <Grid.ColumnDefinitions><ColumnDefinition Width="90"/><ColumnDefinition Width="420"/><ColumnDefinition Width="*"/><ColumnDefinition Width="130"/></Grid.ColumnDefinitions>
                <TextBlock Text="{Binding Place}" FontSize="40" FontWeight="Bold" Foreground="#F2B33D" VerticalAlignment="Center"/>
                <TextBlock Grid.Column="1" Text="{Binding Team}" FontSize="40" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/>
                <Border Grid.Column="2" Height="26" CornerRadius="13" Background="#22FFFFFF" VerticalAlignment="Center" Margin="10,0,20,0">
                  <Border HorizontalAlignment="Left" Width="{Binding Bar}" CornerRadius="13" Background="#F2B33D"/>
                </Border>
                <TextBlock Grid.Column="3" Text="{Binding Total}" FontSize="42" FontWeight="Bold" TextAlignment="Right" VerticalAlignment="Center"/>
              </Grid>
            </DataTemplate></ItemsControl.ItemTemplate>
          </ItemsControl>
        </StackPanel>

        <TextBlock x:Name="NtHint" VerticalAlignment="Bottom" HorizontalAlignment="Center" Margin="0,0,0,34" FontSize="24" Foreground="#8C94C8"
                   Text="Right arrow or Space: next   ·   Left arrow: back   ·   P: play the clip   ·   S: scores   ·   B: blank   ·   Esc: finish"/>
        <Border x:Name="NtBlank" Background="#000000" Visibility="Collapsed"/>
      </Grid>
    </Viewbox>
    <Border x:Name="NtVideoBox" Background="#000000" Visibility="Collapsed"><Rectangle x:Name="NtVideo"/></Border>
  </Grid>
</Window>
'@

# The page the Chromecast shows: the current slide (a picture made here) and the sound clips.
# It asks this PC what to show four times a second.
$script:CastPage = @'
<!doctype html>
<html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>Quiz night</title>
<style>
  html, body { margin: 0; height: 100%; background: #0B0F2A; overflow: hidden; cursor: none; }
  img, video { position: absolute; left: 0; top: 0; width: 100%; height: 100%; object-fit: contain; transition: opacity .35s; opacity: 0; }
  video { background: #000; }
</style></head>
<body><img id="a" alt=""><img id="b" alt=""><video id="vd" preload="auto" playsinline></video><audio id="au" preload="auto"></audio>
<script>
var v = -1, front = 'a', soundId = null, fadeTimer = null, stopTimer = null;
var au = document.getElementById('au'), vd = document.getElementById('vd'), md = au;
function show(n) {
  var back = front === 'a' ? 'b' : 'a', img = document.getElementById(back);
  img.onload = function () { img.style.opacity = 1; document.getElementById(front).style.opacity = 0; front = back; };
  img.src = 'slide?v=' + n;
}
function hideVideo() { vd.style.opacity = 0; }
function stopSound(fade) {
  clearTimeout(stopTimer); clearInterval(fadeTimer);
  var m = md;
  if (m.paused) { hideVideo(); return; }
  if (!fade) { m.pause(); hideVideo(); return; }
  fadeTimer = setInterval(function () {
    m.volume = Math.max(0, m.volume - 0.1);
    if (m.volume <= 0.01) { clearInterval(fadeTimer); m.pause(); hideVideo(); }
  }, 100);
}
function play(s) {
  stopSound(false);
  var m = s.video ? vd : au;
  md = m;
  m.volume = 1;
  var go = function () {
    m.currentTime = s.start;
    if (s.video) vd.style.opacity = 1;
    var p = m.play();
    if (p && p.catch) p.catch(function () {});
    if (s.len > 0) stopTimer = setTimeout(function () { stopSound(true); }, s.len * 1000);
  };
  m.onloadedmetadata = function () { m.onloadedmetadata = null; go(); };
  m.onended = function () { if (md === m) stopSound(false); };
  m.src = s.url;
  m.load();
}
function poll() {
  var x = new XMLHttpRequest();
  x.open('GET', 'state?t=' + Date.now());
  x.timeout = 2000;
  x.onload = function () {
    try {
      var st = JSON.parse(x.responseText);
      if (st.v !== v) { v = st.v; show(v); }
      var id = st.sound ? st.sound.id : null;
      if (id !== soundId) { soundId = id; if (st.sound) play(st.sound); else stopSound(true); }
    } catch (e) {}
    setTimeout(poll, 250);
  };
  x.onerror = x.ontimeout = function () { setTimeout(poll, 1000); };
  x.send();
}
poll();
</script></body></html>
'@

$script:ControlXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="760" Height="640" ShowInTaskbar="True" WindowStartupLocation="Manual"
        FontFamily="Segoe UI" FontSize="14" Background="{Page}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <DockPanel Margin="16,14,16,14">
    <DockPanel DockPanel.Dock="Bottom" Margin="0,12,0,0">
      <Button x:Name="CtFinish" DockPanel.Dock="Right" Content="Finish" Margin="0"/>
      <StackPanel Orientation="Horizontal">
        <Button x:Name="CtBack" Content="Back"/>
        <Button x:Name="CtNext" Content="Next" Style="{StaticResource Accent}" MinWidth="110"/>
        <Button x:Name="CtPlay" Content="Play clip (P)"/>
        <Button x:Name="CtScores" Content="Scores (S)"/>
        <Button x:Name="CtBlank" Content="Blank (B)"/>
      </StackPanel>
    </DockPanel>
    <Border DockPanel.Dock="Top" Style="{StaticResource Card}" Padding="16,12" Margin="0,0,0,12">
      <StackPanel>
        <TextBlock x:Name="CtWhere" Foreground="{Soft}"/>
        <TextBlock x:Name="CtQuestion" FontSize="17" FontWeight="SemiBold" TextWrapping="Wrap" Margin="0,4,0,0"/>
        <TextBlock x:Name="CtAnswer" FontSize="17" FontWeight="SemiBold" Foreground="{Good}" TextWrapping="Wrap" Margin="0,6,0,0"/>
        <TextBlock x:Name="CtNotes" Foreground="{Warn}" TextWrapping="Wrap" Margin="0,4,0,0"/>
      </StackPanel>
    </Border>
    <Border Style="{StaticResource Card}">
      <ListBox x:Name="CtList" BorderThickness="0" Background="Transparent" Margin="4" ScrollViewer.HorizontalScrollBarVisibility="Disabled" DisplayMemberPath="Label"/>
    </Border>
  </DockPanel>
</Window>
'@.Replace('STYLES', $script:Styles)

function Start-QuizNight {
    $quiz = $script:Quiz
    $s = $script:Settings
    $teamsWanted = [bool]$s.NightScores
    $slides = Get-NightSlides $quiz $s.NightAnswers $teamsWanted
    $screens = @(Get-Screens)
    $target = $screens | Where-Object { $_.Device -eq $s.NightScreen } | Select-Object -First 1
    if (-not $target) { $target = $screens[0] }
    $other = $screens | Where-Object { $_.Device -ne $target.Device } | Select-Object -First 1
    # Casting: the slides are drawn off screen and sent to the Chromecast as pictures, with the clips;
    # the control window on this screen runs it.
    $cast = $null
    if ($s.NightScreen -match '^cast:([^:]+):(\d+)\|(.*)$') {
        $cast = @{ Ip = $Matches[1]; Port = [int]$Matches[2]; Name = $Matches[3] }
        $other = $screens | Where-Object { $_.Primary } | Select-Object -First 1
        if (-not $other) { $other = $screens[0] }
    }

    $nw = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader ([xml]$script:NightXaml)))
    $nw.Title = "$($quiz.Name) - Quiz night"
    $nw.Icon = $script:Window.Icon
    $n = @{}
    foreach ($name in 'NtCount', 'NtTop', 'NtTimerBox', 'NtTimer', 'NtMain', 'NtBadge', 'NtBadgeText', 'NtKicker', 'NtBig', 'NtNote', 'NtPic', 'NtAnswerBox', 'NtAnswer', 'NtSmall', 'NtScores', 'NtHint', 'NtBlank', 'NtVideoBox', 'NtVideo') { $n[$name] = $nw.FindName($name) }
    # Videos on this PC's screen fill the quiz night window (on a Chromecast the TV shows them).
    $editorVideo = $script:VideoTarget
    if (-not $cast) { $script:VideoTarget = @{ Box = $n.NtVideoBox; Rect = $n.NtVideo } }

    # Placed on the chosen screen, then maximised there (so it fills it at any scaling).
    # Screen positions are in pixels; WPF places windows in its own units (pixels / scaling).
    $scale = 1.0
    try { $scale = [Windows.PresentationSource]::FromVisual($script:Window).CompositionTarget.TransformFromDevice.M11 } catch { $scale = 1.0 }
    $b = $target.Screen.Bounds
    $nw.WindowStartupLocation = 'Manual'
    if ($cast) {
        $nw.Left = -20000; $nw.Top = 0; $nw.Width = 1600; $nw.Height = 900; $nw.ShowInTaskbar = $false
        $n.NtHint.Visibility = 'Collapsed'
    } else {
        $nw.Left = $b.Left * $scale + 40; $nw.Top = $b.Top * $scale + 40
        $nw.Width = 800; $nw.Height = 450
        $nw.Add_SourceInitialized({ $nw.WindowState = 'Maximized' })
    }
    $canvas = $nw.FindName('NtCanvas')
    $script:CastPlayId = 0
    $capture = {
        # The slide as a 1920 x 1080 picture for the Chromecast.
        if (-not $cast -or -not $nw.IsVisible) { return }
        $canvas.UpdateLayout()
        $dv = New-Object Windows.Media.DrawingVisual
        $dc = $dv.RenderOpen()
        $vb = New-Object Windows.Media.VisualBrush $canvas
        $dc.DrawRectangle($vb, $null, (New-Object Windows.Rect 0, 0, 1600, 900))
        $dc.Close()
        $rtb = New-Object Windows.Media.Imaging.RenderTargetBitmap 1920, 1080, 115.2, 115.2, ([Windows.Media.PixelFormats]::Pbgra32)
        $rtb.Render($dv)
        $enc = New-Object Windows.Media.Imaging.JpegBitmapEncoder
        $enc.QualityLevel = 88
        [void]$enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($rtb))
        $ms = New-Object IO.MemoryStream
        $enc.Save($ms)
        [QuizMakerCore.CastServer]::SetSlide($ms.ToArray())
        $ms.Dispose()
    }
    $startClip = {
        param($Question)
        if ($cast) {
            $script:CastPlayId++
            $inv = [Globalization.CultureInfo]::InvariantCulture
            $json = '{{"url":"sound/{0}","start":{1},"len":{2},"id":{3},"video":{4}}}' -f [Uri]::EscapeDataString($Question.Sound), $Question.SoundStart.ToString($inv), $Question.SoundLength, $script:CastPlayId, $(if ($Question.HasVideo) { 'true' } else { 'false' })
            [QuizMakerCore.CastServer]::SetSound($json)
        } else { [void](Start-Clip $Question) }
    }
    $stopClip = { if ($cast) { [QuizMakerCore.CastServer]::SetSound('null') } else { Stop-Clip } }

    $state = @{ Index = 0; Timer = 0; Blank = $false; Control = $null }
    $script:Night = $state
    $tick = New-Object Windows.Threading.DispatcherTimer
    $tick.Interval = [TimeSpan]::FromSeconds(1)
    $hintTimer = New-Object Windows.Threading.DispatcherTimer
    $hintTimer.Interval = [TimeSpan]::FromSeconds(8)
    $hintTimer.Add_Tick({ $hintTimer.Stop(); $n.NtHint.Visibility = 'Hidden' })

    $setText = {
        param($Box, [string]$Text)
        $Box.Text = $Text
        $Box.Visibility = if ($Text) { 'Visible' } else { 'Collapsed' }
    }
    $scoreRows = {
        param($UpToRoundId)
        $teams = New-Object Collections.Generic.List[string]
        foreach ($t in $quiz.TeamList) { $teams.Add($t) }
        foreach ($sc in $quiz.Scores) { if ($sc.Team -and -not ($teams | Where-Object { $_ -eq $sc.Team })) { $teams.Add($sc.Team) } }
        $rows = @($teams | ForEach-Object { [pscustomobject]@{ Team = $_; Value = $quiz.Total($_, $UpToRoundId) } } | Sort-Object Value -Descending)
        $top = ($rows | Measure-Object Value -Maximum).Maximum
        $place = 0; $last = $null; $i = 0
        foreach ($r in $rows) {
            $i++
            if ($r.Value -ne $last) { $place = $i; $last = $r.Value }
            $r | Add-Member Place ([string]$place)
            $r | Add-Member Total (Format-Points $r.Value)
            $r | Add-Member Bar ([double]$(if ($top -gt 0) { [Math]::Max(8, 440 * $r.Value / $top) } else { 8 }))
        }
        return , @($rows | Select-Object -First 10)
    }
    $render = {
        $sl = $slides[$state.Index]
        $tick.Stop(); $n.NtTimerBox.Visibility = 'Collapsed'
        & $stopClip
        $n.NtNote.Visibility = 'Collapsed'
        $n.NtPic.Source = $null; $n.NtPic.Visibility = 'Collapsed'
        $n.NtAnswerBox.Visibility = 'Collapsed'; $n.NtScores.ItemsSource = $null; $n.NtScores.Visibility = 'Collapsed'
        $n.NtBadge.Visibility = 'Collapsed'
        & $setText $n.NtKicker ''; & $setText $n.NtSmall ''
        $n.NtBig.FontSize = 72; $n.NtBig.LineHeight = 86
        $r = $sl.Round; $q = $sl.Question
        $n.NtTop.Text = if ($r) { "$($quiz.Name)   ·   $($r.Title)" } else { $quiz.Name }
        $n.NtCount.Text = ''
        switch ($sl.Kind) {
            'Title' {
                $n.NtTop.Text = ''
                & $setText $n.NtKicker $(if ($quiz.LongDate) { $quiz.LongDate } else { 'Quiz night' })
                & $setText $n.NtBig $quiz.Name
                $n.NtBig.FontSize = 96; $n.NtBig.LineHeight = 110
                $nr = @($quiz.Rounds | Where-Object { $_.Questions.Count }).Count
                & $setText $n.NtSmall "$nr round$(if ($nr -ne 1) { 's' })  ·  get your pens ready!"
            }
            'Round' {
                $n.NtBadge.Visibility = 'Visible'; $n.NtBadgeText.Text = [string]$r.Number
                & $setText $n.NtKicker "Round $($r.Number)"
                & $setText $n.NtBig $(if ($r.Name) { $r.Name } else { "Round $($r.Number)" })
                $n.NtBig.FontSize = 90; $n.NtBig.LineHeight = 104
                & $setText $n.NtSmall $r.Summary
            }
            { $_ -in 'Question', 'Answer' } {
                $n.NtBadge.Visibility = 'Visible'; $n.NtBadgeText.Text = [string]$q.Number
                $n.NtCount.Text = "Question $($q.Number) of $($r.Questions.Count)"
                $text = $q.Text.Trim()
                $len = $text.Length
                if ($q.HasPicture) { $n.NtBig.FontSize = 50; $n.NtBig.LineHeight = 62 }
                elseif ($len -gt 220) { $n.NtBig.FontSize = 46; $n.NtBig.LineHeight = 58 }
                elseif ($len -gt 120) { $n.NtBig.FontSize = 58; $n.NtBig.LineHeight = 70 }
                & $setText $n.NtBig $text
                if ($q.HasPicture) {
                    $n.NtPic.Source = Get-PictureImage $q.PicturePath 1600
                    $n.NtPic.Visibility = 'Visible'
                    $n.NtPic.MaxHeight = if ($sl.Kind -eq 'Answer') { 330 } elseif ($text) { 470 } else { 600 }
                }
                if ($q.Points -ne 1) { & $setText $n.NtSmall "$($q.Points) points" }
                if ($q.HasSound -and -not $q.HasPicture -and $sl.Kind -eq 'Question') {
                    $n.NtNote.Text = [string][char]$(if ($q.HasVideo) { 0xE714 } else { 0xE8D6 })
                    $n.NtNote.Visibility = 'Visible'
                }
                if ($q.HasSound -and $sl.Kind -eq 'Question' -and $s.NightAutoPlay) { & $startClip $q }
                if ($sl.Kind -eq 'Answer') {
                    $n.NtCount.Text = "Answer $($q.Number) of $($r.Questions.Count)"
                    $n.NtAnswer.Text = $q.AnswerLine
                    $n.NtAnswerBox.Visibility = 'Visible'
                    if ($text.Length -gt 120) { $n.NtBig.FontSize = 40; $n.NtBig.LineHeight = 50 }
                } elseif ([int]$s.NightTimer -gt 0) {
                    $state.Timer = [int]$s.NightTimer
                    $n.NtTimer.Text = [string]$state.Timer
                    $n.NtTimer.Foreground = [Windows.Media.Brushes]::White
                    $n.NtTimerBox.Visibility = 'Visible'
                    $tick.Start()
                }
            }
            'RoundEnd' {
                & $setText $n.NtKicker "End of round $($r.Number)"
                & $setText $n.NtBig $(if ($s.NightAnswers -eq 'Round') { 'Swap your answer sheets for marking' } else { 'Pens down!' })
                $n.NtBig.FontSize = 72
            }
            'AnswersIntro' {
                $n.NtBadge.Visibility = 'Visible'; $n.NtBadgeText.Text = [string]$r.Number
                & $setText $n.NtKicker 'The answers'
                & $setText $n.NtBig $r.Title
                $n.NtBig.FontSize = 84; $n.NtBig.LineHeight = 98
            }
            { $_ -in 'Scores', 'Final' } {
                $upto = if ($sl.Kind -eq 'Scores') { $r.Id } else { $null }
                & $setText $n.NtKicker $(if ($sl.Kind -eq 'Final') { 'Final scores' } else { "Scores after round $($r.Number)" })
                $rows = & $scoreRows $upto
                if ($rows.Count -and ($quiz.Scores.Count -gt 0)) {
                    & $setText $n.NtBig ''
                    $n.NtScores.ItemsSource = $rows; $n.NtScores.Visibility = 'Visible'
                    if ($sl.Kind -eq 'Final' -and $rows[0].Value -gt 0) {
                        $winners = @($rows | Where-Object { $_.Place -eq '1' } | ForEach-Object { $_.Team })
                        & $setText $n.NtSmall $(if ($winners.Count -gt 1) { "It's a tie: $($winners -join ' and ')!" } else { "Well done, $($winners[0])!" })
                    }
                } else {
                    & $setText $n.NtBig 'No scores yet'
                    $n.NtBig.FontSize = 64
                    & $setText $n.NtSmall 'Press S to type them in.'
                }
            }
            'End' {
                & $setText $n.NtBig 'Thanks for playing!'
                $n.NtBig.FontSize = 100; $n.NtBig.LineHeight = 114
                & $setText $n.NtSmall $quiz.Name
            }
        }
        $ct = $state.Control
        if ($ct) {
            $ct.List.SelectedIndex = $state.Index
            $ct.List.ScrollIntoView($ct.List.SelectedItem)
            $ct.Where.Text = "Slide $($state.Index + 1) of $($slides.Count)" + $(if ($r) { "   ·   $($r.Title)" } else { '' })
            if ($q) {
                $ct.Question.Text = "$($q.Number). " + $(if ($q.Text.Trim()) { $q.Text.Trim() } else { '(picture)' })
                $ct.Answer.Text = "Answer: $($q.AnswerLine)"
                $ct.Notes.Text = if ($q.Notes) { "Note: $($q.Notes)" } else { '' }
            } else {
                $ct.Question.Text = $sl.Label.Trim(); $ct.Answer.Text = ''; $ct.Notes.Text = ''
            }
            $ct.Back.IsEnabled = $state.Index -gt 0
            $ct.Next.IsEnabled = $state.Index -lt $slides.Count - 1
        }
        & $capture
    }
    $go = {
        param([int]$To)
        $state.Index = [Math]::Max(0, [Math]::Min($slides.Count - 1, $To))
        & $render
    }
    $scores = {
        $tick.Stop()
        if (Show-Scores -Quiz $quiz -Owner $(if ($state.Control) { $state.Control.Window } else { $nw })) { & $render }
        $nw.Activate() | Out-Null
    }
    $blank = {
        $state.Blank = -not $state.Blank
        if ($state.Blank -and $slides[$state.Index].Question -and $slides[$state.Index].Question.HasVideo) { & $stopClip }
        $n.NtBlank.Visibility = if ($state.Blank) { 'Visible' } else { 'Collapsed' }
        & $capture
    }
    $finish = { $tick.Stop(); & $stopClip; $nw.Close() }
    $playClip = {
        $q = $slides[$state.Index].Question
        if ($q -and $q.HasSound) { & $startClip $q }
    }
    $keys = {
        param($src, $e)
        switch ($e.Key) {
            { $_ -in 'Right', 'Space', 'PageDown', 'Down', 'Return', 'N' } { $e.Handled = $true; & $go ($state.Index + 1) }
            { $_ -in 'Left', 'PageUp', 'Up', 'Back' } { $e.Handled = $true; & $go ($state.Index - 1) }
            'P' { $e.Handled = $true; & $playClip }
            'Home' { $e.Handled = $true; & $go 0 }
            'End' { $e.Handled = $true; & $go ($slides.Count - 1) }
            'S' { $e.Handled = $true; & $scores }
            { $_ -in 'B', 'OemPeriod' } { $e.Handled = $true; & $blank }
            'Escape' { $e.Handled = $true; & $finish }
        }
    }
    $tick.Add_Tick({
        $state.Timer--
        $n.NtTimer.Text = [string][Math]::Max(0, $state.Timer)
        if ($state.Timer -le 5) { $n.NtTimer.Foreground = New-Object Windows.Media.SolidColorBrush ([Windows.Media.Color]::FromRgb(0xFF, 0x8A, 0x80)) }
        if ($state.Timer -le 0) {
            $tick.Stop()
            $n.NtTimer.Text = '0'
            try { [System.Media.SystemSounds]::Exclamation.Play() } catch { Write-Verbose 'no sound' }
        }
        & $capture
    })
    $nw.Add_PreviewKeyDown($keys)
    $nw.Add_MouseLeftButtonUp({ & $go ($state.Index + 1) })
    $nw.Add_MouseRightButtonUp({ & $go ($state.Index - 1) })
    $nw.Add_MouseMove({ $nw.Cursor = $null })

    if ($other) {
        $cw = New-XamlWindow $script:ControlXaml
        $cw.Title = "Quiz night control - $($quiz.Name)"
        $cw.Icon = $script:Window.Icon
        $ob = $other.Screen.WorkingArea
        $cw.Left = $ob.Left * $scale + 30; $cw.Top = $ob.Top * $scale + 30
        $cw.Height = [Math]::Min(760, $ob.Height * $scale - 60)
        $ct = @{ Window = $cw }
        foreach ($name in 'CtWhere', 'CtQuestion', 'CtAnswer', 'CtNotes', 'CtList', 'CtBack', 'CtNext', 'CtPlay', 'CtScores', 'CtBlank', 'CtFinish') { $ct[$name.Substring(2)] = $cw.FindName($name) }
        $ct.List.ItemsSource = $slides
        $ct.List.Add_SelectionChanged({ $i = $ct.List.SelectedIndex; if ($i -ge 0 -and $i -ne $state.Index) { & $go $i } })
        $ct.Back.Add_Click({ & $go ($state.Index - 1) })
        $ct.Next.Add_Click({ & $go ($state.Index + 1) })
        $ct.Scores.Add_Click($scores)
        $ct.Blank.Add_Click($blank)
        $ct.Finish.Add_Click($finish)
        $ct.Play.Add_Click($playClip)
        $cw.Add_PreviewKeyDown({
            param($src, $e)
            # Keys pressed in the control window drive the slides too.
            & $keys $src $e
        })
        $cw.Add_Closing({ param($src, $e) if ($nw.IsVisible) { $e.Cancel = $true; & $finish } })
        $state.Control = $ct
        $nw.Add_ContentRendered({
            $state.Control.Window.Owner = $nw
            $state.Control.Window.Show()
            if ($cast) { & $capture; $state.Control.Window.Activate() | Out-Null } else { $nw.Activate() | Out-Null }
        })
    }
    $nw.Add_Closed({
        $tick.Stop(); $hintTimer.Stop(); & $stopClip
        if ($cast) { [QuizMakerCore.CastClient]::StopCasting(); [QuizMakerCore.CastServer]::Stop() }
        if ($state.Control) { try { $state.Control.Window.Close() } catch { Write-Verbose 'control closed' } }
    })
    & $render
    $hintTimer.Start()
    if ($cast) {
        Set-Status "Casting to $($cast.Name)..."
        $script:Window.Cursor = [Windows.Input.Cursors]::Wait
        try {
            [QuizMakerCore.CastServer]::Page = $script:CastPage
            [QuizMakerCore.CastServer]::SetSound('null')
            $port = [QuizMakerCore.CastServer]::Start()
            $url = "http://$([QuizMakerCore.CastServer]::LocalAddressFor($cast.Ip)):$port/"
            [QuizMakerCore.CastClient]::Cast($cast.Ip, $cast.Port, $url)
            Write-AppLog "Casting quiz night to $($cast.Name) ($($cast.Ip)), page $url"
        } catch {
            $why = if ($_.Exception.InnerException) { $_.Exception.InnerException.Message } else { $_.Exception.Message }
            [QuizMakerCore.CastServer]::Stop()
            Write-AppLog "Casting to $($cast.Ip) failed: $why"
            $script:Window.Cursor = $null
            [void](Show-AppMessage "Quiz night couldn't be cast to $($cast.Name):`n`n$why`n`nCheck the Chromecast is switched on and on the same network as this PC. If Windows asked about the firewall, allow PowerShell on private networks, then try again.")
            Set-Status 'Quiz night didn''t start.' 'Warn'
            $script:Night = $null
            return
        }
        $script:Window.Cursor = $null
    }
    Write-AppLog "Quiz night started: $($quiz.Name), $($slides.Count) slides, $(if ($cast) { "cast to $($cast.Name)" } else { "screen $($target.Device)" })"
    # Minimised, not hidden: the main window is shown with ShowDialog, and hiding a dialog in WPF ends it,
    # so Quiz Maker would close as soon as quiz night finished.
    $mainState = $script:Window.WindowState
    $script:Window.WindowState = 'Minimized'
    try { [void]$nw.ShowDialog() }
    finally {
        Stop-Clip
        $script:VideoTarget = $editorVideo
        $script:Window.WindowState = $mainState; $script:Window.Activate() | Out-Null
        $script:Night = $null
    }
    Set-Status 'Quiz night finished.'
}
#endregion NIGHT

# ---------------------------------------------------------------------------
#  Start
# ---------------------------------------------------------------------------
try {
    $window = New-XamlWindow $mainXaml
    $script:Window = $window
    $window.Title = "$script:AppName v$script:AppVersion"
    # A roomy window: most of the screen, never smaller than 1320 x 800 (when the screen has room).
    $area = [Windows.SystemParameters]::WorkArea
    $window.Width  = [Math]::Min($area.Width, [Math]::Max(1320, $area.Width * 0.86))
    $window.Height = [Math]::Min($area.Height, [Math]::Max(800, $area.Height * 0.88))
    # On a big screen everything is drawn larger too (text, buttons, lists), not just the window.
    $zoom = [Math]::Max(1.0, [Math]::Min(1.3, $area.Width / 1900.0))
    if ($zoom -gt 1.01) { $window.FindName('Root').LayoutTransform = New-Object Windows.Media.ScaleTransform $zoom, $zoom }
    $icon = Get-AssetImage 'Quiz-Maker.ico'
    if ($icon) { $window.Icon = $icon }
    $ui = @{}
    foreach ($n in 'ImgLogo', 'BtnBank', 'BtnScores', 'BtnSheets', 'BtnNight', 'BtnSettings', 'BtnLook', 'BtnHelp', 'BtnAbout', 'TxtStatus',
                   'TxtFind', 'TxtFindHint', 'BtnClearFind', 'BtnNew', 'BtnImport', 'BtnCopy', 'BtnDelete', 'TxtNoQuizzes', 'LstQuizzes',
                   'TxtPickQuiz', 'PanelQuiz', 'TxtTitle', 'TxtDate', 'BtnCalendar', 'PopCalendar', 'CalDate', 'BtnToday', 'BtnNoDate', 'TxtDateNote', 'TxtTeams', 'BtnAddRound', 'BtnPicRound', 'BtnMusicRound', 'BtnVideoRound', 'BtnRoundUp', 'BtnRoundDown', 'BtnDelRound', 'LstRounds',
                   'TxtPickRound', 'PanelRound', 'TxtRoundNo', 'TxtRoundName', 'TxtRoundSummary', 'BtnAddQ', 'BtnFromBank', 'BtnQUp', 'BtnQDown', 'BtnMoveTo', 'BtnShuffle', 'BtnDelQ',
                   'TxtNoQuestions', 'LstQuestions', 'TxtPickQuestion', 'PanelQuestion', 'TxtQNo', 'TxtQ', 'TxtA', 'TxtPoints', 'TxtNotes', 'PicDrop', 'TxtNoPic', 'ImgPic',
                   'BtnPic', 'BtnPaste', 'BtnNoPic', 'SoundDrop', 'TxtSound', 'PanelClip', 'TxtClipStart', 'TxtClipLen', 'BtnSound', 'BtnPlayClip', 'BtnStopClip', 'BtnNoSound', 'VidBox', 'VidRect') { $ui[$n] = $window.FindName($n) }
    $script:UI = $ui
    $script:VideoTarget = @{ Box = $ui.VidBox; Rect = $ui.VidRect }
    $ui.ImgLogo.Source = Get-AssetImage 'Quiz-Maker.png'

    # Saved a moment after typing stops.
    $script:SaveTimer = New-Object Windows.Threading.DispatcherTimer
    $script:SaveTimer.Interval = [TimeSpan]::FromMilliseconds(700)
    $script:SaveTimer.Add_Tick({ $script:SaveTimer.Stop(); Save-Dirty })

    Import-AllQuizzes
    $view = [Windows.Data.CollectionViewSource]::GetDefaultView($script:Quizzes)
    $ui.LstQuizzes.ItemsSource = $view
    $view.Filter = {
        param($item)
        $t = $ui.TxtFind.Text.Trim()
        if (-not $t) { return $true }
        return $item.Name.IndexOf($t, [StringComparison]::CurrentCultureIgnoreCase) -ge 0
    }
    $ui.TxtFind.Add_TextChanged({
        $ui.TxtFindHint.Visibility = if ($ui.TxtFind.Text) { 'Collapsed' } else { 'Visible' }
        $ui.BtnClearFind.IsEnabled = [bool]$ui.TxtFind.Text
        $view.Refresh()
    })
    $ui.BtnClearFind.Add_Click({ $ui.TxtFind.Clear(); [void]$ui.TxtFind.Focus() })
    $ui.TxtFind.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'Escape' -and $ui.TxtFind.Text) { $e.Handled = $true; $ui.TxtFind.Clear() } })

    $setLook = { $ui.BtnLook.Content = switch ($script:Settings.Look) { 'Dark' { 'Look: Dark' } 'System' { 'Look: Auto' } default { 'Look: Light' } } }
    & $setLook
    $ui.BtnLook.ToolTip = 'Light, dark, or the same as Windows. Used the next time the app starts.'
    $ui.BtnLook.Add_Click({
        $script:Settings.Look = switch ($script:Settings.Look) { 'Light' { 'Dark' } 'Dark' { 'System' } default { 'Light' } }
        Save-AppSetting; & $setLook
        Set-Status 'Look saved. It is used the next time the app starts.'
    })
    $ui.BtnHelp.Add_Click({ Show-Help })
    $ui.BtnAbout.Add_Click({ Show-About -Owner $window })
    $ui.BtnSettings.Add_Click({ Invoke-Safely { Show-Settings } })

    # Quizzes
    $ui.LstQuizzes.Add_SelectionChanged({ Invoke-Safely { Show-Quiz $ui.LstQuizzes.SelectedItem } })
    $ui.BtnNew.Add_Click({ Invoke-Safely { Show-NewQuizMenu } })
    $ui.BtnCopy.Add_Click({ Invoke-Safely { Copy-Quiz } })
    $ui.BtnDelete.Add_Click({ Invoke-Safely { Remove-Quiz } })
    $ui.BtnImport.Add_Click({ Invoke-Safely { Import-WordQuizzes } })
    $ui.TxtDate.Add_TextChanged({ Invoke-Safely { Set-QuizDate } })
    # The calendar: opens on the quiz's date (or today); picking a day fills the date box.
    $setDateText = {
        param([string]$Text)
        $ui.TxtDate.Text = $Text
        $ui.PopCalendar.IsOpen = $false
    }
    $ui.BtnCalendar.Add_Click({
        if (-not $script:Quiz) { return }
        $d = if ($script:Quiz.When) { $script:Quiz.When } else { (Get-Date).Date }
        $script:SettingCalendar = $true
        $ui.CalDate.SelectedDate = if ($script:Quiz.When) { $d } else { $null }
        $ui.CalDate.DisplayDate = $d
        $script:SettingCalendar = $false
        $ui.PopCalendar.IsOpen = $true
    })
    $ui.CalDate.Add_SelectedDatesChanged({
        if ($script:SettingCalendar -or -not $ui.CalDate.SelectedDate) { return }
        & $setDateText $ui.CalDate.SelectedDate.ToString('d MMMM yyyy')
    })
    # A click on a day in the calendar leaves the mouse captured; let it go so the next click works.
    $ui.CalDate.Add_PreviewMouseUp({ if ([Windows.Input.Mouse]::Captured -is [Windows.Controls.Primitives.CalendarItem] -or [Windows.Input.Mouse]::Captured -is [Windows.Controls.Primitives.CalendarDayButton]) { [void][Windows.Input.Mouse]::Capture($null) } })
    $ui.BtnToday.Add_Click({ & $setDateText (Get-Date).ToString('d MMMM yyyy') })
    $ui.BtnNoDate.Add_Click({ & $setDateText '' })
    $ui.TxtDate.Add_LostKeyboardFocus({ if ($script:Quiz -and $script:Quiz.When) { $script:SettingDate = $true; $ui.TxtDate.Text = $script:Quiz.DateLabel; $script:SettingDate = $false } })

    # Rounds
    $ui.LstRounds.Add_SelectionChanged({ Invoke-Safely { Show-Round $ui.LstRounds.SelectedItem } })
    $ui.BtnAddRound.Add_Click({ Invoke-Safely { Add-Round } })
    $ui.BtnPicRound.Add_Click({ Invoke-Safely { Add-PictureRound } })
    $ui.BtnMusicRound.Add_Click({ Invoke-Safely { Add-PictureRound -Kind Music } })
    $ui.BtnVideoRound.Add_Click({ Invoke-Safely { Add-PictureRound -Kind Video } })
    $ui.BtnRoundUp.Add_Click({ Invoke-Safely { Move-Round -1 } })
    $ui.BtnRoundDown.Add_Click({ Invoke-Safely { Move-Round 1 } })
    $ui.BtnDelRound.Add_Click({ Invoke-Safely { Remove-Round } })

    # Questions
    $ui.LstQuestions.Add_SelectionChanged({ Invoke-Safely { Show-Question $ui.LstQuestions.SelectedItem } })
    $ui.BtnAddQ.Add_Click({ Invoke-Safely { Add-Question } })
    $ui.BtnQUp.Add_Click({ Invoke-Safely { Move-Question -1 } })
    $ui.BtnQDown.Add_Click({ Invoke-Safely { Move-Question 1 } })
    $ui.BtnDelQ.Add_Click({ Invoke-Safely { Remove-Question } })
    $ui.BtnMoveTo.Add_Click({ Invoke-Safely { Show-MoveMenu } })
    $ui.BtnShuffle.Add_Click({ Invoke-Safely { Invoke-Shuffle } })
    $ui.BtnFromBank.Add_Click({ Invoke-Safely { Show-Bank } })
    $ui.LstQuestions.Add_KeyDown({
        param($s, $e)
        if ($e.Key -eq 'Delete') { $e.Handled = $true; Invoke-Safely { Remove-Question } }
    })
    $window.Add_PreviewKeyDown({
        param($s, $e)
        $alt = ([Windows.Input.Keyboard]::Modifiers -band [Windows.Input.ModifierKeys]::Alt)
        if ($alt -and $e.SystemKey -eq 'Up') { $e.Handled = $true; Invoke-Safely { Move-Question -1 } }
        elseif ($alt -and $e.SystemKey -eq 'Down') { $e.Handled = $true; Invoke-Safely { Move-Question 1 } }
    })
    $ui.TxtPoints.Add_PreviewTextInput({ param($s, $e) if ($e.Text -notmatch '^\d+$') { $e.Handled = $true } })

    # Pictures
    $ui.BtnPic.Add_Click({ Invoke-Safely { Select-QuestionPicture } })
    $ui.BtnPaste.Add_Click({ Invoke-Safely { Copy-ClipboardPicture } })
    $ui.BtnNoPic.Add_Click({ $q = Get-SelectedQuestion; if ($q) { $q.Picture = $null; Show-Picture; Set-Status 'Picture taken off the question.' } })
    $ui.BtnSound.Add_Click({ Invoke-Safely { Select-QuestionSound } })
    $ui.BtnNoSound.Add_Click({ $q = Get-SelectedQuestion; if ($q) { Stop-Clip; $q.Sound = $null; $q.SoundName = $null; $q.VideoStill = $null; Show-Sound; Set-Status 'Clip taken off the question.' } })
    $ui.BtnPlayClip.Add_Click({ Invoke-Safely { [void](Start-Clip (Get-SelectedQuestion)) } })
    $ui.BtnStopClip.Add_Click({ Stop-Clip })
    $ui.TxtClipStart.Add_TextChanged({
        if ($script:SettingClip) { return }
        $q = Get-SelectedQuestion
        $v = ConvertFrom-Clock $ui.TxtClipStart.Text
        if ($q -and $null -ne $v) { $q.SoundStart = $v; $ui.TxtClipStart.BorderBrush = Get-Brush 'Line' } else { $ui.TxtClipStart.BorderBrush = Get-Brush 'Warn' }
    })
    $ui.TxtClipLen.Add_PreviewTextInput({ param($s, $e) if ($e.Text -notmatch '^\d+$') { $e.Handled = $true } })
    $ui.SoundDrop.Add_DragOver({
        param($s, $e)
        $e.Effects = if ($e.Data.GetDataPresent([Windows.DataFormats]::FileDrop)) { 'Copy' } else { 'None' }
        $e.Handled = $true
    })
    $ui.SoundDrop.Add_Drop({
        param($s, $e)
        $files = $e.Data.GetData([Windows.DataFormats]::FileDrop)
        if ($files) { Invoke-Safely { Set-QuestionSound @($files)[0] } }
    })
    $ui.PicDrop.Add_DragOver({
        param($s, $e)
        $e.Effects = if ($e.Data.GetDataPresent([Windows.DataFormats]::FileDrop)) { 'Copy' } else { 'None' }
        $e.Handled = $true
    })
    $ui.PicDrop.Add_Drop({
        param($s, $e)
        $files = $e.Data.GetData([Windows.DataFormats]::FileDrop)
        if ($files) { Invoke-Safely { Set-QuestionPicture @($files)[0] } }
    })

    # The big buttons
    $ui.BtnBank.Add_Click({ Invoke-Safely { Show-Bank } })
    $ui.BtnScores.Add_Click({ Invoke-Safely { [void](Show-Scores) } })
    $ui.BtnSheets.Add_Click({ Invoke-Safely { Save-Dirty; Show-SheetMaker } })
    $ui.BtnNight.Add_Click({ Invoke-Safely { Save-Dirty; Show-NightSetup } })
    $ui.TxtStatus.Add_MouseLeftButtonUp({ if ($script:StatusClick) { Invoke-Safely $script:StatusClick } })

    $window.Add_ContentRendered({
        if ($script:Quizzes.Count) { $ui.LstQuizzes.SelectedIndex = 0; Set-Status "$($script:Quizzes.Count) quiz$(if ($script:Quizzes.Count -ne 1) { 'zes' }). Everything is saved as you type." }
        else { Show-Quiz $null; Set-Status 'Start with New quiz... (a normal quiz or a picture quiz), or Import... to bring in quizzes you typed in Word.' }
        Update-Buttons
    })
    $window.Add_Closing({ $script:SaveTimer.Stop(); Stop-Clip; Save-Dirty })
    Write-AppLog "Started v$script:AppVersion from $script:ProgramDir"
    [void]$window.ShowDialog()
} catch {
    $inner = $_.Exception.InnerException
    $where = if ($inner -and $inner.ErrorRecord) { $inner.ErrorRecord.InvocationInfo.PositionMessage + ' ' + $inner.ErrorRecord.ScriptStackTrace } else { $_.InvocationInfo.PositionMessage }
    Write-AppLog "Error: $($_.Exception.Message) $where"
    [void][Windows.MessageBox]::Show("$script:AppName couldn't start:`n`n$($_.Exception.Message)`n`nDetails are in $script:LogPath", $script:AppName, 'OK', 'Error')
    exit 1
}
