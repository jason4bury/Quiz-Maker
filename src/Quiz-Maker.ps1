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
$script:AppVersion  = '1.09'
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

# Quiz Maker is split into parts, kept in parts\ beside this script (src\parts in the repo). They
# are loaded here, in this order, into this script's own scope, so they work exactly as one script.
. (Join-Path $PSScriptRoot 'parts\01-Folder-picker-helpers-and-look.ps1')
. (Join-Path $PSScriptRoot 'parts\02-Messages-and-About.ps1')
. (Join-Path $PSScriptRoot 'parts\03-Quiz-core-CSharp.ps1')
. (Join-Path $PSScriptRoot 'parts\04-Help-and-main-window.ps1')
. (Join-Path $PSScriptRoot 'parts\05-Sound-clips.ps1')
. (Join-Path $PSScriptRoot 'parts\06-Editing-and-Settings.ps1')
. (Join-Path $PSScriptRoot 'parts\07-Word-sheets.ps1')
. (Join-Path $PSScriptRoot 'parts\08-Word-import.ps1')
. (Join-Path $PSScriptRoot 'parts\09-Question-bank.ps1')
. (Join-Path $PSScriptRoot 'parts\10-Scores.ps1')
. (Join-Path $PSScriptRoot 'parts\11-Quiz-night.ps1')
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
    $window.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'F1') { $e.Handled = $true; Show-Help } })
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
