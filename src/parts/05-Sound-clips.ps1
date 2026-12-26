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
