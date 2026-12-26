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
    if (p && p.catch) p.catch(function () {});   // the TV may refuse to start sound by itself; nothing more to do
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
    } catch (e) { /* a half-received answer: the next poll tries again */ }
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
    try { $scale = [Windows.PresentationSource]::FromVisual($script:Window).CompositionTarget.TransformFromDevice.M11 } catch { $scale = 1.0 }   # window not on screen yet: assume 100% scaling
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

