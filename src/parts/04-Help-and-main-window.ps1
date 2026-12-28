# ---------------------------------------------------------------------------
#  Help
# ---------------------------------------------------------------------------
$script:HelpText = @'
=== Getting started
## What it does
Quiz Maker is for writing quizzes, the pub-quiz kind: rounds of questions with their answers. It makes the Word documents you print (the questions, the answers for the quizmaster, answer sheets for the teams and a score sheet) and shows the quiz on a TV or second screen on the night.
## 1. Make a quiz
New quiz... then Normal quiz starts one. Give it a title and the date of the night: type it, or press the calendar button beside it and click the day (Today and No date are there too). The date can stay empty. Team names are optional: one per line, or separated by commas. They go on the score sheet and the scores screen. Find a quiz, above the list of quizzes, finds one by its title; Clear (or Esc) empties it.
## 2. Rounds
Add round makes a round. Give it a name (General Knowledge, Music, Picture Round ...) in the box above its questions. The arrows move a round up or down; Delete round takes it out (Undo in the status bar puts it back).
## 3. Questions
Add question adds one to the round you picked, after the question you picked. Type the question and its answer on the right; everything is saved as you type. Points is what the question is worth (1 unless you change it). Notes for the quizmaster are only shown on the answer sheet and the quizmaster's screen, such as "accept Holland".
- Move a question with the arrows (or Alt + Up and Alt + Down), or to another round with Move to round.
- Shuffle mixes up the order of the round you picked.
- Delete (or the Delete key) takes a question out. Undo in the status bar puts it back.

=== Music and video
## Music questions
Choose sound... adds a song or sound to a question (.mp3, .m4a, .wav, .wma, .aac or .flac), or drag one onto the sound box.
- Start at is how far into the song the clip begins (such as 1:05, for the chorus).
- Play for is how many seconds it plays (0 plays to the end); it fades out at the end.
- The play and stop buttons let you hear it. On quiz night the clip plays when its question comes up, and P plays it again.
Music round... makes a whole round from a folder of songs: one question per song, a clip of each from the same point for the same number of seconds, and each song's artist and title (from its tags, or else its file name) as the answer. New quiz..., then Music quiz, makes a whole quiz the same way, a round for each folder of songs. Songs are copied into Quiz Maker's own folder, so the quiz still plays if the originals move.
## Video questions
A clip can be a video too (.mp4, .m4v, .mov, .wmv, .avi, .mkv or .webm): press Choose sound or video..., or drag one onto the clip box, and set where it starts and how long it plays, the same as a song. Play shows it in the box. On quiz night the video fills the screen when its question comes up, then the question comes back when it ends (P plays it again). Good for name the film or TV show, what happens next, or a music video round.
Video round... makes a whole round from a folder of videos, and New quiz..., then Video quiz, makes a whole quiz, a round for each folder of videos. The answers are the file names (Jaws (1975).mp4 gives Jaws (1975)). The question sheet shows a still from each video with (watch).
For a Chromecast, use .mp4 (H.264) videos: the TV plays the video straight from this PC, and it can't play most .mkv, .avi, .mov or .wmv files. A video converter (such as HandBrake) turns them into .mp4.

=== Pictures
## Picture questions
Choose picture... adds a picture to a question (.jpg, .png, .gif or .bmp). You can also drag a picture file onto the picture box, or copy a picture and press Paste picture. A round where every question has a picture is a picture round: its pictures are printed two to a row, each with its number and a line to write on. Pictures are copied into Quiz Maker's own folder, so moving or deleting the original later doesn't matter.
## Picture rounds
Picture round... makes a whole round from a folder of pictures: one question per picture, with the picture's file name as its answer (Beagle.jpg gives Beagle), all asking the same question (What is this? unless you change it). The order is mixed up unless you untick it. Check the answers afterwards: a file name like chestercathedral.jpg needs a tidy-up.
## Picture quizzes
New quiz..., then Picture quiz, makes a whole quiz the same way. Pick a folder: each folder of pictures inside it becomes a round, named after that folder, and pictures loose in the folder itself make a round called Pictures. The quiz is named after the folder unless you change it.

=== Questions you've asked
## Warnings
A question in amber was asked before: twice in the same quiz, or in another quiz within the last 12 months of this one (by its date; the number of months is in Settings). Capitals, spaces and punctuation don't matter when comparing.
## Question bank
Question bank lists every question in all your quizzes. Search it by any words in the question, the answer, the quiz or the round.
- Pick one or more (Ctrl or Shift + click) and press Add to round, or double-click one, to copy them into the round you picked.
- Pick at random adds so many questions at random from the ones shown, leaving out any asked in the last 12 months.
- "Hide this quiz's questions" and "Hide recently asked" narrow the list. Clear empties the search box.
## Importing Word quizzes
Import... reads quizzes you typed in Word (.docx, or .doc if Word is installed). Pick one or more files. It finds the title, rounds ("Round 2: Music", a heading, or a short line in bold), numbered questions (1. or 1) or Word's own numbering), pictures, and answers written as "Answer: ...", in the same line, or in a table (number, question, answer).
When a quiz has its answers in another file, such as "Dog Breeds.docx" and "Dog Breeds (Answers).docx", the two are put together; it finds the answers file by itself when it's in the same folder. In an answers file the answer can come after the question, on the next line, or in bold or a different colour.
Check the list it shows, untick any you don't want and press Import. Look through the questions afterwards: the Word file is only read, never changed, and any mistakes are easy to fix here. An imported quiz takes its date from the file, so the "asked before" warnings work.

=== Word sheets
## 4. Word sheets
Word sheets... makes the Word documents (.docx). Each quiz gets a folder of its own, named after the quiz, inside the folder you choose (Documents\Quizzes at first), so quizzes never mix. Pick which:
- Questions: the questions, with a line under each to write the answer on (untick "Lines to write answers on" for a sheet to read from).
- Answers: for the quizmaster, with each question and its answer (or only the answers), notes and round totals.
- Team answer sheets: numbered lines to write on, with the pictures for picture questions, and a round score box.
- Score sheet: a table of teams and rounds, with the scores filled in where you've entered them.
Each round can start on a new page. The paper (A4 or US Letter) and text size are up to you. Open in Word opens them all; nothing needs Word to make them, so you can also open them in LibreOffice or Google Docs.

=== Quiz night
## 5. Quiz night
Quiz night shows the quiz full screen on the TV or second screen: the title, each round, each question (with its picture), then the answers and the scores. Choose the screen, when to show the answers (after each round or all at the end), whether to show the scores, and an optional countdown for each question.
- Next: Right arrow, Space, Page Down or a click. Back: Left arrow or Page Up. A presentation clicker works too.
- S: enter the scores. B: blank the screen (press again to bring it back). Home: the start. Esc: finish.
- With two screens, a control window on your own screen shows each question's answer and notes, the list of slides (click one to jump to it) and the buttons.
- P: play the question's sound or video clip again (clips play by themselves when their question comes up, unless you untick that). B also stops a video.
## Chromecast
Chromecast (or a TV with Chromecast built in): pick it under Show it on. Quiz Maker finds the ones on your network; if yours isn't listed, type its address (in the Google Home app: the device, Settings, Device information) and press Add. The TV shows the quiz and plays the sound and video clips, and you run it from the control window on this PC (the keys work there too). The first time, Windows may ask whether PowerShell may use the network: allow it on private networks, or the TV can't load the quiz. Finish (or Esc) puts the TV back to its usual screen.
## Scores
Scores... (or S on quiz night) is a table of teams and rounds. Type each team's score for each round (halves are fine: 4.5). Add team adds one. Scores are saved with the quiz, shown on quiz night and filled in on the score sheet.

=== More
## Your quizzes
Everything is saved as you go, in Quiz Maker's folder (see About). Copy makes a copy of the quiz you picked, for next time's quiz in the same shape. Delete quiz sends it to the Recycle Bin.
## Look
The Look button switches between Light, Dark and the same as Windows, from the next start.
## Opening Help
Press F1 (or the Help button) to open this Help.
'@

function Show-Help {
    <# Help, one page per topic (buttons along the top). -Topic opens a page, such as More. #>
    param([string]$Topic = 'Getting started', $Owner = $script:Window)
    $x = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="1100" Height="880" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        FontFamily="Segoe UI" FontSize="14.5" Background="{Card}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <DockPanel Margin="24,18,24,16">
    <WrapPanel x:Name="HelpTabs" DockPanel.Dock="Top" Margin="0,0,0,14"/>
    <Button x:Name="HelpClose" DockPanel.Dock="Bottom" Content="Close" HorizontalAlignment="Right" MinWidth="80" Margin="0,14,0,0" IsCancel="True" IsDefault="True"/>
    <Border BorderBrush="{Line}" BorderThickness="0,1,0,0" Padding="0,10,0,0">
      <ScrollViewer x:Name="HelpScroll" VerticalScrollBarVisibility="Auto"><StackPanel x:Name="HelpHost" Margin="0,0,14,0" MaxWidth="880" HorizontalAlignment="Left"/></ScrollViewer>
    </Border>
  </DockPanel>
</Window>
'@.Replace('STYLES', $script:Styles)
    $w = New-XamlWindow $x $Owner
    $w.Title = "$script:AppName Help"
    $pages = [ordered]@{}
    $name = ''
    foreach ($line in ($script:HelpText -split "`r?`n")) {
        if ($line -match '^=== (.+)$') { $name = $Matches[1]; $pages[$name] = New-Object System.Collections.Generic.List[string]; continue }
        if ($name) { $pages[$name].Add($line) }
    }
    $state = @{ Window = $w; Pages = $pages; Host = $w.FindName('HelpHost'); Scroll = $w.FindName('HelpScroll'); Tabs = $w.FindName('HelpTabs'); Buttons = @{} }
    $state.Show = {
        param($st, [string]$Page)
        $hostPanel = $st.Host
        $hostPanel.Children.Clear()
        foreach ($k in $st.Buttons.Keys) {
            $b = $st.Buttons[$k]
            if ($k -eq $Page) { $b.Style = $st.Window.FindResource('Accent') } else { $b.ClearValue([Windows.FrameworkElement]::StyleProperty) }
        }
        $title = New-Object Windows.Controls.TextBlock
        $title.Text = $Page; $title.FontSize = 22; $title.FontWeight = 'SemiBold'; $title.Margin = '0,0,0,4'
        [void]$hostPanel.Children.Add($title)
        foreach ($line in $st.Pages[$Page]) {
            if (-not $line.Trim()) { continue }
            $tb = New-Object Windows.Controls.TextBlock
            $tb.TextWrapping = 'Wrap'; $tb.LineHeight = 22
            if ($line -match '^## (.+)$') {
                $tb.Text = $Matches[1]; $tb.FontWeight = 'SemiBold'; $tb.FontSize = 16; $tb.Foreground = Get-Brush 'Accent'; $tb.Margin = '0,16,0,6'
                [void]$hostPanel.Children.Add($tb); continue
            }
            $mark = ''
            if ($line -match '^(\d+)\. (.+)$') { $mark = "$($Matches[1])."; $line = $Matches[2] }
            elseif ($line -match '^- (.+)$') { $mark = [string][char]0x2022; $line = $Matches[1] }
            if ($mark) {
                $row = New-Object Windows.Controls.DockPanel
                $row.Margin = '6,2,0,4'
                $m = New-Object Windows.Controls.TextBlock
                $m.Text = $mark; $m.Width = 26; $m.Foreground = Get-Brush 'Accent'; $m.FontWeight = 'SemiBold'; $m.LineHeight = 22
                [Windows.Controls.DockPanel]::SetDock($m, 'Left')
                $tb.Text = $line
                [void]$row.Children.Add($m); [void]$row.Children.Add($tb)
                [void]$hostPanel.Children.Add($row); continue
            }
            $tb.Text = $line; $tb.Margin = '0,0,0,6'
            [void]$hostPanel.Children.Add($tb)
        }
        $st.Scroll.ScrollToTop()
    }
    foreach ($p in $pages.Keys) {
        $b = New-Object Windows.Controls.Button
        $b.Content = $p; $b.Margin = '0,0,8,8'; $b.MinWidth = 90; $b.Tag = @{ St = $state; Page = $p }
        $b.Add_Click({ & $this.Tag.St.Show $this.Tag.St $this.Tag.Page })
        $state.Buttons[$p] = $b
        [void]$state.Tabs.Children.Add($b)
    }
    if (-not $pages.Contains($Topic)) { $Topic = @($pages.Keys)[0] }
    & $state.Show $state $Topic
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
          <Button x:Name="BtnHelp" Content="Help" ToolTip="Help (F1)" Style="{StaticResource Small}"/>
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

