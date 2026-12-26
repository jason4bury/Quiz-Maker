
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

