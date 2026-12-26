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

