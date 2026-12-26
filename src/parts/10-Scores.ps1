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

