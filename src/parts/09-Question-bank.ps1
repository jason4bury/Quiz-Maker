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

