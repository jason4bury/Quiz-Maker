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

