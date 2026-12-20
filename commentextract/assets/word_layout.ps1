param([string]$InputFile, [string]$OutputFile, [string]$ConvertedFile, [switch]$IncludeComments, [switch]$ConvertOnly)
$ErrorActionPreference = 'Stop'
$word = $null
$document = $null
$stage = 'START'
$utf8 = [Text.UTF8Encoding]::new($false)
function Set-LayoutStage([string]$Name) {
    $script:stage = $Name
    [IO.File]::WriteAllText("$OutputFile.stage", $Name, $utf8)
}
try {
    Set-LayoutStage 'WORD_START'
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    Set-LayoutStage 'OPEN'
    $document = $word.Documents.Open($InputFile, $false, $true, $false, '__no_password_prompt__')
    Set-LayoutStage 'CONVERT'
    if ($ConvertedFile) {
        $document.SaveAs2($ConvertedFile, 16)
        if ($ConvertOnly) {
            [IO.File]::WriteAllText($OutputFile, '{"paragraphs":[],"comments":[]}')
            return
        }
    }
    Set-LayoutStage 'LAYOUT'
    $document.Repaginate()
    $commentRows = [Collections.Generic.List[object]]::new()
    if ($IncludeComments) {
        Set-LayoutStage 'COMMENTS'
        foreach ($comment in $document.Comments) {
            try {
                $scope = $comment.Scope
                $startRange = $scope.Duplicate
                $startRange.Collapse(1)
                $endRange = $scope.Duplicate
                if ($endRange.End -gt $endRange.Start) { $endRange.Start = $endRange.End - 1 }
                $endRange.Collapse(1)
                $startPage = [int]$startRange.Information(1)
                $endPage = [int]$endRange.Information(1)
                if ($startPage -le 0) { $startPage = [int]$startRange.Information(3) }
                if ($endPage -le 0) { $endPage = [int]$endRange.Information(3) }
                if ($startPage -le 0) { continue }
                $row = @{
                    start=[int]$scope.Start
                    author=[string]$comment.Author
                    text=[string]$comment.Range.Text
                    scope=[string]$scope.Text
                    start_page=$startPage
                    end_page=$endPage
                }
            } catch {
                continue
            }
            $commentRows.Add($row)
            $line = ConvertTo-Json -InputObject $row -Compress
            [IO.File]::AppendAllText("$OutputFile.rows", $line + "`n", $utf8)
        }
    }
    $pages = [Collections.Generic.List[object]]::new()
    if (-not $IncludeComments -or $commentRows.Count -lt $document.Comments.Count) {
        Set-LayoutStage 'PAGES'
        # Read the main story in page-sized ranges, keeping Word's page labels.
        $count = [int]$document.ComputeStatistics(2)
        $end = $document.Content.End
        $first = 1
        if (-not $IncludeComments -and $env:CE_WORD_RESUME) {
            $first = [int]$env:CE_WORD_RESUME
        }
        $range = $document.GoTo(1, 1, $first)
        if ($first -gt 1 -and ($count -ne [int]$env:CE_WORD_TOTAL -or $range.Start -ne [int]$env:CE_WORD_OFFSET)) {
            throw 'Pagination changed during retry'
        }
        for ($index = $first; $index -le $count; $index++) {
            $next = if ($index -lt $count) { $document.GoTo(1, 1, ($index + 1)) } else { $null }
            $stop = if ($null -ne $next) { $next.Start } else { $end }
            $start = $range.Start
            if ($stop -lt $start) { throw 'Invalid page boundary' }
            $page = [int]$range.Information(1)
            if ([int]$range.Information(3) -ne $index) {
                # Word can report the preceding page at a table row boundary.
                $probe = $document.Range($start, [Math]::Min([int]$stop, [int]($start + 1)))
                $page = if ([int]$probe.Information(3) -eq $index) { [int]$probe.Information(1) } else { 0 }
            }
            if ($page -le 0) { $page = $index }
            $row = @{page=$page; body=[string]$document.Range($start, $stop).Text}
            if ($IncludeComments) {
                $pages.Add($row)
            } else {
                $row.stop = $stop
                $row.total = $count
                $file = "$OutputFile.page.$index"
                [IO.File]::WriteAllText("$file.tmp", (ConvertTo-Json -InputObject $row -Compress), $utf8)
                [IO.File]::Move("$file.tmp", $file)
            }
            Set-LayoutStage 'PAGES'
            $range = $next
        }
    }
    $payload = @{pages=$pages.ToArray(); comments=$commentRows.ToArray()}
    [IO.File]::WriteAllText($OutputFile, (ConvertTo-Json -InputObject $payload -Depth 5 -Compress), [Text.UTF8Encoding]::new($false))
    Set-LayoutStage 'CLOSE'
} catch {
    [IO.File]::WriteAllText("$OutputFile.stage", "$stage|" + $_.Exception.GetBaseException().HResult.ToString('X8'))
    [Console]::Error.WriteLine('CE_WORD_STAGE=' + $stage)
    exit 1
} finally {
    if ($null -ne $document) { $document.Close(0) }
    if ($null -ne $word) { $word.Quit() }
}
