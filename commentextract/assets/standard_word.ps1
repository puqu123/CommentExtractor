param([string]$InputFile, [string]$OutputFile, [string]$ConvertedFile, [switch]$IncludeComments, [switch]$ConvertOnly)
$ErrorActionPreference = 'Stop'
$word = $null
$document = $null
$stage = 'START'
function Set-LayoutStage([string]$Name) {
    $script:stage = $Name
    [IO.File]::WriteAllText("$OutputFile.stage", $Name)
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
    if (-not $IncludeComments -and -not $ConvertedFile) {
        # Reading every Paragraph.Range over COM times out on long manuals.
        # Read the main story in page-sized ranges, keeping Word's page labels.
        $pages = [Collections.Generic.List[object]]::new()
        $count = [int]$document.ComputeStatistics(2)
        $end = $document.Content.End
        $range = $document.GoTo(1, 1, 1)
        for ($index = 1; $index -le $count; $index++) {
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
            $pages.Add(@{page=$page; body=[string]$document.Range($start, $stop).Text})
            $range = $next
        }
        $payload = @{pages=$pages.ToArray()}
        [IO.File]::WriteAllText($OutputFile, (ConvertTo-Json -InputObject $payload -Depth 5 -Compress), [Text.UTF8Encoding]::new($false))
        return
    }
    $paragraphs = [Collections.Generic.List[object]]::new()
    $heading = ''
    foreach ($paragraph in $document.Paragraphs) {
        $value = $paragraph.Range.Text.Trim([char]13, [char]7)
        if ($value) {
            $numberedHeading = $value -match '^(?:\d+(?:\.\d+){0,5}[、．.]?\s*\S.{0,120}|第[一二三四五六七八九十百\d]+[章节].{0,120})$'
            if ([int]$paragraph.OutlineLevel -lt 10 -or $numberedHeading) {
                $number = [string]$paragraph.Range.ListFormat.ListString
                $heading = if ($number -and -not $value.StartsWith($number)) { "$number $value" } else { $value }
            }
            $range = $paragraph.Range.Duplicate
            $range.Collapse(1)
            $endRange = $paragraph.Range.Duplicate
            if ($endRange.End -gt $endRange.Start) { $endRange.Start = $endRange.End - 1 }
            $page = [int]$range.Information(1)
            $endPage = [int]$endRange.Information(1)
            if ($page -le 0) { $page = [int]$range.Information(3) }
            if ($endPage -le 0) { $endPage = [int]$endRange.Information(3) }
            $paragraphs.Add(@{text=$value; page=$page; end_page=$endPage; heading=$heading; start=[int]$range.Start})
        }
    }
    $commentRows = [Collections.Generic.List[object]]::new()
    if ($IncludeComments) {
        Set-LayoutStage 'COMMENTS'
        foreach ($comment in $document.Comments) {
            try {
                $scope = $comment.Scope
                $startRange = $scope.Duplicate
                $startRange.Collapse(1)
                $endRange = $scope.Duplicate
                $endRange.Collapse(0)
                $scopeStart = [int]$scope.Start
                $headingRows = @($paragraphs | Where-Object { $_.start -le $scopeStart -and $_.heading })
                $scopeHeading = if ($headingRows.Count) { [string]$headingRows[-1].heading } else { '' }
                $startPage = [int]$startRange.Information(1)
                $endPage = [int]$endRange.Information(1)
                if ($startPage -le 0) { $startPage = [int]$startRange.Information(3) }
                if ($endPage -le 0) { $endPage = [int]$endRange.Information(3) }
                $commentRows.Add(@{
                    start=$scopeStart
                    author=[string]$comment.Author
                    text=[string]$comment.Range.Text
                    scope=[string]$scope.Text
                    start_page=$startPage
                    end_page=$endPage
                    heading=$scopeHeading
                })
            } catch {
                # Leave this comment to the extraction fallback if Word cannot expose its scope.
            }
        }
    }
    $payload = @{paragraphs=$paragraphs.ToArray(); comments=$commentRows.ToArray()}
    [IO.File]::WriteAllText($OutputFile, (ConvertTo-Json -InputObject $payload -Depth 5 -Compress), [Text.UTF8Encoding]::new($false))
} catch {
    [IO.File]::WriteAllText("$OutputFile.stage", "$stage|" + $_.Exception.GetBaseException().HResult.ToString('X8'))
    [Console]::Error.WriteLine('CE_WORD_STAGE=' + $stage)
    exit 1
} finally {
    if ($null -ne $document) { $document.Close(0) }
    if ($null -ne $word) { $word.Quit() }
}
