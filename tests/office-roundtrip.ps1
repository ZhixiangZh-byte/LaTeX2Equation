param([string]$Corpus, [string]$Output = 'work/roundtrip', [switch]$ParserOnly)
$ErrorActionPreference = 'Stop'
if (!$ParserOnly -and [Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    throw 'Use PowerShell in STA mode (powershell.exe -STA or pwsh -STA).'
}
$root = Split-Path -Parent $PSScriptRoot
$outputPath = [IO.Path]::GetFullPath($Output)
New-Item -ItemType Directory -Path $outputPath -Force | Out-Null
Add-Type -LiteralPath (Join-Path $root 'dist/LatexOffice.dll')
Add-Type -AssemblyName System.IO.Compression.FileSystem

$cases = @(Get-Content -LiteralPath (Join-Path $PSScriptRoot 'cases.json') -Raw -Encoding UTF8 | ConvertFrom-Json)
if ($Corpus) { $cases += @(Get-Content -LiteralPath $Corpus -Raw -Encoding UTF8 | ConvertFrom-Json) }
$renderer = [LatexOffice.Renderer]::new((Get-Command node.exe).Source,(Join-Path $root 'dist/renderer.cjs'))

function Read-PackagePart($archivePath, $part) {
    $archive = [IO.Compression.ZipFile]::OpenRead($archivePath)
    try {
        $reader = [IO.StreamReader]::new($archive.GetEntry($part).Open())
        try { [xml]$reader.ReadToEnd() } finally { $reader.Dispose() }
    } finally { $archive.Dispose() }
}

function Check-Equation($nodes, $case, [bool]$paddedTextOK) {
    $math = @($nodes | Where-Object { $_ })
    if ($math.Count -ne 1) { return "Expected one native equation; found $($math.Count)." }
    if (!$paddedTextOK) { return 'The text surrounding a formula was changed.' }
    foreach ($requirement in @($case.need | Where-Object { $_ })) {
        if ($requirement -eq '@literal-slash') {
            if ($math[0].SelectSingleNode('.//*[local-name()="f"]')) { return 'A literal slash became a fraction.' }
            continue
        }
        if ($requirement -eq '@space') {
            if (!$math[0].SelectSingleNode('.//*[local-name()="t" and (contains(., " ") or contains(., " "))]')) {
                return 'The exact LaTeX space was not preserved.'
            }
            continue
        }
        if ($requirement -eq '@overbar') {
            if (!$math[0].SelectSingleNode('.//*[local-name()="bar" or
                (local-name()="borderBoxPr" and *[local-name()="hideBot"] and
                *[local-name()="hideLeft"] and *[local-name()="hideRight"] and not(*[local-name()="hideTop"]))]')) {
                return 'The overbar is missing.'
            }
            continue
        }
        $found = $false
        foreach ($alternative in $requirement.Split('|')) {
            $nameAndCount = $alternative.Split(':')
            $n = if ($nameAndCount.Length -eq 2) { [int]$nameAndCount[1] } else { 1 }
            $found = $found -or ($math[0].SelectNodes(".//*[local-name()='$($nameAndCount[0])']").Count -ge $n)
        }
        if (!$found) { return "Structure lost: $requirement" }
    }
    $text = (@($math[0].SelectNodes('.//*[local-name()="t"]') | ForEach-Object InnerText) -join '').Normalize('FormKC')
    foreach ($expected in @($case.text | Where-Object { $_ })) {
        if (!$text.Contains($expected)) { return "Equation content lost: $expected" }
    }
    if ($case.color -and !$math[0].OuterXml.Contains($case.color)) { return "Color lost: $($case.color)" }
    return ''
}

$rows = [Collections.Generic.List[object]]::new()
$accepted = [Collections.Generic.List[object]]::new()
try {
    $clock = [Diagnostics.Stopwatch]::StartNew()
    foreach ($case in $cases) {
        $clock.Restart()
        $result = if ($case.mathml) { @{mathml=$case.mathml} } else { $renderer.Render($case.tex, [bool]$case.display) }
        $clock.Stop()
        $row = [pscustomobject]@{ id=$case.id; file=$case.file; line=$case.line
            parserMs=$clock.Elapsed.TotalMilliseconds; parser=if($case.mathml){'direct'}elseif($result.mathml){'ok'}else{$result.kind}
            expected=$case.reject; word=''; wordMs=$null; powerpoint=''; powerpointMs=$null }
        if (($case.reject -and $case.reject -ne $result.kind) -or (!$case.reject -and !$result.mathml)) {
            Write-Warning ("Parser case " + $case.id + ": " + $result.kind)
        }
        if ($result.mathml) { $accepted.Add(@{ case=$case; row=$row; mathml=$result.mathml }) }
        $rows.Add($row)
    }
} finally { $renderer.Dispose() }

if (!$ParserOnly) {
    $word = New-Object -ComObject Word.Application
    $ppt = New-Object -ComObject PowerPoint.Application
    $doc = $null
    $deck = $null
    $docPath = Join-Path $outputPath 'scratch.docx'
    $deckPath = Join-Path $outputPath 'scratch.pptx'
    $slideCount = 0
    try {
        $doc = $word.Documents.Add([Type]::Missing,[Type]::Missing,[Type]::Missing,$false)
        $deck = $ppt.Presentations.Add(0)
        $attempted = 0
        foreach ($item in $accepted) {
            if ($attempted % 24 -eq 0) {
                $slideCount++
                $slide = $deck.Slides.Add($slideCount,12)
            }
            $case = $item.case
            $row = $item.row
            # Identifiers keep checking robust if Office turns an inline equation into a separate paragraph.
            $prefix = 'BEGIN_' + $case.id + '_ '
            $suffix = ' _END_' + $case.id
            $source = if ($case.tex) { $case.tex } else { 'fixture' }
            $raw = '$' + $source.Replace([char]10,[char]32).Replace([char]13,[char]32) + '$'

            try {
                $start = $doc.Content.End - 1
                $doc.Range($start,$start).InsertAfter($prefix + $raw + $suffix + [char]13)
                $wr = $doc.Range($start+$prefix.Length,$start+$prefix.Length+$raw.Length)
                $clock.Restart()
                [LatexOffice.OfficeInsertion]::Word($word,$wr,$item.mathml)
                $row.wordMs = $clock.Elapsed.TotalMilliseconds
                $row.word = 'check'
            } catch { $row.word = 'host: ' + $_.Exception.GetBaseException().Message }

            try {
                $index = $slide.Shapes.Count
                $shape = $slide.Shapes.AddTextbox(1, 15 + (350 * [Math]::Floor($index / 12)), 10 + 35 * ($index % 12), 340, 32)
                $shape.Name = $case.id
                $range = $shape.TextFrame.TextRange
                $range.Text = $prefix + $raw + $suffix
                $pr = $range.Characters($prefix.Length+1,$raw.Length)
                $clock.Restart()
                [LatexOffice.OfficeInsertion]::PowerPoint($ppt,$pr,$item.mathml,$false)
                $row.powerpointMs = $clock.Elapsed.TotalMilliseconds
                $row.powerpoint = 'check'
            } catch { $row.powerpoint = 'host: ' + $_.Exception.GetBaseException().Message }
            $attempted++
            if ($attempted % 100 -eq 0) { Write-Output "Tested $attempted of $($accepted.Count) in both apps." }
        }
        $doc.SaveAs2($docPath,12)
        $deck.SaveAs($deckPath,24)
    } finally {
        if ($doc) { $doc.Close(0) }
        if ($deck) { $deck.Saved = -1; $deck.Close() }
        if ($word -and !$word.Visible -and $word.Documents.Count -eq 0) { $word.Quit(0) }
    }

    $docXml = Read-PackagePart $docPath 'word/document.xml'
    $wordParts = @{}
    $current = $null
    foreach ($p in $docXml.SelectNodes('//*[local-name()="body"]/*[local-name()="p"]')) {
        $outerText = @($p.SelectNodes('.//*[local-name()="t" and not(ancestor::*[local-name()="oMath"])]') |
            ForEach-Object InnerText) -join ''
        if ($outerText -match 'BEGIN_(?<case>[a-z0-9-]+)_') {
            $current = $Matches.case
            $wordParts[$current] = @{ math=@(); text='' }
        }
        if ($current) {
            $wordParts[$current].math += @($p.SelectNodes('.//*[local-name()="oMath"]'))
            $wordParts[$current].text += $outerText
        }
    }

    $pptParts = @{}
    for ($i = 1; $i -le $slideCount; $i++) {
        $slideXml = Read-PackagePart $deckPath "ppt/slides/slide$i.xml"
        foreach ($shapeXml in $slideXml.SelectNodes('//*[local-name()="sp" and not(ancestor::*[local-name()="Fallback"])]')) {
            $name = $shapeXml.SelectSingleNode('./*/*[local-name()="cNvPr"]')
            if ($name) { $pptParts[$name.name] = $shapeXml }
        }
    }

    foreach ($item in $accepted) {
        $case = $item.case
        $row = $item.row
        $prefix = 'BEGIN_' + $case.id + '_ '
        $suffix = ' _END_' + $case.id
        if ($row.word -eq 'check') {
            $part = $wordParts[$case.id]
            $failure = Check-Equation $part.math $case (($part.text -replace '\s+',' ').Trim() -eq ($prefix + $suffix -replace '\s+',' ').Trim())
            $row.word = if ($failure) { 'review: '+$failure } else { 'ok' }
        }
        if ($row.powerpoint -eq 'check') {
            $shapeXml = $pptParts[$case.id]
            $outerText = @($shapeXml.SelectNodes('.//*[local-name()="t" and not(ancestor::*[local-name()="oMath"])]') |
                ForEach-Object InnerText) -join ''
            # PowerPoint adds non-breaking space runs around inline equations.
            $failure = Check-Equation @($shapeXml.SelectNodes('.//*[local-name()="oMath"]')) $case (($outerText -replace '\s+',' ').Trim() -eq ($prefix + $suffix -replace '\s+',' ').Trim())
            $row.powerpoint = if ($failure) { 'review: '+$failure } else { 'ok' }
        }
    }
}

ConvertTo-Json -InputObject $rows.ToArray() -Depth 4 | Set-Content -Encoding UTF8 -LiteralPath (Join-Path $outputPath 'results.json')
foreach ($field in 'parser','word','powerpoint') {
    Write-Output "$field."
    $rows | Group-Object { $_.$field.Split(':')[0] } | Select-Object Name,Count | Format-Table -HideTableHeaders | Out-String | Write-Output
}
$rows | Where-Object { (!$_.expected -and $_.parser -notin 'ok','direct') -or ($_.word -and $_.word -ne 'ok') -or ($_.powerpoint -and $_.powerpoint -ne 'ok') } |
    Select-Object id,parser,word,powerpoint | Format-Table -Wrap -AutoSize | Out-String | Write-Output
