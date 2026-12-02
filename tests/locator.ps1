$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Add-Type -LiteralPath (Join-Path $root 'dist/LatexOffice.dll')

function Test-Location([string]$text, [int]$start, [int]$length, [string]$tex, [bool]$display) {
    $actual = [LatexOffice.FormulaLocator]::Locate($text,$start,$length)
    if ($actual.Tex -cne $tex -or $actual.Display -ne $display) { throw "Wrong range: $text" }
    if (!$text.Substring($actual.Start,$actual.Length).Contains($tex)) { throw 'Wrong source boundaries.' }
}
function Test-Rejected([string]$text, [int]$start, [int]$length) {
    try { $null = [LatexOffice.FormulaLocator]::Locate($text,$start,$length) }
    catch { if ($_.Exception.InnerException -is [InvalidOperationException]) { return }; throw }
    throw "Invalid input was accepted: $text"
}

Test-Location '中文 $x^2$' 8 0 'x^2' $false
Test-Location '$x$  ' 5 0 'x' $false
Test-Location '$x$ and $y$' 11 0 'y' $false
Test-Location '$x\$y$ after' 6 0 'x\$y' $false
Test-Location 'text \(x^2\) here' 7 3 'x^2' $false
Test-Location '\[x^2\]' 7 0 'x^2' $true
Test-Location '$$\frac{a}{b}$$' 15 0 '\frac{a}{b}' $true
Test-Location ' $\alpha$ ' 0 10 '\alpha' $false
Test-Location '  \sqrt{x}  ' 0 12 '\sqrt{x}' $false
Test-Location '😀 $x$' 6 0 'x' $false
Test-Rejected '$x' 2 0
Test-Rejected '$x$ and $y$' 0 11
Test-Rejected 'price \$5' 9 0
Test-Rejected '$x$ after' 9 0
Write-Output '14 locator cases passed.'
