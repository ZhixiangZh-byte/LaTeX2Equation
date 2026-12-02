$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$dist = Join-Path $root 'dist'
$work = Join-Path $root 'work'
New-Item -ItemType Directory -Path $dist, $work -Force | Out-Null

$version = '0.14.0'
$integrity = 'tz1LW/5IZpThK8c7ZpdTSH/n56eAj+ThirLieErtKxYC3EKCIiB4sKdRUehAgH+fQmvIKqMfP3gqTLBdLpy9zw=='
$archive = Join-Path $work "temml-$version.tgz"
if (!(Test-Path -LiteralPath $archive)) {
    Invoke-WebRequest -UseBasicParsing "https://registry.npmjs.org/temml/-/temml-$version.tgz" -OutFile $archive
}
$stream = [IO.File]::OpenRead($archive)
$sha = [Security.Cryptography.SHA512]::Create()
try { $actual = [Convert]::ToBase64String($sha.ComputeHash($stream)) }
finally { $sha.Dispose(); $stream.Dispose() }
if ($actual -cne $integrity) { throw 'Temml archive hash mismatch. Remove it from work and rebuild.' }

& tar.exe -xf $archive -C $work package/dist/temml.cjs package/LICENSE
if ($LASTEXITCODE -ne 0) { throw 'Could not extract the Temml runtime.' }
Copy-Item -LiteralPath (Join-Path $work 'package/dist/temml.cjs') -Destination $dist
Copy-Item -LiteralPath (Join-Path $work 'package/LICENSE') -Destination (Join-Path $dist 'Temml-LICENSE.txt')
Copy-Item -LiteralPath (Join-Path $root 'src/renderer.cjs') -Destination $dist

$csc = Join-Path $env:WINDIR 'Microsoft.NET/Framework64/v4.0.30319/csc.exe'
if (!(Test-Path -LiteralPath $csc)) { throw 'The Windows .NET Framework 4.x C# compiler is required.' }
$sources = (Get-ChildItem -LiteralPath (Join-Path $root 'src') -Filter '*.cs').FullName
$options = @('/nologo','/target:library','/optimize+','/codepage:65001','/platform:anycpu',"/out:$dist\LatexOffice.dll",
    '/r:Microsoft.CSharp.dll','/r:System.Windows.Forms.dll','/r:System.Drawing.dll','/r:System.Runtime.Serialization.dll','/r:System.Xml.Linq.dll')
& $csc @options $sources
if ($LASTEXITCODE -ne 0) { throw 'Add-in compilation failed.' }
$dist
