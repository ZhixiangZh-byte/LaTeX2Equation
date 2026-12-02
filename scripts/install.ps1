[CmdletBinding(SupportsShouldProcess)]
param([string]$NodePath, [switch]$Uninstall, [switch]$ManualLoad)
$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $PSScriptRoot
$progId = 'LatexOffice.EquationAddIn'
$guid = '{F5D38191-E7FE-4E9F-9638-7B94AA836D28}'
$class = 'HKCU:\Software\Classes'
$settings = 'HKCU:\Software\LatexOffice\EquationAddIn'
$office = 'HKCU:\Software\Microsoft\Office'
$installRoot = Join-Path $env:LOCALAPPDATA 'LatexOffice\bin'
$officeKeys = @('Word','PowerPoint' | ForEach-Object { "$office\$_\Addins\$progId" })

if ($Uninstall) {
    foreach ($key in ($officeKeys + @("$class\CLSID\$guid","$class\$progId",$settings))) {
        if ((Test-Path -LiteralPath $key) -and $PSCmdlet.ShouldProcess($key,'Unregister LaTeX2Equation')) {
            Remove-Item -LiteralPath $key -Recurse
        }
    }
    Write-Output "Unregistered. After closing Office, the add-in files can be removed from $installRoot."
    return
}

if (!$NodePath) { $NodePath = (Get-Command node.exe -ErrorAction Stop).Source }
$NodePath = (Resolve-Path -LiteralPath $NodePath).ProviderPath
& $NodePath --version
if ($LASTEXITCODE -ne 0) { throw 'The specified Node.js executable did not start.' }

$dist = Join-Path $root 'dist'
$files = @('LatexOffice.dll','renderer.cjs','temml.cjs','Temml-LICENSE.txt')
foreach ($file in $files) {
    if (!(Test-Path -LiteralPath (Join-Path $dist $file))) { throw 'Run scripts/build.ps1 first.' }
}
if (!$PSCmdlet.ShouldProcess('Word and PowerPoint for the current user','Register LaTeX2Equation')) { return }

# Versioned directory allows upgrading while Office still has the previous DLL loaded.
$manifest = foreach ($file in $files) { (Get-FileHash -LiteralPath (Join-Path $dist $file)).Hash }
$hashProvider = [Security.Cryptography.SHA256]::Create()
try { $version = [BitConverter]::ToString($hashProvider.ComputeHash([Text.Encoding]::ASCII.GetBytes(($manifest -join '')))).Replace('-','').Substring(0,16) }
finally { $hashProvider.Dispose() }
$install = Join-Path $installRoot $version
New-Item -ItemType Directory -Path $install -Force | Out-Null
foreach ($file in $files) {
    $destination = Join-Path $install $file
    if (!(Test-Path -LiteralPath $destination)) { Copy-Item -LiteralPath (Join-Path $dist $file) -Destination $destination }
}
$dll = Join-Path $install 'LatexOffice.dll'
$assembly = [Reflection.AssemblyName]::GetAssemblyName($dll)
$codebase = [uri]::new($dll).AbsoluteUri

function Set-RegValue([string]$Path, [string]$Name, $Value, [string]$Type = 'String') {
    if (!(Test-Path -LiteralPath $Path)) { New-Item -Path $Path -Force | Out-Null }
    if ($Name -eq '') { Set-Item -LiteralPath $Path -Value $Value }
    else { New-ItemProperty -LiteralPath $Path -Name $Name -Value $Value -PropertyType $Type -Force | Out-Null }
}

Set-RegValue "$class\$progId" '' 'LaTeX2Equation for Word and PowerPoint'
Set-RegValue "$class\$progId\CLSID" '' $guid
Set-RegValue "$class\CLSID\$guid" '' 'LaTeX2Equation for Word and PowerPoint'
Set-RegValue "$class\CLSID\$guid\ProgId" '' $progId
$server = "$class\CLSID\$guid\InprocServer32"
Set-RegValue $server '' 'mscoree.dll'
Set-RegValue $server 'ThreadingModel' 'Both'
foreach ($key in @($server,"$server\$($assembly.Version)")) {
    Set-RegValue $key 'Class' 'LatexOffice.AddIn'
    Set-RegValue $key 'Assembly' $assembly.FullName
    Set-RegValue $key 'RuntimeVersion' 'v4.0.30319'
    Set-RegValue $key 'CodeBase' $codebase
}
Set-RegValue $settings 'NodePath' $NodePath
foreach ($key in $officeKeys) {
    Set-RegValue $key 'FriendlyName' 'LaTeX2Equation'
    Set-RegValue $key 'Description' 'Convert LaTeX to editable Office equations (Ctrl+Alt+Shift+M).'
    $load = if ($ManualLoad) { 0 } else { 3 }
    Set-RegValue $key 'LoadBehavior' $load 'DWord'
}
if ($ManualLoad) { Write-Output "Registered at $install for manual loading." }
else { Write-Output "Installed at $install. Word and PowerPoint load the add-in on next start." }
