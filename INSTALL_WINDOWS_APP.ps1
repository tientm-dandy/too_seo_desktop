# Installs the standalone EXE to a user-writable, persistent location and
# creates an icon on the real Windows Desktop (including OneDrive redirect).
# No Python and no admin rights required to run this installer.
param([string]$ExePath = '')
$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot
if (-not $ExePath) { $ExePath = Join-Path $PSScriptRoot 'dist\ToolSEO.exe' }
$src = (Resolve-Path -LiteralPath $ExePath -ErrorAction Stop).Path
if ([IO.Path]::GetExtension($src).ToLowerInvariant() -ne '.exe') {
    throw 'Expected a Windows .exe file.'
}
$hash = (Get-FileHash -LiteralPath $src -Algorithm SHA256).Hash.ToLowerInvariant()
$installDir = Join-Path $env:LOCALAPPDATA 'Programs\ToolSEO'
New-Item -Path $installDir -ItemType Directory -Force | Out-Null
$target = Join-Path $installDir ('ToolSEO_' + $hash.Substring(0,12) + '.exe')
if (-not (Test-Path -LiteralPath $target -PathType Leaf) -or
    (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash.ToLowerInvariant() -ne $hash) {
    $tmp = Join-Path $installDir ('.toolseo-' + [guid]::NewGuid().ToString('N') + '.tmp')
    try {
        Copy-Item -LiteralPath $src -Destination $tmp -Force
        if ((Get-FileHash -LiteralPath $tmp -Algorithm SHA256).Hash.ToLowerInvariant() -ne $hash) {
            throw 'EXE checksum mismatch during installation.'
        }
        Move-Item -LiteralPath $tmp -Destination $target -Force
    } finally {
        Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
    }
}
$desktop = [Environment]::GetFolderPath([Environment+SpecialFolder]::DesktopDirectory)
if (-not (Test-Path -LiteralPath $desktop -PathType Container)) {
    throw "Desktop directory unavailable: $desktop"
}
$link = Join-Path $desktop 'Tool SEO v18.4.6.lnk'
$shortcut = (New-Object -ComObject WScript.Shell).CreateShortcut($link)
# A same-named shortcut to another app belongs to its owner; don't replace it.
$oldTarget = [string]$shortcut.TargetPath
if ($oldTarget -and (Test-Path -LiteralPath $oldTarget -PathType Leaf) -and
    $oldTarget -notmatch '(?i)tool\s*_?seo') {
    throw "A different application already owns this Desktop shortcut: $link"
}
$shortcut.TargetPath = $target
$shortcut.WorkingDirectory = $installDir
$shortcut.IconLocation = "$target,0"
$shortcut.Description = 'Open ToolSEO v18.4.6'
$shortcut.Save()
Write-Host "Installed: $target"
Write-Host "Desktop shortcut: $link"
