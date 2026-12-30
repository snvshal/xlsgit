$ErrorActionPreference = 'Stop'

$Repo = if ($env:XLSGIT_REPO) { $env:XLSGIT_REPO } else { 'snvshal/xlsgit' }
$InstallDir = if ($env:XLSGIT_INSTALL_DIR) { $env:XLSGIT_INSTALL_DIR } else { Join-Path $env:LOCALAPPDATA 'xlsgit\bin' }
$Version = $env:XLSGIT_VERSION

if (-not $Version) {
    $release = Invoke-RestMethod -Uri "https://api.github.com/repos/$Repo/releases/latest" -Headers @{ 'User-Agent' = 'xlsgit-installer' }
    $Version = $release.tag_name
    if (-not $Version) {
        throw "Could not determine latest release tag for $Repo."
    }
}

$Target = 'x86_64-pc-windows-msvc'
$Archive = "xlsgit-$Target.zip"
$BaseUrl = "https://github.com/$Repo/releases/download/$Version"
$TmpDir = Join-Path $env:TEMP ('xlsgit_install_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Force -Path $TmpDir | Out-Null

try {
    $ZipPath = Join-Path $TmpDir $Archive
    $SumsPath = Join-Path $TmpDir 'SHA256SUMS.txt'

    Write-Host "Downloading xlsgit $Version ($Target)..."
    Invoke-WebRequest -Uri "$BaseUrl/$Archive" -OutFile $ZipPath -UseBasicParsing
    Invoke-WebRequest -Uri "$BaseUrl/SHA256SUMS.txt" -OutFile $SumsPath -UseBasicParsing

    $ExpectedLine = Get-Content $SumsPath | Where-Object { $_ -match "\s+$([regex]::Escape($Archive))$" } | Select-Object -First 1
    if (-not $ExpectedLine) {
        throw "No checksum entry found for $Archive in SHA256SUMS.txt."
    }
    $Expected = ($ExpectedLine -split '\s+')[0].ToLowerInvariant()
    if (-not $Expected) {
        throw "Invalid checksum entry for $Archive in SHA256SUMS.txt."
    }
    $Actual = (Get-FileHash -Path $ZipPath -Algorithm SHA256).Hash.ToLowerInvariant()
    if ($Actual -ne $Expected) {
        throw "Checksum mismatch for $Archive (expected $Expected, got $Actual)."
    }

    Expand-Archive -Path $ZipPath -DestinationPath $TmpDir -Force
    New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null
    Copy-Item -Path (Join-Path $TmpDir 'xlsgit.exe') -Destination (Join-Path $InstallDir 'xlsgit.exe') -Force

    $UserPath = [Environment]::GetEnvironmentVariable('Path', 'User')
    $Entries = @()
    if ($UserPath) { $Entries = $UserPath -split ';' | Where-Object { $_ -ne '' } }
    $AlreadyPresent = $Entries | Where-Object { $_.TrimEnd('\') -ieq $InstallDir.TrimEnd('\') }
    if (-not $AlreadyPresent) {
        $NewPath = (@($Entries) + $InstallDir) -join ';'
        [Environment]::SetEnvironmentVariable('Path', $NewPath, 'User')
        $env:Path = "$env:Path;$InstallDir"
        Write-Host "Added $InstallDir to your user PATH (restart open terminals to pick it up)."
    }

    Write-Host "Installed xlsgit to $(Join-Path $InstallDir 'xlsgit.exe')"
    & (Join-Path $InstallDir 'xlsgit.exe') --version
}
finally {
    if (Test-Path $TmpDir) {
        Remove-Item -Path $TmpDir -Recurse -Force
    }
}
