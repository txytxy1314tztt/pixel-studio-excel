$ErrorActionPreference = 'Stop'
$projectRoot = (Resolve-Path -LiteralPath $PSScriptRoot).Path
$releaseRoot = Join-Path $projectRoot 'release'
$packageRoot = Join-Path $releaseRoot 'Pixel_Studio_V1.0'
$zipPath = Join-Path $releaseRoot 'Pixel_Studio_V1.0.zip'

$required = @(
    'Excel Pixel Animation V1.0.xlsm',
    'bin\ImageConverter.exe',
    'bin\VideoConverter.exe',
    'README.txt'
)
foreach ($relativePath in $required) {
    if (-not (Test-Path -LiteralPath (Join-Path $projectRoot $relativePath))) {
        throw "Required file is missing: $relativePath"
    }
}

if (-not (Test-Path -LiteralPath $releaseRoot)) {
    [void](New-Item -ItemType Directory -Path $releaseRoot)
}
if (Test-Path -LiteralPath $packageRoot) {
    $resolvedTarget = (Resolve-Path -LiteralPath $packageRoot).Path
    if (-not $resolvedTarget.StartsWith($releaseRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
        throw 'Refusing to clear a path outside the release directory.'
    }
    Remove-Item -LiteralPath $packageRoot -Recurse -Force
}

[void](New-Item -ItemType Directory -Path $packageRoot)
[void](New-Item -ItemType Directory -Path (Join-Path $packageRoot 'bin'))
[void](New-Item -ItemType Directory -Path (Join-Path $packageRoot 'assets'))
[void](New-Item -ItemType Directory -Path (Join-Path $packageRoot 'output'))

Copy-Item -LiteralPath (Join-Path $projectRoot 'Excel Pixel Animation V1.0.xlsm') -Destination $packageRoot
Copy-Item -LiteralPath (Join-Path $projectRoot 'README.txt') -Destination $packageRoot
Copy-Item -LiteralPath (Join-Path $projectRoot 'bin\ImageConverter.exe') -Destination (Join-Path $packageRoot 'bin')
Copy-Item -LiteralPath (Join-Path $projectRoot 'bin\VideoConverter.exe') -Destination (Join-Path $packageRoot 'bin')
Copy-Item -LiteralPath (Join-Path $projectRoot 'output\settings.csv') -Destination (Join-Path $packageRoot 'output')

if (Test-Path -LiteralPath $zipPath) {
    Remove-Item -LiteralPath $zipPath -Force
}
Compress-Archive -LiteralPath $packageRoot -DestinationPath $zipPath -CompressionLevel Optimal
Write-Output "Created: $zipPath"
