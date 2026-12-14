$ErrorActionPreference = "Stop"

# Pin to script directory so relative paths work from any cwd
$scriptRoot = $PSScriptRoot
Set-Location $scriptRoot

$projectDir = "TableMagic.Cli"
$npmRoot = Join-Path $scriptRoot "npm"
$npmMainDir = Join-Path $npmRoot "tablemagic"
$npmPlatDir = Join-Path $npmRoot "tablemagic-win32-x64"

# Read version from csproj (single source of truth)
$csprojPath = Join-Path $scriptRoot (Join-Path $projectDir "TableMagic.Cli.csproj")
[xml]$csproj = Get-Content $csprojPath
$version = ($csproj.Project.PropertyGroup | Where-Object { $_.Version } | Select-Object -First 1).Version
if (-not $version) { Write-Error "Cannot read <Version> from csproj"; exit 1 }

# npm 只接受 semver（major.minor.patch），四段版本 2.5.2.2 -> 直接取前三段 2.5.2
$npmVersion = $version
$parts = $version.Split('.')
if ($parts.Count -ge 3) {
    $npmVersion = $parts[0..2] -join '.'
}

Write-Host "=== TableMagic Skill Package Builder (v$version) ===" -ForegroundColor Cyan
Write-Host ""

Write-Host "[1/6] Building single-file self-contained (win-x64)..." -ForegroundColor Yellow
$scDir = "publish-sc"
if (Test-Path $scDir) { Remove-Item $scDir -Recurse -Force }
dotnet publish $projectDir -c Release -r win-x64 --self-contained -p:PublishSingleFile=true -p:EnableCompressionInSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -p:DebugType=none -p:DebugSymbols=false -o $scDir
if ($LASTEXITCODE -ne 0) { Write-Error "Build failed!"; exit 1 }

Write-Host "[2/6] Staging files..." -ForegroundColor Yellow
$stagingDir = "staging-tablemagic"
if (Test-Path $stagingDir) { Remove-Item $stagingDir -Recurse -Force }
New-Item -ItemType Directory -Path $stagingDir | Out-Null

Copy-Item -Path "$scDir\tablemagic.exe" -Destination $stagingDir

$nativeDir = Join-Path $stagingDir "runtimes"
New-Item -ItemType Directory -Path $nativeDir -Force | Out-Null
New-Item -ItemType Directory -Path "$nativeDir\win-x64\native" -Force | Out-Null

if (Test-Path "$scDir\runtimes\win-x64\native") {
    Get-ChildItem "$scDir\runtimes\win-x64\native" -File | Where-Object {
        $_.Extension -notin '.pdb'
    } | ForEach-Object {
        Copy-Item $_.FullName -Destination "$nativeDir\win-x64\native"
    }
}

Copy-Item -Path "$projectDir\skill.md" -Destination $stagingDir
Copy-Item -Path "$projectDir\mcp-config.json" -Destination $stagingDir
Copy-Item -Path "$projectDir\README.md" -Destination $stagingDir

Write-Host "[3/6] Creating ZIP..." -ForegroundColor Yellow
if (Test-Path "table-magic-skill.zip") { Remove-Item "table-magic-skill.zip" }
Compress-Archive -Path "$stagingDir\*" -DestinationPath "table-magic-skill.zip" -Force
Remove-Item $stagingDir -Recurse -Force

$scSizeMB = [math]::Round((Get-Item "table-magic-skill.zip").Length / 1MB, 2)
Write-Host ("  -> table-magic-skill.zip (" + $scSizeMB + " MB)") -ForegroundColor Green

Write-Host "[4/6] Preparing npm packages (v$version)..." -ForegroundColor Yellow

if (-not (Test-Path $npmPlatDir)) { New-Item -ItemType Directory -Path $npmPlatDir -Force | Out-Null }
if (-not (Test-Path $npmMainDir)) { New-Item -ItemType Directory -Path $npmMainDir -Force | Out-Null }

Copy-Item -Path "$scDir\tablemagic.exe" -Destination (Join-Path $npmPlatDir "tablemagic.exe") -Force
Copy-Item -Path "$projectDir\skill.md" -Destination (Join-Path $npmMainDir "skill.md") -Force
Copy-Item -Path "$projectDir\mcp-config.json" -Destination (Join-Path $npmMainDir "mcp-config.json") -Force
Copy-Item -Path "$projectDir\README.md" -Destination (Join-Path $npmMainDir "README.md") -Force

# Sync versions in both package.json files
$platPkgPath = Join-Path $npmPlatDir "package.json"
$platPkg = Get-Content $platPkgPath -Raw | ConvertFrom-Json
$platPkg.version = $npmVersion
$platPkg | ConvertTo-Json -Depth 10 | Set-Content $platPkgPath -Encoding UTF8

$mainPkgPath = Join-Path $npmMainDir "package.json"
$mainPkg = Get-Content $mainPkgPath -Raw | ConvertFrom-Json
$mainPkg.name = "@neowotech/tablemagic"
$mainPkg.version = $npmVersion
$mainPkg.optionalDependencies."@neowotech/tablemagic-win32-x64" = $npmVersion
$mainPkg | ConvertTo-Json -Depth 10 | Set-Content $mainPkgPath -Encoding UTF8

Write-Host ("  -> npm/tablemagic-win32-x64 (binary) v" + $npmVersion) -ForegroundColor Green
Write-Host ("  -> npm/tablemagic (@neowotech/tablemagic) v" + $npmVersion) -ForegroundColor Green

Write-Host "[5/6] Building NuGet tool package..." -ForegroundColor Yellow
dotnet pack $projectDir -c Release -o ./nupkg
if ($LASTEXITCODE -ne 0) { Write-Error "Pack failed!"; exit 1 }
Write-Host ("  -> nupkg/TableMagic.Cli." + $version + ".nupkg") -ForegroundColor Green

Write-Host "[6/6] Cleanup..." -ForegroundColor Yellow
if (Test-Path $scDir) { Remove-Item $scDir -Recurse -Force }
if (Test-Path "publish_singlefile") { Remove-Item "publish_singlefile" -Recurse -Force }
if (Test-Path "publish_fdd") { Remove-Item "publish_fdd" -Recurse -Force }

Write-Host ""
Write-Host "=== Done! ===" -ForegroundColor Cyan
Write-Host ""
Write-Host "Installation methods:" -ForegroundColor White
Write-Host ""
Write-Host "Method 1: npm (recommended)" -ForegroundColor Yellow
Write-Host "  npx -y @neowotech/tablemagic mcp"
Write-Host "  npm install -g @neowotech/tablemagic"
Write-Host ""
Write-Host "Method 2: Extract ZIP (offline)" -ForegroundColor Yellow
Write-Host "  Extract table-magic-skill.zip, then point MCP command to tablemagic.exe"
Write-Host ""
Write-Host "Method 3: dotnet tool (requires .NET 8 SDK)" -ForegroundColor Yellow
Write-Host "  dotnet tool install --global --add-source ./nupkg TableMagic.Cli"
Write-Host ""
Write-Host "Publish to npm:" -ForegroundColor Yellow
Write-Host "  cd npm/tablemagic-win32-x64 && npm publish --access public"
Write-Host "  cd npm/tablemagic && npm publish --access public"
