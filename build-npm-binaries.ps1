$ErrorActionPreference = "Stop"

$scriptRoot = $PSScriptRoot
Set-Location $scriptRoot

$projectDir = "TableMagic.Cli"
$npmRoot = Join-Path $scriptRoot "npm"
$npmMainDir = Join-Path $npmRoot "tablemagic"
$platformList = @("win32-x64", "win32-arm64", "linux-x64", "darwin-arm64", "darwin-x64")
$ridMap = @{ "win32-x64" = "win-x64"; "win32-arm64" = "win-arm64"; "linux-x64" = "linux-x64"; "darwin-arm64" = "osx-arm64"; "darwin-x64" = "osx-x64" }

[xml]$csproj = Get-Content (Join-Path $scriptRoot (Join-Path $projectDir "TableMagic.Cli.csproj"))
$version = ($csproj.Project.PropertyGroup | Where-Object { $_.Version } | Select-Object -First 1).Version
$parts = $version.Split('.')
$npmVersion = if ($parts.Count -ge 3) { $parts[0..2] -join '.' } else { $version }

Write-Host "=== Build npm binary packages (product $version, npm $npmVersion) ===" -ForegroundColor Cyan
Write-Host ""

# 构建主包（仅一次，文档等）
$scWin = Join-Path $scriptRoot "publish-sc"
if (Test-Path $scWin) { Remove-Item $scWin -Recurse -Force }
$winRid = $ridMap["win32-x64"]
dotnet publish $projectDir -c Release -r $winRid --self-contained -p:PublishSingleFile=true -p:EnableCompressionInSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -p:DebugType=none -p:DebugSymbols=false -o $scWin
if ($LASTEXITCODE -ne 0) { Write-Error "win build failed"; exit 1 }

Copy-Item "$scWin\tablemagic.exe" "$npmRoot\tablemagic-win32-x64\tablemagic.exe" -Force
Copy-Item "$projectDir\skill.md" "$npmMainDir\skill.md" -Force
Copy-Item "$projectDir\mcp-config.json" "$npmMainDir\mcp-config.json" -Force
Copy-Item "$projectDir\README.md" "$npmMainDir\README.md" -Force

foreach ($rid in $platformList) {
    if ($rid -eq "win32-x64") { continue }
    Write-Host "Building $rid ..." -ForegroundColor Yellow
    $out = Join-Path $scriptRoot ("publish-" + $ridMap[$rid])
    if (Test-Path $out) { Remove-Item $out -Recurse -Force }
    & dotnet publish $projectDir -c Release -r $ridMap[$rid] --self-contained -p:PublishSingleFile=true -p:EnableCompressionInSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -p:DebugType=none -p:DebugSymbols=false -o $out
    if ($LASTEXITCODE -ne 0) { Write-Error ("build failed: " + $rid); exit 1 }

    $platDir = Join-Path $npmRoot ("tablemagic-" + $rid)
    if (-not (Test-Path $platDir)) { New-Item -ItemType Directory -Path $platDir -Force | Out-Null }
    $exeName = if ($rid -like "win*") { "tablemagic.exe" } else { "tablemagic" }
    Copy-Item (Join-Path $out $exeName) (Join-Path $platDir $exeName) -Force
    Write-Host ("  -> " + $platDir + " (" + [math]::Round((Get-Item (Join-Path $platDir $exeName)).Length/1MB,1) + " MB)") -ForegroundColor Green
    Remove-Item $out -Recurse -Force
}

# 为每个平台包生成 package.json
foreach ($rid in $platformList) {
    $platDir = Join-Path $npmRoot ("tablemagic-" + $rid)
    if (-not (Test-Path $platDir)) { New-Item -ItemType Directory -Path $platDir -Force | Out-Null }
    $os = if ($rid -like "win*") { "win32" } elseif ($rid -like "darwin*") { "darwin" } else { "linux" }
    $cpu = "x64"
    if ($rid -like "*arm64") { $cpu = "arm64" }
    $exeName = if ($os -eq "win32") { "tablemagic.exe" } else { "tablemagic" }

    $obj = [ordered]@{
        name = "@neowotech/tablemagic-" + $rid
        version = $npmVersion
        description = "TableMagic CLI binary for " + $rid
        os = @($os)
        cpu = @($cpu)
        main = $exeName
        files = @($exeName)
        license = "MIT"
        author = "NeowoTech"
        repository = [ordered]@{ type = "git"; url = "git+https://github.com/aken721/table-magic.git" }
    }
    $obj | ConvertTo-Json -Depth 10 | Set-Content (Join-Path $platDir "package.json") -Encoding UTF8
}

# 更新主包 optionalDependencies
$mainPkgPath = Join-Path $npmMainDir "package.json"
$mainPkg = Get-Content $mainPkgPath -Raw | ConvertFrom-Json
$mainPkg.version = $npmVersion
$optional = @{}
foreach ($rid in $platformList) {
    $optional["@neowotech/tablemagic-" + $rid] = $npmVersion
}
$mainPkg.optionalDependencies = $optional
$mainPkg | ConvertTo-Json -Depth 10 | Set-Content $mainPkgPath -Encoding UTF8

Write-Host ""
Write-Host "=== npm packages ready ===" -ForegroundColor Cyan
foreach ($rid in $platformList) {
    $platDir = Join-Path $npmRoot ("tablemagic-" + $rid)
    $exeName = if ($rid -like "win*") { "tablemagic.exe" } else { "tablemagic" }
    $p = Join-Path $platDir $exeName
    if (Test-Path $p) { Write-Host ("  @neowotech/tablemagic-" + $rid + " : " + [math]::Round((Get-Item $p).Length/1MB,1) + " MB") }
}
Write-Host ("  main package: " + (Get-Content $mainPkgPath -Raw | ConvertFrom-Json).version)
if (Test-Path $scWin) { Remove-Item $scWin -Recurse -Force }
