<#
    Сборка релизных архивов (Windows x64).
    Запуск из корня репозитория:  pwsh build/publish.ps1 -Version 1.0.0
    Результат: dist/ExcelSqlSync-<версия>-win-x64.zip            (нужен .NET 8 Desktop Runtime)
               dist/ExcelSqlSync-<версия>-win-x64-selfcontained.zip (ничего устанавливать не нужно)
#>
param([string]$Version = "1.0.0")
$ErrorActionPreference = "Stop"
$root = Split-Path $PSScriptRoot -Parent
$dist = Join-Path $root "dist"
Remove-Item $dist -Recurse -Force -ErrorAction SilentlyContinue

foreach ($flavor in @(
    @{ Name = "win-x64";               SelfContained = "false"; Extra = @() },
    @{ Name = "win-x64-selfcontained"; SelfContained = "true";  Extra = @("-p:EnableCompressionInSingleFile=true", "-p:IncludeNativeLibrariesForSelfExtract=true") }
)) {
    $out = Join-Path $dist "ExcelSqlSync-$Version-$($flavor.Name)"
    foreach ($project in "ExcelSqlSync.App", "ExcelSqlSync.Cli") {
        dotnet publish (Join-Path $root "src/$project") -c Release -r win-x64 `
            --self-contained $flavor.SelfContained -p:PublishSingleFile=true -p:DebugType=None `
            -p:Version=$Version @($flavor.Extra) -o $out
        if ($LASTEXITCODE -ne 0) { throw "Ошибка сборки $project" }
    }
    Copy-Item (Join-Path $root "demo") (Join-Path $out "demo") -Recurse
    Copy-Item (Join-Path $root "README.md"), (Join-Path $root "LICENSE") $out
    Compress-Archive -Path "$out/*" -DestinationPath "$out.zip"
}
Get-ChildItem $dist -Filter *.zip | Format-Table Name, Length
