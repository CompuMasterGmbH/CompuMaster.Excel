# Run after the solution build. Use a unique version to keep previously cached packages out of this check.
param([string]$Configuration = 'Debug')

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$version = '0.0.0-import-' + [guid]::NewGuid().ToString('N')
$feed = Join-Path $root "artifacts/npoi-consumer/$version"
$consumer = Join-Path $PSScriptRoot 'NpoiPackageConsumer/Consumer.csproj'
$projects = @(
    'ExcelOps/ExcelOps.vbproj'
    'ExcelOps-OpenXml/ExcelOps-OpenXml.vbproj'
    'ExcelOps-OpenXml-Import/ExcelOps-OpenXml-Import.csproj'
    'ExcelOps-NpoiApacheEdition/ExcelOps-NpoiApacheEdition.csproj'
)
foreach ($project in $projects) {
    dotnet pack (Join-Path $root $project) --no-build -c $Configuration -o $feed "-p:Version=$version"
    if ($LASTEXITCODE) { throw "Packing $project failed." }
}

# Publish to the same folder when changing assembly identity. Both packages contain
# MathNet.Numerics.dll, and the unsigned copy has a newer upstream timestamp.
function Test-ImportConsumer([string]$framework, [string]$variant) {
    $output = Join-Path $feed $framework
    $properties = @("-p:ImportPackageVersion=$version", "-p:MathNetVariant=$variant", "-p:RestoreSources=$feed")
    dotnet publish $consumer -f $framework -c $Configuration -o $output -warnaserror:MSB3243 @properties
    if ($LASTEXITCODE) { throw "Publishing the $variant consumer for $framework failed." }
    if ($framework -eq 'net48') {
        & (Join-Path $output 'Consumer.exe') $variant
    } else {
        dotnet (Join-Path $output 'Consumer.dll') $variant
    }
    if ($LASTEXITCODE) { throw "Running the $variant consumer for $framework failed." }
}

# External packages are already in the NuGet cache after the solution build.
Test-ImportConsumer net8.0 Default
Test-ImportConsumer net8.0 SignedApi
Test-ImportConsumer net10.0 Unsigned
Test-ImportConsumer net10.0 Signed
if ($IsWindows) { Test-ImportConsumer net48 Unsigned }
