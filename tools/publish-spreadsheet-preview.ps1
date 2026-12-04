#requires -Version 7.4

[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateSet('win-x64', 'linux-x64', 'osx-arm64', 'osx-x64')]
    [string] $Runtime,

    [Parameter(Mandatory)]
    [string] $Tag,

    [Parameter(Mandatory)]
    [string] $OutputDirectory
)

$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $true

$version = $Tag -replace '^v'
if ($version -notmatch '^[0-9]+(?:\.[0-9]+){2,3}(?:-[0-9A-Za-z]+(?:[.-][0-9A-Za-z]+)*)?$') {
    throw "The release tag '$Tag' is not a supported application version."
}

$platform = ($Runtime -split '-')[0]
if (($platform -eq 'win' -and !$IsWindows) -or
    ($platform -eq 'linux' -and !$IsLinux) -or
    ($platform -eq 'osx' -and !$IsMacOS)) {
    throw "Package '$Runtime' on its target operating system."
}

$app = 'SpreadsheetPreview.Avalonia.Demo'
$project = Join-Path $PSScriptRoot "../TestAndDemoSpreadsheetPreview/Avalonia/$app.csproj"
$assets = Join-Path (Split-Path -Parent $project) "Assets"
$output = (New-Item -ItemType Directory -Path $OutputDirectory -Force).FullName
$stage = [IO.Directory]::CreateTempSubdirectory('compumaster-spreadsheet-preview-')

try {
    $folder = $app
    if ($IsMacOS) {
        $folder = 'CompuMaster XLSX.app'
    }

    $package = Join-Path $stage.FullName $folder
    $publishDirectory = $package
    if ($IsMacOS) {
        $publishDirectory = Join-Path $package 'Contents/MacOS'
    }

    $buildDirectory = Join-Path $stage.FullName 'build'
    dotnet publish $project --configuration Release --runtime $Runtime --self-contained --artifacts-path $buildDirectory --output $publishDirectory "-p:Version=$version" -p:UseAppHost=true

    $executableName = $app
    $runtimeLibrary = 'libcoreclr.so'
    if ($IsWindows) {
        $executableName += '.exe'
        $runtimeLibrary = 'coreclr.dll'
    }
    elseif ($IsMacOS) {
        $runtimeLibrary = 'libcoreclr.dylib'
    }

    foreach ($requiredFile in @($executableName, "$app.dll", "$app.runtimeconfig.json",
            $runtimeLibrary, 'CompuMaster.Excel.Avalonia.dll', 'CompuMaster.Excel.OpenXml.dll',
            "de/$app.resources.dll", 'de/CompuMaster.Excel.Avalonia.resources.dll',
            'Assets/CompuMasterXlsx.png', 'Assets/Workbook.png', 'Assets/Workbook.ico')) {
        if (!(Test-Path -LiteralPath (Join-Path $publishDirectory $requiredFile) -PathType Leaf)) {
            throw "The $Runtime publish output is missing '$requiredFile'."
        }
    }

    if (!$IsWindows) {
        chmod 0755 (Join-Path $publishDirectory $executableName)
    }

    $appHostPath = $executableName
    if ($IsMacOS) {
        $appHostPath = "Contents/MacOS/$appHostPath"
        $bundleVersion = [regex]::Match($version, '^[0-9]+(?:\.[0-9]+){2}').Value
        $bundleIdentifier = 'com.compumaster.xlsx'
        $bundleName = 'CompuMaster XLSX'
        $bundleResources = (New-Item -ItemType Directory -Path (Join-Path $package 'Contents/Resources')).FullName
        Copy-Item -LiteralPath (Join-Path $assets 'CompuMasterXlsx.icns'), (Join-Path $assets 'Workbook.icns') -Destination $bundleResources
        $workbookTypes = [ordered]@{
            cmxlsx = 'CompuMaster XLSX Workbook'
            cmxlsm = 'CompuMaster XLSX Macro-Enabled Workbook'
            cmxltx = 'CompuMaster XLSX Template'
            cmxltm = 'CompuMaster XLSX Macro-Enabled Template'
            cmxlam = 'CompuMaster XLSX Add-in'
        }
        $workbookTypeIdentifiers = @($workbookTypes.Keys | ForEach-Object { "$bundleIdentifier.$_" })
        $documentTypes = foreach ($type in $workbookTypes.GetEnumerator()) {
            $identifier = "$bundleIdentifier.$($type.Key)"
            @"
        <dict>
            <key>CFBundleTypeName</key>
            <string>$($type.Value)</string>
            <key>CFBundleTypeIconFile</key>
            <string>Workbook.icns</string>
            <key>CFBundleTypeRole</key>
            <string>Editor</string>
            <key>LSHandlerRank</key>
            <string>Owner</string>
            <key>LSItemContentTypes</key>
            <array>
                <string>$identifier</string>
            </array>
        </dict>
"@
        }
        $exportedTypes = foreach ($type in $workbookTypes.GetEnumerator()) {
            $identifier = "$bundleIdentifier.$($type.Key)"
            @"
        <dict>
            <key>UTTypeIdentifier</key>
            <string>$identifier</string>
            <key>UTTypeIconFile</key>
            <string>Workbook.icns</string>
            <key>UTTypeDescription</key>
            <string>$($type.Value)</string>
            <key>UTTypeConformsTo</key>
            <array>
                <string>public.data</string>
                <string>public.spreadsheet</string>
            </array>
            <key>UTTypeTagSpecification</key>
            <dict>
                <key>public.filename-extension</key>
                <array>
                    <string>$($type.Key)</string>
                </array>
            </dict>
        </dict>
"@
        }
        $infoPlist = Join-Path $package 'Contents/Info.plist'
        @"
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>CFBundleExecutable</key>
    <string>$app</string>
    <key>CFBundleIdentifier</key>
    <string>$bundleIdentifier</string>
    <key>CFBundleName</key>
    <string>$bundleName</string>
    <key>CFBundleDisplayName</key>
    <string>$bundleName</string>
    <key>CFBundleIconFile</key>
    <string>CompuMasterXlsx.icns</string>
    <key>LSMinimumSystemVersion</key>
    <string>14.0</string>
    <key>CFBundlePackageType</key>
    <string>APPL</string>
    <key>CFBundleVersion</key>
    <string>$bundleVersion</string>
    <key>CFBundleShortVersionString</key>
    <string>$bundleVersion</string>
    <key>NSHighResolutionCapable</key>
    <true/>
    <key>CFBundleDocumentTypes</key>
    <array>
$($documentTypes -join "`n")
    </array>
    <key>UTExportedTypeDeclarations</key>
    <array>
$($exportedTypes -join "`n")
    </array>
</dict>
</plist>
"@ | Set-Content -LiteralPath $infoPlist -Encoding utf8NoBOM
        plutil -lint $infoPlist
        $macArchitecture = if ($Runtime -eq 'osx-arm64') { 'arm64' } else { 'x86_64' }
        $macSdk = xcrun --sdk macosx --show-sdk-path
        $registrationSource = Join-Path $PSScriptRoot 'RegisterWorkbookFileTypes.swift'
        $registrationTool = Join-Path $publishDirectory 'RegisterWorkbookFileTypes'
        xcrun --sdk macosx swiftc -parse-as-library -O -sdk $macSdk -target "$macArchitecture-apple-macos12.0" -o $registrationTool $registrationSource
        chmod 0755 $registrationTool
    }

    $smokeDirectory = (New-Item -ItemType Directory -Path (Join-Path $stage.FullName 'smoke')).FullName
    if ($IsWindows) {
        $archive = Join-Path $stage.FullName "CompuMaster.XLSX-$Runtime.zip"
        Compress-Archive -LiteralPath $package -DestinationPath $archive
        Expand-Archive -LiteralPath $archive -DestinationPath $smokeDirectory
    }
    else {
        $archive = Join-Path $stage.FullName "CompuMaster.XLSX-$Runtime.tar.gz"
        tar -czf $archive -C $stage.FullName $folder
        tar -xzf $archive -C $smokeDirectory
    }

    $appHost = Join-Path (Join-Path $smokeDirectory $folder) $appHostPath
    if ($IsWindows) {
        $smokeResult = Start-Process -FilePath $appHost -ArgumentList '--smoke' -WindowStyle Hidden -Wait -PassThru
        if ($smokeResult.ExitCode -ne 0) {
            throw "The $Runtime demo smoke test failed with exit code $($smokeResult.ExitCode)."
        }
    }
    else {
        & $appHost --smoke
    }
    if ($IsMacOS) {
        $smokePackage = Join-Path $smokeDirectory $folder
        foreach ($icon in @('CompuMasterXlsx.icns', 'Workbook.icns')) {
            if (!(Test-Path -LiteralPath (Join-Path $smokePackage "Contents/Resources/$icon") -PathType Leaf)) {
                throw "The $Runtime archive is missing the '$icon' bundle resource."
            }
        }
        $smokeRegistrationTool = Join-Path $smokePackage 'Contents/MacOS/RegisterWorkbookFileTypes'
        xcrun lipo $smokeRegistrationTool -verify_arch $macArchitecture
        & $smokeRegistrationTool --check $smokePackage @workbookTypeIdentifiers
    }

    Move-Item -LiteralPath $archive -Destination $output -Force -PassThru
}
finally {
    $tempPath = [IO.Path]::TrimEndingDirectorySeparator([IO.Path]::GetFullPath([IO.Path]::GetTempPath()))
    if ($stage.Parent.FullName -eq $tempPath) {
        Remove-Item -LiteralPath $stage.FullName -Recurse -Force
    }
}
