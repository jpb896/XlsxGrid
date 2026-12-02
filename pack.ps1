# Builds both libraries in Release and packs them from their .nuspec files into ./artifacts.
# Requires the .NET SDK and nuget.exe on PATH (or: winget install Microsoft.NuGet).
$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot

dotnet build XlsxGrid.Core   -c Release
dotnet build XlsxGrid.WinUI  -c Release -p:Platform=AnyCPU

New-Item -ItemType Directory -Force artifacts | Out-Null
# Core first: the WinUI package depends on it.
dotnet pack XlsxGrid.Core/XlsxGrid.Core.csproj -o artifacts -p:NuspecFile=XlsxGrid.Core.nuspec
dotnet pack XlsxGrid.WinUI/XlsxGrid.WinUI.csproj -o artifacts -p:NuspecFile=XlsxGrid.WinUI.nuspec
