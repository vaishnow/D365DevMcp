# Publishes the server to bin\releases\<timestamp> and points bin\current at it.
# MCP clients use bin\current\d365-developers-mcp.exe, so their config never changes.
# Running sessions keep their release; new sessions get the new one.
$ErrorActionPreference = 'Stop'

$bin = Join-Path $PSScriptRoot 'bin'
$releases = Join-Path $bin 'releases'
$current = Join-Path $bin 'current'
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$target = Join-Path $releases $stamp

$commit = git -C $PSScriptRoot rev-parse --short HEAD
if ($LASTEXITCODE -ne 0) { throw 'git rev-parse failed.' }
$dirty = if (git -C $PSScriptRoot status --porcelain) { '-dirty' } else { '' }
$version = "1.0.0+$commit$dirty.$stamp"

dotnet publish (Join-Path $PSScriptRoot 'D365DevMcp.csproj') -c Release -o $target --nologo -v quiet `
    "-p:InformationalVersion=$version" -p:IncludeSourceRevisionInInformationalVersion=false
if ($LASTEXITCODE -ne 0) { throw 'dotnet publish failed; bin\current is unchanged.' }

$link = Get-Item $current -Force -ErrorAction SilentlyContinue
if ($link)
{
    if ($link.LinkType -ne 'Junction') { throw "$current is a real folder, not a junction. Move it away first." }
    $link.Delete()  # removes the link only, never the release behind it
}
New-Item -ItemType Junction -Path $current -Target $target | Out-Null

# A running server locks the files it loaded. Its process path is no help: Windows reports bin\current, not the release behind it.
function Test-InUse([string]$folder)
{
    foreach ($file in Get-ChildItem $folder -Recurse -File)
    {
        try { [IO.File]::Open($file.FullName, 'Open', 'ReadWrite', 'None').Dispose() }
        catch { return $true }
    }
    return $false
}

# Keep the newest three releases, and any older one that is still running.
Get-ChildItem $releases -Directory | Where-Object Name -match '^\d{8}-\d{6}$' | Sort-Object Name -Descending | Select-Object -Skip 3 |
    Where-Object { -not (Test-InUse $_.FullName) } | Remove-Item -Recurse -Force

Write-Host "Installed $version"
Write-Host "Command for MCP configs: $current\d365-developers-mcp.exe"
