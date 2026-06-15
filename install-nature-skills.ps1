# Install or update nature-skills for Cursor
# Source: https://github.com/Yuan1z0825/nature-skills

$ErrorActionPreference = "Stop"
$skillsDir = "$env:USERPROFILE\.cursor\skills"
$zipUrl = "https://github.com/Yuan1z0825/nature-skills/archive/refs/heads/main.zip"
$tempZip = Join-Path $env:TEMP "nature-skills-main.zip"
$tempExtract = Join-Path $env:TEMP "nature-skills-extract"
$srcSkills = Join-Path $tempExtract "nature-skills-main\skills"

Write-Host "Downloading nature-skills..."
Invoke-WebRequest -Uri $zipUrl -OutFile $tempZip

if (Test-Path $tempExtract) { Remove-Item $tempExtract -Recurse -Force }
Expand-Archive -Path $tempZip -DestinationPath $tempExtract -Force

New-Item -ItemType Directory -Force -Path $skillsDir | Out-Null

Write-Host "Installing _shared..."
Copy-Item -Path "$srcSkills\_shared" -Destination "$skillsDir\_shared" -Recurse -Force

Get-ChildItem -Path $srcSkills -Directory -Filter "nature-*" | ForEach-Object {
    Write-Host "Installing $($_.Name)..."
    Copy-Item -Path $_.FullName -Destination "$skillsDir\$($_.Name)" -Recurse -Force
}

# Preserve router skill (not in upstream repo)
$routerPath = "$skillsDir\nature-skills\SKILL.md"
if (-not (Test-Path $routerPath)) {
    Write-Host "Note: nature-skills router not found; re-run /create-skill to recreate it."
}

Remove-Item $tempZip -Force -ErrorAction SilentlyContinue
Remove-Item $tempExtract -Recurse -Force -ErrorAction SilentlyContinue

Write-Host "Done. Installed to $skillsDir"
Write-Host "Start a new Cursor chat session to pick up the skills."
