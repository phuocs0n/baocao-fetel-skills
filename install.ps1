# Cai skill /doan va /thuchanh cho Claude Code (Windows PowerShell).
#   .\install.ps1            -> cai cho ca nhan: %USERPROFILE%\.claude\skills
#   .\install.ps1 -Project   -> cai cho du an hien tai: .\.claude\skills
param([switch]$Project)
$ErrorActionPreference = "Stop"

$src = Join-Path $PSScriptRoot "skills"
if ($Project) { $dst = Join-Path (Get-Location) ".claude\skills" }
else { $dst = Join-Path $HOME ".claude\skills" }
New-Item -ItemType Directory -Force -Path $dst | Out-Null

foreach ($name in @("doan", "thuchanh")) {
    $target = Join-Path $dst $name
    if (Test-Path $target) { Remove-Item -Recurse -Force -Path $target }
    Copy-Item -Recurse -Path (Join-Path $src $name) -Destination $target
    Write-Host "Da cai /$name -> $target"
}

Write-Host "Cai thu vien Python (python-docx, latex2mathml, pywin32)..."
python -m pip install --quiet -r (Join-Path $PSScriptRoot "requirements.txt")
Write-Host "Xong. Mo Claude Code va go /doan hoac /thuchanh."
