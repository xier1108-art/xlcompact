# xlcompact onefile 창모드 exe 빌드 스크립트.
# 사용법: 프로젝트 루트에서 `powershell -File build.ps1` 또는 `.\build.ps1`

$ErrorActionPreference = "Stop"

if (Test-Path "build") { Remove-Item -Recurse -Force "build" }
if (Test-Path "dist") { Remove-Item -Recurse -Force "dist" }

$python = ".\.venv\Scripts\python.exe"
if (-not (Test-Path $python)) {
    $python = "python"
}

& $python -m PyInstaller build.spec --noconfirm

Copy-Item "README.md" "dist\README.md" -Force

Write-Host ""
Write-Host "빌드 완료: dist\xlcompact.exe"
Write-Host "배포 전 README.md의 '배포 전 안내' 섹션을 반드시 확인하세요 (백신/EDR 오탐 관련)."
