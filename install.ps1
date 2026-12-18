# Встановлює команду voiceover: копіює файли в %LOCALAPPDATA%\VoiceOver і додає цю теку в PATH користувача.
# Також прибирає з PATH стару теку %LOCALAPPDATA%\Golos (попередня назва цього скрипта).
$ErrorActionPreference = "Stop"
$src  = Split-Path -Parent $MyInvocation.MyCommand.Path
$dest = Join-Path $env:LOCALAPPDATA "VoiceOver"
$old  = Join-Path $env:LOCALAPPDATA "Golos"
New-Item -ItemType Directory -Force -Path $dest | Out-Null

foreach ($f in @("voiceover.py", "voiceover.cmd")) {
    Copy-Item -Force (Join-Path $src $f) $dest
}
$envFile = Join-Path $src ".env"
if (Test-Path $envFile) {
    Copy-Item -Force $envFile $dest
    Write-Host "Ключ: .env скопійовано в $dest"
} elseif (-not (Test-Path (Join-Path $dest ".env"))) {
    Write-Host "УВАГА: .env не знайдено. Створіть $dest\.env з рядком GOOGLE_TTS_API_KEY=ваш_ключ"
}

$userPath = [Environment]::GetEnvironmentVariable("Path", "User")
$parts = @()
if ($userPath) { $parts = @($userPath -split ";" | Where-Object { $_ -ne "" }) }

# Стара тека Golos: прибираємо з PATH, лише якщо в ній справді наш старий скрипт.
$oldInPath = @($parts | Where-Object { $_.TrimEnd("\") -ieq $old })
if ($oldInPath.Count -gt 0 -and (Test-Path (Join-Path $old "golos_tts.py"))) {
    $parts = @($parts | Where-Object { $_.TrimEnd("\") -ine $old })
    Write-Host "Стару теку $old прибрано з PATH. Її можна видалити вручну."
}

if (@($parts | Where-Object { $_.TrimEnd("\") -ieq $dest }).Count -eq 0) {
    $parts += $dest
    Write-Host "Теку $dest додано в PATH."
} else {
    Write-Host "Тека $dest уже є в PATH."
}
[Environment]::SetEnvironmentVariable("Path", ($parts -join ";"), "User")

if (-not (Get-Command python -ErrorAction SilentlyContinue)) { Write-Host "УВАГА: не знайдено python у PATH." }
if (-not (Get-Command ffmpeg -ErrorAction SilentlyContinue)) { Write-Host "УВАГА: не знайдено ffmpeg у PATH." }

Write-Host ""
Write-Host "Готово. Закрийте й знову відкрийте термінал, потім у будь-якій теці з prepared наберіть: voiceover"
