# Ставит навыки этой папки в Codex для всех папок на компьютере (необязательно:
# внутри этой папки Codex и так видит их сам из .agents\skills).
# Запуск: правый клик → «Выполнить с помощью PowerShell», или в Codex: «запусти install-skills.ps1».
$ErrorActionPreference = 'Stop'
$src = Join-Path $PSScriptRoot '.agents\skills'
$dst = Join-Path $HOME '.agents\skills'
New-Item -ItemType Directory -Force -Path $dst | Out-Null
$n = 0
Get-ChildItem -Directory $src | ForEach-Object {
  $target = Join-Path $dst $_.Name
  if (Test-Path $target) { Remove-Item -Recurse -Force $target }
  Copy-Item -Recurse $_.FullName $target
  $n++
}
Write-Host "Готово: $n навыков в $dst. Перезапустите Codex."
