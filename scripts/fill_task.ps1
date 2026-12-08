# Обёртка: подписать JWT, добавить блок задачи в таблицу отчётности, убрать ключи.
#
# Запускать из папки задачи; ключ и .jwt создаются в текущей папке, сами скрипты
# (gsauth.ps1, make_jwt.ps1, append_task.py) лежат рядом с этим файлом в _qa.
#
#   pwsh -File "...\All Tusck\_qa\fill_task.ps1" -Task RAZRABOTKA-6131 -Title "[BE] Метод ..."
#   pwsh -File "...\All Tusck\_qa\fill_task.ps1" -Task ... -Cases "C:\...\cases.json" -DryRun
#   pwsh -File "...\All Tusck\_qa\fill_task.ps1" -Selftest
#
# Требует sa.json (ключ сервисного аккаунта): рядом, в текущей папке или в Загрузках.

[CmdletBinding()]
param(
    [string]$Task,
    [string]$Title,
    [string]$Cases,
    [int]$Gid = 0,
    [string]$Spreadsheet = '1AHpc22vL0n6SfLt-1a8mfy6GOmy7zGPrT402a9GhBS8',
    [switch]$DryRun,
    [switch]$Selftest,
    [switch]$KeepKey
)

$ErrorActionPreference = 'Stop'
$workDir = (Get-Location).Path
$sa = Join-Path $workDir 'sa.json'
$jwt = Join-Path $workDir '.jwt'
$py = 'C:\Users\toole\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe'
if (-not (Test-Path $py)) { $py = 'python' }

# 1. Файл с проверками: -Cases или cases.json в текущей папке
if (-not $Cases) { $Cases = Join-Path $workDir 'cases.json' }
if (-not (Test-Path $Cases)) {
    throw "Нет файла проверок: $Cases. Укажите -Cases."
}

# 2. Ключ: текущая папка -> папка _qa -> Загрузки
if (-not (Test-Path $sa)) {
    $nearby = Join-Path $PSScriptRoot 'sa.json'
    if (Test-Path $nearby) {
        Copy-Item -LiteralPath $nearby -Destination $sa -Force
    } else {
        $cand = Get-ChildItem (Join-Path $env:USERPROFILE 'Downloads') -Filter *.json -File -ErrorAction SilentlyContinue |
            Where-Object { (Get-Content -LiteralPath $_.FullName -Raw -ErrorAction SilentlyContinue) -match '"type"\s*:\s*"service_account"' } |
            Sort-Object LastWriteTime -Descending | Select-Object -First 1
        if (-not $cand) {
            throw "Нет ключа сервисного аккаунта: положите sa.json в $workDir (см. check_sa.ps1)."
        }
        Copy-Item -LiteralPath $cand.FullName -Destination $sa -Force
        Write-Host "Ключ взят из Загрузок: $($cand.Name)"
    }
}

$code = 1
try {
    & (Join-Path $PSScriptRoot 'make_jwt.ps1') -SaPath $sa -OutJwt $jwt | Out-Null

    $args = @((Join-Path $PSScriptRoot 'append_task.py'),
              '--spreadsheet', $Spreadsheet, '--gid', "$Gid", '--cases', $Cases, '--jwt', $jwt)
    if ($Selftest) {
        $args += '--selftest'
    } else {
        if (-not $Task -or -not $Title) { throw 'Нужны -Task и -Title (или -Selftest)' }
        $args += @('--task', $Task, '--title', $Title)
    }
    if ($DryRun) { $args += '--dry-run' }

    $out = Join-Path $workDir '_fill.out'
    $err = Join-Path $workDir '_fill.err'
    $argLine = '-X utf8 ' + (($args | ForEach-Object { '"{0}"' -f $_ }) -join ' ')
    $p = Start-Process -FilePath $py -ArgumentList $argLine `
            -NoNewWindow -PassThru -Wait -RedirectStandardOutput $out -RedirectStandardError $err
    Get-Content $out -Raw
    if ((Get-Item $err).Length) { Get-Content $err -Raw }
    $p.WaitForExit()
    $p.Refresh()
    $code = $p.ExitCode
    if ($null -eq $code) {
        $text = (Get-Content $out -Raw) + (Get-Content $err -Raw)
        $code = if ($text -match 'Traceback|ОШИБКА') { 1 } else { 0 }
    }
    Remove-Item $out, $err -Force -ErrorAction SilentlyContinue
}
finally {
    Remove-Item $jwt -Force -ErrorAction SilentlyContinue
    if (-not $KeepKey) { Remove-Item $sa -Force -ErrorAction SilentlyContinue }
}

if ($code -ne 0) { Write-Host "Скрипт завершился с кодом $code" }
exit $code
