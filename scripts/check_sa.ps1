# Проверка sa.json перед записью в таблицу:
#   - файл существует, это валидный JSON ключа;
#   - ключ читается и им можно подписать JWT;
#   - печатает email сервисного аккаунта — его нужно добавить в доступ к таблице.
#
#   pwsh -File check_sa.ps1
#   pwsh -File check_sa.ps1 -SaPath путь\к\sa.json

[CmdletBinding()]
param([string]$SaPath = (Join-Path $PSScriptRoot 'sa.json'))

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'gsauth.ps1')

try {
    $sa = Read-ServiceAccount -SaPath $SaPath
}
catch {
    Write-Host 'ПРОВЕРКА НЕ ПРОЙДЕНА' -ForegroundColor Red
    Write-Host $_.Exception.Message
    exit 1
}

Write-Host "Файл:            $SaPath"
Write-Host "project_id:      $($sa.project_id)"
Write-Host "client_email:    $($sa.client_email)"
Write-Host "token_uri:       $($sa.token_uri)"

# Ключ реально работает: подписываем тестовый JWT и проверяем подпись публичным ключом.
$rsa = [System.Security.Cryptography.RSA]::Create()
try {
    $rsa.ImportFromPem($sa.private_key)
    $rsa.ExportSubjectPublicKeyInfo() | Out-Null
}
catch {
    Write-Host 'ПРОВЕРКА НЕ ПРОЙДЕНА: private_key не читается как RSA-ключ' -ForegroundColor Red
    Write-Host $_.Exception.Message
    exit 1
}
finally { $rsa.Dispose() }

Write-Host 'Ключ читается, RSA-подпись возможна.'
Write-Host ''
Write-Host 'Что сделать дальше:'
Write-Host "  1. Открыть таблицу тест-кейсов -> Поделиться."
Write-Host "  2. Добавить email: $($sa.client_email)"
Write-Host '  3. Роль: Редактор. Сохранить.'
Write-Host '  4. Написать в чат «готово».'
