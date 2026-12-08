# Подписывает JWT для сервисного аккаунта и кладёт его в файл.
# Сеть здесь не используется: обмен JWT на access token делает write_sheet.py.
#
#   pwsh -File make_jwt.ps1 -SaPath sa.json -OutJwt .jwt

[CmdletBinding()]
param(
    [string]$SaPath  = (Join-Path $PSScriptRoot 'sa.json'),
    [string]$OutJwt  = (Join-Path $PSScriptRoot '.jwt'),
    [string]$Scope   = 'https://www.googleapis.com/auth/spreadsheets'
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'gsauth.ps1')

$sa = Read-ServiceAccount -SaPath $SaPath
$jwt = New-SignedJwt -ClientEmail $sa.client_email -PrivateKeyPem $sa.private_key `
                     -Scope $Scope -TokenUri $sa.token_uri -LifetimeSeconds 3000

# файл только для текущего пользователя, содержимое нигде не логируем
$enc = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText($OutJwt, $jwt, $enc)

Write-Host "Сервисный аккаунт: $($sa.client_email)"
Write-Host "JWT записан в $(Split-Path -Leaf $OutJwt) (длина $($jwt.Length))"
