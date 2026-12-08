# Google service-account auth helpers (JWT RS256 -> access token).
# Требуется PowerShell 7 (.NET 5+), без внешних модулей и pip-пакетов.

function ConvertTo-Base64Url {
    param([Parameter(Mandatory)][byte[]]$Bytes)
    [Convert]::ToBase64String($Bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_')
}

function ConvertTo-Base64UrlString {
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Text)
    ConvertTo-Base64Url ([System.Text.Encoding]::UTF8.GetBytes($Text))
}

function New-SignedJwt {
    param(
        [Parameter(Mandatory)][string]$ClientEmail,
        [Parameter(Mandatory)][string]$PrivateKeyPem,
        [string]$Scope = 'https://www.googleapis.com/auth/spreadsheets',
        [string]$TokenUri = 'https://oauth2.googleapis.com/token',
        [int]$LifetimeSeconds = 3600
    )

    $now = [DateTimeOffset]::UtcNow
    $header = @{ alg = 'RS256'; typ = 'JWT' } | ConvertTo-Json -Compress
    $claims = [ordered]@{
        iss   = $ClientEmail
        scope = $Scope
        aud   = $TokenUri
        iat   = [int]$now.ToUnixTimeSeconds()
        exp   = [int]$now.AddSeconds($LifetimeSeconds).ToUnixTimeSeconds()
    } | ConvertTo-Json -Compress

    $unsigned = (ConvertTo-Base64UrlString $header) + '.' + (ConvertTo-Base64UrlString $claims)

    $rsa = [System.Security.Cryptography.RSA]::Create()
    try {
        $rsa.ImportFromPem($PrivateKeyPem)
        $signature = $rsa.SignData(
            [System.Text.Encoding]::ASCII.GetBytes($unsigned),
            [System.Security.Cryptography.HashAlgorithmName]::SHA256,
            [System.Security.Cryptography.RSASignaturePadding]::Pkcs1
        )
    }
    finally { $rsa.Dispose() }

    return $unsigned + '.' + (ConvertTo-Base64Url $signature)
}

function Read-ServiceAccount {
    param([Parameter(Mandatory)][string]$SaPath)
    if (-not (Test-Path -LiteralPath $SaPath)) {
        throw "Файл сервисного аккаунта не найден: $SaPath"
    }
    $raw = Get-Content -LiteralPath $SaPath -Raw -Encoding UTF8
    if (-not $raw -or $raw.Trim() -eq '') {
        throw "Файл $SaPath пуст. Вставьте в него содержимое JSON-ключа сервисного аккаунта."
    }
    try {
        $sa = $raw | ConvertFrom-Json
    }
    catch {
        throw "Файл $SaPath не является валидным JSON: $($_.Exception.Message). Вставьте содержимое ключа целиком, без лишнего текста."
    }
    foreach ($f in 'client_email', 'private_key', 'token_uri') {
        if (-not $sa.$f) { throw "В JSON сервисного аккаунта нет поля '$f'" }
    }
    if ("$($sa.client_email)" -match 'ВСТАВЬТЕ' -or "$($sa.project_id)" -match 'ВСТАВЬТЕ') {
        throw "sa.json пока не заполнен: это заготовка. Замените файл содержимым скачанного JSON-ключа."
    }
    if ("$($sa.private_key)" -notmatch 'BEGIN PRIVATE KEY') {
        throw "Поле private_key не похоже на PEM-ключ (нет 'BEGIN PRIVATE KEY'). Проверьте, что скопирован файл ключа, а не его описание."
    }
    return $sa
}

function Get-GoogleAccessToken {
    param(
        [Parameter(Mandatory)][string]$SaPath,
        [string]$Scope = 'https://www.googleapis.com/auth/spreadsheets'
    )
    $sa = Read-ServiceAccount -SaPath $SaPath
    $jwt = New-SignedJwt -ClientEmail $sa.client_email -PrivateKeyPem $sa.private_key `
                         -Scope $Scope -TokenUri $sa.token_uri

    $body = @{
        grant_type = 'urn:ietf:params:oauth:grant-type:jwt-bearer'
        assertion  = $jwt
    }
    try {
        $resp = Invoke-RestMethod -Method Post -Uri $sa.token_uri -Body $body `
                    -ContentType 'application/x-www-form-urlencoded' -TimeoutSec 40
    }
    catch {
        $detail = ''
        if ($_.ErrorDetails.Message) { $detail = $_.ErrorDetails.Message }
        throw "Не удалось получить access token. $detail"
    }
    if (-not $resp.access_token) { throw "Ответ Google без access_token: $($resp | ConvertTo-Json -Compress)" }
    return $resp.access_token
}

function Invoke-SheetsApi {
    param(
        [Parameter(Mandatory)][string]$Uri,
        [Parameter(Mandatory)][string]$Token,
        [ValidateSet('GET', 'POST', 'PUT')][string]$Method = 'GET',
        $Body = $null
    )
    $headers = @{ Authorization = "Bearer $Token" }
    $params = @{
        Uri         = $Uri
        Method      = $Method
        Headers     = $headers
        TimeoutSec  = 60
        ContentType = 'application/json'
    }
    if ($null -ne $Body) { $params['Body'] = ($Body | ConvertTo-Json -Depth 20 -Compress) }
    try {
        return Invoke-RestMethod @params
    }
    catch {
        $detail = ''
        if ($_.ErrorDetails.Message) { $detail = $_.ErrorDetails.Message }
        throw "Sheets API $Method $Uri вернул ошибку. $detail"
    }
}
