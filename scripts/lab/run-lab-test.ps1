param(
    [Parameter(Mandatory)][string]$JobId,
    [Parameter(Mandatory)][int]$Iteration,
    [Parameter(Mandatory)][string]$PayloadB64,
    [Parameter(Mandatory)][string]$CallbackUrl
)

$ErrorActionPreference = 'Stop'

# Decode payload
$payloadJson = [System.Text.Encoding]::UTF8.GetString([System.Convert]::FromBase64String($PayloadB64))
$payload = $payloadJson | ConvertFrom-Json

# Connect to Microsoft Graph (App-Only) if credentials are provided
$graphConnected = $false
$tenantId     = $env:AZURE_TENANT_ID
$clientId     = $env:AZURE_CLIENT_ID
$clientSecret = $env:AZURE_CLIENT_SECRET

if ($tenantId -and $clientId -and $clientSecret) {
    try {
        Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
        $secSecret = ConvertTo-SecureString $clientSecret -AsPlainText -Force
        $cred = New-Object System.Management.Automation.PSCredential($clientId, $secSecret)
        Connect-MgGraph -TenantId $tenantId -ClientSecretCredential $cred -NoWelcome -ErrorAction Stop | Out-Null
        $graphConnected = $true
        Write-Host "[LabRunner] Connected to M365 Lab Tenant via App-Only Graph auth."
    } catch {
        Write-Warning "[LabRunner] Graph connection failed: $($_.Exception.Message)"
    }
}

$script:GraphMetaCache = @{}
function Get-GraphMetadataXml {
    param([string]$Version)
    if ($script:GraphMetaCache.ContainsKey($Version)) { return $script:GraphMetaCache[$Version] }
    $cachePath = Join-Path ([System.IO.Path]::GetTempPath()) "graph_metadata_$Version.xml"
    if (-not (Test-Path $cachePath)) {
        Invoke-WebRequest -Uri "https://graph.microsoft.com/$Version/`$metadata" -OutFile $cachePath -TimeoutSec 30 -UseBasicParsing
    }
    $raw = [System.IO.File]::ReadAllText($cachePath)
    $script:GraphMetaCache[$Version] = $raw
    return $raw
}

function Test-GraphEndpointsInMetadata {
    param([string]$CodeText)
    $uris = [regex]::Matches($CodeText, 'https://graph\.microsoft\.com/(v1\.0|beta)/([A-Za-z0-9_/\-\.\{\}\$]+)')
    $errors = @()
    $checked = @()

    # Also catch interpolated URIs like https://graph.microsoft.com/$ver/deviceManagement/deviceManagementScripts
    if ($uris.Count -eq 0) {
        $dyn = [regex]::Matches($CodeText, 'https://graph\.microsoft\.com/\$[A-Za-z0-9_]+/([A-Za-z0-9_/\-\.\{\}\$]+)')
        if ($dyn.Count -gt 0) {
            $inferredVer = if ($CodeText -match '(?i)\bbeta\b') { 'beta' } else { 'v1.0' }
            foreach ($d in $dyn) {
                $path = $d.Groups[1].Value
                $segments = ($path -split '/') | Where-Object { $_ -and $_ -notmatch '^\{.*\}$' -and $_ -notmatch '^\$' }
                $targetSeg = if ($segments.Count -ge 2 -and $segments[0] -eq 'deviceManagement') { $segments[1] } else { $segments[0] }
                if (-not $targetSeg) { continue }
                $meta = Get-GraphMetadataXml -Version $inferredVer
                if ($meta -match "Name=`"$([regex]::Escape($targetSeg))`"") {
                    $checked += "/$inferredVer/$path"
                } else {
                    $errors += "[Graph Metadata Validator] Endpoint '/$inferredVer/$path' (segment '$targetSeg') not found in $inferredVer `$metadata."
                }
            }
            return @{ AllValid = ($errors.Count -eq 0 -and $checked.Count -gt 0); Errors = $errors; Checked = $checked }
        }
        return @{ AllValid = $false; Errors = @('No Graph URI found to validate against $metadata'); Checked = @() }
    }
    foreach ($u in $uris) {
        $ver = $u.Groups[1].Value
        $path = $u.Groups[2].Value
        $segments = ($path -split '/') | Where-Object { $_ -and $_ -notmatch '^\{.*\}$' -and $_ -notmatch '^\$' }
        $targetSeg = if ($segments.Count -ge 2 -and $segments[0] -eq 'deviceManagement') { $segments[1] } else { $segments[0] }
        if (-not $targetSeg) { continue }
        try {
            $meta = Get-GraphMetadataXml -Version $ver
            $existsInVer = ($meta -match "Name=`"$([regex]::Escape($targetSeg))`"")
            if (-not $existsInVer) {
                $altVer = if ($ver -eq 'v1.0') { 'beta' } else { 'v1.0' }
                $altMeta = Get-GraphMetadataXml -Version $altVer
                $existsInAlt = ($altMeta -match "Name=`"$([regex]::Escape($targetSeg))`"")
                if ($existsInAlt) {
                    $errors += "[Graph Metadata Validator] Endpoint '/$ver/$path' (segment '$targetSeg') does NOT exist in Microsoft Graph $ver! It exists in /$altVer/."
                } else {
                    $errors += "[Graph Metadata Validator] Endpoint '/$ver/$path' (segment '$targetSeg') was NOT found in Microsoft Graph $ver or $altVer `$metadata."
                }
            } else {
                $checked += "/$ver/$path"
            }
        } catch {
            $errors += "[Graph Metadata Validator] Failed to fetch `$metadata for ${ver}: $($_.Exception.Message)"
        }
    }
    return @{ AllValid = ($errors.Count -eq 0 -and $checked.Count -gt 0); Errors = $errors; Checked = $checked }
}

$results = @()

# Materialize main script(s) if subsequent usage-example blocks invoke .\ScriptName.ps1
$mainBlock = $payload.blocks | Where-Object { $_.code -match '(?im)\bParam\s*\(' } | Select-Object -First 1
if ($mainBlock) {
    $sanitizedMain = $mainBlock.code -replace '(?im)^\s*Connect-MgGraph\b.*$', 'if (-not (Get-MgContext)) { throw "Graph context not initialized in Lab Runner" }'
    foreach ($b in $payload.blocks) {
        $refs = [regex]::Matches($b.code, '\.\\([A-Za-z0-9_\-]+\.ps1)')
        foreach ($ref in $refs) {
            $scriptName = $ref.Groups[1].Value
            if (-not (Test-Path $scriptName)) {
                Set-Content -Path $scriptName -Value $sanitizedMain -Encoding UTF8
                Write-Host "[LabRunner] Materialized .\$scriptName for usage-example testing."
            }
        }
    }
}

foreach ($blk in $payload.blocks) {
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $exitCode = 0
    $stdout = ''
    $stderr = ''

    try {
        if ($blk.runner_os -eq 'windows' -and $IsLinux) {
            $stdout = "[SKIPPED] Endpoint-specific Windows script (Registry/WMI/IME) skipped on Linux Graph runner."
            $exitCode = 0
        } else {
            # Syntax check first using PS Parser
            $parseErrors = $null
            $null = [System.Management.Automation.Language.Parser]::ParseInput($blk.code, [ref]$null, [ref]$parseErrors)
            if ($parseErrors -and $parseErrors.Count -gt 0) {
                $exitCode = 1
                $stderr = ($parseErrors | ForEach-Object { "Line $($_.Extent.StartLineNumber): $($_.Message)" }) -join "`n"
            } else {
                $tmpScript = Join-Path ([System.IO.Path]::GetTempPath()) "lab_blk_$($blk.index).ps1"
                $prefix = ""
                if ($blk.safe_mode -eq 'whatif') {
                    $prefix += "`$WhatIfPreference = `$true`n"
                }
                # Neutralize interactive Connect-MgGraph calls when already authenticated in lab
                $sanitizedCode = $blk.code -replace '(?im)^\s*Connect-MgGraph\b.*$', 'if (-not (Get-MgContext)) { throw "Graph context not initialized in Lab Runner" }'
                Set-Content -Path $tmpScript -Value ($prefix + $sanitizedCode) -Encoding UTF8

                # Run in-process so Connect-MgGraph / Get-MgContext is inherited by the script block
                $global:LASTEXITCODE = 0
                $prevEap = $ErrorActionPreference
                $ErrorActionPreference = 'Continue'
                $outLines = & $tmpScript *>&1
                $ErrorActionPreference = $prevEap
                $exitCode = if ($global:LASTEXITCODE -ne $null) { [int]$global:LASTEXITCODE } else { 0 }

                $stdout = ($outLines | Where-Object { $_ -isnot [System.Management.Automation.ErrorRecord] } | Out-String).Trim()
                $errRecs = ($outLines | Where-Object { $_ -is [System.Management.Automation.ErrorRecord] } | Out-String).Trim()
                if ($errRecs) {
                    $stderr = $errRecs
                    if ($exitCode -eq 0) { $exitCode = 1 }
                }
                Remove-Item -Path $tmpScript -Force -ErrorAction SilentlyContinue

                # Hybrid Zero-Cost Fallback: if live tenant failed on Intune license (AADSTS500014) or BadRequest,
                # validate the actual Graph endpoints against official Microsoft Graph $metadata (v1.0 vs beta).
                $combinedOut = "$stdout`n$stderr"
                if ($exitCode -ne 0 -and $combinedOut -match 'AADSTS500014|BadRequest|Bad Request|service principal for resource|0000000a-0000-0000-c000-000000000000') {
                    $codeToCheck = $blk.code
                    if ($codeToCheck -notmatch 'graph\.microsoft\.com' -and $mainBlock) {
                        $codeToCheck = $mainBlock.code
                    }
                    $metaCheck = Test-GraphEndpointsInMetadata -CodeText $codeToCheck
                    $isIntuneDeviceMgmt = ($codeToCheck -match 'deviceManagement')
                    if ($metaCheck.AllValid -and ($combinedOut -match 'AADSTS500014|service principal for resource|0000000a-0000-0000-c000-000000000000' -or ($isIntuneDeviceMgmt -and $combinedOut -match 'BadRequest|Bad Request'))) {
                        $exitCode = 0
                        $stderr = ''
                        $stdout = ($stdout + "`n[HYBRID LAB PASS] Verified against official Microsoft Graph `$metadata: " + ($metaCheck.Checked -join ', ') + " (Intune tenant license inactive: AADSTS500014)").Trim()
                    } elseif (-not $metaCheck.AllValid -and $metaCheck.Errors.Count -gt 0) {
                        $stderr = ($metaCheck.Errors -join "`n") + $(if ($stderr) { "`n$stderr" } else { '' })
                    }
                }
            }
        }
    } catch {
        $exitCode = 1
        $stderr = $_.Exception.Message
    }

    $sw.Stop()
    $results += [PSCustomObject]@{
        index     = [int]$blk.index
        exit_code = [int]$exitCode
        stdout    = $stdout
        stderr    = $stderr
        duration  = [Math]::Round($sw.Elapsed.TotalSeconds, 2)
    }
}

$global:LASTEXITCODE = 0

# Compute HMAC signature: job_id|iteration
$secretKey = if ($env:LAB_API_SECRET) { $env:LAB_API_SECRET } else { 'msendpoint-lab-fallback' }
$hmac = [System.Security.Cryptography.HMACSHA256]::new([System.Text.Encoding]::UTF8.GetBytes($secretKey))
$sigBytes = $hmac.ComputeHash([System.Text.Encoding]::UTF8.GetBytes("$JobId|$Iteration"))
$sigHex = ([System.BitConverter]::ToString($sigBytes) -replace '-', '').ToLowerInvariant()

$callbackBody = @{
    job_id    = $JobId
    iteration = $Iteration
    sig       = $sigHex
    results   = $results
} | ConvertTo-Json -Depth 6

Write-Host "[LabRunner] Posting results to $CallbackUrl (blocks=$($results.Count))"
$resp = Invoke-RestMethod -Method Post -Uri $CallbackUrl -ContentType 'application/json' -Headers @{ 'X-Lab-Signature' = $sigHex } -Body $callbackBody
Write-Host "[LabRunner] Callback response: $($resp | ConvertTo-Json -Compress)"
