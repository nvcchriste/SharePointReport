# sharepoint_diagnose.ps1 - zeigt ALLE Drives einer Site + Ordnergrößen

param(
    [Parameter(Mandatory=$true)]  [string]$SiteUrl,
    [Parameter(Mandatory=$true)]  [string]$AccessToken
)

$ErrorActionPreference = "Continue"

function GGet([string]$url) {
    return Invoke-RestMethod -Uri $url -Headers @{Authorization="Bearer $AccessToken"} -Method Get
}
function GGetAll([string]$url) {
    $all = [System.Collections.Generic.List[object]]::new()
    $next = $url
    while ($next) {
        $r = GGet $next
        if ($r.value) { $all.AddRange([object[]]$r.value) }
        $next = $r.'@odata.nextLink'
    }
    return $all
}
function FmtGB([long]$bytes) {
    if ($bytes -gt 1073741824)  { return "{0:N2} GB" -f ($bytes / 1073741824) }
    if ($bytes -gt 1048576)     { return "{0:N1} MB" -f ($bytes / 1048576) }
    if ($bytes -gt 0)           { return "{0:N0} KB" -f ($bytes / 1024) }
    return "0"
}
function Get-MyLoginName {
    $parts  = $AccessToken.Split('.')
    $padded = $parts[1].PadRight(($parts[1].Length + 3) -band -bnot 3, '=')
    $json   = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($padded)) | ConvertFrom-Json
    if ($json.upn)         { return "i:0#.f|membership|$($json.upn)" }
    if ($json.unique_name) { return "i:0#.f|membership|$($json.unique_name)" }
    return $null
}

$uri      = [Uri]$SiteUrl
$hostPart = $uri.Host
$pathPart = $uri.AbsolutePath.Trim('/')

$si     = GGet "https://graph.microsoft.com/v1.0/sites/${hostPart}:/${pathPart}"
$siteId = $si.id
Write-Host "Site: '$($si.displayName)'  ID: $siteId" -ForegroundColor Green

# ── SiteAdmin temporär setzen ─────────────────────────────────────────────────
$myLogin      = Get-MyLoginName
$adminGranted = $false
$adminUserId  = $null
if ($myLogin) {
    Write-Host "[INFO] Setze temporäre SiteAdmin-Rechte..." -ForegroundColor Cyan
    $spH = @{
        Authorization  = "Bearer $AccessToken"
        Accept         = "application/json;odata=nometadata"
        "Content-Type" = "application/json;odata=nometadata"
    }
    try {
        $user = Invoke-RestMethod -Uri "$SiteUrl/_api/web/ensureuser" `
            -Method Post -Headers $spH -Body (@{logonName=$myLogin}|ConvertTo-Json)
        $adminUserId = $user.Id
        $mergeH = $spH + @{ "X-HTTP-Method"="MERGE"; "IF-MATCH"="*" }
        Invoke-RestMethod -Uri "$SiteUrl/_api/web/getuserbyid($adminUserId)" `
            -Method Post -Headers $mergeH -Body '{"IsSiteAdmin":true}' | Out-Null
        $adminGranted = $true
        Write-Host "[INFO] SiteAdmin gesetzt (UserId: $adminUserId)" -ForegroundColor Green
        Start-Sleep -Seconds 2
    } catch {
        Write-Host "[WARN] SiteAdmin nicht gesetzt: $_" -ForegroundColor Yellow
    }
}

Write-Host ""
Write-Host "=== ALLE DRIVES (ungefiltert) ===" -ForegroundColor Yellow
$drives = GGetAll "https://graph.microsoft.com/v1.0/sites/$siteId/drives"
Write-Host "Anzahl Drives: $($drives.Count)" -ForegroundColor Cyan

foreach ($d in $drives) {
    Write-Host ""
    Write-Host ("  ── Drive: {0}  [{1}]" -f $d.name, $d.driveType) -ForegroundColor White
    Write-Host ("     WebUrl  : {0}" -f $d.webUrl) -ForegroundColor Gray
    Write-Host ("     DriveID : {0}" -f $d.id) -ForegroundColor DarkGray

    # Top-Level Ordner + Dateien mit Größe
    try {
        $items = GGetAll "https://graph.microsoft.com/v1.0/drives/$($d.id)/root/children"
        $totalDrive = 0L
        $folders = @()
        $fileSize = 0L

        foreach ($item in $items) {
            if ($item.folder) {
                # Ordnergröße über search/delta ist nicht direkt verfügbar
                # Verwende children-Rekursion ist zu langsam - stattdessen drilldown 1 Ebene
                $sz = 0L
                if ($item.size) { $sz = [long]$item.size }
                $folders += [PSCustomObject]@{ Name=$item.name; Size=$sz; IsFolder=$true }
                $totalDrive += $sz
            } else {
                $sz = if ($item.size) { [long]$item.size } else { 0L }
                $fileSize += $sz
                $totalDrive += $sz
            }
        }

        # Sortiert nach Größe absteigend
        $sorted = $folders | Sort-Object Size -Descending
        foreach ($f in $sorted) {
            $bar = if ($f.Size -gt 10GB) { " ◄◄◄ GROSS!" } elseif ($f.Size -gt 1GB) { " ◄" } else { "" }
            Write-Host ("     [Ordner] {0,-40}  {1}{2}" -f $f.Name, (FmtGB $f.Size), $bar) `
                -ForegroundColor $(if ($f.Size -gt 1073741824) { "Yellow" } else { "Gray" })
        }
        if ($fileSize -gt 0) {
            Write-Host ("     [Dateien root]  {0}" -f (FmtGB $fileSize)) -ForegroundColor DarkGray
        }
        Write-Host ("     SUMME sichtbar: {0}" -f (FmtGB $totalDrive)) -ForegroundColor Cyan
    } catch {
        Write-Host ("     [Fehler beim Lesen der Ordner: {0}]" -f $_.Exception.Message) -ForegroundColor Red
    }
}

Write-Host ""
Write-Host "=== ALLE LISTEN ===" -ForegroundColor Yellow
# 'hidden' ist kein gueltiges OData-Feld fuer Graph - weglassen
try {
    $lists = GGetAll "https://graph.microsoft.com/v1.0/sites/$siteId/lists?`$select=id,displayName,name,list,webUrl"
    Write-Host "Anzahl Listen: $($lists.Count)" -ForegroundColor Cyan
    foreach ($l in $lists) {
        $tmpl = if ($l.list) { $l.list.template } else { "?" }
        $isDL = $tmpl -eq "documentLibrary"
        Write-Host ("  [{0,-40}]  Template: {1}" -f $l.displayName, $tmpl) `
            -ForegroundColor $(if ($isDL) { "White" } else { "DarkGray" })
    }
} catch {
    Write-Host ("[Fehler Listen: {0}]" -f $_.Exception.Message) -ForegroundColor Red
}

Write-Host ""
Write-Host "[DIAGNOSE_DONE]" -ForegroundColor Green

# ── SiteAdmin wieder entfernen ────────────────────────────────────────────────
if ($adminGranted -and $adminUserId) {
    try {
        $mergeH = @{
            Authorization   = "Bearer $AccessToken"
            Accept          = "application/json;odata=nometadata"
            "Content-Type"  = "application/json;odata=nometadata"
            "X-HTTP-Method" = "MERGE"
            "IF-MATCH"      = "*"
        }
        Invoke-RestMethod -Uri "$SiteUrl/_api/web/getuserbyid($adminUserId)" `
            -Method Post -Headers $mergeH -Body '{"IsSiteAdmin":false}' | Out-Null
        Write-Host "[INFO] SiteAdmin-Rechte wieder entfernt" -ForegroundColor Green
    } catch {
        Write-Host "[WARN] SiteAdmin entfernen fehlgeschlagen – bitte manuell prüfen: $_" -ForegroundColor Yellow
    }
}