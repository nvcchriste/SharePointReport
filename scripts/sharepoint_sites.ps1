# sharepoint_sites.ps1
# Listet alle SharePoint-Sites via Microsoft Graph.
# Token wird von Python (MSAL) uebergeben – kein eigener Login noetig.
#
# Parameter:
#   -AccessToken    Graph-Token von Python/MSAL
#   -TenantAdminUrl nur zur Anzeige / Tenant-Name-Ableitung (optional)

param(
    [Parameter(Mandatory = $true)]
    [string]$AccessToken,

    [Parameter(Mandatory = $false)]
    [string]$TenantAdminUrl = ""
)

$ErrorActionPreference = "Stop"

function Invoke-GraphGet {
    param([string]$Token, [string]$Url)
    $headers = @{ Authorization = "Bearer $Token"; "Content-Type" = "application/json" }
    return Invoke-RestMethod -Uri $Url -Headers $headers -Method Get
}

function Get-GraphAllPages {
    param([string]$Token, [string]$Url)
    $all = New-Object System.Collections.Generic.List[object]
    $next = $Url
    while ($next) {
        $resp = Invoke-GraphGet -Token $Token -Url $next
        if ($resp.value) { $all.AddRange($resp.value) }
        $next = $resp.'@odata.nextLink'
    }
    return $all
}

function Get-SiteStorage {
    param([string]$Token, [string]$SiteId)
    try {
        $drive = Invoke-GraphGet -Token $Token -Url "https://graph.microsoft.com/v1.0/sites/$SiteId/drive"
        return [PSCustomObject]@{
            UsedBytes  = if ($drive.quota.used)  { [Int64]$drive.quota.used }  else { [Int64]0 }
            TotalBytes = if ($drive.quota.total) { [Int64]$drive.quota.total } else { [Int64]0 }
        }
    } catch {
        return [PSCustomObject]@{ UsedBytes = [Int64]0; TotalBytes = [Int64]0 }
    }
}

Write-Host "[INFO] Lade Sites via Microsoft Graph..." -ForegroundColor Cyan

$rawSites = Get-GraphAllPages -Token $AccessToken -Url `
    "https://graph.microsoft.com/v1.0/sites?search=*&`$select=id,displayName,webUrl,name&`$top=200"

$filtered = $rawSites | Where-Object {
    $_.webUrl -notmatch "my\.sharepoint\.com" -and
    -not ([string]::IsNullOrWhiteSpace($_.displayName))
}

Write-Host "[INFO] $($filtered.Count) Sites gefunden. Lade Speicherinfo..." -ForegroundColor Cyan

$result = New-Object System.Collections.Generic.List[object]
$i = 0
foreach ($site in $filtered) {
    $i++
    if ($i % 20 -eq 0) {
        Write-Host "[INFO] Speicherinfo $i / $($filtered.Count)..." -ForegroundColor Gray
    }
    $storage = Get-SiteStorage -Token $AccessToken -SiteId $site.id
    $result.Add([PSCustomObject]@{
        Title          = $site.displayName
        Url            = $site.webUrl
        SiteId         = $site.id
        StorageUsedGB  = [Math]::Round($storage.UsedBytes  / 1GB, 4)
        StorageQuotaGB = [Math]::Round($storage.TotalBytes / 1GB, 4)
        StorageUsedMB  = [Math]::Round($storage.UsedBytes  / 1MB, 2)
        Template       = ""
        LastModified   = if ($site.lastModifiedDateTime) { $site.lastModifiedDateTime } else { "" }
    }) | Out-Null
}

$sorted = $result | Sort-Object StorageUsedGB -Descending
$json   = $sorted | ConvertTo-Json -Compress -Depth 3

Write-Host "[JSON_SITES_BEGIN]"
Write-Host $json
Write-Host "[JSON_SITES_END]"

Write-Host "[INFO] Fertig. $($sorted.Count) Sites exportiert." -ForegroundColor Green