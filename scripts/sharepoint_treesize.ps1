# sharepoint_treesize.ps1
# Analysiert ALLE Dokumentbibliotheken einer SharePoint-Site via Graph API.
# Token wird von Python (MSAL) uebergeben - kein eigener Login noetig.

param(
    [Parameter(Mandatory=$true)]  [string]$SiteUrl,
    [Parameter(Mandatory=$true)]  [string]$AccessToken,
    [Parameter(Mandatory=$false)] [string]$SpAccessToken = "",
    [Parameter(Mandatory=$false)] [int]$PageSize = 200,
    [Parameter(Mandatory=$false)] [int]$TopFilesView = 200
)

$ErrorActionPreference = "Stop"

# .NET-Klasse fuer Ordner-Akkumulatoren - verhindert alle PS-Typ-Koerzioni
Add-Type -TypeDefinition @"
public class FolderAcc {
    public long DirectSize        = 0;
    public long TotalSize         = 0;
    public long DirectSizeWithVer = 0;
    public long TotalSizeWithVer  = 0;
    public int  DirectCount       = 0;
    public int  TotalCount        = 0;
    public string Library         = "";
}
"@

function Readable([long]$b) {
    if ($b -ge 1099511627776) { return ("{0:N2} TB" -f ($b / 1099511627776)) }
    if ($b -ge 1073741824)    { return ("{0:N2} GB" -f ($b / 1073741824)) }
    if ($b -ge 1048576)       { return ("{0:N2} MB" -f ($b / 1048576)) }
    if ($b -ge 1024)          { return ("{0:N2} KB" -f ($b / 1024)) }
    return "$b B"
}

function GGet([string]$url) {
    return Invoke-RestMethod -Uri $url -Headers @{Authorization="Bearer $AccessToken"} -Method Get
}

function GGetAll([string]$url) {
    $all  = [System.Collections.Generic.List[object]]::new()
    $next = $url
    while ($next) {
        $r = GGet $next
        if ($r.value) { $all.AddRange([object[]]$r.value) }
        $next = $r.'@odata.nextLink'
    }
    return $all
}

# ── SiteAdmin Helper ──────────────────────────────────────────────────────────
# Eigene LoginName aus dem Token lesen (sub → UPN)
function Get-MyLoginName {
    $parts  = $AccessToken.Split('.')
    $padded = $parts[1].PadRight(($parts[1].Length + 3) -band -bnot 3, '=')
    $json   = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($padded)) | ConvertFrom-Json
    # upn bevorzugen, Fallback unique_name
    if ($json.upn)         { return "i:0#.f|membership|$($json.upn)" }
    if ($json.unique_name) { return "i:0#.f|membership|$($json.unique_name)" }
    return $null
}

function Set-SiteAdmin([string]$siteUrl, [string]$loginName, [bool]$isAdmin) {
    # SharePoint REST API: _api/web/ensureuser + siteadmin setzen
    $spHeaders = @{
        Authorization  = "Bearer $AccessToken"
        Accept         = "application/json;odata=nometadata"
        "Content-Type" = "application/json;odata=nometadata"
    }
    # Schritt 1: User in Site sicherstellen
    $body = @{ logonName = $loginName } | ConvertTo-Json
    try {
        $user = Invoke-RestMethod -Uri "$siteUrl/_api/web/ensureuser" `
            -Method Post -Headers $spHeaders -Body $body
        $userId = $user.Id
    } catch {
        Write-Host "[WARN] EnsureUser fehlgeschlagen: $_" -ForegroundColor Yellow
        return $false
    }
    # Schritt 2: IsSiteAdmin setzen
    $body2 = @{ isSiteAdmin = $isAdmin } | ConvertTo-Json
    try {
        Invoke-RestMethod -Uri "$siteUrl/_api/web/getuserbyid($userId)" `
            -Method Post -Headers $spHeaders -Body $body2 `
            -Headers (@{ "X-HTTP-Method" = "MERGE" } + $spHeaders) | Out-Null
        return $true
    } catch {
        # Fallback: direkt über siteadmin-Endpoint
        try {
            Invoke-RestMethod -Uri "$siteUrl/_api/web/getuserbyid($userId)/isSiteAdmin" `
                -Method Post -Headers $spHeaders -Body $body2 | Out-Null
            return $true
        } catch {
            Write-Host "[WARN] SiteAdmin setzen fehlgeschlagen: $_" -ForegroundColor Yellow
            return $false
        }
    }
}

function Set-SiteAdminViaGraph([string]$siteId, [string]$userUpn, [bool]$isAdmin) {
    # Graph API: Site Permissions – funktioniert nur mit Sites.FullControl.All (App-Permission)
    # Daher als Fallback, primär nutzen wir SharePoint REST
    $headers = @{ Authorization = "Bearer $AccessToken"; "Content-Type" = "application/json" }
    if ($isAdmin) {
        $body = @{
            roles = @("fullControl")
            grantedToIdentities = @(@{ user = @{ id = $userUpn } })
        } | ConvertTo-Json -Depth 5
        try {
            Invoke-RestMethod -Uri "https://graph.microsoft.com/v1.0/sites/$siteId/permissions" `
                -Method Post -Headers $headers -Body $body | Out-Null
            return $true
        } catch { return $false }
    }
    return $false
}

# Typed Dictionary: string -> FolderAcc
$fm = [System.Collections.Generic.Dictionary[string,FolderAcc]]::new(
    [System.StringComparer]::OrdinalIgnoreCase)

function EnsureFolder([string]$p) {
    if (-not $fm.ContainsKey($p)) { $fm[$p] = [FolderAcc]::new() }
}

function AddAncestors([string]$path, [string]$root, [long]$sz) {
    $cur = $path.TrimEnd('/')
    while ($cur -and $cur.StartsWith($root, [System.StringComparison]::OrdinalIgnoreCase)) {
        EnsureFolder $cur
        $fm[$cur].TotalSize  += $sz
        $fm[$cur].TotalCount += 1
        if ($cur -eq $root) { break }
        $i = $cur.LastIndexOf('/')
        if ($i -lt 0) { break }
        $cur = $cur.Substring(0, $i)
    }
}

function AddAncestorsVer([string]$path, [string]$root, [long]$szVer) {
    $cur = $path.TrimEnd('/')
    while ($cur -and $cur.StartsWith($root, [System.StringComparison]::OrdinalIgnoreCase)) {
        EnsureFolder $cur
        $fm[$cur].TotalSizeWithVer += $szVer
        if ($cur -eq $root) { break }
        $i = $cur.LastIndexOf('/')
        if ($i -lt 0) { break }
        $cur = $cur.Substring(0, $i)
    }
}

# ── Site laden ────────────────────────────────────────────────────────────────
$uri      = [Uri]$SiteUrl
$hostPart = $uri.Host
$pathPart = $uri.AbsolutePath.Trim('/')
$vroot    = $uri.AbsolutePath.TrimEnd('/')

Write-Host "[INFO] Lade Site-Info..." -ForegroundColor Cyan
$si       = GGet "https://graph.microsoft.com/v1.0/sites/${hostPart}:/${pathPart}"
$siteId   = $si.id
$siteName = [string]$si.displayName
Write-Host "[INFO] Site: '$siteName'  Root: $vroot" -ForegroundColor Green

# ── Bibliotheken einer Site verarbeiten (Funktion) ────────────────────────────
function Process-Site([string]$processSiteUrl, [string]$processSiteId, [string]$processSiteName) {

    Write-Host "[INFO] Verarbeite Site: '$processSiteName' ($processSiteUrl)" -ForegroundColor Green

    # SiteAdmin-Grant: immer Graph-Token ($AccessToken)
    # Versionsabfragen: SP-Token ($SpAccessToken) wenn vorhanden, sonst Graph-Token

    # SiteAdmin temporär setzen
    $localAdminGranted = $false
    $localAdminUserId  = $null
    $myLogin = Get-MyLoginName
    if ($myLogin) {
        $spH = @{
            Authorization  = "Bearer $AccessToken"
            Accept         = "application/json;odata=nometadata"
            "Content-Type" = "application/json;odata=nometadata"
        }
        try {
            $euBody = @{ logonName = $myLogin } | ConvertTo-Json
            $user   = Invoke-RestMethod -Uri "$processSiteUrl/_api/web/ensureuser" `
                          -Method Post -Headers $spH -Body $euBody
            $localAdminUserId = $user.Id
            $mergeH = @{
                Authorization   = "Bearer $AccessToken"
                Accept          = "application/json;odata=nometadata"
                "Content-Type"  = "application/json;odata=nometadata"
                "X-HTTP-Method" = "MERGE"
                "IF-MATCH"      = "*"
            }
            Invoke-RestMethod -Uri "$processSiteUrl/_api/web/getuserbyid($localAdminUserId)" `
                -Method Post -Headers $mergeH -Body '{"IsSiteAdmin":true}' | Out-Null
            $localAdminGranted = $true
            Write-Host "[INFO]   SiteAdmin gesetzt (UserId: $localAdminUserId)" -ForegroundColor Cyan
            Start-Sleep -Seconds 2
        } catch {
            Write-Host "[WARN]   SiteAdmin nicht gesetzt: $_" -ForegroundColor Yellow
        }
    }

    # Drives laden
    $siteDrives = @()
    try {
        $siteDrives = @(GGetAll "https://graph.microsoft.com/v1.0/sites/$processSiteId/drives" | Where-Object {
            $_.driveType -eq "documentLibrary" -and
            $_.name -notmatch "^(Style Library|FormServerTemplates|Site Assets|Site Pages)$"
        })
    } catch {
        Write-Host "[WARN]   Drives laden fehlgeschlagen: $_" -ForegroundColor Yellow
    }
    Write-Host "[INFO]   $($siteDrives.Count) Bibliothek(en)" -ForegroundColor Cyan
    foreach ($d in $siteDrives) { Write-Host "         - [$($d.name)]" -ForegroundColor Gray }

    # Jede Bibliothek verarbeiten
    for ($li = 0; $li -lt $siteDrives.Count; $li++) {
        $drv     = $siteDrives[$li]
        $libName = [string]$drv.name
        $driveId = [string]$drv.id
        Write-Host "[INFO]   [$($li+1)/$($siteDrives.Count)] '$libName'..." -ForegroundColor Cyan

        # Drive-Quota via Graph (inkl. Versionen) – 1 Call pro Library
        $driveQuotaUsed = 0
        try {
            $driveDetail = GGet "https://graph.microsoft.com/v1.0/drives/$($driveId)?`$select=quota"
            if ($driveDetail.quota -and $driveDetail.quota.used) {
                $driveQuotaUsed = [long]$driveDetail.quota.used
                Write-Host "[INFO]   Drive-Quota: $('{0:N2}' -f ($driveQuotaUsed/1GB)) GB inkl. Versionen" -ForegroundColor DarkCyan
            }
        } catch {}

        # Bibliotheks-Root-Pfad
        $libRoot = $vroot
        try {
            $dr = GGet "https://graph.microsoft.com/v1.0/drives/$driveId/root"
            if ($dr.webUrl) {
                $du = [Uri]$dr.webUrl
                $libRoot = [Uri]::UnescapeDataString($du.AbsolutePath).TrimEnd('/')
            }
        } catch { $libRoot = "$vroot/$libName" }

        EnsureFolder $libRoot
        $fm[$libRoot].Library = $libName
        # Quota für diesen Drive merken (wird nach Dateiverarbeitung gesetzt)
        # Key = driveId, Value = @{Quota=bytes; LibRoot=path}
        if (-not (Get-Variable -Name 'driveQuotaMap' -Scope Script -ErrorAction SilentlyContinue)) {
            $script:driveQuotaMap = @{}
        }
        if ($driveQuotaUsed -gt 0) {
            $script:driveQuotaMap[$driveId] = @{ Quota = $driveQuotaUsed; LibRoot = $libRoot; LibName = $libName }
        }

        $url         = "https://graph.microsoft.com/v1.0/drives/$driveId/root/delta?`$select=id,name,size,parentReference,file,folder,lastModifiedDateTime,createdDateTime&`$top=$PageSize"
        $total       = 0
        $graphFailed = $false

        while ($url) {
            try   { $resp = GGet $url }
            catch {
                Write-Host "[WARN]   Graph Delta fehlgeschlagen für '$libName': $_" -ForegroundColor Yellow
                $graphFailed = $true
                break
            }
            foreach ($item in $resp.value) {
                $total++
                $pgp = ""
                if ($item.parentReference -and $item.parentReference.PSObject.Properties["path"]) {
                    $pgp = [string]$item.parentReference.path
                }
                $ci = $pgp.IndexOf("root:")
                if ($ci -ge 0) { $rel = $pgp.Substring($ci + 5).Trim('/') } else { $rel = "" }
                $parentAbs = if ($rel) { "$vroot/$rel" } else { $vroot }

                if ($item.PSObject.Properties["folder"]) {
                    $itemAbs = "$parentAbs/$($item.name)"
                    EnsureFolder $itemAbs
                    $fm[$itemAbs].Library = $libName
                    continue
                }
                if (-not $item.PSObject.Properties["file"]) { continue }

                [long]$sz = 0
                try { $raw = $item.size; if ($raw -ne $null) { $sz = [long]$raw } } catch { $sz = 0 }

                EnsureFolder $parentAbs
                $fm[$parentAbs].DirectSize  += $sz
                $fm[$parentAbs].DirectCount += 1
                $fm[$parentAbs].Library      = $libName
                AddAncestors $parentAbs $vroot $sz

                $fileList.Add([PSCustomObject]@{
                    FileName             = [string]$item.name
                    FilePath             = "$parentAbs/$($item.name)"
                    ParentFolder         = $parentAbs
                    LibraryName          = $libName
                    SizeBytes            = $sz
                    SizeMB               = [Math]::Round($sz / 1048576.0, 2)
                    SizeGB               = [Math]::Round($sz / 1073741824.0, 4)
                    SizeReadable         = Readable $sz
                    LastModifiedDateTime = if ($item.lastModifiedDateTime) { [string]$item.lastModifiedDateTime } else { "" }
                    CreatedDateTime      = if ($item.createdDateTime)      { [string]$item.createdDateTime      } else { "" }
                }) | Out-Null
            }
            if ($total % 1000 -eq 0 -and $total -gt 0) {
                Write-Host "[INFO]     $total Items..." -ForegroundColor Gray
            }
            $url = $resp.'@odata.nextLink'
        }

        # SharePoint REST Fallback
        if ($graphFailed) {
            Write-Host "[INFO]   REST Fallback für '$libName'..." -ForegroundColor Yellow
            try {
                $spH     = @{ Authorization = "Bearer $(if ($SpAccessToken) { $SpAccessToken } else { $AccessToken })"; Accept = "application/json;odata=nometadata" }
                $spItems = [System.Collections.Generic.List[object]]::new()
                $spUrl   = "$processSiteUrl/_api/web/lists/getbytitle('$libName')/items?`$select=FileLeafRef,FileDirRef,File_x0020_Size,FSObjType,Modified,Created&`$top=5000"
                while ($spUrl) {
                    $spResp = Invoke-RestMethod -Uri $spUrl -Headers $spH -Method Get
                    if ($spResp.value) { $spItems.AddRange([object[]]$spResp.value) }
                    $spUrl = $spResp.'@odata.nextLink'
                }
                Write-Host "[INFO]     REST: $($spItems.Count) Items" -ForegroundColor Gray
                foreach ($item in $spItems) {
                    if ($item.FSObjType -eq 1) {
                        $folderPath = "$vroot/$($item.FileDirRef.TrimStart('/'))/$($item.FileLeafRef)".Replace("//","/")
                        EnsureFolder $folderPath
                        $fm[$folderPath].Library = $libName
                        continue
                    }
                    [long]$sz = 0
                    if ($item.File_x0020_Size) { try { $sz = [long]$item.File_x0020_Size } catch {} }
                    $parentPath = "$vroot/$($item.FileDirRef.TrimStart('/'))".Replace("//","/")
                    EnsureFolder $parentPath
                    $fm[$parentPath].DirectSize  += $sz
                    $fm[$parentPath].DirectCount += 1
                    $fm[$parentPath].Library      = $libName
                    AddAncestors $parentPath $vroot $sz
                    $total++
                    $fileList.Add([PSCustomObject]@{
                        FileName             = [string]$item.FileLeafRef
                        FilePath             = "$parentPath/$($item.FileLeafRef)"
                        ParentFolder         = $parentPath
                        LibraryName          = $libName
                        SizeBytes            = $sz
                        SizeMB               = [Math]::Round($sz / 1048576.0, 2)
                        SizeGB               = [Math]::Round($sz / 1073741824.0, 4)
                        SizeReadable         = Readable $sz
                        LastModifiedDateTime = if ($item.Modified)       { [string]$item.Modified       } else { "" }
                        CreatedDateTime      = if ($item.Created)        { [string]$item.Created        } else { "" }
                    }) | Out-Null
                }
                Write-Host "[INFO]   REST Fallback: $total Dateien in '$libName'" -ForegroundColor Green
            } catch {
                Write-Host "[WARN]   REST Fallback fehlgeschlagen: $_" -ForegroundColor Red
            }
        }
        Write-Host "[INFO]   $total Items in '$libName' fertig." -ForegroundColor Gray
    }

    # SiteAdmin wieder entfernen
    if ($localAdminGranted -and $localAdminUserId) {
        try {
            $mergeH = @{
                Authorization   = "Bearer $AccessToken"
                Accept          = "application/json;odata=nometadata"
                "Content-Type"  = "application/json;odata=nometadata"
                "X-HTTP-Method" = "MERGE"
                "IF-MATCH"      = "*"
            }
            Invoke-RestMethod -Uri "$processSiteUrl/_api/web/getuserbyid($localAdminUserId)" `
                -Method Post -Headers $mergeH -Body '{"IsSiteAdmin":false}' | Out-Null
            Write-Host "[INFO]   SiteAdmin-Rechte entfernt" -ForegroundColor Cyan
        } catch {
            Write-Host "[WARN]   SiteAdmin entfernen fehlgeschlagen: $_" -ForegroundColor Yellow
        }
    }
}

# ── Bibliotheken laden ────────────────────────────────────────────────────────
EnsureFolder $vroot
$fileList = [System.Collections.Generic.List[object]]::new()

# Haupt-Site verarbeiten (SiteAdmin wurde bereits oben gesetzt/entfernt wird in Funktion gemacht)
Process-Site $SiteUrl $siteId $siteName

# ── Subsites rekursiv laden ───────────────────────────────────────────────────
Write-Host "" 
Write-Host "[INFO] Suche Subsites..." -ForegroundColor Cyan
$subsiteQueue = [System.Collections.Generic.Queue[object]]::new()

try {
    $subs = GGetAll "https://graph.microsoft.com/v1.0/sites/$siteId/sites"
    foreach ($s in $subs) { $subsiteQueue.Enqueue($s) }
    Write-Host "[INFO] $($subs.Count) direkte Subsite(s) gefunden" -ForegroundColor Green
} catch {
    Write-Host "[WARN] Subsites laden fehlgeschlagen: $_" -ForegroundColor Yellow
}

while ($subsiteQueue.Count -gt 0) {
    $sub        = $subsiteQueue.Dequeue()
    $subId      = $sub.id
    $subName    = $sub.displayName
    $subUrl     = $sub.webUrl

    Write-Host ""
    Write-Host "[INFO] Subsite: '$subName' ($subUrl)" -ForegroundColor Magenta
    Process-Site $subUrl $subId $subName

    # Weitere Subsites dieser Subsite prüfen
    try {
        $subSubs = GGetAll "https://graph.microsoft.com/v1.0/sites/$subId/sites"
        foreach ($ss in $subSubs) { $subsiteQueue.Enqueue($ss) }
        if ($subSubs.Count -gt 0) {
            Write-Host "[INFO]   $($subSubs.Count) weitere Subsite(s) gefunden" -ForegroundColor Gray
        }
    } catch {}
}

# ── Drive-Quotas zuordnen ──────────────────────────────────────────────────────
# Jede Library bekommt ihre eigene Quota auf dem libRoot-Ordner gesetzt
# Libraries mit gleichem libRoot (z.B. /sites/CCM) werden nach LibName unterschieden
if ($script:driveQuotaMap -and $script:driveQuotaMap.Count -gt 0) {
    Write-Host "[INFO] Ordne Drive-Quotas zu ($($script:driveQuotaMap.Count) Drives)..." -ForegroundColor Cyan

    # Gruppiere nach LibRoot um Kollisionen zu erkennen
    $rootGroups = @{}
    foreach ($dq in $script:driveQuotaMap.Values) {
        $r = $dq.LibRoot
        if (-not $rootGroups.ContainsKey($r)) { $rootGroups[$r] = @() }
        $rootGroups[$r] += $dq
    }

    foreach ($dq in $script:driveQuotaMap.Values) {
        $r = $dq.LibRoot
        # Wenn mehrere Libraries den gleichen libRoot haben → Quota nur setzen wenn eindeutig
        if ($rootGroups[$r].Count -eq 1) {
            EnsureFolder $r
            $fm[$r].TotalSizeWithVer  = $dq.Quota
            $fm[$r].DirectSizeWithVer = $dq.Quota
            Write-Host "[INFO]   Quota '$($dq.LibName)': $('{0:N2}' -f ($dq.Quota/1GB)) GB → '$r'" -ForegroundColor DarkCyan
        } else {
            # Mehrere Libraries auf gleichem Root: Quotas summieren
            if ($fm[$r].TotalSizeWithVer -eq 0) { $fm[$r].TotalSizeWithVer = 0 }
            $fm[$r].TotalSizeWithVer  += $dq.Quota
            $fm[$r].DirectSizeWithVer += $dq.Quota
            Write-Host "[INFO]   Quota '$($dq.LibName)' (summiert): $('{0:N2}' -f ($dq.Quota/1GB)) GB → '$r'" -ForegroundColor DarkCyan
        }
    }
}

# ── Serialisieren ─────────────────────────────────────────────────────────────
Write-Host "[INFO] Serialisiere ($($fm.Count) Ordner, $($fileList.Count) Dateien)..." -ForegroundColor Cyan

$rows = [System.Collections.Generic.List[object]]::new()
foreach ($kv in $fm.GetEnumerator()) {
    $fp  = [string]$kv.Key
    $acc = $kv.Value   # typed FolderAcc - kein Cast noetig

    $rel = $fp.Substring($vroot.Length).Trim('/')
    if ($rel -eq '') {
        $lvl = 0; $fname = $siteName; $par = ''
    } else {
        $parts = $rel.Split('/')
        $lvl   = $parts.Length
        $fname = $parts[$parts.Length - 1]
        $lsi   = $fp.LastIndexOf('/')
        $par   = if ($lsi -gt 0) { $fp.Substring(0, $lsi) } else { $vroot }
    }

    $rows.Add([PSCustomObject]@{
        FolderPath         = $fp
        FolderName         = $fname
        ParentFolderPath   = $par
        LibraryName        = $acc.Library
        Level              = $lvl
        DirectFileCount        = $acc.DirectCount
        TotalFileCount         = $acc.TotalCount
        DirectSizeBytes        = $acc.DirectSize
        TotalSizeBytes         = $acc.TotalSize
        DirectSizeWithVerBytes = $acc.DirectSizeWithVer
        TotalSizeWithVerBytes  = $acc.TotalSizeWithVer
        DirectSizeReadable     = Readable $acc.DirectSize
        TotalSizeReadable      = Readable $acc.TotalSize
        DirectSizeWithVerReadable = if ($acc.DirectSizeWithVer -gt 0) { Readable $acc.DirectSizeWithVer } else { "" }
        TotalSizeWithVerReadable  = if ($acc.TotalSizeWithVer  -gt 0) { Readable $acc.TotalSizeWithVer  } else { "" }
        DirectSizeMB           = [Math]::Round($acc.DirectSize / 1048576.0, 2)
        TotalSizeMB            = [Math]::Round($acc.TotalSize  / 1048576.0, 2)
        DirectSizeGB           = [Math]::Round($acc.DirectSize / 1073741824.0, 4)
        TotalSizeGB            = [Math]::Round($acc.TotalSize  / 1073741824.0, 4)
        TotalSizeWithVerGB     = [Math]::Round($acc.TotalSizeWithVer / 1073741824.0, 4)
    }) | Out-Null
}

$folders  = $rows     | Sort-Object { $_.TotalSizeBytes }  -Descending
$allFiles = $fileList | Sort-Object { $_.SizeBytes }       -Descending
$topFiles = $allFiles | Select-Object -First $TopFilesView

Write-Host "[JSON_FOLDERS_BEGIN]"
$folders  | ConvertTo-Json -Compress -Depth 3
Write-Host "[JSON_FOLDERS_END]"

Write-Host "[JSON_FILES_BEGIN]"
$topFiles | ConvertTo-Json -Compress -Depth 3
Write-Host "[JSON_FILES_END]"

Write-Host "[JSON_ALL_FILES_BEGIN]"
$allFiles | ConvertTo-Json -Compress -Depth 3
Write-Host "[JSON_ALL_FILES_END]"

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

Write-Host "[INFO] Fertig. Ordner: $($rows.Count), Dateien: $($fileList.Count)" -ForegroundColor Green
# DIAGNOSE-VERSION - wird nicht geliefert, nur zum Testen