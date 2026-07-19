<#
.SYNOPSIS
    Downloads every picture from a Reddit gallery ("lightbox") post and saves
    them locally, named sequentially (1, 2, 3, ...).

.DESCRIPTION
    As of 2026, Reddit blocks anonymous/unauthenticated ".json" API requests
    (they now return 403 Forbidden, even with browser-like headers), and
    registering a new official API app is unreliable. Because of that, this
    script supports three ways to get the picture URLs, tried in this order:

    1. -ImageUrls / -UrlsFile: you supply the direct picture URLs yourself
       (grabbed once from your browser - see below). This is the most
       reliable option because it never talks to Reddit's blocked API, only
       to Reddit's image CDN (i.redd.it / preview.redd.it), which is NOT
       behind the same anti-bot wall.
    2. -ClientId / -ClientSecret: if you have (or can create) a Reddit API
       "script" app, the script signs in via OAuth2 and fetches the post
       through the official API.
    3. Otherwise, the script tries the old public ".json" endpoint. This
       still works for some networks, but is increasingly likely to fail
       with a 403.

    HOW TO GET THE URLS MANUALLY (recommended, no Reddit account/app needed):
      a. Open the post in a desktop browser and click into the lightbox.
      b. Open browser Developer Tools (F12) -> Network tab -> filter by
         "redd.it", then click through every picture in the lightbox. Each
         one will show up as a request to i.redd.it or preview.redd.it.
      c. Right-click each request -> Copy -> Copy URL, and paste all the
         URLs into a text file, one per line, in the order shown.
         (Alternatively, right-click each full-size picture -> "Copy image
         address" and paste those instead.)
      d. Run: .\Download-RedditGallery.ps1 -UrlsFile ".\urls.txt"

.PARAMETER PostUrl
    URL of the Reddit gallery post. Query strings and the "#lightbox"
    fragment are stripped automatically. Only used when -ImageUrls/-UrlsFile
    are not supplied. Defaults to the Iceland June 2026 gallery post.

.PARAMETER OutputFolder
    Folder where the pictures will be saved. Created automatically if it
    doesn't already exist. Defaults to ".\reddit_images".

.PARAMETER ImageUrls
    Direct picture URLs to download, in order, bypassing Reddit's API
    entirely. Use this if the automatic fetch fails with a 403.

.PARAMETER UrlsFile
    Path to a text file containing one direct picture URL per line (in
    order). Alternative to -ImageUrls for convenience. Blank lines and lines
    starting with "#" are ignored.

.PARAMETER ClientId
    Optional Reddit API "script" app client ID, for fetching the gallery via
    the official OAuth API instead of the blocked public endpoint. See
    https://www.reddit.com/prefs/apps to create one.

.PARAMETER ClientSecret
    Optional Reddit API "script" app client secret, paired with -ClientId.

.PARAMETER UserAgent
    User-Agent header sent with every request. Reddit requires a unique,
    descriptive value. Keep the "product/version" part free of colons and
    spaces (e.g. "myapp/1.0 (by /u/my_username)") - .NET strictly validates
    that part of the header.

.PARAMETER DelayMilliseconds
    Pause between each picture download, to stay polite to Reddit's
    servers. Defaults to 300ms.

.EXAMPLE
    .\Download-RedditGallery.ps1 -UrlsFile ".\urls.txt"

    Downloads every picture listed in urls.txt (one URL per line, in order)
    into ".\reddit_images", named 1.jpg, 2.jpg, 3.jpg, ...

.EXAMPLE
    .\Download-RedditGallery.ps1 -ImageUrls "https://i.redd.it/one.jpg", "https://i.redd.it/two.jpg"

    Downloads the given pictures directly, in the order supplied.

.EXAMPLE
    .\Download-RedditGallery.ps1

    Tries to fetch the default gallery post automatically. Likely to fail
    with a 403 as of 2026 - if so, use -UrlsFile instead (see above).

.EXAMPLE
    .\Download-RedditGallery.ps1 -ClientId "abc123" -ClientSecret "def456"

    Fetches the default gallery post via the official Reddit OAuth API.
#>

[CmdletBinding()]
param(
    [string]$PostUrl = "https://www.reddit.com/r/VisitingIceland/comments/1uvbys2/iceland_june_2026/",
    [string]$OutputFolder = ".\reddit_images",
    [string[]]$ImageUrls,
    [string]$UrlsFile,
    [string]$ClientId,
    [string]$ClientSecret,
    [string]$UserAgent = "reddit-gallery-downloader/1.0 (by /u/anonymous)",
    [int]$DelayMilliseconds = 300
)

$ErrorActionPreference = "Stop"

# Older Windows PowerShell (5.1) defaults to an outdated TLS version that
# Reddit's servers reject. This is a no-op on PowerShell 7+.
try {
    [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12
}
catch {
    # Ignore on platforms where this isn't settable.
}

# Reddit requires a descriptive, unique User-Agent - generic/default ones
# are increasingly likely to be rejected. Feel free to personalize this via
# -UserAgent, but keep the "product/version" part free of colons/spaces -
# .NET's HTTP stack strictly validates that part of the header and throws
# "The format of value '...' is invalid" otherwise. Extra detail belongs in
# the parenthesized comment, e.g. "myapp/1.0 (by /u/my_username)".
$Headers = @{ "User-Agent" = $UserAgent }

function Get-RedditJsonUrl {
    param([string]$Url)

    $CleanUrl = $Url.Split('#')[0].Split('?')[0].TrimEnd('/')
    return "$CleanUrl.json?raw_json=1"
}

function Get-RedditApiPath {
    param([string]$Url)

    $CleanUrl = $Url.Split('#')[0].Split('?')[0].TrimEnd('/')
    return ($CleanUrl -replace '^https?://(www\.|old\.|new\.)?reddit\.com', '')
}

function Get-OAuthAccessToken {
    param(
        [string]$ClientId,
        [string]$ClientSecret,
        [string]$UserAgent
    )

    $Pair = "$($ClientId):$($ClientSecret)"
    $BasicAuth = [Convert]::ToBase64String([System.Text.Encoding]::ASCII.GetBytes($Pair))
    $TokenHeaders = @{
        "Authorization" = "Basic $BasicAuth"
        "User-Agent"    = $UserAgent
    }

    $TokenResponse = Invoke-RestMethod -Uri "https://www.reddit.com/api/v1/access_token" `
        -Method Post -Headers $TokenHeaders -Body "grant_type=client_credentials" `
        -ContentType "application/x-www-form-urlencoded"

    if (-not $TokenResponse.access_token) {
        throw "Reddit did not return an access token. Double-check -ClientId/-ClientSecret."
    }

    return $TokenResponse.access_token
}

function Get-GalleryImageUrls {
    param($PostData)

    $Urls = [System.Collections.Generic.List[string]]::new()

    if ($PostData.is_gallery -and $PostData.gallery_data -and $PostData.gallery_data.items) {
        foreach ($Item in $PostData.gallery_data.items) {
            $Meta = $PostData.media_metadata.($Item.media_id)
            if (-not $Meta) { continue }

            $SourceUrl = $null
            if ($Meta.s) {
                if ($Meta.s.u) { $SourceUrl = $Meta.s.u }
                elseif ($Meta.s.gif) { $SourceUrl = $Meta.s.gif }
            }

            if ($SourceUrl) {
                # Reddit's JSON HTML-escapes "&" inside gallery URLs.
                $Urls.Add(($SourceUrl -replace '&amp;', '&'))
            }
        }
    }
    elseif ($PostData.url -match '\.(jpg|jpeg|png|gif|webp)(\?.*)?$') {
        # Fallback for a plain single-image post (not a gallery).
        $Urls.Add($PostData.url)
    }

    return $Urls
}

function Get-ImageUrlsFromRedditApi {
    param(
        [string]$PostUrl,
        [string]$ClientId,
        [string]$ClientSecret,
        [string]$UserAgent
    )

    if ($ClientId -and $ClientSecret) {
        Write-Host "Requesting OAuth access token..."
        $Token = Get-OAuthAccessToken -ClientId $ClientId -ClientSecret $ClientSecret -UserAgent $UserAgent

        $ApiPath = Get-RedditApiPath -Url $PostUrl
        $ApiUrl = "https://oauth.reddit.com$ApiPath`?raw_json=1"
        Write-Host "Fetching post data from $ApiUrl"

        $ApiHeaders = @{
            "Authorization" = "Bearer $Token"
            "User-Agent"    = $UserAgent
        }
        $Response = Invoke-RestMethod -Uri $ApiUrl -Headers $ApiHeaders -Method Get
    }
    else {
        $JsonUrl = Get-RedditJsonUrl -Url $PostUrl
        Write-Host "Fetching post data from $JsonUrl"
        $Response = Invoke-RestMethod -Uri $JsonUrl -Headers $Headers -Method Get
    }

    $PostData = $Response[0].data.children[0].data
    return Get-GalleryImageUrls -PostData $PostData
}

if (-not (Test-Path -LiteralPath $OutputFolder)) {
    New-Item -ItemType Directory -Path $OutputFolder | Out-Null
}

$ResolvedImageUrls = [System.Collections.Generic.List[string]]::new()

if ($UrlsFile) {
    if (-not (Test-Path -LiteralPath $UrlsFile)) {
        throw "The file specified by -UrlsFile does not exist: $UrlsFile"
    }
    Get-Content -LiteralPath $UrlsFile | ForEach-Object {
        $Line = $_.Trim()
        if ($Line -and -not $Line.StartsWith('#')) {
            $ResolvedImageUrls.Add($Line)
        }
    }
    Write-Host "Loaded $($ResolvedImageUrls.Count) URL(s) from '$UrlsFile'."
}
elseif ($ImageUrls) {
    $ImageUrls | ForEach-Object { $ResolvedImageUrls.Add($_) }
    Write-Host "Using $($ResolvedImageUrls.Count) URL(s) supplied via -ImageUrls."
}
else {
    try {
        $Fetched = Get-ImageUrlsFromRedditApi -PostUrl $PostUrl -ClientId $ClientId -ClientSecret $ClientSecret -UserAgent $UserAgent
        $Fetched | ForEach-Object { $ResolvedImageUrls.Add($_) }
    }
    catch {
        # Reddit's block page is HTML, not JSON/plain text, so the raw
        # exception message can be a huge wall of CSS. Show just the HTTP
        # status when available, and the short message otherwise.
        $StatusCode = $null
        if ($_.Exception.Response -and $_.Exception.Response.StatusCode) {
            $StatusCode = [int]$_.Exception.Response.StatusCode
        }

        if ($StatusCode) {
            Write-Warning "Automatic fetch from Reddit failed with HTTP status $StatusCode."
        }
        else {
            Write-Warning "Automatic fetch from Reddit failed: $($_.Exception.Message)"
        }
        Write-Host ""
        Write-Host "Reddit blocks most automated/unauthenticated requests to reddit.com as of 2026." -ForegroundColor Yellow
        Write-Host "The most reliable fix is to grab the picture URLs yourself and pass them in:" -ForegroundColor Yellow
        Write-Host "  1. Open the post in a browser and open the lightbox." -ForegroundColor Yellow
        Write-Host "  2. Open DevTools (F12) -> Network tab, filter by 'redd.it'," -ForegroundColor Yellow
        Write-Host "     then click through every picture. Copy each request's URL." -ForegroundColor Yellow
        Write-Host "     (or right-click each picture -> 'Copy image address')." -ForegroundColor Yellow
        Write-Host "  3. Paste the URLs into a text file, one per line, in order." -ForegroundColor Yellow
        Write-Host "  4. Re-run: .\Download-RedditGallery.ps1 -UrlsFile '.\urls.txt'" -ForegroundColor Yellow
        Write-Host ""
        Write-Host "Alternatively, pass -ClientId/-ClientSecret for a registered Reddit API app." -ForegroundColor Yellow
        throw "Aborting - see instructions above."
    }
}

if ($ResolvedImageUrls.Count -eq 0) {
    Write-Warning "No pictures were found. The post may not be a gallery, or Reddit's response format may have changed."
    return
}

Write-Host "Found $($ResolvedImageUrls.Count) picture(s). Downloading to '$OutputFolder'..."

$Index = 1
foreach ($Url in $ResolvedImageUrls) {
    $Extension = [System.IO.Path]::GetExtension(($Url -split '\?')[0])
    if ([string]::IsNullOrWhiteSpace($Extension)) { $Extension = ".jpg" }

    $Destination = Join-Path $OutputFolder "$Index$Extension"

    try {
        Invoke-WebRequest -Uri $Url -Headers $Headers -OutFile $Destination
        Write-Host "[$Index/$($ResolvedImageUrls.Count)] Saved $Destination"
    }
    catch {
        Write-Warning "[$Index/$($ResolvedImageUrls.Count)] Failed to download $Url - $_"
    }

    $Index++
    if ($Index -le $ResolvedImageUrls.Count) {
        Start-Sleep -Milliseconds $DelayMilliseconds
    }
}

Write-Host "Done. $($ResolvedImageUrls.Count) picture(s) processed into '$OutputFolder'."
