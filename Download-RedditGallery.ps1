<#
.SYNOPSIS
    Downloads every picture from a Reddit gallery ("lightbox") post and saves
    them locally, named sequentially (1, 2, 3, ...).

.DESCRIPTION
    Reddit exposes the full data behind any post as JSON by appending
    ".json" to the post's URL. Gallery posts store the order of the pictures
    in `gallery_data.items` and the actual image URLs in `media_metadata`
    (keyed by media id). This script fetches that JSON, walks the gallery in
    order, and downloads the full-resolution version of each picture.

    Reddit blocks requests that don't look like they're coming from a
    browser, so a realistic User-Agent header is sent with every request. If
    Reddit still responds with an error (e.g. HTTP 403/429), wait a bit and
    re-run the script, or try again from a different network.

.PARAMETER PostUrl
    URL of the Reddit gallery post. Query strings and the "#lightbox"
    fragment are stripped automatically. Defaults to the Iceland June 2026
    gallery post.

.PARAMETER OutputFolder
    Folder where the pictures will be saved. Created automatically if it
    doesn't already exist. Defaults to ".\reddit_images".

.PARAMETER DelayMilliseconds
    Pause between each picture download, to stay polite to Reddit's
    servers. Defaults to 300ms.

.EXAMPLE
    .\Download-RedditGallery.ps1

    Downloads every picture from the default gallery post into
    ".\reddit_images", named 1.jpg, 2.jpg, 3.jpg, ...

.EXAMPLE
    .\Download-RedditGallery.ps1 -PostUrl "https://www.reddit.com/r/foo/comments/abc123/some_title/" -OutputFolder "C:\Pictures\Iceland"

    Downloads every picture from the given post into "C:\Pictures\Iceland".
#>

[CmdletBinding()]
param(
    [string]$PostUrl = "https://www.reddit.com/r/VisitingIceland/comments/1uvbys2/iceland_june_2026/",
    [string]$OutputFolder = ".\reddit_images",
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

# Reddit needs a browser-like User-Agent, otherwise API calls return 403.
$Headers = @{
    "User-Agent" = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36"
}

function Get-RedditJsonUrl {
    param([string]$Url)

    $CleanUrl = $Url.Split('#')[0].Split('?')[0].TrimEnd('/')
    return "$CleanUrl.json?raw_json=1"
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

if (-not (Test-Path -LiteralPath $OutputFolder)) {
    New-Item -ItemType Directory -Path $OutputFolder | Out-Null
}

$JsonUrl = Get-RedditJsonUrl -Url $PostUrl
Write-Host "Fetching post data from $JsonUrl"

try {
    $Response = Invoke-RestMethod -Uri $JsonUrl -Headers $Headers -Method Get
}
catch {
    throw "Failed to fetch post data from Reddit. It may be rate limiting or blocking this request - wait a moment and try again. Details: $_"
}

$PostData = $Response[0].data.children[0].data
$ImageUrls = Get-GalleryImageUrls -PostData $PostData

if ($ImageUrls.Count -eq 0) {
    Write-Warning "No pictures were found on this post. It may not be a gallery/image post, or Reddit's response format may have changed."
    return
}

Write-Host "Found $($ImageUrls.Count) picture(s). Downloading to '$OutputFolder'..."

$Index = 1
foreach ($Url in $ImageUrls) {
    $Extension = [System.IO.Path]::GetExtension(($Url -split '\?')[0])
    if ([string]::IsNullOrWhiteSpace($Extension)) { $Extension = ".jpg" }

    $Destination = Join-Path $OutputFolder "$Index$Extension"

    try {
        Invoke-WebRequest -Uri $Url -Headers $Headers -OutFile $Destination
        Write-Host "[$Index/$($ImageUrls.Count)] Saved $Destination"
    }
    catch {
        Write-Warning "[$Index/$($ImageUrls.Count)] Failed to download $Url - $_"
    }

    $Index++
    if ($Index -le $ImageUrls.Count) {
        Start-Sleep -Milliseconds $DelayMilliseconds
    }
}

Write-Host "Done. $($ImageUrls.Count) picture(s) processed into '$OutputFolder'."
