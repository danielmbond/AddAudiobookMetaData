[CmdletBinding(SupportsShouldProcess=$true)]
param(
    [Parameter(Mandatory=$false, Position=0)]
    [string]$Folder = "D:\Books",

    [Parameter(Mandatory=$false, Position=1)]
    [string]$ApiKey = $env:ISBNDB_API_KEY
)

[bool]$PromptBeforeChanges = $true
[int]$MaxApiCalls = 200
[int]$DelayBetweenBooksSeconds = 5
[int]$AuthorSearchPageSize = 50
$script:ApiCalls = 0
$script:ProcessedFiles = @{}
$script:AuthorSearchCache = @{}
$script:TagLibLoaded = $false

function Import-ProcessedFiles {
    $cachePath = Join-Path $PSScriptRoot '.TagBooksProcessed.json'
    if (-not (Test-Path $cachePath)) { return @{} }
    try {
        $map = @{}
        Get-Content -Path $cachePath -Raw | ConvertFrom-Json -ErrorAction Stop | ForEach-Object { $map[$_] = $true }
        return $map
    } catch {
        Write-Warning "Failed to read processed-files cache: $($_.Exception.Message)"
        return @{}
    }
}

function Export-ProcessedFiles {
    $script:ProcessedFiles.Keys | Sort-Object | ConvertTo-Json -Compress |
        Set-Content -Path (Join-Path $PSScriptRoot '.TagBooksProcessed.json')
}

function Add-ProcessedFile {
    param([Parameter(Mandatory=$true)] [string]$Path)
    $script:ProcessedFiles[$Path] = $true
    Export-ProcessedFiles
}

function Import-AuthorSearchCache {
    $cachePath = Join-Path $PSScriptRoot '.TagBooksAuthorCache.json'
    if (-not (Test-Path $cachePath)) { return @{} }
    try {
        return Get-Content -Path $cachePath -Raw | ConvertFrom-Json -AsHashtable -ErrorAction Stop
    } catch {
        Write-Warning "Failed to read author-search cache: $($_.Exception.Message)"
        return @{}
    }
}

function Export-AuthorSearchCache {
    $script:AuthorSearchCache | ConvertTo-Json -Compress |
        Set-Content -Path (Join-Path $PSScriptRoot '.TagBooksAuthorCache.json')
}

function Get-AuthorSearchResults {
    param(
        [Parameter(Mandatory=$true)] [string]$Author,
        [Parameter(Mandatory=$true)] [string]$ApiKey
    )
    $authorQuery = Format-SearchQuery -Query $Author
    if (-not $authorQuery) { return $null }

    if ($script:AuthorSearchCache.ContainsKey($authorQuery)) {
        Write-Host "Using cached author results for '$Author'"
        return $script:AuthorSearchCache[$authorQuery]
    }

    $response = Invoke-IsbnDbSearch -Query $authorQuery -ApiKey $ApiKey -Column 'author' -PageSize $AuthorSearchPageSize
    if ($null -ne $response) {
        $script:AuthorSearchCache[$authorQuery] = $response
        Export-AuthorSearchCache
    }
    return $response
}

function Get-ShellPropertyIndices {
    param([Parameter(Mandatory=$true)] [object]$ShellNamespace)
    if ($script:ShellIndices) { return $script:ShellIndices }
    $map = @{}
    for ($i = 0; $i -lt 200; $i++) {
        $name = $ShellNamespace.GetDetailsOf($null, $i)
        if (-not [string]::IsNullOrWhiteSpace($name) -and -not $map.ContainsKey($name)) {
            $map[$name] = $i
        }
    }
    $script:ShellIndices = $map
    return $map
}

function Get-FileMetadata {
    param([Parameter(Mandatory=$true)] [string]$Path)
    $folderPath = Split-Path $Path
    $fileName   = Split-Path $Path -Leaf
    $shell      = New-Object -ComObject Shell.Application
    $namespace  = $shell.NameSpace($folderPath)
    if (-not $namespace) { return $null }
    $item = $namespace.ParseName($fileName)
    if (-not $item) { return $null }
    $indices = Get-ShellPropertyIndices -ShellNamespace $namespace
    $get = { param($key) if ($indices.ContainsKey($key)) { $namespace.GetDetailsOf($item, $indices[$key]) } else { $null } }

    $rawArtist      = (& $get 'Artist')
    $rawAuthors     = (& $get 'Authors')
    $rawContributing = (& $get 'Contributing artists')
    $artistValue    = if ($rawArtist) { $rawArtist } elseif ($rawAuthors) { $rawAuthors } else { $rawContributing }

    [pscustomobject]@{
        Path                = $Path
        FileName            = $fileName
        Title               = (& $get 'Title')
        Artist              = $artistValue
        Authors             = $rawAuthors
        ContributingArtists = $rawContributing
        Album               = (& $get 'Album')
        Year                = (& $get 'Year')
        Genre               = (& $get 'Genre')
        Comments            = (& $get 'Comments')
        Subtitle            = (& $get 'Subtitle')
        URL                 = (& $get 'URL')
        ISRC                = (& $get 'ISRC')
        TrackNumber         = (& $get 'Track Number')
    }
}

function Invoke-IsbnDbSearch {
    param(
        [Parameter(Mandatory=$true)] [string]$Query,
        [Parameter(Mandatory=$true)] [string]$ApiKey,
        [string]$Column = '',
        [int]$PageSize = 20
    )
    if ($script:ApiCalls -ge $MaxApiCalls) {
        Write-Warning "API call limit reached ($MaxApiCalls). Skipping further ISBNdb lookups."
        return $null
    }
    $script:ApiCalls++

    $escaped     = [uri]::EscapeDataString($Query)
    $queryString = "shouldMatchAll=true"
    if ($Column) { $queryString += "&column=$Column" }
    $queryString += "&page=1&pageSize=$PageSize"
    $uri = "https://api2.isbndb.com/books/${escaped}?$queryString"
    try {
        Write-Host "Querying ISBNdb for '$Query' (call $script:ApiCalls of $MaxApiCalls)"
        return Invoke-RestMethod -Uri $uri -Headers @{ 'Authorization' = $ApiKey } -Method Get -ErrorAction Stop
    } catch {
        $message = "ISBNdb request failed: $($_.Exception.Message)"
        Write-Error $message
        throw $message
    }
}

function Get-BestMatch {
    param(
        [Parameter(Mandatory=$true)] $SearchResponse,
        [Parameter(Mandatory=$true)] [string]$ExistingTitle,
        [string]$ExistingAuthor = ''
    )
    if (-not $SearchResponse.books) { return $null }
    $target = $ExistingTitle.ToLowerInvariant().Trim()
    if (-not $target) { return $null }

    $normalizedAuthor = $ExistingAuthor.ToLowerInvariant().Trim()
    $bestMatch = $null

    foreach ($book in $SearchResponse.books) {
        if (-not $book.title) { continue }
        $title = $book.title.ToLowerInvariant().Trim()

        if ($title -eq $target) { return $book }

        if ($title.Contains($target)) {
            if ($normalizedAuthor -and $book.authors) {
                $authorText = if ($book.authors -is [System.Array]) { $book.authors -join '; ' } else { $book.authors.ToString() }
                if ($authorText -and $authorText.ToLowerInvariant().Contains($normalizedAuthor)) {
                    return $book
                }
            }
            if (-not $bestMatch -or (-not $bestMatch.isbn13 -and $book.isbn13)) {
                $bestMatch = $book
            }
        }
    }

    return $bestMatch
}

function Get-FourDigitYear {
    param([Parameter(Mandatory=$true)] [string]$YearValue)
    $value = $YearValue.Trim()
    if (-not $value) { return $null }

    if ($value -match '^\d{4}$') { return $value }

    if ($value -match '^(?<yy>\d{2})$') {
        $yy          = [int]$Matches['yy']
        $currentYear = [datetime]::Now.Year
        $century     = [math]::Floor($currentYear / 100)
        $prefix      = if ($yy -le ($currentYear % 100)) { $century } else { $century - 1 }
        return "$prefix$($Matches['yy'])"
    }

    try { return ([datetime]::Parse($value)).Year.ToString() } catch { }

    if ($value -match '\b(?<year>\d{4})\b') { return $Matches['year'] }

    return $null
}

function Initialize-TagLib {
    if ($script:TagLibLoaded) { return $true }
    $mod = 'taglib'
    if (-not (Get-Module -Name $mod)) {
        if (Get-Module -ListAvailable -Name $mod) {
            Import-Module $mod -ErrorAction SilentlyContinue | Out-Null
        } else {
            $path = Join-Path $env:USERPROFILE 'Documents\WindowsPowerShell\Modules\taglib\taglib.psd1'
            if (Test-Path $path) { Import-Module $path -ErrorAction SilentlyContinue | Out-Null }
        }
    }
    $script:TagLibLoaded = [bool](Get-Module -Name $mod)
    if (-not $script:TagLibLoaded) {
        Write-Warning 'TagLib module is not available; metadata writes will be skipped.'
    }
    return $script:TagLibLoaded
}

function Set-FileMetadata {
    param(
        [Parameter(Mandatory=$true)] [string]$Path,
        [Parameter(Mandatory=$true)] [hashtable]$Metadata
    )
    if (-not (Initialize-TagLib)) { return $false }

    try {
        $tagFile = [TagLib.File]::Create($Path)
    } catch {
        Write-Warning "Failed to open '$Path' with TagLib: $($_.Exception.Message)"
        return $false
    }

    try {
        if ($Metadata.ISRC)      { $tagFile.Tag.ISRC        = $Metadata.ISRC }
        if ($Metadata.Publisher) { $tagFile.Tag.Publisher    = $Metadata.Publisher }
        if ($Metadata.Genre) {
            $genres = $Metadata.Genre -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ }
            if ($genres) { $tagFile.Tag.Genres = $genres }
        }
        if ($Metadata.Year) {
            $y = Get-FourDigitYear -YearValue $Metadata.Year
            if ($y) { $tagFile.Tag.Year = $y }
        }
        if ($Metadata.Comment)  { $tagFile.Tag.Comment      = $Metadata.Comment }
        if ($Metadata.Subtitle) { $tagFile.Tag.Subtitle     = $Metadata.Subtitle }
        if ($Metadata.URL)      { $tagFile.Tag.Description  = $Metadata.URL }

        $tagFile.Save()
        $tagFile.Dispose()
        return $true
    } catch {
        Write-Warning "Failed to save tags to '$Path': $($_.Exception.Message)"
        if ($tagFile) { $tagFile.Dispose() }
        return $false
    }
}

function Format-SearchQuery {
    param([Parameter(Mandatory=$true)] [string]$Query)
    $clean = $Query -replace '(?i)\.(m4b|mp4|mp3)\b', ''
    $clean = $clean -replace '[^\w\s]', ' '
    $clean = $clean -replace '\s{2,}', ' '
    return $clean.Trim()
}

function Get-SearchQueries {
    param(
        [Parameter(Mandatory=$true)] $Metadata,
        [string]$FileName
    )
    $queries = @()
    $title  = if ($Metadata.Title)  { $Metadata.Title.ToString().Trim()  } else { '' }
    $artist = if ($Metadata.Artist) { $Metadata.Artist.ToString().Trim() } else { '' }

    if ($title) {
        $q = Format-SearchQuery -Query $title
        if ($q -and $q -notin $queries) { $queries += $q }
    }
    if ($title -and $artist) {
        $q = Format-SearchQuery -Query "$title $artist"
        if ($q -and $q -notin $queries) { $queries += $q }
    }
    if ($artist) {
        $q = Format-SearchQuery -Query $artist
        if ($q -and $q -notin $queries) { $queries += $q }
    }
    if ($FileName) {
        $q = Format-SearchQuery -Query ([System.IO.Path]::GetFileNameWithoutExtension($FileName))
        if ($q -and $q -notin $queries) { $queries += $q }
    }

    return $queries
}

# ── Main ────────────────────────────────────────────────────────────────────

if (-not $ApiKey) {
    Write-Error 'ISBNdb API key is required. Provide via -ApiKey or set ISBNDB_API_KEY environment variable.'
    exit 1
}

Write-Host "Starting audiobook metadata tagging in '$Folder'"

$script:ProcessedFiles    = Import-ProcessedFiles
$script:AuthorSearchCache = Import-AuthorSearchCache
$files     = Get-ChildItem -Path $Folder -File -Recurse | Where-Object { $_.Extension -in '.m4b', '.mp4', '.mp3' }
$fileCount = $files.Count
Write-Host "Found $fileCount supported audio file(s) in '$Folder'"
if ($fileCount -eq 0) { return }

$index                    = 0
$previouslyProcessedCount = 0
$updatedCount             = 0
$unchangedCount           = 0
$failedCount              = 0
$skippedCount             = 0

foreach ($file in $files) {
    $index++
    Write-Progress -Activity 'Tagging audiobooks' -Status "Processing file $index of $fileCount" -PercentComplete (($index / $fileCount) * 100)

    if ($script:ProcessedFiles.ContainsKey($file.FullName)) {
        Write-Host "Skipping previously updated file: $($file.FullName)"
        $previouslyProcessedCount++
        continue
    }

    Write-Host "Processing: $($file.FullName)"
    $current = Get-FileMetadata -Path $file.FullName
    if (-not $current) {
        Write-Warning "Unable to read metadata for $($file.FullName)"
        $skippedCount++
        continue
    }

    $queries = Get-SearchQueries -Metadata $current -FileName $file.Name
    if (-not $queries) {
        Write-Warning "Could not build a search query for $($file.FullName)"
        $skippedCount++
        continue
    }

    $match = $null
    if ($current.Artist) {
        $primaryArtist = $current.Artist.ToString().Trim()
        if ($primaryArtist) {
            Write-Host "Searching books by author (from Artist) '$primaryArtist' first"
            $response = Get-AuthorSearchResults -Author $primaryArtist -ApiKey $ApiKey
            if ($response -and $response.books) {
                $match = Get-BestMatch -SearchResponse $response -ExistingTitle $current.Title -ExistingAuthor $current.Artist
                if ($match) {
                    Write-Host "Found author-based match for '$($file.Name)'"
                } else {
                    Write-Host "No author-based match found for '$primaryArtist'"
                }
            }
        }
    }

    if (-not $match) {
        foreach ($query in $queries) {
            $column   = if ($query -eq $current.Title) { 'title' } else { '' }
            $response = Invoke-IsbnDbSearch -Query $query -ApiKey $ApiKey -Column $column
            if ($response -and $response.books) {
                $match = Get-BestMatch -SearchResponse $response -ExistingTitle $current.Title -ExistingAuthor $current.Artist
                if ($match) { break }
                Write-Host "No matching book found in ISBNdb results for query '$query'"
            } else {
                Write-Host "No ISBNdb books returned for query '$query'"
            }
        }
    }

    if (-not $match) {
        Write-Warning "No ISBNdb results found for '$($file.Name)' with matching author/title"
        $skippedCount++
        if ($DelayBetweenBooksSeconds -gt 0) { Start-Sleep -Seconds $DelayBetweenBooksSeconds }
        continue
    }

    $newMetadata = @{}
    if ($match.isbn13)         { $newMetadata.ISRC      = $match.isbn13 }
    if ($match.publisher)      { $newMetadata.Publisher  = $match.publisher }
    if ($match.subjects)       { $newMetadata.Genre      = ($match.subjects -join '; ') }
    if ($match.date_published) {
        $y = Get-FourDigitYear -YearValue $match.date_published
        if ($y) { $newMetadata.Year = $y }
    }
    if ($match.synopsis)       { $newMetadata.Comment    = $match.synopsis }
    if ($match.title_long)     { $newMetadata.Subtitle   = $match.title_long }
    if ($match.image)          { $newMetadata.URL        = $match.image }

    $changes = $newMetadata.Keys |
        Where-Object  { $current.$_ -ne $newMetadata[$_] } |
        ForEach-Object { [pscustomobject]@{ Field = $_; Current = $current.$_; Proposed = $newMetadata[$_] } }

    if (-not $changes) {
        Write-Host "Metadata already appears up to date for '$($file.Name)'"
        $unchangedCount++
        continue
    }

    Write-Host "Proposed metadata updates for $($file.Name):"
    $changes | ForEach-Object { Write-Host "  $($_.Field): '$($_.Current)' -> '$($_.Proposed)'" }

    if ($PSCmdlet.ShouldProcess($file.FullName, 'Update metadata')) {
        if ($PromptBeforeChanges) {
            $confirmed = $PSCmdlet.ShouldContinue("Update metadata for '$($file.Name)'?", 'Confirm metadata update')
            if (-not $confirmed) {
                Write-Host "Skipped $($file.Name)"
                $skippedCount++
                continue
            }
        }

        if (Set-FileMetadata -Path $file.FullName -Metadata $newMetadata) {
            Add-ProcessedFile -Path $file.FullName
            Write-Host "Updated metadata for '$($file.Name)'"
            $updatedCount++
        } else {
            Write-Warning "Failed to update metadata for '$($file.Name)'"
            $failedCount++
        }
    } else {
        Write-Host "Skipped $($file.Name)"
        $skippedCount++
    }

    if ($DelayBetweenBooksSeconds -gt 0) { Start-Sleep -Seconds $DelayBetweenBooksSeconds }
}

Write-Progress -Activity 'Tagging audiobooks' -Completed
Write-Host "Finished processing $fileCount files."
Write-Host "Updated: $updatedCount, Previously processed: $previouslyProcessedCount, Unchanged: $unchangedCount, Failed: $failedCount, Other skips: $skippedCount"
Write-Host "Total ISBNdb calls used: $script:ApiCalls of $MaxApiCalls"
