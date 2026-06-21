$ApiKey = $env:ISBNDB_API_KEY
if (-not $ApiKey) {
    Write-Error 'Set ISBNDB_API_KEY environment variable before running this script.'
    exit 1
}

function CallUri($uri) {
    try {
        (Invoke-RestMethod -Uri $uri -Headers @{ Authorization = $ApiKey } -Method Get -ErrorAction Stop) |
            ConvertTo-Json -Depth 6
    } catch {
        "ERROR: $uri -> $($_.Exception.Message)"
    }
}

$uris = @(
    'https://api2.isbndb.com/authors/Angery%20American?pageSize=10',
    'https://api2.isbndb.com/books/Angery%20American?column=author&pageSize=20',
    'https://api2.isbndb.com/books/Avenging%20Home?column=title&pageSize=20',
    'https://api2.isbndb.com/book/9780996696012'
)

foreach ($u in $uris) {
    Write-Host '---' $u '---'
    CallUri $u | ForEach-Object { Write-Host $_ }
}
