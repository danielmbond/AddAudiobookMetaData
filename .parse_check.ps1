try {
    [ScriptBlock]::Create((Get-Content -Raw 'F:\Scripts\PowerShell\AddAutiobookMetaData\TagBooks.ps1')) | Out-Null
    Write-Host 'Parse OK'
} catch {
    Write-Host 'ERROR:'
    Write-Host $_.Exception.Message
    exit 2
}
