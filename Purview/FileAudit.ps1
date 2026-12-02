#Requires -Modules Microsoft.Graph.Authentication,Microsoft.Graph.Users

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$File,

    [Parameter()]
    [int16]$Days = 7
)

$scopes = 'AuditLogsQuery.Read.All'

$MissingScopes = $scopes | Where-Object { (Get-MgContext).Scopes -notcontains $_ }

if ($MissingScopes) {
    Write-Host "Scopes missing:" -ForegroundColor Yellow
    $scopes | ForEach-Object { Write-Host "`t> $_" -ForegroundColor Yellow }
    Write-Host "Adding scopes to current environment. Please allow the connection if asked." -ForegroundColor Yellow
    Connect-MgGraph -Scopes $MissingScopes
}

$startDate = (Get-Date).AddDays(-$Days).ToUniversalTime()
$endDate   = (Get-Date).ToUniversalTime()

$body = @{
    "@odata.type"       = "#microsoft.graph.security.auditLogQuery"
    displayName         = "{0}-{1}-File-{2}" -f $startDate.ToString('dd/MM/yyyy'),$endDate.ToString('dd/MM/yyyy'), $itemInfo.Name
    filterStartDateTime = $startDate.ToString("o")
    filterEndDateTime   = $endDate.ToString("o")

    operationFilters = @(
        "FileAccessed"
        "FilePreviewed"
        "FileDownloaded"
        "FileModified"
    )

    objectIdFilters = @(
        $itemInfo.ServerRelativeUrl
    )
} | ConvertTo-Json -Depth 10

$auditSearch = Invoke-MgGraphRequest -Method POST -Uri "https://graph.microsoft.com/beta/security/auditLog/queries" -Body $body -ContentType "application/json"

return $auditSearch


<#
    .SYNOPSIS
    Returns the activity of the given file.
    
    .DESCRIPTION
    Prepares a Purview SharePoint activity audit for the given user over the last give days.
    The activities that are being monitored are:
    - File Accessed
    - File Previewed
    - File Download
    - File Modified
    The final result of the search is then available at: https://purview.microsoft.com/audit/

    .PARAMETER File
    This is the server relative url of the given file.
    For more information on how to recover a file server-relative-url I would recommend using
    PnP Powershell: https://pnp.github.io/powershell/index.html

    .PARAMETER Days
    Number of days back the report will go back.

    .LINK
    https://learn.microsoft.com/en-us/purview/audit-solutions-overview

    .EXAMPLE
    PS> .\FileAudit.ps1 -File '/sites/Accounting/Documents/2026/Report.xlsx'

    .EXAMPLE
    PS> .\FileAudit.ps1 -File '/sites/Accounting/Documents/2026/Report.xlsx' -Days 30
#>

