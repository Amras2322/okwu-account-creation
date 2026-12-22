<#
    Read-only verification for the J1PRD lookup used by Alumni30Grace.ps1.

    Confirmed schema (2026-12):
      NAME_MASTER            ID_NUM (Jenzabar "ID #"), APPID (row key),
                             FIRST_NAME, LAST_NAME, EMAIL_ADDRESS, MOBILE_PHONE
      AlternateContactMethod NameMasterAppID -> NAME_MASTER.APPID,
                             AlternateContact, AlternateContactTypeDefAppID (-1 = email),
                             INSTITUTION_EMAIL, IsPreferred, NOTIFICATION_ENABLED
      OKWU_Phone_View        ID_NUM, phonetype, phone

    Uses System.Data.SqlClient directly instead of Invoke-Sqlcmd: on adsync,
    Invoke-Sqlcmd throws FileNotFoundException for Azure.Core when called from
    inside a script, even though the same call works at the prompt.

    Nothing is written to the database.

    EXAMPLE
        .\Probe-J1Schema.ps1 -IdNumber 7347
#>

[CmdletBinding()]
param(
    # The Jenzabar "ID #" (NAME_MASTER.ID_NUM), not APPID.
    [Parameter(Mandatory = $true)]
    [ValidatePattern('^\d+$')]
    [string]$IdNumber,

    [string]$ServerInstance = 'jzowo-sql1.owo.jaas',
    [string]$Database = 'J1PRD'
)

$ErrorActionPreference = 'Stop'

$idValue = [string][int]($IdNumber.Trim() -replace '^0+', '')

function Invoke-ProbeQuery {
    param([string]$Query)

    $connectionString = "Server=$ServerInstance;Database=$Database;Integrated Security=True;Encrypt=True;TrustServerCertificate=True;Connect Timeout=15;Application Name=Probe-J1Schema"
    $connection = New-Object System.Data.SqlClient.SqlConnection $connectionString
    try {
        $connection.Open()
        $command = $connection.CreateCommand()
        $command.CommandText = $Query
        $command.CommandTimeout = 0

        $adapter = New-Object System.Data.SqlClient.SqlDataAdapter $command
        $table = New-Object System.Data.DataTable
        [void]$adapter.Fill($table)
        # The comma is load-bearing: PowerShell enumerates a returned DataTable,
        # so a single-row result would come back as a bare DataRow, which has no
        # .Rows - and $null.Count is 0 in PS 5.1, so every one-row result would
        # be reported as "(no rows)".
        return ,$table
    }
    finally {
        $connection.Dispose()
    }
}

function Show-QueryResult {
    param(
        [string]$Title,
        [string]$Query,
        [switch]$List
    )

    Write-Host ""
    Write-Host ('=' * 78) -ForegroundColor Cyan
    Write-Host $Title -ForegroundColor Cyan
    Write-Host ('=' * 78) -ForegroundColor Cyan

    try {
        $table = Invoke-ProbeQuery -Query $Query
    }
    catch {
        Write-Host "QUERY FAILED: $($_.Exception.Message)" -ForegroundColor Red
        return
    }

    if ($table.Rows.Count -eq 0) {
        Write-Host '(no rows)' -ForegroundColor Yellow
        return
    }

    if ($VerbosePreference -ne 'SilentlyContinue') {
        Write-Host "SQL: $($Query.Trim())" -ForegroundColor DarkGray
    }

    if ($List) {
        $table.Rows | Format-List | Out-String -Width 200 | Write-Host
    }
    else {
        $table.Rows | Format-Table -AutoSize -Wrap | Out-String -Width 200 | Write-Host
    }
}

Write-Host ""
Write-Host "J1PRD probe" -ForegroundColor Green
Write-Host "  Server  : $ServerInstance"
Write-Host "  Database: $Database"
Write-Host "  ID#     : $IdNumber (ID_NUM = $idValue)"

# 0. Which server, database and login this client actually reached. If this
#    disagrees with what Invoke-Sqlcmd reports, the two clients are not talking
#    to the same place.
Show-QueryResult -Title 'Connection identity' -Query @"
SELECT @@SERVERNAME AS ServerName,
       DB_NAME()    AS DatabaseName,
       ORIGINAL_DB_NAME() AS OriginalDb,
       SUSER_SNAME() AS LoginName,
       (SELECT COUNT(*) FROM NAME_MASTER) AS NameMasterRows,
       (SELECT COUNT(*) FROM NAME_MASTER WHERE ID_NUM = $idValue) AS RowsForThisId;
"@

# 1. The name record, by the ID# Jenzabar shows.
Show-QueryResult -Title "NAME_MASTER where ID_NUM = $idValue" -List -Query @"
SELECT APPID, ID_NUM, FIRST_NAME, MIDDLE_NAME, LAST_NAME, EMAIL_ADDRESS, MOBILE_PHONE
FROM NAME_MASTER
WHERE ID_NUM = $idValue;
"@

# 2. The same number as APPID. Different person unless the numbers collide -
#    this is what makes the two keys easy to confuse.
Show-QueryResult -Title "NAME_MASTER where APPID = $idValue" -List -Query @"
SELECT APPID, ID_NUM, FIRST_NAME, MIDDLE_NAME, LAST_NAME, EMAIL_ADDRESS, MOBILE_PHONE
FROM NAME_MASTER
WHERE APPID = $idValue;
"@

# 3. Alternate contact rows, joined the way the script joins them:
#    AlternateContactMethod.NameMasterAppID = NAME_MASTER.APPID.
Show-QueryResult -Title 'AlternateContactMethod for that APPID' -Query @"
SELECT a.AppID, a.NameMasterAppID, a.AlternateContact,
       a.AlternateContactTypeDefAppID, a.INSTITUTION_EMAIL,
       a.IsPreferred, a.IsActive, a.NOTIFICATION_ENABLED
FROM AlternateContactMethod a
JOIN NAME_MASTER nm ON nm.APPID = a.NameMasterAppID
WHERE nm.ID_NUM = $idValue
ORDER BY a.AlternateContactTypeDefAppID, a.IsPreferred DESC;
"@

# 4. Phone view, keyed on ID_NUM.
Show-QueryResult -Title 'OKWU_Phone_View for that ID_NUM' -Query @"
SELECT p.NamePhoneMasterAppID, p.PhoneMasterAppID, p.phonetype, p.phone
FROM OKWU_Phone_View p
WHERE p.ID_NUM = $idValue;
"@

# 5. The exact query Alumni30Grace.ps1 runs. Compare these four values against
#    what Jenzabar One shows before trusting a live run.
Show-QueryResult -Title "Production query for ID# $IdNumber" -List -Query @"
SELECT
    nm.ID_NUM     AS IdNumber,
    nm.APPID      AS NameMasterAppID,
    nm.FIRST_NAME AS GivenName,
    nm.LAST_NAME  AS Surname,
    COALESCE(
        em.AlternateContact,
        CASE
            WHEN nm.EMAIL_ADDRESS NOT LIKE '%@okwu.edu'
             AND nm.EMAIL_ADDRESS NOT LIKE '%@okwustudents.edu'
            THEN NULLIF(LTRIM(RTRIM(nm.EMAIL_ADDRESS)), '')
        END
    ) AS PersonalEmail,
    COALESCE(
        NULLIF(LTRIM(RTRIM(CONVERT(varchar(20), nm.MOBILE_PHONE))), ''),
        ph.phone
    ) AS MobilePhone
FROM NAME_MASTER nm
OUTER APPLY (
    SELECT TOP 1 a.AlternateContact
    FROM AlternateContactMethod a
    WHERE a.NameMasterAppID = nm.APPID
      AND a.AlternateContactTypeDefAppID = -1
      AND a.AlternateContact LIKE '%@%'
      AND ISNULL(a.INSTITUTION_EMAIL, 'N') <> 'Y'
      AND a.AlternateContact NOT LIKE '%@okwu.edu'
      AND a.AlternateContact NOT LIKE '%@okwustudents.edu'
    ORDER BY a.IsPreferred DESC, a.NOTIFICATION_ENABLED DESC, a.AlternateContact
) em
OUTER APPLY (
    SELECT TOP 1 p.phone
    FROM OKWU_Phone_View p
    WHERE p.ID_NUM = nm.ID_NUM
      AND LTRIM(RTRIM(ISNULL(p.phone, ''))) <> ''
    ORDER BY CASE
                 WHEN p.phonetype LIKE '%cell%' OR p.phonetype LIKE '%mobile%' THEN 0
                 ELSE 1
             END
) ph
WHERE nm.ID_NUM = $idValue;
"@

Write-Host ""
Write-Host 'Probe complete. Paste this whole output back.' -ForegroundColor Green
