<#
    Read-only schema probe for the J1PRD lookup used by Alumni30Grace.ps1.

    Answers the open questions:
      * which table/columns hold phone and email for an ID_NUM
      * whether NAME_MASTER has FIRST_NAME / LAST_NAME / NAME_MASTER_APPID
      * what AlternateContactMethod actually holds for the ID

    Uses System.Data.SqlClient directly instead of Invoke-Sqlcmd: on adsync,
    Invoke-Sqlcmd throws FileNotFoundException for Azure.Core when called from
    inside a script, even though the same call works at the prompt.

    Nothing is written to the database.

    EXAMPLE
        .\Probe-J1Schema.ps1 -IdNumber 7347
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidatePattern('^\d+$')]
    [string]$IdNumber,

    [string]$ServerInstance = 'jzowo-sql1.owo.jaas',
    [string]$Database = 'J1PRD'
)

$ErrorActionPreference = 'Stop'

# Both padding forms, since J1 and AD disagree about leading zeros.
$normalized = $IdNumber.Trim() -replace '^0+', ''
$idForms = @($normalized)
if ($normalized -match '^\d+$') { $idForms += ('{0:D9}' -f [int]$normalized) }
$idForms = @($idForms | Select-Object -Unique)
$idList = ($idForms | ForEach-Object { "'$_'" }) -join ','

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
        return $table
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

    if ($List) {
        $table | Format-List | Out-String -Width 200 | Write-Host
    }
    else {
        $table | Format-Table -AutoSize -Wrap | Out-String -Width 200 | Write-Host
    }
}

Write-Host ""
Write-Host "J1PRD schema probe" -ForegroundColor Green
Write-Host "  Server : $ServerInstance"
Write-Host "  Database: $Database"
Write-Host "  ID#    : $IdNumber (searching $($idForms -join ' and '))"

# 1. Every table that keys on ID_NUM and has a phone- or email-looking column.
Show-QueryResult -Title 'Tables with ID_NUM that carry phone/email columns' -Query @"
SELECT c.TABLE_SCHEMA, c.TABLE_NAME, c.COLUMN_NAME, c.DATA_TYPE
FROM INFORMATION_SCHEMA.COLUMNS c
JOIN (SELECT TABLE_SCHEMA, TABLE_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE COLUMN_NAME = 'ID_NUM') t
  ON t.TABLE_SCHEMA = c.TABLE_SCHEMA AND t.TABLE_NAME = c.TABLE_NAME
WHERE c.COLUMN_NAME LIKE '%PHONE%'
   OR c.COLUMN_NAME LIKE '%EMAIL%'
ORDER BY c.TABLE_NAME, c.ORDINAL_POSITION;
"@

# 2. Does NAME_MASTER exist, and with which columns?
Show-QueryResult -Title 'NAME_MASTER columns' -Query @"
SELECT COLUMN_NAME, DATA_TYPE, CHARACTER_MAXIMUM_LENGTH
FROM INFORMATION_SCHEMA.COLUMNS
WHERE TABLE_NAME = 'NAME_MASTER'
ORDER BY ORDINAL_POSITION;
"@

# 3. The actual NAME_MASTER row(s) for this ID.
Show-QueryResult -Title "NAME_MASTER row(s) for $IdNumber" -List -Query @"
SELECT *
FROM NAME_MASTER
WHERE ID_NUM IN ($idList);
"@

# 4. AlternateContactMethod columns (04 writes this table, so it should exist).
Show-QueryResult -Title 'AlternateContactMethod columns' -Query @"
SELECT COLUMN_NAME, DATA_TYPE, CHARACTER_MAXIMUM_LENGTH
FROM INFORMATION_SCHEMA.COLUMNS
WHERE TABLE_NAME = 'AlternateContactMethod'
ORDER BY ORDINAL_POSITION;
"@

# 5. The actual AlternateContactMethod row(s) for this ID.
Show-QueryResult -Title "AlternateContactMethod row(s) for $IdNumber" -Query @"
SELECT *
FROM AlternateContactMethod
WHERE ID_NUM IN ($idList);
"@

# 6. Which AlternateContactTypeDefAppID values appear, so the '-1 = email'
#    assumption can be checked rather than trusted.
Show-QueryResult -Title 'AlternateContactMethod type distribution' -Query @"
SELECT AlternateContactTypeDefAppID, COUNT(*) AS Rows
FROM AlternateContactMethod
GROUP BY AlternateContactTypeDefAppID
ORDER BY Rows DESC;
"@

# 7. The exact query Alumni30Grace.ps1 runs, so a real ID can be verified
#    end to end. Compare the four values against what J1's UI shows.
Show-QueryResult -Title "Production query for $IdNumber" -List -Query @"
SELECT
    nm.ID_NUM   AS IdNumber,
    nm.APPID    AS NameMasterAppID,
    nm.FIRST_NAME AS GivenName,
    nm.LAST_NAME  AS Surname,
    COALESCE(
        em.AlternateContact,
        NULLIF(LTRIM(RTRIM(nm.EMAIL_ADDRESS)), '')
    ) AS PersonalEmail,
    COALESCE(
        NULLIF(LTRIM(RTRIM(CONVERT(varchar(20), nm.MOBILE_PHONE))), ''),
        ph.phone
    ) AS MobilePhone
FROM NAME_MASTER nm
OUTER APPLY (
    SELECT TOP 1 a.AlternateContact
    FROM AlternateContactMethod a
    WHERE a.ID_NUM = nm.ID_NUM
      AND a.AlternateContactTypeDefAppID = -1
      AND a.AlternateContact LIKE '%@%'
      AND ISNULL(a.INSTITUTION_EMAIL, 'N') <> 'Y'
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
WHERE nm.ID_NUM = $($idForms[0]);
"@

Write-Host ""
Write-Host 'Probe complete. Paste this whole output back.' -ForegroundColor Green
