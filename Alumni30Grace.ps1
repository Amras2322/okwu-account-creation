<#
    One-off account creator for alumni who need transcript access but exist
    only in Jenzabar One (no AD and no Entra account).

    Run manually on adsync. This is NOT part of the hourly pipeline.

    Flow:
        1. Look the person up in J1PRD by ID# (or take a one-row CSV with
           -CsvPath while the J1 query is being verified).
        2. Hard stop if AD already has an account for that employeeID /
           employeeNumber (any OU, enabled or not). Returning students belong
           in 05-ReAdmitAccounts.ps1, not here.
        3. Show exactly what will be created and require a typed YES.
        4. Create the AD account in OU=Alumni 30Grace, Department=Alumni,
           with StudentGroup + StudentWireless (the 30Grace baseline - all 18
           current members have StudentGroup, 12 have StudentWireless).
        5. Run the normal delta sync, wait for Entra, then hand off to
           02 -> 03 -> 04 exactly like the hourly pipeline does.
        6. Print a handoff block with the username, UPN and next steps.

    Password: reuses the same initial password 01-CreateStudentAccounts.ps1
    uses, with ChangePasswordAtLogon = $true. The student sets their own via
    the MyOKWU forgot-password flow.

    EXAMPLE USE (dry run - no AD writes, no pipeline run)
        .\Alumni30Grace.ps1 -IdNumber 190699 -WhatIf

    EXAMPLE USE (real run - elevated session on adsync)
        .\Alumni30Grace.ps1 -IdNumber 190699

    EXAMPLE USE (account created, but the sync or 02/03/04 failed)
        .\Alumni30Grace.ps1 -IdNumber 190699 -Resume
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param(
    # Jenzabar ID#. Digits only; leading zeros are fine (normalized below).
    [Parameter(Mandatory = $true)]
    [ValidatePattern('^\d+$')]
    [string]$IdNumber,

    # Escape hatch: a one-row CSV with the same headers the feed uses
    # (GivenName, Surname, employeeID, PersonalEmail, MobilePhone,
    # NameMasterAPPID). Skips the J1 query entirely.
    [string]$CsvPath,

    # Verified 2026-06: top-level OU, sibling of OU=Alumni. 04's alumni block
    # only matches OU=Alumni-WebAccessOnly,OU=Alumni, so 04 provisions these
    # users normally - which is what transcript access needs.
    [string]$TargetOU = 'OU=Alumni 30Grace,DC=okwu,DC=edu',

    # Matches the 17/18 current 30Grace members. 05 maps "Alumni" to
    # OU=Previous Students-Alumni, so never feed these people to 05.
    [string]$Department = 'Alumni',

    # The 30Grace baseline: StudentGroup on all 18 members, StudentWireless on
    # the 12 who were not Online/AGS-only. Add alumni-specific groups here if
    # that changes.
    [string[]]$Groups = @('StudentGroup', 'StudentWireless'),

    [string]$UPNSuffix = 'okwustudents.edu',

    [string]$SmtpServer = '10.0.5.16',

    # Create the account only; skip 02/03/04. Useful when verifying in Entra
    # first.
    [switch]$SkipPipeline,

    # Finish the pipeline for an account that already exists (created by an
    # earlier run whose sync or 02/03/04 step failed). Skips creation, then runs
    # the delta sync and 02/03/04 exactly as a fresh run would.
    [switch]$Resume
)

$ErrorActionPreference = 'Stop'

Import-Module ActiveDirectory

$LogDir = 'C:\Account_Creation\Logs'
if (-not (Test-Path -LiteralPath $LogDir)) {
    New-Item -ItemType Directory -Path $LogDir -Force | Out-Null
}
$time = Get-Date -Format MMddyyyyHHmmss
Start-Transcript -Path "$LogDir\Alumni30Grace_${IdNumber}_$time.log" -NoClobber -IncludeInvocationHeader -WhatIf:$false

$serverName   = 'jzowo-sql1.owo.jaas'
$databaseName = 'J1PRD'

# Same initial password and UPN suffix as 01-CreateStudentAccounts.ps1.
# ChangePasswordAtLogon forces a reset on first sign-in.
$InitialPassword = 'T#8uW6$mK0p&sAG2y!erB27'

# --- Username length and compound names -----------------------------------------
# Identical to 01/04/05. The scripts are deployed by copying them to
# C:\Account_Creation, so there is no shared module to import; keep the copies
# in sync when the convention changes.
$SamAccountNameMaxLength = 20

function Get-NamePart {
    param(
        [string]$Name,
        [switch]$FirstTokenOnly
    )

    if ([string]::IsNullOrWhiteSpace($Name)) { return '' }
    $value = $Name.Trim()
    if ($FirstTokenOnly) {
        $value = @($value -split '[\s\-]+' | Where-Object { $_ })[0]
    }
    $value = ($value -replace "[^\p{L}\p{N}._'-]", '')
    return $value.Trim('.')
}

function Get-BaseSamAccountName {
    param([string]$GivenName, [string]$Surname)

    $given = Get-NamePart $GivenName
    $family = Get-NamePart $Surname

    $fullName = "$given.$family"
    if ($fullName.Length -le $SamAccountNameMaxLength) { return $fullName }

    $reduced = "$(Get-NamePart $GivenName -FirstTokenOnly).$(Get-NamePart $Surname -FirstTokenOnly)"
    if ($reduced.Length -le $SamAccountNameMaxLength) { return $reduced }

    return $reduced.Substring(0, $SamAccountNameMaxLength).Trim('.')
}

function Get-SamAccountNameCandidate {
    param(
        [string]$BaseSamAccountName,
        [int]$Suffix = 0
    )

    $suffixText = if ($Suffix -gt 0) { "$Suffix" } else { '' }
    $room = $SamAccountNameMaxLength - $suffixText.Length
    $stem = if ($BaseSamAccountName.Length -gt $room) {
        $BaseSamAccountName.Substring(0, $room)
    }
    else {
        $BaseSamAccountName
    }
    return "$($stem.TrimEnd('.'))$suffixText"
}

# employeeID is compared with leading zeros stripped: J1 sends "190699" while
# AD may hold "000190699". Both forms are searched.
function Get-NormalizedEmployeeId {
    param([string]$EmployeeId)
    if ([string]::IsNullOrWhiteSpace($EmployeeId)) { return $null }
    $normalized = ($EmployeeId.Trim() -replace '^0+', '')
    if ([string]::IsNullOrWhiteSpace($normalized)) { return $null }
    return $normalized
}

function Get-EmployeeIdForms {
    param([string]$NormalizedId)
    $forms = @($NormalizedId)
    if ($NormalizedId -match '^\d+$') {
        $forms += ('{0:D9}' -f [int]$NormalizedId)
    }
    return ($forms | Select-Object -Unique)
}

# ---------------------------------------------------------------------------
# J1 LOOKUP  <<< partially unverified >>>
#
# Known-good (04-ProvisionJenzabar.ps1 writes them): AlternateContactMethod
# columns ID_NUM, AlternateContact, AlternateContactTypeDefAppID.
# NAME_MASTER (ID_NUM, NAME_MASTER_APPID, FIRST_NAME, LAST_NAME) is a strong
# assumption and resolves in J1PRD. TELEPHONE does NOT exist - the phone lookup
# below is a placeholder until the schema probe identifies the real table.
# ---------------------------------------------------------------------------

# Runs one read-only query. Tries Invoke-Sqlcmd first (the module the other
# scripts use) and falls back to System.Data.SqlClient, which needs no module.
# On adsync, Invoke-Sqlcmd throws FileNotFoundException for Azure.Core when
# called from inside a script, even though the identical call succeeds at the
# prompt, so the fallback is the path that actually runs.
function Invoke-J1Query {
    param([string]$Query)

    try {
        Import-Module SqlServer -ErrorAction SilentlyContinue
        $rows = @(Invoke-Sqlcmd -Query $Query -ServerInstance $serverName -Database $databaseName `
                -TrustServerCertificate -ErrorAction SilentlyContinue)
        if ($rows.Count -gt 0) { return $rows }
        # Zero rows is ambiguous: no match, or Invoke-Sqlcmd failed quietly.
        # Re-run directly - a genuine no-match still comes back empty.
        Write-Verbose "Invoke-Sqlcmd returned nothing; retrying via System.Data.SqlClient."
    }
    catch {
        Write-Verbose "Invoke-Sqlcmd failed ($($_.Exception.Message)); using System.Data.SqlClient."
    }

    return @(Invoke-J1QueryDirect -Query $Query)
}

function Invoke-J1QueryDirect {
    param([string]$Query)

    $connectionString = "Server=$serverName;Database=$databaseName;Integrated Security=True;Encrypt=True;TrustServerCertificate=True;Connect Timeout=15;Application Name=Alumni30Grace"
    $connection = New-Object System.Data.SqlClient.SqlConnection $connectionString
    try {
        $connection.Open()
        $command = $connection.CreateCommand()
        $command.CommandText = $Query
        $command.CommandTimeout = 0

        $adapter = New-Object System.Data.SqlClient.SqlDataAdapter $command
        $table = New-Object System.Data.DataTable
        [void]$adapter.Fill($table)

        return @($table.Rows | ForEach-Object {
                $values = @{}
                foreach ($column in $table.Columns) {
                    $values[$column.ColumnName] = [string]$_[($column.ColumnName)]
                }
                [PSCustomObject]$values
            })
    }
    finally {
        $connection.Dispose()
    }
}

# Schema confirmed against J1PRD (2026-12):
#   NAME_MASTER  ID_NUM int (the Jenzabar "ID #"), APPID int (the row key that
#                AlternateContactMethod.NameMasterAppID points at), FIRST_NAME,
#                LAST_NAME, EMAIL_ADDRESS varchar(60), MOBILE_PHONE numeric
#   AlternateContactMethod  NameMasterAppID, AlternateContact,
#                AlternateContactTypeDefAppID (-1 = email, 47,687 rows),
#                INSTITUTION_EMAIL, IsPreferred, NOTIFICATION_ENABLED
#   OKWU_Phone_View  ID_NUM, phonetype, phone  (fallback when MOBILE_PHONE is empty)
# TELEPHONE and NAME_MASTER_APPID do not exist.
#
# Two different keys, verified against Michael Huffman (ID_NUM 7347, APPID
# 135230): a person is looked up by ID_NUM, but the value 04 writes to
# AlternateContactMethod.NameMasterAppID is APPID. Joining on ID_NUM instead
# only works when the two numbers happen to collide.
function Get-J1User {
    param([string]$Id)

    # ID_NUM is int, so compare against the bare number.
    $idValue = [string][int](Get-NormalizedEmployeeId $Id)

    $query = @"
SELECT
    nm.ID_NUM   AS IdNumber,
    nm.APPID    AS NameMasterAppID,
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
WHERE nm.ID_NUM = $idValue
"@

    $rows = @(Invoke-J1Query -Query $query)

    $people = @()
    foreach ($row in $rows) {
        $people += [PSCustomObject]@{
            IdNumber        = ([string]$row.IdNumber).Trim()
            NameMasterAppID = ([string]$row.NameMasterAppID).Trim()
            GivenName       = ([string]$row.GivenName).Trim()
            Surname         = ([string]$row.Surname).Trim()
            PersonalEmail   = ([string]$row.PersonalEmail).Trim()
            MobilePhone     = ([string]$row.MobilePhone).Trim()
        }
    }

    return $people
}

# ---------------------------------------------------------------------------
# 1. Hard stop if an AD account already exists for this ID
#
# Runs before the J1 lookup on purpose: if AD already knows the person, there
# is nothing to create and no reason to query J1 at all.
# ---------------------------------------------------------------------------
Write-Host ""
Write-Host "=== Alumni 30Grace account creation ===" -ForegroundColor Cyan
Write-Host "ID#:    $IdNumber"

$normalizedId = Get-NormalizedEmployeeId $IdNumber
$idForms      = Get-EmployeeIdForms $normalizedId

$idMatches = @()
foreach ($form in $idForms) {
    $idMatches += @(Get-ADUser -Filter "employeeID -eq '$form'" -Properties employeeID, employeeNumber, DistinguishedName, Enabled, UserPrincipalName)
    $idMatches += @(Get-ADUser -Filter "employeeNumber -eq '$form'" -Properties employeeID, employeeNumber, DistinguishedName, Enabled, UserPrincipalName)
}
$idMatches = @($idMatches | Where-Object { $_ } | Sort-Object -Property DistinguishedName -Unique)

if ($idMatches.Count -gt 0) {
    # -Resume continues against the single existing account. Anything else stops:
    # this script creates accounts, it does not repair them.
    $canResume = $Resume -and $idMatches.Count -eq 1
    if (-not $canResume) {
        Write-Host ""
        Write-Host "STOP: an AD account already exists for ID# $IdNumber." -ForegroundColor Red
        $idMatches | Select-Object SamAccountName, Enabled, UserPrincipalName, DistinguishedName |
            Format-Table -AutoSize -Wrap | Out-String | Write-Host
        if ($idMatches.Count -gt 1) {
            Write-Host "$($idMatches.Count) accounts share this ID; resolve the duplicate manually." -ForegroundColor Yellow
        }
        else {
            Write-Host "This script only creates missing accounts. Use 05-ReAdmitAccounts.ps1 for a" -ForegroundColor Yellow
            Write-Host "returning student, or re-run with -Resume to finish the pipeline for this account." -ForegroundColor Yellow
        }
        try { Stop-Transcript } catch {}
        exit 2
    }
}

# ---------------------------------------------------------------------------
# 2. Resolve the person
# ---------------------------------------------------------------------------

if ($CsvPath) {
    Write-Host "Source: CSV $CsvPath"
    $row = @(Import-Csv -LiteralPath $CsvPath -Delimiter ',') | Select-Object -First 1
    if (-not $row) { throw "CSV $CsvPath is empty." }
    $person = [PSCustomObject]@{
        IdNumber        = "$($row.employeeID)".Trim()
        NameMasterAppID = "$($row.NameMasterAPPID)".Trim()
        GivenName       = "$($row.GivenName)".Trim()
        Surname         = "$($row.Surname)".Trim()
        PersonalEmail   = "$($row.PersonalEmail)".Trim()
        MobilePhone     = "$($row.MobilePhone)".Trim()
    }
}
else {
    Write-Host "Source: J1PRD on $serverName"
    $j1Rows = @(Get-J1User -Id $IdNumber)
    if ($j1Rows.Count -eq 0) {
        throw "No J1 row found for ID# $IdNumber. Check the ID, or verify the query's column names against the probe in the README, or supply -CsvPath."
    }
    if ($j1Rows.Count -gt 1) {
        $summary = ($j1Rows | ForEach-Object { "$($_.IdNumber)/$($_.NameMasterAppID)" }) -join ', '
        throw "ID# $IdNumber matched $($j1Rows.Count) J1 rows ($summary). Refusing to guess - resolve the duplicate in J1 first."
    }
    $row = $j1Rows[0]
    $person = [PSCustomObject]@{
        IdNumber        = "$($row.IdNumber)".Trim()
        NameMasterAppID = "$($row.NameMasterAppID)".Trim()
        GivenName       = "$($row.GivenName)".Trim()
        Surname         = "$($row.Surname)".Trim()
        PersonalEmail   = "$($row.PersonalEmail)".Trim()
        MobilePhone     = "$($row.MobilePhone)".Trim()
    }
}

if ([string]::IsNullOrWhiteSpace($person.GivenName) -or [string]::IsNullOrWhiteSpace($person.Surname)) {
    throw "J1 row for ID# $IdNumber has no usable first/last name. Refusing to create an account with an empty name."
}
if ([string]::IsNullOrWhiteSpace($person.NameMasterAppID)) {
    throw "J1 row for ID# $IdNumber has no NameMasterAPPID. 04-ProvisionJenzabar.ps1 needs it; refusing to create an account it cannot provision."
}

# Missing contact info is a warning, not a stop: 02/03 simply export nothing
# and the student self-registers MFA via SSPR.
if ([string]::IsNullOrWhiteSpace($person.PersonalEmail)) {
    Write-Warning "No personal email in J1 for ID# $IdNumber. 04 cannot send the welcome email and no authentication-email method will be created."
}
if ([string]::IsNullOrWhiteSpace($person.MobilePhone)) {
    Write-Warning "No mobile phone in J1 for ID# $IdNumber. No mobile authentication method will be created; the student self-registers MFA."
}


# ---------------------------------------------------------------------------
# Resume: creation already happened, so only the sync and 02/03/04 remain.
# ---------------------------------------------------------------------------
$created = $false
if ($Resume) {
    $resumeUser = $idMatches[0]
    $SamAccountName = $resumeUser.SamAccountName
    $UPN            = $resumeUser.UserPrincipalName
    $Name           = "$($person.GivenName) $($person.Surname)"
    $EmployeeNumber = $normalizedId
    $created        = $true

    $currentOU = $resumeUser.DistinguishedName -replace '^[^,]+,', ''
    Write-Host ""
    Write-Host "Resume: skipping creation, using the existing account." -ForegroundColor Yellow
    Write-Host "  Username : $SamAccountName"
    Write-Host "  UPN      : $UPN"
    Write-Host "  OU       : $currentOU"
    Write-Host "  Enabled  : $($resumeUser.Enabled)"
    Write-Host "  Groups   : $($Groups -join ', ')"
    if ($currentOU -ne $TargetOU) {
        Write-Warning "Account is not in $TargetOU. This script does not move it."
    }
    if (-not $resumeUser.Enabled) {
        Write-Warning "Account is disabled. This script does not enable it."
    }

    if (-not $WhatIfPreference) {
        $answer = Read-Host "Type YES to run the Entra sync and 02/03/04 for this account"
        if ($answer -cne 'YES') {
            Write-Host "Aborted by operator. Nothing was changed." -ForegroundColor Yellow
            try { Stop-Transcript } catch {}
            return
        }
    }
}

if (-not $Resume) {
    # ---------------------------------------------------------------------------
    # 3. Resolve the username (namesakes get a numbered suffix)
    # ---------------------------------------------------------------------------
    $BaseSamAccountName = Get-BaseSamAccountName -GivenName $person.GivenName -Surname $person.Surname
    $BaseName           = "$($person.GivenName) $($person.Surname)"
    $SamAccountName     = $BaseSamAccountName
    $Name               = $BaseName
    $suffix             = 0

    while ($true) {
        $candidate = Get-SamAccountNameCandidate -BaseSamAccountName $BaseSamAccountName -Suffix $suffix
        $candidateUpn = "$candidate@$UPNSuffix"
        $candidateName = if ($suffix -gt 0) { "$BaseName $suffix" } else { $BaseName }
        $cn = $candidateName -replace '([\\,+"<>;=])', '\$1'

        $taken = $false
        if (Get-ADUser -Filter "SamAccountName -eq '$candidate'" -ErrorAction SilentlyContinue) { $taken = $true }
        if (-not $taken -and (Get-ADUser -Filter "UserPrincipalName -eq '$candidateUpn'" -ErrorAction SilentlyContinue)) { $taken = $true }
        if (-not $taken) {
            try { Get-ADObject -Identity "CN=$cn,$TargetOU" -ErrorAction Stop | Out-Null; $taken = $true }
            catch { $taken = $false }
        }

        if (-not $taken) {
            $SamAccountName = $candidate
            $Name = $candidateName
            break
        }
        if ($suffix -ge 999) { throw "No available username found for $BaseSamAccountName after 999 suffixes." }
        $suffix++
    }

    if ($SamAccountName -ne $BaseSamAccountName) {
        Write-Warning "$BaseSamAccountName is already taken; this account will use $SamAccountName (namesake)."
    }

    $UPN = "$SamAccountName@$UPNSuffix"
    $EmployeeNumber = $normalizedId

    # ---------------------------------------------------------------------------
}

if (-not $Resume) {
    # 4. Show the plan and require an explicit confirmation
    # ---------------------------------------------------------------------------
    Write-Host ""
    Write-Host "--- Planned changes ---" -ForegroundColor Cyan
    Write-Host "  Name             : $Name"
    Write-Host "  Given / Surname  : $($person.GivenName) / $($person.Surname)"
    Write-Host "  J1 ID#           : $($person.IdNumber)  (NameMasterAPPID $($person.NameMasterAppID))"
    Write-Host "  Personal email   : $(if ($person.PersonalEmail) { $person.PersonalEmail } else { '<none>' })"
    Write-Host "  Mobile           : $(if ($person.MobilePhone) { $person.MobilePhone } else { '<none>' })"
    Write-Host "  Username         : $SamAccountName"
    Write-Host "  UPN / email      : $UPN"
    Write-Host "  OU               : $TargetOU"
    Write-Host "  Department       : $Department"
    Write-Host "  Groups           : $($Groups -join ', ')"
    Write-Host "  employeeID       : $($person.IdNumber)"
    Write-Host "  employeeNumber   : $EmployeeNumber"
    Write-Host "  Enabled          : yes, must change password at first logon"
    Write-Host "  Then             : delta sync -> 02 -> 03 -> 04$(if ($SkipPipeline) { ' (SKIPPED)' } else { '' })"
    Write-Host ""

    if (-not $WhatIfPreference) {
        $answer = Read-Host "Type YES to create this account"
        if ($answer -cne 'YES') {
            Write-Host "Aborted by operator. Nothing was changed." -ForegroundColor Yellow
            try { Stop-Transcript } catch {}
            return
        }
    }

    # ---------------------------------------------------------------------------
}

if (-not $Resume) {
    # 5. Create the account
    # ---------------------------------------------------------------------------
    $created = $false
    try {
        if ($PSCmdlet.ShouldProcess($SamAccountName, "Create AD account in $TargetOU")) {
            $userParams = @{
                GivenName             = $person.GivenName
                Surname               = $person.Surname
                Name                  = $Name
                DisplayName           = $BaseName
                SamAccountName        = $SamAccountName
                UserPrincipalName     = $UPN
                EmailAddress          = $UPN
                EmployeeID            = $person.IdNumber
                Department            = $Department
                Company               = 'Oklahoma Wesleyan University'
                Country               = 'US'
                Path                  = $TargetOU
                Enabled               = $true
                ChangePasswordAtLogon = $true
                AccountPassword       = (ConvertTo-SecureString $InitialPassword -AsPlainText -Force)
            }

            New-ADUser @userParams

            $customAttributes = @{}
            if (-not [string]::IsNullOrWhiteSpace($person.PersonalEmail)) {
                $customAttributes['extensionAttribute1'] = $person.PersonalEmail
            }
            if (-not [string]::IsNullOrWhiteSpace($person.MobilePhone)) {
                $customAttributes['extensionAttribute2'] = $person.MobilePhone
            }
            $customAttributes['employeeNumber'] = $EmployeeNumber
            Set-ADUser -Identity $SamAccountName -Replace $customAttributes

            foreach ($group in $Groups) {
                Add-ADGroupMember -Identity $group -Members $SamAccountName
            }

            Write-Host "Created $SamAccountName ($UPN) in $TargetOU" -ForegroundColor Green
            Write-Host "Attributes: $($customAttributes.Keys -join ', ')" -ForegroundColor Green
            Write-Host "Groups: $($Groups -join ', ')" -ForegroundColor Green
            $created = $true
        }
        else {
            Write-Host "WhatIf: would have created $SamAccountName ($UPN) in $TargetOU." -ForegroundColor Yellow
        }
    }
    catch {
        Write-Host "Account creation FAILED for $SamAccountName - $($_.Exception.Message)" -ForegroundColor Red
        try {
            Send-MailMessage -To 'support@okwu.edu' -From 'accounts@okwu.edu' `
                -Subject "Alumni 30Grace creation failed - $SamAccountName" `
                -Body "Failed to create $Name ($SamAccountName, ID# $IdNumber).`n`nError: $($_.Exception.Message)" `
                -SmtpServer $SmtpServer
        }
        catch { Write-Warning "Could not email support: $($_.Exception.Message)" }
        try { Stop-Transcript } catch {}
        exit 1
    }

}
else {
    $created = $true
}

if ($WhatIfPreference -or -not $created) {
    Write-Host "WhatIf: skipping sync and the 02/03/04 pipeline." -ForegroundColor Yellow
    try { Stop-Transcript } catch {}
    return
}

# ---------------------------------------------------------------------------
# 6. Handoff block (printed before the pipeline so it is never lost)
# ---------------------------------------------------------------------------
$handoff = @"

======================= HANDOFF =======================
  Username : $SamAccountName
  UPN      : $UPN
  OU       : $TargetOU
  Groups   : $($Groups -join ', ')
  ID#      : $($person.IdNumber)  (NameMasterAPPID $($person.NameMasterAppID))
  Personal : $(if ($person.PersonalEmail) { $person.PersonalEmail } else { '<none>' })

  The student sets their own password:
    1. https://my.okwu.edu  ->  Login  ->  Forgot Password
    2. Enter the username above
    3. Complete MFA self-registration (SMS or email)
=======================================================
"@
Write-Host $handoff -ForegroundColor Cyan

# ---------------------------------------------------------------------------
# 7. Sync to Entra and run 02 -> 03 -> 04 (same behaviour as the pipeline)
# ---------------------------------------------------------------------------
Start-Sleep -Seconds 5

try {
    Start-ADSyncSyncCycle -PolicyType delta -ErrorAction Stop
}
catch {
    Write-Warning "Start-ADSyncSyncCycle failed: $($_.Exception.Message)"
    Write-Warning "Continuing without the sync cycle - trigger a delta sync manually if needed."
}

# Wait up to 15 minutes for the new user to appear in Entra before 03 runs.
Write-Host "Waiting for AAD Connect to provision $UPN in Entra..." -ForegroundColor Cyan
$graphConnected = $false
try {
    Import-Module Microsoft.Graph.Authentication -RequiredVersion 2.33.0 -Force -ErrorAction Stop

    $pollClientId   = 'e5ec9711-41fb-494a-86d8-2bdf70859e8c'
    $pollTenantId   = '3ec35b81-463a-4801-864c-fedf6e44de2e'
    $pollThumbprint = 'a668ab98819e1be444d7d486029e4d4ad6cdb20c'

    $cert = Get-ChildItem -Path Cert:\CurrentUser\My -ErrorAction SilentlyContinue |
        Where-Object { $_.Thumbprint -eq $pollThumbprint }
    if (-not $cert) {
        $cert = Get-ChildItem -Path Cert:\LocalMachine\My -ErrorAction SilentlyContinue |
            Where-Object { $_.Thumbprint -eq $pollThumbprint }
    }

    if (-not $cert) {
        Write-Warning "Entra polling certificate not found; skipping the sync wait."
    }
    else {
        Connect-MgGraph -ClientId $pollClientId -TenantId $pollTenantId -CertificateThumbprint $pollThumbprint -NoWelcome -ContextScope Process -ErrorAction Stop | Out-Null
        $graphConnected = $true

        $deadline = (Get-Date).AddMinutes(15)
        $seen = $false
        while (-not $seen -and (Get-Date) -lt $deadline) {
            $encoded = [uri]::EscapeDataString($UPN)
            try {
                Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/users/${encoded}?`$select=id" -ErrorAction Stop | Out-Null
                $seen = $true
                Write-Host "Provisioned: $UPN" -ForegroundColor Green
            }
            catch {
                $statusCode = $null
                if ($_.Exception.Response) { $statusCode = [int]$_.Exception.Response.StatusCode }
                Write-Host "Not in Entra yet (HTTP $statusCode); retrying in 10s..." -ForegroundColor Yellow
                Start-Sleep -Seconds 10
            }
        }

        if (-not $seen) {
            Write-Warning "Timed out waiting for $UPN to sync to Entra. Check AAD Connect sync errors; 03 will skip this user."
        }
    }
}
catch {
    Write-Warning "Entra sync-wait failed ($($_.Exception.Message)); continuing anyway."
}
finally {
    # Only sign out if a session was actually established. Calling
    # Disconnect-MgGraph without one throws, and with ErrorActionPreference=Stop
    # that used to abort the script before 02/03/04 ran.
    if ($graphConnected -and (Get-Command Disconnect-MgGraph -ErrorAction SilentlyContinue)) {
        try { Disconnect-MgGraph -ErrorAction Stop | Out-Null }
        catch { Write-Verbose "Disconnect-MgGraph: $($_.Exception.Message)" }
    }
}

if ($SkipPipeline) {
    Write-Host "SkipPipeline set: stopping after account creation. Run 02/03/04 manually." -ForegroundColor Yellow
    try { Stop-Transcript } catch {}
    return
}

cd C:\Account_Creation
$stageFailures = @()

# One-row CSV for 02/03/04, kept for audit.
$PipelineCsv = "C:\Account_Creation\Alumni30Grace_${normalizedId}_$time.csv"
[PSCustomObject]@{
    GivenName       = $person.GivenName
    Surname         = $person.Surname
    employeeID      = $person.IdNumber
    PersonalEmail   = $person.PersonalEmail
    MobilePhone     = $person.MobilePhone
    NameMasterAPPID = $person.NameMasterAppID
    Department      = $Department
} | Export-Csv -LiteralPath $PipelineCsv -NoTypeInformation -Encoding UTF8

$PhoneCsv = 'C:\Account_Creation\EntraMethods.csv'
Remove-Item -LiteralPath $PhoneCsv -ErrorAction SilentlyContinue

Write-Host "`n#-#-# 02-SyncPhoneAttribute.ps1 #-#-#" -ForegroundColor Cyan
try { .\02-SyncPhoneAttribute.ps1 -HoursBack 1 -CsvExportPath $PhoneCsv }
catch { Write-Warning "02-SyncPhoneAttribute.ps1 failed: $($_.Exception.Message)"; $stageFailures += '02' }

if ((Test-Path -LiteralPath $PhoneCsv) -and @(Import-Csv -LiteralPath $PhoneCsv).Count -gt 0) {
    Write-Host "`n#-#-# 03-ImportEntraMethods.ps1 #-#-#" -ForegroundColor Cyan
    try { .\03-ImportEntraMethods.ps1 -CsvPath $PhoneCsv -Apply -Confirm:$false }
    catch { Write-Warning "03-ImportEntraMethods.ps1 failed: $($_.Exception.Message)"; $stageFailures += '03' }
}
else {
    Write-Host "No phone/email methods to import (02 exported no rows)." -ForegroundColor Yellow
}

Write-Host "`n#-#-# 04-ProvisionJenzabar.ps1 #-#-#" -ForegroundColor Cyan
try { .\04-ProvisionJenzabar.ps1 -CsvPath $PipelineCsv }
catch { Write-Warning "04-ProvisionJenzabar.ps1 failed: $($_.Exception.Message)"; $stageFailures += '04' }

Write-Host ""
if ($stageFailures.Count -gt 0) {
    Write-Warning "Pipeline stage(s) failed: $($stageFailures -join ', '). The AD account exists; re-run the failed stage manually. Review the transcript above."
}
else {
    Write-Host "Done. $SamAccountName created and provisioned through 04." -ForegroundColor Green
}
Write-Host $handoff -ForegroundColor Cyan

cd C:\Account_Creation
try { Stop-Transcript } catch { Write-Warning "Could not stop transcript: $($_.Exception.Message)" }
