# OKWU Student Account Creation

PowerShell pipeline that turns the student feed into working OKWU accounts: Active Directory, Entra ID authentication methods, and Jenzabar One access.

## Where it lives

- **Runs on:** the `adsync` server at `C:\Account_Creation`
- **Source:** `https://github.com/Amras2322/okwu-account-creation`
- **Logs:** `C:\Account_Creation\Logs` (transcripts older than 60 days are deleted by the pipeline)
- **Inputs/outputs:** CSV files in `C:\Account_Creation` (see below)

Deploy by copying the scripts to `C:\Account_Creation` on `adsync`. `01-CreateStudentAccounts.ps1` is run by the hourly scheduled task.

## What it does

```
NewStudentsAccounts-auto.csv
        |
        v
01-CreateStudentAccounts.ps1   Create AD accounts, OUs, groups, attributes
        |                      Run AAD Connect delta sync, wait for Entra
        v
02-SyncPhoneAttribute.ps1      Normalize phones -> EntraMethods.csv
        |
        v
03-ImportEntraMethods.ps1      Add/update/remove Entra phone & email methods
        |
        v
04-ProvisionJenzabar.ps1       Provision Jenzabar SQL rows, email the student
```

### 01 - Create student accounts

Reads `NewStudentsAccounts-auto.csv`, creates enabled AD accounts and places them in the OU for their department (Traditional, Concurrent, AGS/GPS, NonDegree, Online, Cross Training, Alumni). Sets `extensionAttribute1` (personal email), `extensionAttribute2` (raw mobile), and `employeeNumber` (for PaperCut), and adds the department security group plus `StudentGroup`.

Identity is `employeeID`, not name. If the ID already has an account, no duplicate is created. If the base `First.Last` username belongs to a different student, a number is appended (`First.Last1`, `First.Last2`, ...). Ambiguous rows are skipped and reported in the transcript. After creating accounts, it runs an AAD Connect delta sync and waits up to 15 minutes for the new users to appear in Entra.

A username may not exceed 20 characters (AD's `sAMAccountName` limit) and may not contain spaces or characters a UPN rejects. When `First.Last` is too long, the username falls back to the first first name and the first last name: `Christian Sanchez Phillips` becomes `Christian.Sanchez`, while `Christian SanchezPhillips` (one word, still 25 characters) becomes `Christian.SanchezPhi`. Under the limit nothing is dropped, only invalid characters are removed (`Mary Ann Smith` -> `MaryAnn.Smith`). Numbered namesake suffixes share the same 20 characters, so `Christian.SanchezPhi` + 1 is `Christian.SanchezPh1`. Rows that fail to create are emailed to support from stage 01, with the AD error, instead of surfacing later as "User does not exist in AD".

### 02 - Sync phone and email attributes

Delta job (default: users changed in the last hour; use `-FullSync` for everything). Normalizes `extensionAttribute2` to `+1 XXXXXXXXXX` in `extensionAttribute10`, exports phone numbers and personal emails to `EntraMethods.csv`, and emails support about malformed numbers. A blank `extensionAttribute2` intentionally clears the exported phone.

### 03 - Import Entra authentication methods

Reads `EntraMethods.csv` and adds, updates, or removes mobile-phone and authentication-email methods in Entra ID. Runs in preview mode unless `-Apply` is passed; the pipeline always passes `-Apply`. Uses certificate app-only auth when available, otherwise delegated sign-in.

### 04 - Provision Jenzabar

Matches each student to their AD account by `employeeID`, then inserts the OKWU email into Jenzabar's `AlternateContactMethod`, `TW_WEB_SECURITY`, and `TW_GRP_MEMBERSHIP` tables (with retries). Sends the "MyOKWU Login created" welcome email to the student's personal address. Missing, duplicate, or alumni-only accounts are reported to support.

### 05 - Re-admit returning students

Separate script for `NewStudentsAccounts-ReAdmit.csv`, not part of the hourly run. It re-enables the existing account, moves it to the correct department OU, refreshes attributes, reconciles the managed student groups, then runs `02` -> `03` -> `04` against the readmit CSV. Passwords are never changed; students use the MyOKWU forgot-password flow. Use `-WhatIf` for a dry run.

## Files

| File | Purpose |
| --- | --- |
| `01-CreateStudentAccounts.ps1` | Create AD accounts and orchestrate the pipeline |
| `02-SyncPhoneAttribute.ps1` | Normalize phone attributes and export Entra methods CSV |
| `03-ImportEntraMethods.ps1` | Write phone/email authentication methods to Entra ID |
| `04-ProvisionJenzabar.ps1` | Provision Jenzabar SQL and send the welcome email |
| `05-ReAdmitAccounts.ps1` | Reactivate returning students and run the pipeline |
| `Alumni30Grace.ps1` | One-off creator for J1-only alumni who need transcript access |

Usernames in `01`, `04`, `05`, and `Alumni30Grace` are built by the same three helpers (`Get-NamePart`, `Get-BaseSamAccountName`, `Get-SamAccountNameCandidate`). The block is duplicated in each script on purpose: the scripts are deployed by copying them to `C:\Account_Creation`, so there is no shared module to import. Keep the four copies identical when changing the convention.
| `NewStudentsAccounts-auto.csv` | New student feed (not in git) |
| `NewStudentsAccounts-ReAdmit.csv` | Readmit feed (not in git) |
| `EntraMethods.csv` | Generated handoff between 02 and 03 |
| `Logs/` | Transcripts (not in git) |

## Running manually

Run from `C:\Account_Creation` in an elevated PowerShell session on `adsync`:

```powershell
# Normal pipeline (creates accounts and runs 02-04)
.\01-CreateStudentAccounts.ps1

# Readmit dry run, then a real run
.\05-ReAdmitAccounts.ps1 -WhatIf
.\05-ReAdmitAccounts.ps1

# Phone/email only
.\02-SyncPhoneAttribute.ps1 -HoursBack 1 -WhatIf
.\03-ImportEntraMethods.ps1 -CsvPath .\EntraMethods.csv          # preview
.\03-ImportEntraMethods.ps1 -CsvPath .\EntraMethods.csv -Apply   # commit
```

### Alumni 30Grace (transcript requests)

A small number of alumni need a transcript but exist only in Jenzabar One - never in AD or Entra. `Alumni30Grace.ps1` is a manual, one-person-at-a-time script for them. It is **not** part of the hourly run.

Run on `adsync` in an elevated session:

```powershell
.\Alumni30Grace.ps1 -IdNumber 190699 -WhatIf
.\Alumni30Grace.ps1 -IdNumber 190699
```

It looks the person up in `J1PRD` by ID#, **hard stops** if AD already has an account for that `employeeID`/`employeeNumber` (that is a returning student - use `05`), prints the full plan, and requires a typed `YES`.

If the account was created but the run died before `02/03/04` (for example the Entra sync or the Graph certificate failed), finish it with `-Resume` - it skips creation and re-runs only the sync and pipeline:

```powershell
.\Alumni30Grace.ps1 -IdNumber 7347 -Resume
```

**Run it elevated.** `Start-ADSyncSyncCycle` fails with `80070005` and the Graph certificate fails with `Keyset does not exist` unless the session has the Administrators group in its token; both work from an elevated session on `adsync`. It then creates the account in `OU=Alumni 30Grace,DC=okwu,DC=edu` with `Department=Alumni`, `StudentGroup` and `StudentWireless` - the baseline every current 30Grace member shares - and hands off to `02 -> 03 -> 04` exactly like the pipeline. Missing personal email or mobile is a warning, not a stop: MFA is self-registered through SSPR.

`04` provisions these users normally: its alumni block only matches `OU=Alumni-WebAccessOnly,OU=Alumni`, and 30Grace is a top-level OU. When J1 has no personal email on record (the only contact is the new OKWU address, `INSTITUTION_EMAIL='Y'`), `04` now skips the welcome email instead of throwing after the SQL inserts succeed.

The J1 lookup uses `Invoke-Sqlcmd` with the minimal parameter set (`-Query`, `-ServerInstance`, `-Database`, `-TrustServerCertificate`). On `adsync`, adding `-QueryTimeout 0 -SuppressProviderContextWarning -OutputSqlErrors $true` to SqlServer 22.3.0 throws `FileNotFoundException: Azure.Core, Version=1.35.0.0`, so this script does not use them. If `Invoke-Sqlcmd` still fails it falls back to `System.Data.SqlClient` for that one query and says so.

### Verifying the J1 query

The J1PRD schema is confirmed (probed 2026-12):

| Field | Source |
| --- | --- |
| `GivenName` / `Surname` | `NAME_MASTER.FIRST_NAME` / `LAST_NAME` |
| `NameMasterAppID` | `NAME_MASTER.APPID` (int) - the key `AlternateContactMethod.NameMasterAppID` joins on. The Jenzabar "ID #" is `ID_NUM`; they are different numbers (Michael Huffman: `ID_NUM` 7347, `APPID` 135230). There is no `NAME_MASTER_APPID` |
| `PersonalEmail` | `AlternateContactMethod` type `-1` where `INSTITUTION_EMAIL <> 'Y'` and not an `okwu.edu`/`okwustudents.edu` address, else `NAME_MASTER.EMAIL_ADDRESS` if non-institutional |
| `MobilePhone` | `NAME_MASTER.MOBILE_PHONE`, else `OKWU_Phone_View.phone` |

`ID_NUM` and `APPID` are `int`, so the zero-padding the AD lookups need is irrelevant here. Compare with a bare integer (`= 7347`).

To check a real person end to end, run the probe - its last section executes the exact query the script runs:

```powershell
.\Probe-J1Schema.ps1 -IdNumber <real-id>
```

It uses `System.Data.SqlClient` directly, because `Invoke-Sqlcmd` throws `FileNotFoundException: Azure.Core, Version=1.35.0.0` when called from inside a script on `adsync` (the same call works at the prompt).

`-CsvPath` still accepts a one-row CSV with the feed headers (`GivenName, Surname, employeeID, PersonalEmail, MobilePhone, NameMasterAPPID`) and skips the J1 lookup entirely.

## Requirements

- Windows PowerShell 5.1, `ActiveDirectory` and `SqlServer` modules, `PSFramework`, and `Microsoft.Graph.Authentication` 2.33.0
- Access to the `okwu.edu` domain and the `jzowo-sql1.owo.jaas` SQL server
- Entra app registration with `UserAuthenticationMethod.ReadWrite.All` and its certificate installed on `adsync`
- SMTP relay at `10.0.5.16` for support notifications and student welcome emails

## Notes

- Scripts contain environment-specific values (tenant/client IDs, certificate thumbprint, SMTP host, initial password). Treat the repo as internal and rotate these values if they change.
- All stages log to `Logs\`. Stage failures are caught so later stages still run; check the transcript and support emails after a failed run.
