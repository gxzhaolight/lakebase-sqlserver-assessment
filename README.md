# Lakebase pre-migration assessment for SQL Server

A read-only PowerShell script that collects SQL Server / Azure SQL **metadata** so the effort of migrating to Databricks Lakebase (PostgreSQL) can be assessed: sizing, T-SQL constructs, data types, collations, cross-database references, jobs and workload shape.

## What it does and doesn't touch
- Runs only `SELECT` statements against catalog views (`sys.*`), dynamic management views (`sys.dm_*`) and msdb history. No DDL, no DML, no DBCC, and nothing is changed on the server.
- Never copies stored-procedure, function, view or trigger source text, query text, password hashes or linked-server connection strings. Code constructs are **counted**, not copied.
- Size estimate: by default it samples up to 200,000 rows per table to measure average column widths. Only per-table averages leave the server. Turn this off with `-NoSizeEstimate`.

## Requirements
- Windows PowerShell 5.1 or PowerShell 7+ (Windows, Linux or macOS). Nothing to install.
- A login with `VIEW SERVER STATE`, `VIEW ANY DEFINITION` and `CONNECT` on the databases to assess. Run `-Help` for the exact grants. Missing permissions don't stop the run; that check is just marked "not collected".

## Run it
```powershell
# Windows login, all user databases on the instance
.\lakebase_sqlserver_assessment.ps1 -Server "myserver" -IntegratedSecurity

# SQL login (the password is prompted for, never typed on the command line)
.\lakebase_sqlserver_assessment.ps1 -Server "myserver,1433" -Credential (Get-Credential)

# Azure SQL Database with a Microsoft Entra ID token, one database
$env:MSSQL_ACCESS_TOKEN = (az account get-access-token --resource https://database.windows.net/ --query accessToken -o tsv)
.\lakebase_sqlserver_assessment.ps1 -Server "myserver.database.windows.net" -Database "mydb" -DbType azure-sql-database

# Only some databases, and skip the size sampling
.\lakebase_sqlserver_assessment.ps1 -Server "myserver" -IntegratedSecurity -IncludeDatabases "db1,db2" -NoSizeEstimate
```
Full options: `.\lakebase_sqlserver_assessment.ps1 -Help`

## After the run
1. The script creates a ZIP in the current directory (or `-OutputDir`).
2. Open it first if you like; it's plain CSV/JSON metadata.
3. Send the ZIP to your Databricks Solutions Architect. We review it with you and turn it into a feasibility report (sizing, complexity, effort).

See the usage guide your Databricks team shared for the full walk-through.
