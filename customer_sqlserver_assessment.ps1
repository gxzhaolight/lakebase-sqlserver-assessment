#Requires -Version 5.1
<#
==============================================================================
 Lakebase Pre-Migration Data Collector — SQL Server edition  v1.2
 Step 1 of 2 — runs on the CUSTOMER side
==============================================================================
PURPOSE
  Collect SQL Server metadata needed to assess migration effort to Databricks
  Lakebase (PostgreSQL). This script only READS system catalog views and
  dynamic management views. It never modifies your databases, never reads
  row-level application data, and never collects password hashes, connection
  strings of linked servers, query text, or the source text of stored
  procedures, functions, views and triggers.

WHY THIS IS DIFFERENT FROM THE POSTGRES COLLECTOR
  Lakebase *is* PostgreSQL, so a Postgres source is a near-identity move.
  SQL Server is a heterogeneous migration: a different SQL dialect (T-SQL),
  type system, collation model and feature set. This collector focuses on the
  *conversion-effort* and *behaviour-change* signals: T-SQL constructs in code
  objects (counted, never copied), case-insensitive collations, types without a
  PostgreSQL equivalent, edition-only features, cross-database references,
  SQL Agent jobs, CLR, Service Broker, replication, and the workload shape.

SCOPE
  Most SQL Server catalog views are PER-DATABASE: a connection sees the
  objects of the database it is connected to. The script therefore enumerates
  the user databases on the instance and connects to each in turn. On Azure
  SQL Database (one database per logical connection) it collects the database
  you connect to, or each database listed with -IncludeDatabases.

BUNDLE LAYOUT
  <bundle>/                     instance-wide data (version, configuration,
                                databases, logins, jobs, workload counters...)
  <bundle>/databases/<dbname>/  per-database data (tables, columns, indexes,
                                code object metadata, dependencies...)

WHAT TO DO AFTER RUNNING
  1. A ZIP file is created in the current directory.
  2. Upload it to the Lakebase Toolkit (Assessments > Upload) or send it to
     your Databricks Solution Architect.

READ-ONLY GUARANTEE
  Every statement is a SELECT against catalog views (sys.*), dynamic
  management views (sys.dm_*) or msdb history tables. The script issues no
  DDL, no DML, no DBCC and no SET on the server. Row data is never read.

REQUIREMENTS
  - Windows PowerShell 5.1 or PowerShell 7+ (Windows, Linux or macOS). The
    SQL client (System.Data.SqlClient) ships with .NET; nothing to install.
  - A login with VIEW SERVER STATE, VIEW ANY DEFINITION and CONNECT on the
    databases to assess (see -Help for the exact grants). Missing permissions
    degrade gracefully: the affected file is replaced by an ERROR stub and the
    report marks that check "not collected".

SOURCES
  SQL Server catalog views reference:
    https://learn.microsoft.com/sql/relational-databases/system-catalog-views/
  Dynamic management views reference:
    https://learn.microsoft.com/sql/relational-databases/system-dynamic-management-views/
  Edition-only feature detection follows sys.dm_db_persisted_sku_features and
  the approach of sp_Blitz (First Responder Kit, MIT License).
==============================================================================
#>
[CmdletBinding()]
param(
    # Server name, "host,port" or "host\instance". Optional with -ConnectionString.
    [string]$Server = "",
    # TCP port (default 1433 when -Server has no port or instance).
    [int]$Port = 0,
    # Database to connect to first (default master; on Azure SQL Database the
    # database to assess).
    [string]$Database = "",
    # SQL login name. The password comes from -Credential or the MSSQL_PWD
    # environment variable, never from the command line.
    [string]$User = "",
    # A PSCredential (for example from Get-Credential). Takes precedence over -User.
    [System.Management.Automation.PSCredential]$Credential = $null,
    # Use the Windows identity running the script (Windows only).
    [switch]$IntegratedSecurity,
    # A Microsoft Entra ID access token for Azure SQL (or MSSQL_ACCESS_TOKEN env):
    #   az account get-access-token --resource https://database.windows.net/ --query accessToken -o tsv
    [string]$AccessToken = "",
    # Raw ADO.NET connection string. Anything in it is visible in the process
    # list while the script starts; prefer the options above for the password.
    [string]$ConnectionString = "",
    # Do not encrypt the connection (default: encrypt).
    [switch]$NoEncrypt,
    # Accept the server certificate without validation (self-signed servers).
    [switch]$TrustServerCertificate,
    # Comma-separated allow-list of databases; empty means every user database.
    [string]$IncludeDatabases = "",
    # Comma-separated deny-list of databases.
    [string]$ExcludeDatabases = "",
    # Source platform hint for the reviewer; does not change what is collected:
    # on-prem | azure-sql-database | azure-sql-mi | aws-rds-sqlserver |
    # gcp-cloudsql-sqlserver | generic
    [string]$DbType = "generic",
    # Directory in which the bundle folder and ZIP are created (default: current).
    [string]$OutputDir = ".",
    # Skip the PostgreSQL size estimate. By default the collector samples up to
    # 200,000 rows per table (TABLESAMPLE, read uncommitted) to measure average column
    # byte widths; only per-table averages and the derived sizes leave the server.
    [switch]$NoSizeEstimate,
    [switch]$Help
)

Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'

$Script:ScriptVersion = "1.2"
$Script:BundlePrefix = "sqlserver_assessment"
$Script:SystemDatabases = @('master', 'model', 'msdb', 'tempdb', 'rdsadmin', 'SSISDB',
    'DWConfiguration', 'DWDiagnostics', 'DWQueue', 'ReportServer', 'ReportServerTempDB')
# Schemas that are never user content (fixed database roles own a schema of the same name).
$Script:SystemSchemasSql = "('sys','INFORMATION_SCHEMA','guest','db_owner','db_accessadmin'," +
    "'db_securityadmin','db_ddladmin','db_backupoperator','db_datareader','db_datawriter'," +
    "'db_denydatareader','db_denydatawriter')"
$Script:QueryTimeoutSeconds = 300
# The size estimate samples every table of a database in one batch; give it longer.
$Script:EstimateTimeoutSeconds = 1800
$Script:EstimateSampleRows = 200000

# ── Console output ────────────────────────────────────────────────────────────
function Write-Step($text) { Write-Host "▸ $text" }
function Write-Ok($text)   { Write-Host "  ✓ $text" -ForegroundColor Green }
function Write-Skip($text, $cause = "see error.log") {
    $word = ($cause -split ' ')[0] -replace '_', ' '
    Write-Host "  – $text (skipped — $word)" -ForegroundColor Yellow
}
function Write-Fail($text) { Write-Host "  ✗ $text" -ForegroundColor Red }

# ── Usage ─────────────────────────────────────────────────────────────────────
function Show-Usage {
@'
Lakebase Pre-Migration Data Collector (SQL Server) — Usage & Connection Guide
============================================================================

USAGE
  $env:MSSQL_PWD = 'secret'
  .\customer_sqlserver_assessment.ps1 -Server HOST[,PORT] -User LOGIN [OPTIONS]
  .\customer_sqlserver_assessment.ps1 -Server HOST -Credential (Get-Credential) [OPTIONS]
  .\customer_sqlserver_assessment.ps1 -Server HOST -IntegratedSecurity [OPTIONS]      # Windows auth
  .\customer_sqlserver_assessment.ps1 -Server HOST.database.windows.net -Database DB -AccessToken TOKEN
  .\customer_sqlserver_assessment.ps1 -ConnectionString "Server=...;..."            # advanced

  On Linux/macOS run with pwsh:  pwsh ./customer_sqlserver_assessment.ps1 -Server ...

CONNECTION
  -Server HOST            Host name or IP; "host,1433" or "host\INSTANCE" also work.
  -Port N                 TCP port (default 1433).
  -Database NAME          First database to connect to (default: master). Required on
                          Azure SQL Database, where it is the database assessed.
  -NoEncrypt              Plain connection (default: encrypted). Needed for some
                          older or misconfigured servers.
  -TrustServerCertificate Accept a self-signed server certificate.

AUTHENTICATION (pick one)
  -User LOGIN             SQL login. Password from MSSQL_PWD or -Credential.
  -Credential CRED        A PSCredential, e.g. -Credential (Get-Credential assessor)
  -IntegratedSecurity     Windows authentication (the account running the script).
  -AccessToken TOKEN      Microsoft Entra ID token for Azure SQL, or set
                          MSSQL_ACCESS_TOKEN. Obtain one with:
                          az account get-access-token --resource https://database.windows.net/ --query accessToken -o tsv

DATABASE SELECTION
  -IncludeDatabases "a,b" Only these databases.
  -ExcludeDatabases "x,y" Skip these databases.
  System databases (master, model, msdb, tempdb, rdsadmin, SSISDB, ...) are never assessed.

OTHER
  -DbType TYPE            Source platform for your Databricks SA: on-prem |
                          azure-sql-database | azure-sql-mi | aws-rds-sqlserver |
                          gcp-cloudsql-sqlserver | generic (default). Does not change
                          what is collected.
  -OutputDir PATH         Where to write the bundle (default: current directory).
  -NoSizeEstimate         Skip the PostgreSQL size estimate. By default the collector
                          samples up to 200,000 rows per table (TABLESAMPLE, read
                          uncommitted) to measure average column byte widths. Only
                          per-table averages and the derived sizes leave the server,
                          never a value. Needs SELECT on the tables (db_datareader)
                          and SQL Server 2019 or later, or Azure SQL.
  -Help                   This message.

PASSWORD — never on the command line
  Command-line arguments are visible to other users (Task Manager, ps) and land in
  shell history, so this script has no -Password parameter. Use ONE of:
  1. Environment variable, for the current session only:
       $env:MSSQL_PWD = 'your_password'           (PowerShell)
       export MSSQL_PWD='your_password'           (Linux or macOS shell)
  2. Secure prompt: -Credential (Get-Credential assessor), or pass -User assessor
     without MSSQL_PWD and the script prompts for the password.
  3. Windows authentication: -IntegratedSecurity (no password at all).
  4. Microsoft Entra ID (Azure SQL): -AccessToken TOKEN, or set MSSQL_ACCESS_TOKEN.
  A password written inside a -ConnectionString is accepted but visible in the
  process list while the script starts. Prefer one of the options above.

MINIMUM PERMISSIONS (ask your DBA if you cannot use an administrator login)
  USE master;
  CREATE LOGIN assessor WITH PASSWORD = '...';
  GRANT VIEW SERVER STATE TO assessor;        -- DMVs: workload counters, sessions, waits
  GRANT VIEW ANY DEFINITION TO assessor;      -- object metadata in every database
  GRANT VIEW ANY DATABASE TO assessor;
  -- In each database to assess (also lets the collector connect):
  USE <db>; CREATE USER assessor FOR LOGIN assessor;
  -- For the PostgreSQL size estimate (row sampling; skip with -NoSizeEstimate):
  ALTER ROLE db_datareader ADD MEMBER assessor;
  -- Optional, for SQL Agent job inventory and backup history:
  USE msdb; CREATE USER assessor FOR LOGIN assessor;
  ALTER ROLE SQLAgentReaderRole ADD MEMBER assessor;
  -- On Azure SQL Managed Instance the role is not enough; grant the tables directly:
  GRANT SELECT ON msdb.dbo.sysjobs TO assessor;         GRANT SELECT ON msdb.dbo.sysjobsteps TO assessor;
  GRANT SELECT ON msdb.dbo.sysjobschedules TO assessor; GRANT SELECT ON msdb.dbo.sysschedules TO assessor;
  GRANT SELECT ON msdb.dbo.sysjobhistory TO assessor;   GRANT SELECT ON msdb.dbo.syscategories TO assessor;
  Azure SQL Database: a database user with VIEW DATABASE STATE and VIEW DEFINITION,
  created in the database you assess. Everything degrades gracefully: a file the login
  cannot produce becomes an ERROR stub and its check reads "not collected".
  Row-level security and dynamic data masking: the size estimate samples rows as the
  login sees them. Tables whose rows are hidden or whose columns are masked fall back to
  SQL Server's own row size, with a note; an RLS exemption or UNMASK gives measured widths.

================================================================
 CONNECTION EXAMPLES BY DATABASE TYPE
================================================================

1. SQL SERVER ON WINDOWS (on-prem or VM), Windows authentication
   .\customer_sqlserver_assessment.ps1 -Server SQLPROD01 -IntegratedSecurity -DbType on-prem

2. SQL SERVER WITH A SQL LOGIN, self-signed certificate
   $env:MSSQL_PWD = 'your_password'
   .\customer_sqlserver_assessment.ps1 -Server 10.0.0.12,1433 -User assessor -TrustServerCertificate -DbType on-prem

3. AZURE SQL DATABASE (one database per connection)
   $env:MSSQL_PWD = 'your_password'
   .\customer_sqlserver_assessment.ps1 -Server myserver.database.windows.net -Database SalesDb -User assessor -DbType azure-sql-database
   Several databases on the same logical server, one connection each:
   ... -Database SalesDb -IncludeDatabases "SalesDb,Billing" -User assessor -DbType azure-sql-database
   Microsoft Entra ID instead of a SQL login:
   $env:MSSQL_ACCESS_TOKEN = (az account get-access-token --resource https://database.windows.net/ --query accessToken -o tsv)
   .\customer_sqlserver_assessment.ps1 -Server myserver.database.windows.net -Database SalesDb -DbType azure-sql-database
   Note: allow your IP under Networking > Firewall rules in the Azure Portal. A paused
   serverless database resumes on the first connection; the script retries while it does.

4. AZURE SQL MANAGED INSTANCE
   .\customer_sqlserver_assessment.ps1 -Server mi-name.public.xxxx.database.windows.net,3342 -User assessor -DbType azure-sql-mi
   Note: the public endpoint must be enabled and the subnet's NSG must allow TCP 3342
   inbound from your IP; from inside the VNet use the private name on port 1433.
   In a failover group run against the primary (the listener name).

5. AMAZON RDS FOR SQL SERVER
   .\customer_sqlserver_assessment.ps1 -Server mydb.xxxx.us-east-1.rds.amazonaws.com -User admin -DbType aws-rds-sqlserver
   Note: your IP must be allowed in the RDS Security Group (TCP 1433).

6. GOOGLE CLOUD SQL FOR SQL SERVER (through the Cloud SQL Auth Proxy)
   ./cloud-sql-proxy --port=1434 project:region:instance &
   pwsh ./customer_sqlserver_assessment.ps1 -Server 127.0.0.1,1434 -User sqlserver -DbType gcp-cloudsql-sqlserver -NoEncrypt
'@
}

# ── CSV writer ────────────────────────────────────────────────────────────────
# RFC-4180, UTF-8 without BOM, every field quoted, embedded quotes doubled, SQL NULL
# as an empty field. Values are rendered culture-invariantly: bit -> 1/0, dates ->
# ISO 8601, numbers with a '.' decimal separator, binary -> 0x hex.
function Format-CsvValue($value) {
    if ($null -eq $value -or $value -is [System.DBNull]) { return '' }
    if ($value -is [bool]) { if ($value) { return '1' } else { return '0' } }
    if ($value -is [datetime]) { return $value.ToString('yyyy-MM-ddTHH:mm:ss.fff', [cultureinfo]::InvariantCulture) }
    if ($value -is [System.DateTimeOffset]) { return $value.ToString('yyyy-MM-ddTHH:mm:ss.fffzzz', [cultureinfo]::InvariantCulture) }
    if ($value -is [byte[]]) { return '0x' + [System.BitConverter]::ToString($value).Replace('-', '') }
    if ($value -is [System.IFormattable]) { return $value.ToString($null, [cultureinfo]::InvariantCulture) }
    return [string]$value
}

function ConvertTo-CsvText([System.Data.DataTable]$table) {
    $sb = New-Object System.Text.StringBuilder
    $columns = @($table.Columns | ForEach-Object { $_.ColumnName })
    [void]$sb.AppendLine(($columns | ForEach-Object { '"' + $_.Replace('"', '""') + '"' }) -join ',')
    foreach ($row in $table.Rows) {
        $fields = foreach ($c in $columns) { '"' + (Format-CsvValue $row[$c]).Replace('"', '""') + '"' }
        [void]$sb.AppendLine($fields -join ',')
    }
    return $sb.ToString()
}

$Script:Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
function Write-TextFile([string]$path, [string]$content) {
    [System.IO.File]::WriteAllText($path, $content, $Script:Utf8NoBom)
}

# JSON string escape for metadata.json (no ConvertTo-Json: its output differs
# between PowerShell 5.1 and 7, and the file is hand-shaped to match the other
# collectors).
function ConvertTo-JsonString([string]$value) {
    if ($null -eq $value) { return '""' }
    $escaped = $value.Replace('\', '\\').Replace('"', '\"').Replace("`r", '\r').Replace("`n", '\n').Replace("`t", '\t')
    return '"' + $escaped + '"'
}

# ── Connection ────────────────────────────────────────────────────────────────
# Builds the ADO.NET connection string once; per-database connections swap the
# Initial Catalog. The password only ever lives in this in-memory string.
function New-ConnectionString {
    if ($ConnectionString) {
        $b = New-Object System.Data.SqlClient.SqlConnectionStringBuilder($ConnectionString)
    } else {
        if (-not $Server) { throw "Provide -Server (or -ConnectionString). Run with -Help for usage." }
        $b = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
        $dataSource = $Server
        if ($Port -gt 0 -and $Server -notmatch '[,\\]') { $dataSource = "$Server,$Port" }
        $b['Data Source'] = $dataSource
        $b['Encrypt'] = -not $NoEncrypt
        $b['TrustServerCertificate'] = [bool]$TrustServerCertificate
        if ($IntegratedSecurity) {
            $b['Integrated Security'] = $true
        } elseif (-not $Script:Token) {
            $cred = $Credential
            if (-not $cred -and $User) {
                $pwd = $env:MSSQL_PWD
                if (-not $pwd) {
                    $cred = Get-Credential -UserName $User -Message "Password for SQL login '$User'"
                } else {
                    $secure = ConvertTo-SecureString $pwd -AsPlainText -Force
                    $cred = New-Object System.Management.Automation.PSCredential($User, $secure)
                }
            }
            if (-not $cred) {
                throw "Provide -User (with MSSQL_PWD), -Credential, -IntegratedSecurity or -AccessToken. Run with -Help."
            }
            $b['User ID'] = $cred.UserName
            $b['Password'] = $cred.GetNetworkCredential().Password
        }
    }
    if ($Database) { $b['Initial Catalog'] = $Database }
    if (-not $b['Initial Catalog']) { $b['Initial Catalog'] = 'master' }
    $b['Application Name'] = "Lakebase Toolkit assessment collector $Script:ScriptVersion"
    $b['Connect Timeout'] = 20
    return $b.ConnectionString
}

# SQL Server error numbers worth a retry: Azure SQL Database serverless resuming from
# auto-pause (40613), service busy or reconfiguring (40197, 40501, 49918-49920), the
# generic "cannot open database right now" (4060 is NOT retried: it means no access),
# and transport-level drops.
$Script:TransientErrors = @(40613, 40197, 40501, 49918, 49919, 49920, 10928, 10929, 233, 64, 10053, 10054, 10060, -2)
$Script:ConnectAttempts = 6
$Script:ConnectRetryDelaySeconds = 15

# Why a query failed, by SQL Server error number. The stub in place of the file carries the
# cause and the number, never the message, so the report can say what to do: grant a
# permission, collect off-peak, or nothing, because the server has no such object. Anything
# else is query_failed; error.log has the message. The live collector classifies the same
# numbers the same way (collector/queries.py reads this table).
$Script:FailureCauses = [ordered]@{
    permission_denied = @(229, 230, 262, 297, 300, 916)
    missing_object    = @(207, 208, 2812, 4060)
    timeout           = @(-2, 1222)
    connection        = @(53, 64, 233, 10053, 10054, 10060, 10928, 10929, 40197, 40501, 40613)
}

function Get-FailureCause($exception) {
    if ($exception -is [System.Data.SqlClient.SqlException]) {
        $number = [int]$exception.Number
        foreach ($cause in $Script:FailureCauses.Keys) {
            if ($Script:FailureCauses[$cause] -contains $number) { return "$cause ($number)" }
        }
        return "query_failed ($number)"
    }
    return "query_failed"
}

function Open-Connection([string]$databaseName) {
    $b = New-Object System.Data.SqlClient.SqlConnectionStringBuilder($Script:ConnString)
    if ($databaseName) { $b['Initial Catalog'] = $databaseName }
    for ($attempt = 1; ; $attempt++) {
        $conn = New-Object System.Data.SqlClient.SqlConnection($b.ConnectionString)
        if ($Script:Token) { $conn.AccessToken = $Script:Token }
        try {
            $conn.Open()
            return $conn
        } catch {
            $sqlEx = $_.Exception
            while ($sqlEx -and -not ($sqlEx -is [System.Data.SqlClient.SqlException])) { $sqlEx = $sqlEx.InnerException }
            $number = if ($sqlEx) { $sqlEx.Number } else { 0 }
            if ($attempt -ge $Script:ConnectAttempts -or $Script:TransientErrors -notcontains $number) { throw }
            Write-Host "  … $($b['Initial Catalog']) not available yet (error $number), retrying in $Script:ConnectRetryDelaySeconds s ($attempt/$Script:ConnectAttempts)" -ForegroundColor Yellow
            Start-Sleep -Seconds $Script:ConnectRetryDelaySeconds
        }
    }
}

# Runs one query and returns a DataTable. The one seam the tests replace.
function Invoke-SqlQuery([System.Data.SqlClient.SqlConnection]$conn, [string]$sql) {
    $cmd = $conn.CreateCommand()
    $cmd.CommandText = $sql
    $cmd.CommandTimeout = $Script:QueryTimeoutSeconds
    $table = New-Object System.Data.DataTable
    $reader = $cmd.ExecuteReader()
    try { $table.Load($reader) } finally { $reader.Dispose(); $cmd.Dispose() }
    # The unary comma keeps the table whole: PowerShell would otherwise enumerate a
    # returned DataTable into its rows.
    return ,$table
}

# Scalar helper for probes (first column of the first row, or $null).
function Get-Scalar([System.Data.SqlClient.SqlConnection]$conn, [string]$sql) {
    $t = Invoke-SqlQuery $conn $sql
    if ($t.Rows.Count -eq 0) { return $null }
    $v = $t.Rows[0][0]
    if ($v -is [System.DBNull]) { return $null }
    return $v
}

# Run a query and write its result as CSV. On failure, write an ERROR stub so the
# parser knows the query was attempted but could not run (the parser treats
# ERROR-prefixed files as "not collected", which is different from an empty result).
function Save-Query([System.Data.SqlClient.SqlConnection]$conn, [string]$label, [string]$dir, [string]$file, [string]$sql) {
    $path = Join-Path $dir $file
    try {
        $table = Invoke-SqlQuery $conn $sql
        Write-TextFile $path (ConvertTo-CsvText $table)
        Write-Ok $label
        return $true
    } catch {
        $reason = $_.Exception
        while ($reason.InnerException) { $reason = $reason.InnerException }
        $message = $reason.Message -replace '\s+', ' '
        $cause = Get-FailureCause $reason
        Write-TextFile $path "ERROR: $cause — check error.log`n"
        Add-Content -Path $Script:ErrorLog -Value "$file`: $message" -Encoding UTF8
        Write-Skip $label $cause
        return $false
    }
}

# A feature the platform does not have (no SQL Agent on Azure SQL Database, ...): the
# file carries a NOT_APPLICABLE marker, which the parser reads as collected and empty,
# so the report says "none" rather than "not collected".
function Save-NotApplicable([string]$label, [string]$dir, [string]$file, [string]$reason) {
    Write-TextFile (Join-Path $dir $file) "NOT_APPLICABLE: $reason`n"
    Write-Host "  – $label (not applicable: $reason)" -ForegroundColor DarkGray
}

# Run a query and write the first value of the first row as plain text.
function Save-Scalar([System.Data.SqlClient.SqlConnection]$conn, [string]$label, [string]$dir, [string]$file, [string]$sql) {
    $path = Join-Path $dir $file
    try {
        $value = Get-Scalar $conn $sql
        Write-TextFile $path ((Format-CsvValue $value) + "`n")
        Write-Ok $label
        return $true
    } catch {
        $reason = $_.Exception
        while ($reason.InnerException) { $reason = $reason.InnerException }
        $message = $reason.Message -replace '\s+', ' '
        $cause = Get-FailureCause $reason
        Write-TextFile $path "ERROR: $cause — check error.log`n"
        Add-Content -Path $Script:ErrorLog -Value "$file`: $message" -Encoding UTF8
        Write-Skip $label $cause
        return $false
    }
}

function Split-CsvList([string]$value) {
    if (-not $value) { return @() }
    return @($value.Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
}

# Directory name for a database: letters, digits, dot, dash and underscore only.
function Get-SafeName([string]$name) {
    $safe = [regex]::Replace($name, '[^A-Za-z0-9._-]', '_')
    if (-not $safe) { $safe = 'db' }
    return $safe
}

# ── Instance-wide collection ──────────────────────────────────────────────────
function Collect-Instance([System.Data.SqlClient.SqlConnection]$conn, [string]$dir, [int]$engineEdition) {
    # Azure SQL Database has no instance-level objects, msdb, master_files or host view.
    $azureDb = $engineEdition -eq 5
    $noAzure = 'Azure SQL Database has no such object'
    # Azure SQL Managed Instance has SQL Agent, linked servers and msdb, but neither database
    # mirroring nor log shipping (failover groups replace them).
    $managedInstance = $engineEdition -eq 8
    $noAzureOrManaged = 'Azure SQL Database and Managed Instance have no such feature'
    # A. Identity & environment
    Save-Scalar $conn "Server version" $dir "version.txt" "SELECT @@VERSION;" | Out-Null

    # One row of SERVERPROPERTY values; the parser reads them by name.
    Save-Query $conn "Server properties" $dir "server_properties.csv" @"
SELECT  CONVERT(nvarchar(128), SERVERPROPERTY('ProductVersion'))      AS product_version,
        CONVERT(nvarchar(128), SERVERPROPERTY('ProductMajorVersion')) AS product_major_version,
        CONVERT(nvarchar(128), SERVERPROPERTY('ProductLevel'))        AS product_level,
        CONVERT(nvarchar(128), SERVERPROPERTY('ProductUpdateLevel'))  AS product_update_level,
        CONVERT(nvarchar(128), SERVERPROPERTY('Edition'))             AS edition,
        CONVERT(int,           SERVERPROPERTY('EngineEdition'))       AS engine_edition,
        CONVERT(nvarchar(128), SERVERPROPERTY('Collation'))           AS server_collation,
        CONVERT(int,           SERVERPROPERTY('IsClustered'))         AS is_clustered,
        CONVERT(int,           SERVERPROPERTY('IsHadrEnabled'))       AS is_hadr_enabled,
        CONVERT(int,           SERVERPROPERTY('IsIntegratedSecurityOnly')) AS is_integrated_security_only,
        CONVERT(int,           SERVERPROPERTY('IsFullTextInstalled'))  AS is_fulltext_installed,
        CONVERT(int,           SERVERPROPERTY('IsPolyBaseInstalled'))  AS is_polybase_installed,
        CONVERT(int,           SERVERPROPERTY('IsXTPSupported'))       AS is_xtp_supported,
        CONVERT(int,           SERVERPROPERTY('FilestreamConfiguredLevel')) AS filestream_configured_level,
        CONVERT(nvarchar(128), SERVERPROPERTY('InstanceName'))        AS instance_name,
        CONVERT(nvarchar(128), SERVERPROPERTY('ServerName'))          AS server_name,
        CONVERT(nvarchar(128), SERVERPROPERTY('MachineName'))         AS machine_name,
        CONVERT(nvarchar(128), SERVERPROPERTY('InstanceDefaultDataPath')) AS default_data_path,
        CONVERT(nvarchar(128), SERVERPROPERTY('ResourceLastUpdateDateTime')) AS resource_last_update;
"@ | Out-Null

    # Host OS (SQL Server 2017+; absent on older versions).
    if ($azureDb) { Save-NotApplicable "Host platform" $dir "host_info.csv" $noAzure } else {
        Save-Query $conn "Host platform" $dir "host_info.csv" @"
    SELECT host_platform, host_distribution, host_release, host_sku, os_language_version
    FROM sys.dm_os_host_info;
"@ | Out-Null
    }

    # Hardware shape for sizing: logical CPUs, RAM, start time (uptime window for
    # the cumulative counters below), virtualisation.
    Save-Query $conn "System information (CPU, memory, uptime)" $dir "sys_info.csv" @"
SELECT cpu_count, hyperthread_ratio, physical_memory_kb, committed_kb, committed_target_kb,
       sqlserver_start_time, virtual_machine_type_desc,
       DATEDIFF(second, sqlserver_start_time, SYSDATETIME()) AS uptime_seconds
FROM sys.dm_os_sys_info;
"@ | Out-Null

    # Curated instance configuration of migration interest.
    Save-Query $conn "Server configuration" $dir "configurations.csv" @"
SELECT name, CONVERT(bigint, value) AS value, CONVERT(bigint, value_in_use) AS value_in_use, is_dynamic, is_advanced
FROM sys.configurations
WHERE name IN ('clr enabled','clr strict security','xp_cmdshell','Ole Automation Procedures',
    'Database Mail XPs','Agent XPs','filestream access level','max server memory (MB)',
    'min server memory (MB)','max degree of parallelism','cost threshold for parallelism',
    'remote access','remote admin connections','Ad Hoc Distributed Queries',
    'contained database authentication','default language','optimize for ad hoc workloads',
    'backup compression default','max worker threads','user connections','cross db ownership chaining',
    'default full-text language','fill factor (%)','in-doubt xact resolution','remote query timeout (s)',
    'two digit year cutoff','PolyBase enabled','external scripts enabled','hadoop connectivity')
ORDER BY name;
"@ | Out-Null

    # B. Databases on the instance (system databases excluded). Sizes come from
    # sys.master_files in a separate file, because Azure SQL Database has no master_files.
    Save-Query $conn "Databases" $dir "databases.csv" @"
SELECT  d.name, d.database_id, d.state_desc, d.user_access_desc, d.compatibility_level,
        d.collation_name, d.recovery_model_desc, d.containment_desc, d.create_date,
        d.is_read_only, d.is_auto_close_on, d.is_auto_shrink_on, d.is_in_standby,
        d.is_read_committed_snapshot_on, d.snapshot_isolation_state_desc,
        d.is_cdc_enabled, d.is_encrypted, d.is_broker_enabled, d.is_trustworthy_on,
        d.is_db_chaining_on, d.is_published, d.is_subscribed, d.is_merge_published,
        d.is_distributor, d.is_sync_with_backup, d.is_fulltext_enabled, d.page_verify_option_desc,
        d.log_reuse_wait_desc, d.is_master_key_encrypted_by_server
FROM sys.databases d
WHERE d.database_id > 4
ORDER BY d.name;
"@ | Out-Null

    if ($azureDb) { Save-NotApplicable "Database sizes" $dir "database_sizes.csv" $noAzure } else {
        Save-Query $conn "Database sizes" $dir "database_sizes.csv" @"
    SELECT  DB_NAME(mf.database_id) AS name,
            SUM(CASE WHEN mf.type = 0 THEN CONVERT(bigint, mf.size) * 8 / 1024 ELSE 0 END) AS data_size_mb,
            SUM(CASE WHEN mf.type = 1 THEN CONVERT(bigint, mf.size) * 8 / 1024 ELSE 0 END) AS log_size_mb,
            COUNT(*) AS file_count,
            SUM(CASE WHEN mf.type = 2 THEN 1 ELSE 0 END) AS filestream_file_count
    FROM sys.master_files mf
    WHERE mf.database_id > 4
    GROUP BY mf.database_id
    ORDER BY 1;
"@ | Out-Null
    }

    # tempdb shape: file count and size hint at how heavily the workload leans on
    # temp tables, which have no equivalent on the pooled Lakebase endpoint.
    if ($azureDb) { Save-NotApplicable "tempdb files" $dir "tempdb_files.csv" $noAzure } else {
        Save-Query $conn "tempdb files" $dir "tempdb_files.csv" @"
    SELECT type_desc, COUNT(*) AS file_count, SUM(CONVERT(bigint, size) * 8 / 1024) AS size_mb,
           MAX(CASE WHEN is_percent_growth = 1 THEN 1 ELSE 0 END) AS any_percent_growth
    FROM sys.master_files WHERE database_id = DB_ID('tempdb')
    GROUP BY type_desc;
"@ | Out-Null
    }

    # C. Server-level security & objects (names and types only, never hashes).
    if ($azureDb) {
        Save-Query $conn "Logins (no secrets)" $dir "logins.csv" @"
SELECT  name, type_desc, is_disabled, default_database_name, default_language_name, create_date, modify_date,
        is_policy_checked, is_expiration_checked
FROM sys.sql_logins
WHERE name NOT LIKE '##%'
ORDER BY name;
"@ | Out-Null
    } else {
        Save-Query $conn "Logins (no secrets)" $dir "logins.csv" @"
SELECT  p.name, p.type_desc, p.is_disabled, p.default_database_name, p.default_language_name,
        p.create_date, p.modify_date,
        CASE WHEN sl.principal_id IS NULL THEN NULL ELSE sl.is_policy_checked END AS is_policy_checked,
        CASE WHEN sl.principal_id IS NULL THEN NULL ELSE sl.is_expiration_checked END AS is_expiration_checked
FROM sys.server_principals p
LEFT JOIN sys.sql_logins sl ON sl.principal_id = p.principal_id
WHERE p.type IN ('S','U','G','C','K','E','X')
  AND p.name NOT LIKE '##%' AND p.name NOT LIKE 'NT SERVICE\%' AND p.name NOT LIKE 'NT AUTHORITY\%'
ORDER BY p.name;
"@ | Out-Null
    }

    Save-Query $conn "Server role membership" $dir "server_role_members.csv" @"
SELECT r.name AS role_name, m.name AS member_name, m.type_desc AS member_type
FROM sys.server_role_members rm
JOIN sys.server_principals r ON r.principal_id = rm.role_principal_id
JOIN sys.server_principals m ON m.principal_id = rm.member_principal_id
WHERE m.name NOT LIKE '##%'
ORDER BY r.name, m.name;
"@ | Out-Null

    # Linked servers: a hard dependency with no PostgreSQL equivalent. Provider and
    # product only; no data_source (host names) and never the linked logins.
    if ($azureDb) { Save-NotApplicable "Linked servers" $dir "linked_servers.csv" $noAzure } else {
        Save-Query $conn "Linked servers" $dir "linked_servers.csv" @"
    SELECT name, product, provider, is_linked, is_remote_login_enabled, is_rpc_out_enabled,
           is_data_access_enabled, is_distributor, is_publisher, is_subscriber, modify_date
    FROM sys.servers
    WHERE is_linked = 1
    ORDER BY name;
"@ | Out-Null
    }

    if ($azureDb) { Save-NotApplicable "Server triggers" $dir "server_triggers.csv" $noAzure } else {
        Save-Query $conn "Server triggers" $dir "server_triggers.csv" @"
    SELECT name, type_desc, is_disabled, is_ms_shipped, create_date
    FROM sys.server_triggers ORDER BY name;
"@ | Out-Null
    }

    # D. Scheduled work and operations (msdb; absent on Azure SQL Database).
    if ($azureDb) { Save-NotApplicable "SQL Agent jobs" $dir "agent_jobs.csv" $noAzure } else {
        Save-Query $conn "SQL Agent jobs" $dir "agent_jobs.csv" @"
    SELECT  j.name AS job_name, j.enabled, c.name AS category,
            SUSER_SNAME(j.owner_sid) AS owner_name,
            (SELECT COUNT(*) FROM msdb.dbo.sysjobsteps s WHERE s.job_id = j.job_id) AS step_count,
            STUFF((SELECT DISTINCT ',' + s.subsystem FROM msdb.dbo.sysjobsteps s WHERE s.job_id = j.job_id
                   FOR XML PATH(''), TYPE).value('.', 'nvarchar(max)'), 1, 1, '') AS subsystems,
            STUFF((SELECT DISTINCT ',' + s.database_name FROM msdb.dbo.sysjobsteps s
                   WHERE s.job_id = j.job_id AND s.database_name IS NOT NULL
                   FOR XML PATH(''), TYPE).value('.', 'nvarchar(max)'), 1, 1, '') AS databases,
            (SELECT COUNT(*) FROM msdb.dbo.sysjobschedules js WHERE js.job_id = j.job_id) AS schedule_count,
            (SELECT MIN(sch.freq_type) FROM msdb.dbo.sysjobschedules js
                JOIN msdb.dbo.sysschedules sch ON sch.schedule_id = js.schedule_id
                WHERE js.job_id = j.job_id AND sch.enabled = 1) AS freq_type,
            h.last_run_date, h.last_run_outcome
    FROM msdb.dbo.sysjobs j
    LEFT JOIN msdb.dbo.syscategories c ON c.category_id = j.category_id
    OUTER APPLY (SELECT TOP 1 run_date AS last_run_date, run_status AS last_run_outcome
                 FROM msdb.dbo.sysjobhistory jh WHERE jh.job_id = j.job_id AND jh.step_id = 0
                 ORDER BY jh.run_date DESC, jh.run_time DESC) h
    ORDER BY j.name;
"@ | Out-Null
    }

    # Backup cadence per database (last 30 days): cutover and log-shipping planning.
    if ($azureDb) { Save-NotApplicable "Backup history (30 days)" $dir "backups.csv" $noAzure } else {
        Save-Query $conn "Backup history (30 days)" $dir "backups.csv" @"
    SELECT  bs.database_name, bs.type AS backup_type, COUNT(*) AS backups_30d,
            MAX(bs.backup_finish_date) AS last_backup,
            AVG(CONVERT(bigint, bs.backup_size) / 1048576) AS avg_size_mb,
            AVG(CONVERT(bigint, bs.compressed_backup_size) / 1048576) AS avg_compressed_mb,
            AVG(DATEDIFF(second, bs.backup_start_date, bs.backup_finish_date)) AS avg_duration_s
    FROM msdb.dbo.backupset bs
    WHERE bs.backup_finish_date >= DATEADD(day, -30, SYSDATETIME())
    GROUP BY bs.database_name, bs.type
    ORDER BY bs.database_name, bs.type;
"@ | Out-Null
    }

    # High availability: availability groups, mirroring, log shipping.
    if ($azureDb) { Save-NotApplicable "Availability groups" $dir "availability_groups.csv" $noAzure } else {
        Save-Query $conn "Availability groups" $dir "availability_groups.csv" @"
    SELECT  ag.name AS ag_group, ag.automated_backup_preference_desc,
            (SELECT COUNT(*) FROM sys.availability_replicas r WHERE r.group_id = ag.group_id) AS replica_count,
            (SELECT COUNT(*) FROM sys.availability_databases_cluster adc WHERE adc.group_id = ag.group_id) AS database_count,
            (SELECT COUNT(*) FROM sys.availability_replicas r WHERE r.group_id = ag.group_id
                AND r.availability_mode_desc = 'SYNCHRONOUS_COMMIT') AS synchronous_replicas,
            (SELECT COUNT(*) FROM sys.availability_replicas r WHERE r.group_id = ag.group_id
                AND r.secondary_role_allow_connections_desc <> 'NO') AS readable_secondaries
    FROM sys.availability_groups ag ORDER BY ag.name;
"@ | Out-Null
    }

    if ($azureDb -or $managedInstance) { Save-NotApplicable "Database mirroring" $dir "mirroring.csv" $noAzureOrManaged } else {
        Save-Query $conn "Database mirroring" $dir "mirroring.csv" @"
    SELECT DB_NAME(database_id) AS database_name, mirroring_role_desc, mirroring_state_desc,
           mirroring_safety_level_desc, mirroring_witness_state_desc
    FROM sys.database_mirroring WHERE mirroring_guid IS NOT NULL ORDER BY 1;
"@ | Out-Null
    }

    if ($azureDb -or $managedInstance) { Save-NotApplicable "Log shipping" $dir "log_shipping.csv" $noAzureOrManaged } else {
        Save-Query $conn "Log shipping" $dir "log_shipping.csv" @"
    SELECT primary_database AS database_name, CASE WHEN backup_share IS NOT NULL THEN 1 ELSE 0 END AS has_backup_share,
           backup_retention_period, last_backup_date
    FROM msdb.dbo.log_shipping_primary_databases ORDER BY 1;
"@ | Out-Null
    }

    # Replication topology (publications per database, distributor role).
    Save-Query $conn "Replication (distribution databases)" $dir "replication.csv" @"
SELECT name AS database_name, is_published, is_merge_published, is_subscribed, is_distributor, is_cdc_enabled
FROM sys.databases
WHERE database_id > 4 AND (is_published = 1 OR is_merge_published = 1 OR is_subscribed = 1 OR is_distributor = 1 OR is_cdc_enabled = 1)
ORDER BY name;
"@ | Out-Null

    # E. Workload shape (cumulative counters since start; rates derived in-shell).
    Save-Query $conn "Performance counters (curated)" $dir "performance_counters.csv" @"
SELECT RTRIM(object_name) AS object_name, RTRIM(counter_name) AS counter_name,
       RTRIM(instance_name) AS instance_name, cntr_value, cntr_type
FROM sys.dm_os_performance_counters
WHERE (counter_name IN ('Batch Requests/sec','SQL Compilations/sec','SQL Re-Compilations/sec',
          'Transactions/sec','Page life expectancy','Buffer cache hit ratio','Buffer cache hit ratio base',
          'User Connections','Logins/sec','Lock Waits/sec','Number of Deadlocks/sec','Full Scans/sec',
          'Page reads/sec','Page writes/sec','Log Bytes Flushed/sec','Checkpoint pages/sec',
          'Active Temp Tables','Temp Tables Creation Rate','Memory Grants Pending','Target Server Memory (KB)',
          'Total Server Memory (KB)','Lazy writes/sec','Processes blocked')
       AND (instance_name IN ('', '_Total') OR counter_name = 'Transactions/sec'))
ORDER BY object_name, counter_name, instance_name;
"@ | Out-Null

    # Reads versus writes over every index since start (same shape as the other
    # collectors' workload_signal.csv).
    Save-Query $conn "Workload signal (reads/writes)" $dir "workload_signal.csv" @"
SELECT SUM(CONVERT(bigint, user_seeks + user_scans + user_lookups)) AS reads,
       SUM(CONVERT(bigint, user_updates)) AS writes,
       CASE WHEN SUM(CONVERT(bigint, user_updates)) > 0
            THEN CONVERT(decimal(18,2), SUM(CONVERT(decimal(28,2), user_seeks + user_scans + user_lookups)) / SUM(CONVERT(decimal(28,2), user_updates)))
       END AS read_write_ratio
FROM sys.dm_db_index_usage_stats WHERE database_id > 4;
"@ | Out-Null

    # Connected applications: driver and program names tell which clients must be
    # repointed (no host names, no login names, no query text).
    Save-Query $conn "Connection snapshot" $dir "connections.csv" @"
SELECT s.status, s.client_interface_name, LEFT(s.program_name, 80) AS program_name,
       DB_NAME(s.database_id) AS database_name, COUNT(*) AS sessions
FROM sys.dm_exec_sessions s
WHERE s.is_user_process = 1 AND s.session_id <> @@SPID
GROUP BY s.status, s.client_interface_name, LEFT(s.program_name, 80), DB_NAME(s.database_id)
ORDER BY sessions DESC;
"@ | Out-Null

    # Wait profile since start (top 30, benign waits removed): CPU-, IO- or lock-bound.
    $waitSql = @"
SELECT TOP 30 wait_type, waiting_tasks_count, wait_time_ms, signal_wait_time_ms
FROM {0}
WHERE wait_type NOT IN ('CLR_SEMAPHORE','LAZYWRITER_SLEEP','RESOURCE_QUEUE','SLEEP_TASK','SLEEP_SYSTEMTASK',
    'SQLTRACE_BUFFER_FLUSH','WAITFOR','LOGMGR_QUEUE','CHECKPOINT_QUEUE','REQUEST_FOR_DEADLOCK_SEARCH',
    'XE_TIMER_EVENT','BROKER_TO_FLUSH','BROKER_TASK_STOP','CLR_MANUAL_EVENT','CLR_AUTO_EVENT',
    'DISPATCHER_QUEUE_SEMAPHORE','FT_IFTS_SCHEDULER_IDLE_WAIT','XE_DISPATCHER_WAIT','XE_DISPATCHER_JOIN',
    'BROKER_EVENTHANDLER','TRACEWRITE','FT_IFTSHC_MUTEX','SQLTRACE_INCREMENTAL_FLUSH_SLEEP',
    'BROKER_RECEIVE_WAITFOR','ONDEMAND_TASK_QUEUE','DBMIRROR_EVENTS_QUEUE','DBMIRRORING_CMD',
    'HADR_FILESTREAM_IOMGR_IOCOMPLETION','SP_SERVER_DIAGNOSTICS_SLEEP','QDS_PERSIST_TASK_MAIN_LOOP_SLEEP',
    'QDS_CLEANUP_STALE_QUERIES_TASK_MAIN_LOOP_SLEEP','DIRTY_PAGE_POLL','HADR_WORK_QUEUE','HADR_CLUSAPI_CALL',
    'HADR_LOGCAPTURE_WAIT','HADR_NOTIFICATION_DEQUEUE','HADR_TIMER_TASK','PWAIT_ALL_COMPONENTS_INITIALIZED',
    'PREEMPTIVE_XE_GETTARGETSTATE','PWAIT_DIRECTLOGCONSUMER_GETNEXT','QDS_ASYNC_QUEUE','QDS_SHUTDOWN_QUEUE',
    'REDO_THREAD_PENDING_WORK','SLEEP_DBSTARTUP','SLEEP_DCOMSTARTUP','SLEEP_MASTERDBREADY','SLEEP_MASTERMDREADY',
    'SLEEP_MASTERUPGRADED','SLEEP_MSDBSTARTUP','SLEEP_TEMPDBSTARTUP','SNI_HTTP_ACCEPT','SOS_WORK_DISPATCHER',
    'WAIT_XTP_HOST_WAIT','WAIT_XTP_OFFLINE_CKPT_NEW_LOG','WAIT_XTP_CKPT_CLOSE','XE_LIVE_TARGET_TVF',
    'PARALLEL_REDO_WORKER_WAIT_WORK','PARALLEL_REDO_DRAIN_WORKER','PARALLEL_REDO_LOG_CACHE','PARALLEL_REDO_TRAN_LIST',
    'PARALLEL_REDO_WORKER_SYNC','PARALLEL_REDO_FLOW_CONTROL','VDI_CLIENT_OTHER','SERVER_IDLE_CHECK')
  AND wait_time_ms > 0
ORDER BY wait_time_ms DESC;
"@
    if (-not (Save-Query $conn "Wait statistics" $dir "wait_stats.csv" ($waitSql -f 'sys.dm_os_wait_stats'))) {
        # Azure SQL Database exposes the database-scoped view instead.
        Save-Query $conn "Wait statistics (database-scoped)" $dir "wait_stats.csv" ($waitSql -f 'sys.dm_db_wait_stats') | Out-Null
    }

    # Top statements by CPU from the plan cache: hashes, counts and the owning
    # object name only. The SQL text is never read.
    Save-Query $conn "Query statistics (top 50, no text)" $dir "query_stats.csv" @"
SELECT TOP 50
       CONVERT(varchar(34), qs.query_hash, 1) AS query_hash,
       DB_NAME(st.dbid) AS database_name,
       OBJECT_SCHEMA_NAME(st.objectid, st.dbid) AS object_schema,
       OBJECT_NAME(st.objectid, st.dbid) AS object_name,
       qs.execution_count, qs.total_worker_time, qs.total_elapsed_time,
       qs.total_logical_reads, qs.total_logical_writes, qs.total_rows,
       qs.creation_time, qs.last_execution_time
FROM sys.dm_exec_query_stats qs
CROSS APPLY sys.dm_exec_sql_text(qs.sql_handle) st
ORDER BY qs.total_worker_time DESC;
"@ | Out-Null

    # Azure SQL Database only: purchased capacity and the last hour of resource use.
    Save-Query $conn "Azure service objective" $dir "azure_service_objective.csv" @"
SELECT d.name AS database_name, so.edition, so.service_objective, so.elastic_pool_name
FROM sys.database_service_objectives so
JOIN sys.databases d ON d.database_id = so.database_id
ORDER BY d.name;
"@ | Out-Null
    Save-Query $conn "Azure resource statistics (last hour)" $dir "azure_resource_stats.csv" @"
SELECT COUNT(*) AS samples, MIN(end_time) AS window_start, MAX(end_time) AS window_end,
       AVG(avg_cpu_percent) AS avg_cpu_percent, MAX(avg_cpu_percent) AS max_cpu_percent,
       AVG(avg_data_io_percent) AS avg_data_io_percent, MAX(avg_data_io_percent) AS max_data_io_percent,
       AVG(avg_log_write_percent) AS avg_log_write_percent, MAX(avg_log_write_percent) AS max_log_write_percent,
       AVG(avg_memory_usage_percent) AS avg_memory_usage_percent,
       MAX(max_worker_percent) AS max_worker_percent, MAX(max_session_percent) AS max_session_percent
FROM sys.dm_db_resource_stats;
"@ | Out-Null
}

# ── Per-database collection ───────────────────────────────────────────────────
# $features: catalog columns that exist on this engine (see Get-EngineFeatures);
# a column that does not exist is replaced by a NULL placeholder so the CSV header
# stays identical across versions.
function Collect-Database([System.Data.SqlClient.SqlConnection]$conn, [string]$dir, [string]$dbName, [hashtable]$features) {
    $S = $Script:SystemSchemasSql
    function Col([string]$flag, [string]$expr, [string]$alias) {
        if ($features[$flag]) { return "$expr AS $alias" } else { return "CONVERT(bit, NULL) AS $alias" }
    }

    Write-TextFile (Join-Path $dir "dbname.txt") ($dbName + "`n")

    # A. Database settings, files, filegroups
    Save-Query $conn "Database properties" $dir "database_info.csv" @"
SELECT  DB_NAME() AS name, d.compatibility_level, d.collation_name, d.recovery_model_desc,
        d.containment_desc, d.is_read_committed_snapshot_on, d.snapshot_isolation_state_desc,
        d.is_cdc_enabled, d.is_encrypted, d.is_broker_enabled, d.is_trustworthy_on,
        d.is_fulltext_enabled, d.is_auto_create_stats_on, d.is_auto_update_stats_on,
        d.is_parameterization_forced, d.is_ansi_nulls_on, d.is_ansi_padding_on,
        d.is_quoted_identifier_on, d.is_recursive_triggers_on, d.is_nested_triggers_on,
        $(if ($features.QueryStore) { "d.is_query_store_on" } else { "CONVERT(bit, NULL) AS is_query_store_on" }),
        $(if ($features.MemoryOptimized) { "d.is_memory_optimized_elevate_to_snapshot_on" } else { "CONVERT(bit, NULL) AS is_memory_optimized_elevate_to_snapshot_on" }),
        $(if ($features.Temporal) { "d.is_temporal_history_retention_enabled" } else { "CONVERT(bit, NULL) AS is_temporal_history_retention_enabled" }),
        DATABASEPROPERTYEX(DB_NAME(), 'Updateability') AS updateability,
        DATABASEPROPERTYEX(DB_NAME(), 'UserAccess') AS user_access
FROM sys.databases d WHERE d.database_id = DB_ID();
"@ | Out-Null

    Save-Query $conn "Database files" $dir "database_files.csv" @"
SELECT  f.name AS logical_name, f.type_desc, fg.name AS filegroup, fg.type_desc AS filegroup_type,
        CONVERT(bigint, f.size) * 8 / 1024 AS size_mb,
        CASE WHEN f.max_size = -1 THEN -1 ELSE CONVERT(bigint, f.max_size) * 8 / 1024 END AS max_size_mb,
        f.growth, f.is_percent_growth, f.state_desc, f.is_read_only,
        CASE WHEN f.type = 0 THEN FILEPROPERTY(f.name, 'SpaceUsed') * 8 / 1024 END AS used_mb
FROM sys.database_files f
LEFT JOIN sys.filegroups fg ON fg.data_space_id = f.data_space_id
ORDER BY f.type, f.file_id;
"@ | Out-Null

    Save-Query $conn "Database-scoped configuration" $dir "scoped_configurations.csv" @"
SELECT name, CONVERT(nvarchar(64), value) AS value, CONVERT(nvarchar(64), value_for_secondary) AS value_for_secondary
FROM sys.database_scoped_configurations ORDER BY name;
"@ | Out-Null

    # B. Schema inventory & sizing
    Save-Query $conn "Schemas" $dir "schemas.csv" @"
SELECT  s.name, USER_NAME(s.principal_id) AS owner_name,
        (SELECT COUNT(*) FROM sys.tables t WHERE t.schema_id = s.schema_id AND t.is_ms_shipped = 0) AS tables,
        (SELECT COUNT(*) FROM sys.views v WHERE v.schema_id = s.schema_id AND v.is_ms_shipped = 0) AS views,
        (SELECT COUNT(*) FROM sys.procedures p WHERE p.schema_id = s.schema_id AND p.is_ms_shipped = 0) AS procedures,
        (SELECT COUNT(*) FROM sys.objects o WHERE o.schema_id = s.schema_id AND o.is_ms_shipped = 0
            AND o.type IN ('FN','IF','TF','AF','FS','FT')) AS functions
FROM sys.schemas s
WHERE s.name NOT IN $S
ORDER BY s.name;
"@ | Out-Null

    # Object counts by catalog type (user objects only).
    Save-Query $conn "Object counts" $dir "object_counts.csv" @"
SELECT RTRIM(o.type) AS type, o.type_desc, COUNT(*) AS object_count
FROM sys.objects o JOIN sys.schemas s ON s.schema_id = o.schema_id
WHERE o.is_ms_shipped = 0 AND s.name NOT IN $S
GROUP BY o.type, o.type_desc
UNION ALL SELECT 'SEQ', 'SEQUENCE_OBJECT', COUNT(*) FROM sys.sequences
UNION ALL SELECT 'TT', 'TABLE_TYPE', COUNT(*) FROM sys.table_types
UNION ALL SELECT 'PG', 'PLAN_GUIDE', COUNT(*) FROM sys.plan_guides
UNION ALL SELECT 'XSC', 'XML_SCHEMA_COLLECTION', COUNT(*) FROM sys.xml_schema_collections WHERE schema_id <> SCHEMA_ID('sys')
UNION ALL SELECT 'ASM', 'CLR_ASSEMBLY', COUNT(*) FROM sys.assemblies WHERE is_user_defined = 1
UNION ALL SELECT 'FTI', 'FULLTEXT_INDEX', COUNT(*) FROM sys.fulltext_indexes
UNION ALL SELECT 'PF', 'PARTITION_FUNCTION', COUNT(*) FROM sys.partition_functions
UNION ALL SELECT 'DBT', 'DATABASE_TRIGGER', COUNT(*) FROM sys.triggers WHERE parent_class = 0
ORDER BY 1;
"@ | Out-Null

    # Every user table with its size, row estimate and the flags a migration cares
    # about. Row counts come from partition statistics (cheap, approximate).
    Save-Query $conn "Tables" $dir "tables.csv" @"
SELECT  s.name AS table_schema, t.name AS table_name, t.create_date, t.modify_date,
        ps.row_count, ps.reserved_kb, ps.data_kb, ps.index_kb, ps.lob_kb, ps.partition_count,
        CASE WHEN EXISTS (SELECT 1 FROM sys.indexes i WHERE i.object_id = t.object_id AND i.type = 0) THEN 1 ELSE 0 END AS is_heap,
        CASE WHEN EXISTS (SELECT 1 FROM sys.indexes i WHERE i.object_id = t.object_id AND i.is_primary_key = 1) THEN 1 ELSE 0 END AS has_primary_key,
        CASE WHEN EXISTS (SELECT 1 FROM sys.indexes i WHERE i.object_id = t.object_id AND i.type IN (5, 6)) THEN 1 ELSE 0 END AS has_columnstore,
        CASE WHEN EXISTS (SELECT 1 FROM sys.identity_columns ic WHERE ic.object_id = t.object_id) THEN 1 ELSE 0 END AS has_identity,
        CASE WHEN EXISTS (SELECT 1 FROM sys.columns c WHERE c.object_id = t.object_id AND c.system_type_id = 189) THEN 1 ELSE 0 END AS has_rowversion,
        CASE WHEN EXISTS (SELECT 1 FROM sys.columns c WHERE c.object_id = t.object_id AND c.is_computed = 1) THEN 1 ELSE 0 END AS has_computed,
        CASE WHEN EXISTS (SELECT 1 FROM sys.columns c WHERE c.object_id = t.object_id AND c.is_sparse = 1) THEN 1 ELSE 0 END AS has_sparse,
        CASE WHEN EXISTS (SELECT 1 FROM sys.partitions p WHERE p.object_id = t.object_id AND p.data_compression <> 0) THEN 1 ELSE 0 END AS is_compressed,
        CASE WHEN EXISTS (SELECT 1 FROM sys.change_tracking_tables ct WHERE ct.object_id = t.object_id) THEN 1 ELSE 0 END AS is_change_tracked,
        CASE WHEN EXISTS (SELECT 1 FROM sys.fulltext_indexes fi WHERE fi.object_id = t.object_id) THEN 1 ELSE 0 END AS has_fulltext,
        CASE WHEN ps.partition_count > 1 THEN 1 ELSE 0 END AS is_partitioned,
        t.is_tracked_by_cdc, t.is_replicated, t.is_filetable, t.lock_escalation_desc,
        $(Col 'MemoryOptimized' 't.is_memory_optimized' 'is_memory_optimized'),
        $(if ($features.MemoryOptimized) { "t.durability_desc" } else { "CONVERT(nvarchar(60), NULL) AS durability_desc" }),
        $(if ($features.Temporal) { "t.temporal_type_desc" } else { "CONVERT(nvarchar(60), NULL) AS temporal_type_desc" }),
        $(Col 'Temporal' 't.is_remote_data_archive_enabled' 'is_remote_data_archive_enabled'),
        $(Col 'External' 't.is_external' 'is_external'),
        $(Col 'Graph' 't.is_node' 'is_node'),
        $(Col 'Graph' 't.is_edge' 'is_edge'),
        $(if ($features.Ledger) { "t.ledger_type_desc" } else { "CONVERT(nvarchar(60), NULL) AS ledger_type_desc" }),
        (SELECT COUNT(*) FROM sys.columns c WHERE c.object_id = t.object_id) AS column_count,
        (SELECT COUNT(*) FROM sys.indexes i WHERE i.object_id = t.object_id AND i.type > 0) AS index_count,
        (SELECT COUNT(*) FROM sys.foreign_keys fk WHERE fk.parent_object_id = t.object_id) AS foreign_key_count,
        (SELECT COUNT(*) FROM sys.triggers tr WHERE tr.parent_id = t.object_id) AS trigger_count
FROM sys.tables t
JOIN sys.schemas s ON s.schema_id = t.schema_id
OUTER APPLY (
    SELECT SUM(CASE WHEN p.index_id IN (0, 1) THEN p.row_count ELSE 0 END) AS row_count,
           SUM(p.reserved_page_count) * 8 AS reserved_kb,
           SUM(CASE WHEN p.index_id IN (0, 1) THEN p.in_row_data_page_count + p.row_overflow_used_page_count ELSE 0 END) * 8 AS data_kb,
           SUM(CASE WHEN p.index_id > 1 THEN p.used_page_count ELSE 0 END) * 8 AS index_kb,
           SUM(p.lob_used_page_count) * 8 AS lob_kb,
           COUNT(DISTINCT CASE WHEN p.index_id IN (0, 1) THEN p.partition_number END) AS partition_count
    FROM sys.dm_db_partition_stats p WHERE p.object_id = t.object_id) ps
WHERE t.is_ms_shipped = 0 AND s.name NOT IN $S
ORDER BY ps.reserved_kb DESC, s.name, t.name;
"@ | Out-Null

    # C. Type fidelity — the core of the advisory. One row per column; expressions
    # (defaults, computed columns) are schema, not data.
    Save-Query $conn "Columns (full inventory)" $dir "columns.csv" @"
SELECT  s.name AS table_schema, o.name AS table_name, RTRIM(o.type) AS object_type, c.column_id AS ordinal,
        c.name AS column_name, bt.name AS system_type, ut.name AS user_type,
        ut.is_user_defined, ut.is_assembly_type AS is_clr_type,
        c.max_length, c.precision, c.scale, c.collation_name, c.is_nullable,
        c.is_identity, c.is_computed, cc.is_persisted, c.is_sparse, c.is_column_set,
        c.is_rowguidcol, c.is_filestream, c.is_xml_document,
        CASE WHEN c.xml_collection_id <> 0 THEN 1 ELSE 0 END AS has_xml_schema,
        CASE WHEN c.default_object_id <> 0 THEN 1 ELSE 0 END AS has_default,
        dc.definition AS default_definition,
        cc.definition AS computed_definition,
        $(Col 'AlwaysEncrypted' 'CASE WHEN c.encryption_type IS NOT NULL THEN 1 ELSE 0 END' 'is_encrypted'),
        $(if ($features.Masking) { "CASE WHEN mc.column_id IS NOT NULL THEN 1 ELSE 0 END AS is_masked" } else { "CONVERT(bit, NULL) AS is_masked" }),
        $(if ($features.Temporal) { "c.generated_always_type_desc" } else { "CONVERT(nvarchar(60), NULL) AS generated_always_type_desc" }),
        $(Col 'Temporal' 'c.is_hidden' 'is_hidden')
FROM sys.columns c
JOIN sys.objects o ON o.object_id = c.object_id
JOIN sys.schemas s ON s.schema_id = o.schema_id
JOIN sys.types ut ON ut.user_type_id = c.user_type_id
JOIN sys.types bt ON bt.user_type_id = c.system_type_id
LEFT JOIN sys.computed_columns cc ON cc.object_id = c.object_id AND cc.column_id = c.column_id
LEFT JOIN sys.default_constraints dc ON dc.object_id = c.default_object_id
$(if ($features.Masking) { "LEFT JOIN sys.masked_columns mc ON mc.object_id = c.object_id AND mc.column_id = c.column_id AND mc.is_masked = 1" })
WHERE o.type IN ('U', 'V') AND o.is_ms_shipped = 0 AND s.name NOT IN $S
ORDER BY s.name, o.name, c.column_id;
"@ | Out-Null

    Save-Query $conn "Type histogram" $dir "type_histogram.csv" @"
SELECT bt.name AS system_type, COUNT(*) AS column_count, COUNT(DISTINCT c.object_id) AS table_count
FROM sys.columns c
JOIN sys.tables t ON t.object_id = c.object_id
JOIN sys.schemas s ON s.schema_id = t.schema_id
JOIN sys.types bt ON bt.user_type_id = c.system_type_id
WHERE t.is_ms_shipped = 0 AND s.name NOT IN $S
GROUP BY bt.name ORDER BY column_count DESC;
"@ | Out-Null

    Save-Query $conn "Collation histogram" $dir "collations.csv" @"
SELECT c.collation_name, COUNT(*) AS column_count, COUNT(DISTINCT c.object_id) AS table_count,
       SUM(u.in_unique) AS in_unique_index_count
FROM sys.columns c
JOIN sys.tables t ON t.object_id = c.object_id
JOIN sys.schemas s ON s.schema_id = t.schema_id
CROSS APPLY (SELECT CASE WHEN EXISTS (SELECT 1 FROM sys.index_columns ic JOIN sys.indexes i
                ON i.object_id = ic.object_id AND i.index_id = ic.index_id
                WHERE ic.object_id = c.object_id AND ic.column_id = c.column_id AND i.is_unique = 1) THEN 1 ELSE 0 END AS in_unique) u
WHERE t.is_ms_shipped = 0 AND s.name NOT IN $S AND c.collation_name IS NOT NULL
GROUP BY c.collation_name ORDER BY column_count DESC;
"@ | Out-Null

    Save-Query $conn "User-defined types" $dir "user_defined_types.csv" @"
SELECT s.name AS type_schema, t.name AS type_name, bt.name AS base_type, t.is_assembly_type AS is_clr_type,
       t.is_table_type, t.max_length, t.precision, t.scale, t.collation_name, t.is_nullable,
       (SELECT COUNT(*) FROM sys.columns c WHERE c.user_type_id = t.user_type_id) AS column_usages,
       (SELECT COUNT(*) FROM sys.parameters p WHERE p.user_type_id = t.user_type_id) AS parameter_usages
FROM sys.types t
JOIN sys.schemas s ON s.schema_id = t.schema_id
LEFT JOIN sys.types bt ON bt.user_type_id = t.system_type_id AND bt.is_user_defined = 0
WHERE t.is_user_defined = 1
ORDER BY s.name, t.name;
"@ | Out-Null

    # D. Structural
    Save-Query $conn "Indexes" $dir "indexes.csv" @"
SELECT  s.name AS table_schema, o.name AS table_name, RTRIM(o.type) AS object_type, i.name AS index_name, i.type_desc,
        i.is_unique, i.is_primary_key, i.is_unique_constraint, i.is_disabled, i.has_filter,
        i.filter_definition, i.fill_factor, i.is_padded, i.ignore_dup_key,
        (SELECT COUNT(*) FROM sys.index_columns ic WHERE ic.object_id = i.object_id AND ic.index_id = i.index_id AND ic.is_included_column = 0) AS key_column_count,
        (SELECT COUNT(*) FROM sys.index_columns ic WHERE ic.object_id = i.object_id AND ic.index_id = i.index_id AND ic.is_included_column = 1) AS included_column_count,
        (SELECT MAX(p.data_compression_desc) FROM sys.partitions p WHERE p.object_id = i.object_id AND p.index_id = i.index_id) AS data_compression,
        (SELECT COUNT(*) FROM sys.partitions p WHERE p.object_id = i.object_id AND p.index_id = i.index_id) AS partition_count,
        ds.type_desc AS data_space_type, ds.name AS data_space_name
FROM sys.indexes i
JOIN sys.objects o ON o.object_id = i.object_id
JOIN sys.schemas s ON s.schema_id = o.schema_id
LEFT JOIN sys.data_spaces ds ON ds.data_space_id = i.data_space_id
WHERE i.type > 0 AND o.is_ms_shipped = 0 AND o.type IN ('U', 'V') AND s.name NOT IN $S
ORDER BY s.name, o.name, i.index_id;
"@ | Out-Null

    Save-Query $conn "Foreign keys" $dir "foreign_keys.csv" @"
SELECT  s.name AS table_schema, t.name AS table_name, fk.name AS constraint_name,
        rs.name AS referenced_schema, rt.name AS referenced_table,
        fk.delete_referential_action_desc, fk.update_referential_action_desc,
        fk.is_disabled, fk.is_not_trusted, fk.is_not_for_replication,
        (SELECT COUNT(*) FROM sys.foreign_key_columns c WHERE c.constraint_object_id = fk.object_id) AS column_count
FROM sys.foreign_keys fk
JOIN sys.tables t ON t.object_id = fk.parent_object_id
JOIN sys.schemas s ON s.schema_id = t.schema_id
JOIN sys.tables rt ON rt.object_id = fk.referenced_object_id
JOIN sys.schemas rs ON rs.schema_id = rt.schema_id
WHERE t.is_ms_shipped = 0 AND s.name NOT IN $S
ORDER BY s.name, t.name, fk.name;
"@ | Out-Null

    Save-Query $conn "CHECK constraints" $dir "check_constraints.csv" @"
SELECT s.name AS table_schema, t.name AS table_name, cc.name AS constraint_name, cc.definition,
       cc.is_disabled, cc.is_not_trusted
FROM sys.check_constraints cc
JOIN sys.tables t ON t.object_id = cc.parent_object_id
JOIN sys.schemas s ON s.schema_id = t.schema_id
WHERE t.is_ms_shipped = 0 AND s.name NOT IN $S
ORDER BY s.name, t.name, cc.name;
"@ | Out-Null

    Save-Query $conn "Partitioning" $dir "partitioning.csv" @"
SELECT  s.name AS table_schema, t.name AS table_name, i.name AS index_name, i.type_desc AS index_type,
        pscheme.name AS partition_scheme, pf.name AS partition_function, pf.type_desc AS function_type,
        pf.boundary_value_on_right, pf.fanout AS partition_count,
        TYPE_NAME(pp.system_type_id) AS partition_column_type,
        (SELECT COUNT(*) FROM sys.partition_range_values rv WHERE rv.function_id = pf.function_id) AS boundary_count
FROM sys.indexes i
JOIN sys.tables t ON t.object_id = i.object_id
JOIN sys.schemas s ON s.schema_id = t.schema_id
JOIN sys.partition_schemes pscheme ON pscheme.data_space_id = i.data_space_id
JOIN sys.partition_functions pf ON pf.function_id = pscheme.function_id
JOIN sys.partition_parameters pp ON pp.function_id = pf.function_id
WHERE t.is_ms_shipped = 0 AND s.name NOT IN $S AND i.type IN (0, 1, 5)
ORDER BY s.name, t.name;
"@ | Out-Null

    Save-Query $conn "Identity columns" $dir "identity_columns.csv" @"
SELECT s.name AS table_schema, t.name AS table_name, ic.name AS column_name, TYPE_NAME(ic.system_type_id) AS system_type,
       CONVERT(bigint, ic.seed_value) AS seed_value, CONVERT(bigint, ic.increment_value) AS increment_value,
       CONVERT(bigint, ic.last_value) AS last_value, ic.is_not_for_replication
FROM sys.identity_columns ic
JOIN sys.tables t ON t.object_id = ic.object_id
JOIN sys.schemas s ON s.schema_id = t.schema_id
WHERE t.is_ms_shipped = 0 AND s.name NOT IN $S
ORDER BY s.name, t.name;
"@ | Out-Null

    Save-Query $conn "Sequences" $dir "sequences.csv" @"
SELECT s.name AS sequence_schema, sq.name AS sequence_name, TYPE_NAME(sq.system_type_id) AS system_type,
       CONVERT(bigint, sq.start_value) AS start_value, CONVERT(bigint, sq.increment) AS increment,
       CONVERT(bigint, sq.minimum_value) AS minimum_value, CONVERT(bigint, sq.maximum_value) AS maximum_value,
       sq.is_cycling, sq.is_cached, sq.cache_size, CONVERT(bigint, sq.current_value) AS current_value
FROM sys.sequences sq JOIN sys.schemas s ON s.schema_id = sq.schema_id
ORDER BY s.name, sq.name;
"@ | Out-Null

    # Synonyms: a base object in another database or on a linked server is a
    # cross-boundary dependency.
    Save-Query $conn "Synonyms" $dir "synonyms.csv" @"
SELECT s.name AS synonym_schema, sy.name AS synonym_name, sy.base_object_name,
       PARSENAME(sy.base_object_name, 3) AS base_database, PARSENAME(sy.base_object_name, 4) AS base_server
FROM sys.synonyms sy JOIN sys.schemas s ON s.schema_id = sy.schema_id
ORDER BY s.name, sy.name;
"@ | Out-Null

    # E. Code objects — METADATA ONLY. The definition is measured (length, lines) and
    # searched for T-SQL constructs (counts), never copied into the bundle.
    Save-Query $conn "Code objects (metadata only)" $dir "modules.csv" @"
SELECT  s.name AS object_schema, o.name AS object_name, RTRIM(o.type) AS type, o.type_desc, o.create_date, o.modify_date,
        CASE WHEN m.object_id IS NOT NULL AND m.definition IS NULL THEN 1 ELSE 0 END AS is_encrypted,
        DATALENGTH(m.definition) / 2 AS definition_length,
        CASE WHEN m.definition IS NULL THEN NULL
             ELSE (DATALENGTH(m.definition) - DATALENGTH(REPLACE(m.definition, NCHAR(10), N''))) / 2 + 1 END AS line_count,
        m.uses_ansi_nulls, m.uses_quoted_identifier, m.is_schema_bound, m.is_recompiled,
        m.null_on_null_input, CASE WHEN m.execute_as_principal_id IS NOT NULL THEN 1 ELSE 0 END AS has_execute_as,
        (SELECT COUNT(*) FROM sys.parameters p WHERE p.object_id = o.object_id AND p.parameter_id > 0) AS parameter_count,
        (SELECT COUNT(*) FROM sys.parameters p WHERE p.object_id = o.object_id AND p.is_output = 1) AS output_parameter_count,
        (SELECT COUNT(*) FROM sys.parameters p JOIN sys.types ty ON ty.user_type_id = p.user_type_id
            WHERE p.object_id = o.object_id AND ty.is_table_type = 1) AS table_valued_parameter_count,
        CASE WHEN o.type = 'V' AND EXISTS (SELECT 1 FROM sys.indexes i WHERE i.object_id = o.object_id AND i.type = 1) THEN 1 ELSE 0 END AS is_indexed_view,
        am.assembly_id, asm.name AS assembly_name
FROM sys.objects o
JOIN sys.schemas s ON s.schema_id = o.schema_id
LEFT JOIN sys.sql_modules m ON m.object_id = o.object_id
LEFT JOIN sys.assembly_modules am ON am.object_id = o.object_id
LEFT JOIN sys.assemblies asm ON asm.assembly_id = am.assembly_id
WHERE o.is_ms_shipped = 0 AND s.name NOT IN $S
  AND o.type IN ('P','V','FN','IF','TF','TR','AF','PC','FS','FT','TA','X','RF')
ORDER BY s.name, o.name;
"@ | Out-Null

    # Occurrences of each T-SQL construct per code object: substring counts over the
    # definition, computed on the server, case-insensitive. Only the counts leave.
    $patterns = ($Script:CodePatterns.GetEnumerator() | ForEach-Object {
        "(N'$($_.Key)', N'$($_.Value.Replace("'", "''"))')" }) -join ",`n        "
    Save-Query $conn "T-SQL construct counts (no source text)" $dir "code_patterns.csv" @"
SELECT  s.name AS object_schema, o.name AS object_name, RTRIM(o.type) AS object_type, p.pattern_id,
        (DATALENGTH(m.definition) - DATALENGTH(REPLACE(m.definition COLLATE Latin1_General_CI_AI, p.needle, N''))) / DATALENGTH(p.needle) AS occurrences
FROM sys.sql_modules m
JOIN sys.objects o ON o.object_id = m.object_id
JOIN sys.schemas s ON s.schema_id = o.schema_id
CROSS APPLY (VALUES
        $patterns
    ) p(pattern_id, needle)
WHERE o.is_ms_shipped = 0 AND s.name NOT IN $S AND m.definition IS NOT NULL
  AND DATALENGTH(m.definition) > DATALENGTH(REPLACE(m.definition COLLATE Latin1_General_CI_AI, p.needle, N''))
ORDER BY s.name, o.name, p.pattern_id;
"@ | Out-Null

    # Cross-database and linked-server references, and references the engine cannot
    # resolve (dropped objects, dynamic names).
    Save-Query $conn "Cross-boundary dependencies" $dir "dependencies.csv" @"
SELECT  s.name AS referencing_schema, o.name AS referencing_object, o.type_desc AS referencing_type,
        d.referenced_server_name, d.referenced_database_name, d.referenced_schema_name, d.referenced_entity_name,
        d.is_ambiguous, d.is_caller_dependent,
        CASE WHEN d.referenced_id IS NULL AND d.referenced_database_name IS NULL AND d.referenced_server_name IS NULL THEN 1 ELSE 0 END AS is_unresolved
FROM sys.sql_expression_dependencies d
JOIN sys.objects o ON o.object_id = d.referencing_id
JOIN sys.schemas s ON s.schema_id = o.schema_id
WHERE o.is_ms_shipped = 0 AND s.name NOT IN $S
  AND (d.referenced_database_name IS NOT NULL OR d.referenced_server_name IS NOT NULL
       OR (d.referenced_id IS NULL AND d.referenced_class = 1
           AND d.referenced_entity_name NOT IN ('inserted', 'deleted')))
ORDER BY s.name, o.name, d.referenced_server_name, d.referenced_database_name, d.referenced_entity_name;
"@ | Out-Null

    Save-Query $conn "Triggers" $dir "triggers.csv" @"
SELECT  CASE WHEN tr.parent_class = 0 THEN 'DATABASE' ELSE s.name END AS table_schema,
        CASE WHEN tr.parent_class = 0 THEN NULL ELSE p.name END AS table_name,
        tr.name AS trigger_name, tr.parent_class_desc, tr.type_desc, tr.is_disabled,
        tr.is_instead_of_trigger, tr.is_not_for_replication,
        STUFF((SELECT ',' + te.type_desc FROM sys.trigger_events te WHERE te.object_id = tr.object_id
               ORDER BY te.type_desc FOR XML PATH(''), TYPE).value('.', 'nvarchar(max)'), 1, 1, '') AS events
FROM sys.triggers tr
LEFT JOIN sys.objects p ON p.object_id = tr.parent_id
LEFT JOIN sys.schemas s ON s.schema_id = p.schema_id
WHERE tr.is_ms_shipped = 0 AND (tr.parent_class = 0 OR s.name NOT IN $S)
ORDER BY 1, 2, tr.name;
"@ | Out-Null

    # F. Features without a PostgreSQL equivalent
    Save-Query $conn "CLR assemblies" $dir "assemblies.csv" @"
SELECT a.name, a.permission_set_desc, a.is_visible, a.create_date, a.clr_name,
       (SELECT COUNT(*) FROM sys.assembly_modules am WHERE am.assembly_id = a.assembly_id) AS module_count,
       (SELECT COUNT(*) FROM sys.assembly_types at WHERE at.assembly_id = a.assembly_id) AS type_count
FROM sys.assemblies a WHERE a.is_user_defined = 1 ORDER BY a.name;
"@ | Out-Null

    Save-Query $conn "XML schema collections" $dir "xml_schema_collections.csv" @"
SELECT s.name AS collection_schema, x.name AS collection_name,
       (SELECT COUNT(*) FROM sys.column_xml_schema_collection_usages u WHERE u.xml_collection_id = x.xml_collection_id) AS column_usages,
       (SELECT COUNT(*) FROM sys.parameter_xml_schema_collection_usages u WHERE u.xml_collection_id = x.xml_collection_id) AS parameter_usages
FROM sys.xml_schema_collections x JOIN sys.schemas s ON s.schema_id = x.schema_id
WHERE x.schema_id <> SCHEMA_ID('sys') ORDER BY s.name, x.name;
"@ | Out-Null

    Save-Query $conn "Full-text indexes" $dir "fulltext_indexes.csv" @"
SELECT s.name AS table_schema, t.name AS table_name, c.name AS catalog_name, fi.is_enabled,
       fi.change_tracking_state_desc, fi.has_crawl_completed,
       (SELECT COUNT(*) FROM sys.fulltext_index_columns fc WHERE fc.object_id = fi.object_id) AS column_count,
       (SELECT COUNT(DISTINCT fc.language_id) FROM sys.fulltext_index_columns fc WHERE fc.object_id = fi.object_id) AS language_count
FROM sys.fulltext_indexes fi
JOIN sys.tables t ON t.object_id = fi.object_id
JOIN sys.schemas s ON s.schema_id = t.schema_id
LEFT JOIN sys.fulltext_catalogs c ON c.fulltext_catalog_id = fi.fulltext_catalog_id
ORDER BY s.name, t.name;
"@ | Out-Null

    Save-Query $conn "Service Broker objects" $dir "service_broker.csv" @"
SELECT 'queue' AS kind, COUNT(*) AS object_count FROM sys.service_queues WHERE is_ms_shipped = 0
UNION ALL SELECT 'service', COUNT(*) FROM sys.services WHERE service_id > 3
UNION ALL SELECT 'contract', COUNT(*) FROM sys.service_contracts WHERE service_contract_id > 3
UNION ALL SELECT 'message_type', COUNT(*) FROM sys.service_message_types WHERE message_type_id > 3
UNION ALL SELECT 'route', COUNT(*) FROM sys.routes WHERE name <> 'AutoCreatedLocal'
UNION ALL SELECT 'conversation', COUNT(*) FROM sys.conversation_endpoints;
"@ | Out-Null

    Save-Query $conn "External data sources (PolyBase)" $dir "external_data_sources.csv" @"
SELECT name, type_desc, CASE WHEN credential_id IS NOT NULL THEN 1 ELSE 0 END AS has_credential,
       (SELECT COUNT(*) FROM sys.external_tables et WHERE et.data_source_id = eds.data_source_id) AS external_table_count
FROM sys.external_data_sources eds ORDER BY name;
"@ | Out-Null

    # Edition-only features actually persisted in this database (Enterprise/Standard
    # gates; per database by design).
    Save-Query $conn "Edition-specific features in use" $dir "sku_features.csv" @"
SELECT feature_name, feature_id FROM sys.dm_db_persisted_sku_features ORDER BY feature_name;
"@ | Out-Null

    # G. Security model (principals and policies; never secrets)
    Save-Query $conn "Database users (no secrets)" $dir "database_principals.csv" @"
SELECT p.name, p.type_desc, p.authentication_type_desc, p.default_schema_name, p.create_date,
       CASE WHEN p.sid IS NOT NULL AND p.type IN ('S','U','G') AND p.authentication_type_desc = 'INSTANCE'
                 AND NOT EXISTS (SELECT 1 FROM sys.server_principals sp WHERE sp.sid = p.sid) THEN 1 ELSE 0 END AS is_orphaned,
       STUFF((SELECT ',' + r.name FROM sys.database_role_members rm JOIN sys.database_principals r ON r.principal_id = rm.role_principal_id
              WHERE rm.member_principal_id = p.principal_id ORDER BY r.name FOR XML PATH(''), TYPE).value('.', 'nvarchar(max)'), 1, 1, '') AS roles
FROM sys.database_principals p
WHERE p.type IN ('S','U','G','C','K','E','X','A') AND p.is_fixed_role = 0
  AND p.name NOT IN ('dbo','guest','INFORMATION_SCHEMA','sys','public')
ORDER BY p.name;
"@ | Out-Null

    Save-Query $conn "Security features (RLS, Always Encrypted, keys)" $dir "security_features.csv" @"
SELECT 'row_level_security_policy' AS feature, COUNT(*) AS object_count FROM sys.security_policies
UNION ALL SELECT 'column_encryption_key', COUNT(*) FROM sys.column_encryption_keys
UNION ALL SELECT 'column_master_key', COUNT(*) FROM sys.column_master_keys
UNION ALL SELECT 'symmetric_key', COUNT(*) FROM sys.symmetric_keys WHERE name NOT LIKE '##%'
UNION ALL SELECT 'asymmetric_key', COUNT(*) FROM sys.asymmetric_keys
UNION ALL SELECT 'certificate', COUNT(*) FROM sys.certificates WHERE name NOT LIKE '##%'
UNION ALL SELECT 'database_audit_specification', COUNT(*) FROM sys.database_audit_specifications
UNION ALL SELECT 'application_role', COUNT(*) FROM sys.database_principals WHERE type = 'A';
"@ | Out-Null

    # H. Workload per table since start: which tables are hot, read-only or idle.
    Save-Query $conn "Table usage since start (top 500)" $dir "table_usage.csv" @"
SELECT TOP 500 s.name AS table_schema, t.name AS table_name,
       SUM(CONVERT(bigint, u.user_seeks)) AS user_seeks, SUM(CONVERT(bigint, u.user_scans)) AS user_scans,
       SUM(CONVERT(bigint, u.user_lookups)) AS user_lookups, SUM(CONVERT(bigint, u.user_updates)) AS user_updates,
       MAX(u.last_user_seek) AS last_user_seek, MAX(u.last_user_scan) AS last_user_scan,
       MAX(u.last_user_update) AS last_user_update
FROM sys.dm_db_index_usage_stats u
JOIN sys.tables t ON t.object_id = u.object_id
JOIN sys.schemas s ON s.schema_id = t.schema_id
WHERE u.database_id = DB_ID() AND t.is_ms_shipped = 0 AND s.name NOT IN $S
GROUP BY s.name, t.name
ORDER BY SUM(CONVERT(bigint, u.user_seeks + u.user_scans + u.user_lookups + u.user_updates)) DESC;
"@ | Out-Null

    # Top statements of this database by CPU (hashes and counters, never text). The
    # instance-level file covers every database on SQL Server; on Azure SQL Database
    # the plan cache is per database, so this is the one that has the application's load.
    Save-Query $conn "Query statistics (top 50, no text)" $dir "query_stats.csv" @"
SELECT TOP 50
       CONVERT(varchar(34), qs.query_hash, 1) AS query_hash,
       OBJECT_SCHEMA_NAME(st.objectid, st.dbid) AS object_schema,
       OBJECT_NAME(st.objectid, st.dbid) AS object_name,
       qs.execution_count, qs.total_worker_time, qs.total_elapsed_time,
       qs.total_logical_reads, qs.total_logical_writes, qs.total_rows,
       qs.creation_time, qs.last_execution_time
FROM sys.dm_exec_query_stats qs
CROSS APPLY sys.dm_exec_sql_text(qs.sql_handle) st
WHERE st.dbid = DB_ID()
ORDER BY qs.total_worker_time DESC;
"@ | Out-Null

    Save-Query $conn "Query Store state" $dir "query_store.csv" @"
SELECT actual_state_desc, desired_state_desc, query_capture_mode_desc, current_storage_size_mb, max_storage_size_mb
FROM sys.database_query_store_options;
"@ | Out-Null

    # L. PostgreSQL size estimate. The only step that reads user tables: it samples rows to
    # measure average column byte widths, and only per-table aggregates leave. Last, because
    # it is the slowest step; -NoSizeEstimate skips it (the file is then absent, which the
    # analysis reports as not collected).
    if ($NoSizeEstimate) {
        Write-Host "  – PostgreSQL size estimate (skipped: -NoSizeEstimate)" -ForegroundColor DarkGray
    } elseif (-not $features.PgSizeEstimate) {
        Save-NotApplicable "PostgreSQL size estimate" $dir "pg_size_estimate.csv" "needs SQL Server 2019 or later (UTF-8 byte measurement)"
    } else {
        $saved = $Script:QueryTimeoutSeconds
        $Script:QueryTimeoutSeconds = $Script:EstimateTimeoutSeconds
        try {
            Save-Query $conn "PostgreSQL size estimate (samples rows for byte widths)" $dir "pg_size_estimate.csv" (Get-PgSizeEstimateSql) | Out-Null
        } finally {
            $Script:QueryTimeoutSeconds = $saved
        }
    }
}

# ── PostgreSQL size estimate ──────────────────────────────────────────────────
# Adapted from estimate_pg_size.sql (field engineering). Model, per table, for the
# PostgreSQL 17 on-disk layout:
#   heap   per sampled row: 24 B header (+ null bitmap when the row has NULLs) + column
#          widths, MAXALIGNed to 8, + 4 B line pointer; padding between columns from the
#          column order; 8168 usable bytes and at most 291 tuples per page; + FSM and VM forks
#   index  entry = maxalign(8 + key and INCLUDE widths) + 4; leaves 90% full after a fresh
#          build, +1% internal pages; the SQL Server clustered index becomes heap + a btree
#   widths text = UTF-8 bytes + 1 (short varlena) or + 4; numeric = 3 + 2 per base-10000
#          digit group; values > 2000 B go to TOAST at a 0.5 compression ratio
# Rows are sampled (TABLESAMPLE, or TOP for small tables) under READ UNCOMMITTED; the
# dynamic SQL aggregates with AVG before anything is stored, so #w holds averages only.
# A table the login cannot read is kept with SQL Server's own average row size and a note.
# Not modelled: bloat after the load, WAL, columnstore / XML / spatial / full-text indexes.
# Writes only #temp tables; the result set is one row per table.
function Get-PgSizeEstimateSql {
    $S = $Script:SystemSchemasSql
    return @"
-- estimate_pg_size: samples rows for average byte widths; writes #temp tables only; one row per table leaves
SET NOCOUNT ON;
SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED;
DECLARE @sample_rows bigint = $($Script:EstimateSampleRows);
DECLARE @toast_ratio float  = 0.5;
DECLARE @btree_fill  float  = 0.90;

IF OBJECT_ID('tempdb..#cols') IS NOT NULL DROP TABLE #cols;
IF OBJECT_ID('tempdb..#w')    IS NOT NULL DROP TABLE #w;
IF OBJECT_ID('tempdb..#err')  IS NOT NULL DROP TABLE #err;
IF OBJECT_ID('tempdb..#pad')  IS NOT NULL DROP TABLE #pad;
IF OBJECT_ID('tempdb..#per')  IS NOT NULL DROP TABLE #per;
CREATE TABLE #cols (object_id int, column_id int, name sysname, kind char(1), fixed_w float, al int, num_type nvarchar(40), is_nullable bit);
CREATE TABLE #w (object_id int, column_id int, w float, toast float, nullfrac float, sampled bigint);
-- The database's collation, not tempdb's: the notes concatenate this with catalog strings.
CREATE TABLE #err (object_id int, message nvarchar(400) COLLATE DATABASE_DEFAULT);

/* columns -> PostgreSQL: kind F fixed | N numeric | S text | B binary | H hierarchyid (ltree) | V sql_variant */
INSERT #cols
SELECT c.object_id, c.column_id, c.name,
       CASE WHEN t.name IN ('decimal','numeric','money','smallmoney') THEN 'N'
            WHEN t.name IN ('char','varchar','text','nchar','nvarchar','ntext','xml','sysname') THEN 'S'
            WHEN t.name IN ('binary','varbinary','image','geography','geometry') THEN 'B'
            WHEN t.name = 'hierarchyid' THEN 'H' WHEN t.name = 'sql_variant' THEN 'V' ELSE 'F' END,
       CASE t.name WHEN 'bit' THEN 1 WHEN 'tinyint' THEN 2 WHEN 'smallint' THEN 2 WHEN 'int' THEN 4 WHEN 'bigint' THEN 8
                   WHEN 'real' THEN 4 WHEN 'float' THEN 8 WHEN 'date' THEN 4 WHEN 'time' THEN 8 WHEN 'datetime' THEN 8
                   WHEN 'datetime2' THEN 8 WHEN 'smalldatetime' THEN 8 WHEN 'datetimeoffset' THEN 8
                   WHEN 'uniqueidentifier' THEN 16 WHEN 'timestamp' THEN 9 ELSE 8 END,
       CASE t.name WHEN 'bit' THEN 1 WHEN 'tinyint' THEN 2 WHEN 'smallint' THEN 2 WHEN 'int' THEN 4 WHEN 'real' THEN 4
                   WHEN 'date' THEN 4 WHEN 'uniqueidentifier' THEN 1 WHEN 'timestamp' THEN 1 ELSE 8 END,
       CASE WHEN t.name = 'money' THEN 'decimal(19,4)' WHEN t.name = 'smallmoney' THEN 'decimal(10,4)'
            WHEN t.name IN ('decimal','numeric') THEN CONCAT('decimal(38,', c.scale, ')') END,
       c.is_nullable
FROM sys.columns c
JOIN sys.tables tb ON tb.object_id = c.object_id AND tb.is_ms_shipped = 0
JOIN sys.schemas sc ON sc.schema_id = tb.schema_id AND sc.name NOT IN $S
JOIN sys.types ut ON ut.user_type_id = c.user_type_id
CROSS APPLY (SELECT CASE WHEN ut.is_user_defined = 1 AND ut.is_assembly_type = 0 THEN TYPE_NAME(ut.system_type_id) ELSE ut.name END AS name) t;

/* sample each table once: per-column average widths and the average aligned tuple size */
DECLARE @oid int, @rows bigint, @src nvarchar(600), @apply nvarchar(max), @vals nvarchar(max), @nulls nvarchar(max),
        @hb int, @from nvarchar(max), @sql nvarchar(max), @run nvarchar(max);
DECLARE tcur CURSOR LOCAL FAST_FORWARD FOR
    SELECT t.object_id, SUM(p.rows) FROM sys.tables t
    JOIN sys.schemas sc ON sc.schema_id = t.schema_id AND sc.name NOT IN $S
    JOIN sys.partitions p ON p.object_id = t.object_id AND p.index_id IN (0, 1)
    WHERE t.is_ms_shipped = 0 GROUP BY t.object_id;
OPEN tcur; FETCH NEXT FROM tcur INTO @oid, @rows;
WHILE @@FETCH_STATUS = 0
BEGIN
    SELECT @apply = NULL, @vals = NULL, @nulls = NULL;
    WITH cc AS (
        SELECT *, CONCAT('s.', QUOTENAME(name)) AS col FROM #cols WHERE object_id = @oid
    ), ex AS (
        SELECT column_id, kind, al, col,
               CASE kind   -- helper applies: raw value v (bytes or numeric text), never stored
                 WHEN 'N' THEN CONCAT(' CROSS APPLY (SELECT CONVERT(varchar(60), ABS(CAST(', col, ' AS ', num_type, '))) AS v) a', column_id,
                                      ' CROSS APPLY (SELECT CHARINDEX(''.'', a', column_id, '.v) AS p) b', column_id,
                                      ' CROSS APPLY (SELECT CASE WHEN b', column_id, '.p > 0 THEN LEFT(a', column_id, '.v, b', column_id, '.p - 1) ELSE a', column_id, '.v END AS ip,',
                                      ' CASE WHEN b', column_id, '.p > 0 THEN SUBSTRING(a', column_id, '.v, b', column_id, '.p + 1, 60) ELSE '''' END AS fp) c', column_id)
                 WHEN 'S' THEN CONCAT(' CROSS APPLY (SELECT CAST(DATALENGTH(CAST(CAST(', col, ' AS nvarchar(max)) COLLATE Latin1_General_100_CI_AS_SC_UTF8 AS varchar(max))) AS float) AS v) a', column_id)
                 WHEN 'B' THEN CONCAT(' CROSS APPLY (SELECT CAST(DATALENGTH(', col, ') AS float) AS v) a', column_id)
                 WHEN 'H' THEN CONCAT(' CROSS APPLY (SELECT CAST(LEN(', col, '.ToString()) AS float) AS v) a', column_id)
                 WHEN 'V' THEN CONCAT(' CROSS APPLY (SELECT CAST(DATALENGTH(', col, ') AS float) AS v) a', column_id)
                 ELSE '' END AS pre,
               CASE kind   -- PostgreSQL in-row width (w) and TOAST bytes (t)
                 WHEN 'F' THEN CONCAT('CASE WHEN ', col, ' IS NULL THEN 0 ELSE ', fixed_w, ' END AS w, 0 AS t')
                 WHEN 'N' THEN CONCAT('CASE WHEN a', column_id, '.v IS NULL THEN 0 ELSE 3 + 2 * (',
                                      'CASE WHEN c', column_id, '.ip IN (''0'', '''') THEN 0 ELSE CEILING(LEN(c', column_id, '.ip) / 4.0) END + ',
                                      'CASE WHEN c', column_id, '.fp LIKE ''%[1-9]%'' THEN CEILING((LEN(c', column_id, '.fp) - PATINDEX(''%[^0]%'', REVERSE(c', column_id, '.fp)) + 1) / 4.0) ELSE 0 END) END AS w, 0 AS t')
                 ELSE CONCAT('CASE WHEN a', column_id, '.v IS NULL THEN 0 WHEN a', column_id, '.v > 2000 THEN 18 WHEN a', column_id, '.v < 127 THEN a', column_id, '.v + 1 ELSE a', column_id, '.v + 4 END AS w, ',
                             'CASE WHEN a', column_id, '.v > 2000 THEN a', column_id, '.v * ', @toast_ratio, ' ELSE 0 END AS t') END AS wt
        FROM cc
    )
    SELECT @apply = STRING_AGG(CAST(CONCAT(pre, ' CROSS APPLY (SELECT ', wt, ') w', column_id) AS nvarchar(max)), '') WITHIN GROUP (ORDER BY column_id),
           @vals  = STRING_AGG(CAST(CONCAT('(', column_id, ', w', column_id, '.w, w', column_id, '.t, 0)') AS nvarchar(max)), ', ')
    FROM ex;
    SELECT @nulls = STRING_AGG(CAST(CONCAT('s.', QUOTENAME(name), ' IS NULL') AS nvarchar(max)), ' OR ') FROM #cols WHERE object_id = @oid AND is_nullable = 1;
    SET @hb = CEILING((23 + CEILING((SELECT COUNT(*) FROM #cols WHERE object_id = @oid) / 8.0)) / 8.0) * 8;

    IF @vals IS NOT NULL
    BEGIN
        SET @src  = CONCAT(QUOTENAME(OBJECT_SCHEMA_NAME(@oid)), '.', QUOTENAME(OBJECT_NAME(@oid)));
        SET @from = CONCAT(N'(SELECT {top} * FROM ', @src, ' {sample}) s', @apply,
                           ' CROSS APPLY (SELECT CASE WHEN ', ISNULL(@nulls, '1 = 0'), ' THEN 1 ELSE 0 END AS anynull) z');
        SET @sql  = CONCAT(N'INSERT #w SELECT @oid, v.c, AVG(CAST(v.w AS float)), AVG(CAST(v.t AS float)), AVG(CAST(v.n AS float)), COUNT_BIG(*) FROM ',
                           @from, ' CROSS APPLY (VALUES (0, 0, 0, z.anynull), ', @vals, ') v(c, w, t, n) GROUP BY v.c;',
                           ' INSERT #w SELECT @oid, -1, AVG(CEILING((CASE WHEN z.anynull = 1 THEN ', @hb, ' ELSE 24 END + rs.s) / 8.0) * 8 + 4), 0, 0, COUNT_BIG(*) FROM ', @from,
                           ' CROSS APPLY (SELECT SUM(CAST(v.w AS float)) AS s FROM (VALUES (0, 0, 0, 0), ', @vals, ') v(c, w, t, n)) rs;');
        BEGIN TRY
            IF @rows > @sample_rows
            BEGIN
                SET @run = REPLACE(REPLACE(@sql, '{top}', ''), '{sample}',
                           CONCAT('TABLESAMPLE (', CAST(CAST(100.0 * @sample_rows / @rows AS decimal(12, 6)) AS varchar(20)), ' PERCENT) REPEATABLE (42)'));
                EXEC sp_executesql @run, N'@oid int', @oid = @oid;
            END
            IF NOT EXISTS (SELECT 1 FROM #w WHERE object_id = @oid AND column_id = -1 AND w IS NOT NULL)
            BEGIN
                DELETE #w WHERE object_id = @oid;
                SET @run = REPLACE(REPLACE(@sql, '{top}', CONCAT('TOP (', @sample_rows, ')')), '{sample}', '');
                EXEC sp_executesql @run, N'@oid int', @oid = @oid;
            END
        END TRY
        BEGIN CATCH
            -- Typically no SELECT permission on this table: keep it, unsampled, with a note.
            DELETE #w WHERE object_id = @oid;
            INSERT #err VALUES (@oid, LEFT(ERROR_MESSAGE(), 400));
        END CATCH
    END
    FETCH NEXT FROM tcur INTO @oid, @rows;
END
CLOSE tcur; DEALLOCATE tcur;

/* alignment padding between columns, from average widths in column order (fixed types align 2/4/8, varlena 1 or 4) */
WITH ord AS (
    SELECT c.object_id, w.w, CASE WHEN c.kind = 'F' THEN c.al WHEN c.kind = 'N' THEN 1 WHEN w.w > 127 AND w.w <> 18 THEN 4 ELSE 1 END AS a,
           ROW_NUMBER() OVER (PARTITION BY c.object_id ORDER BY c.column_id) AS rn
    FROM #cols c JOIN #w w ON w.object_id = c.object_id AND w.column_id = c.column_id WHERE w.w > 0
), walk AS (
    SELECT object_id, rn, CAST(w AS float) AS o, CAST(w AS float) AS s FROM ord WHERE rn = 1
    UNION ALL
    SELECT o.object_id, o.rn, CEILING(k.o / o.a) * o.a + o.w, k.s + o.w FROM walk k JOIN ord o ON o.object_id = k.object_id AND o.rn = k.rn + 1
)
SELECT object_id, MAX(o) - MAX(s) AS pad INTO #pad FROM walk GROUP BY object_id OPTION (MAXRECURSION 2000);

/* per-table estimate */
WITH tb AS (
    SELECT t.object_id, OBJECT_SCHEMA_NAME(t.object_id) AS sch, t.name AS tbl,
           (SELECT SUM(rows) FROM sys.partitions p WHERE p.object_id = t.object_id AND p.index_id IN (0, 1)) AS rows_,
           (SELECT SUM(used_page_count) * 8192.0 FROM sys.dm_db_partition_stats s WHERE s.object_id = t.object_id AND s.index_id IN (0, 1)) AS sql_data_b,
           (SELECT ISNULL(SUM(used_page_count), 0) * 8192.0 FROM sys.dm_db_partition_stats s WHERE s.object_id = t.object_id AND s.index_id > 1) AS sql_idx_b,
           (SELECT MAX(data_compression_desc) FROM sys.partitions p WHERE p.object_id = t.object_id AND p.data_compression_desc <> 'NONE') AS compression
    FROM sys.tables t JOIN sys.schemas sc ON sc.schema_id = t.schema_id AND sc.name NOT IN $S
    WHERE t.is_ms_shipped = 0
), heap AS (
    SELECT tb.*,
           ISNULL((SELECT SUM(toast) FROM #w WHERE #w.object_id = tb.object_id AND column_id > 0), 0) AS toastw,
           ISNULL((SELECT sampled FROM #w WHERE #w.object_id = tb.object_id AND column_id = 0), 0) AS sampled,
           sw.w AS sampled_w,
           -- Unsampled table, or a sampled width of 0 (no row visible to the login under row-level
           -- security, or every sampled value masked): SQL Server's own average row size stands in.
           -- Never below the 28-byte minimum (header and line pointer), so the page arithmetic
           -- below cannot divide by zero.
           CASE WHEN tw.v < 28 THEN 28 ELSE tw.v END AS tuple_b
    FROM tb
    CROSS APPLY (SELECT (SELECT w FROM #w WHERE #w.object_id = tb.object_id AND column_id = -1) AS w) sw
    CROSS APPLY (SELECT COALESCE(NULLIF(sw.w, 0) + ISNULL((SELECT pad FROM #pad WHERE #pad.object_id = tb.object_id), 0),
                                 CASE WHEN tb.rows_ > 0 AND tb.sql_data_b > 0 THEN CEILING(tb.sql_data_b / tb.rows_ / 8.0) * 8 + 4 ELSE 28 END) AS v) tw
), idx AS (
    SELECT i.object_id, i.type,
           (SELECT SUM(rows) FROM sys.partitions p WHERE p.object_id = i.object_id AND p.index_id = i.index_id) AS irows,
           (SELECT SUM(used_page_count) * 8192.0 FROM sys.dm_db_partition_stats s WHERE s.object_id = i.object_id AND s.index_id = i.index_id) AS sql_b,
           CEILING((8 + ISNULL((SELECT SUM(w.w) FROM sys.index_columns ic JOIN #w w ON w.object_id = ic.object_id AND w.column_id = ic.column_id
                                WHERE ic.object_id = i.object_id AND ic.index_id = i.index_id AND (i.type = 2 OR ic.key_ordinal > 0)), 0)) / 8.0) * 8 + 4 AS entry_b,
           CASE WHEN EXISTS (SELECT 1 FROM #w WHERE #w.object_id = i.object_id AND column_id = -1) THEN 1 ELSE 0 END AS sampled
    FROM sys.indexes i JOIN sys.tables t ON t.object_id = i.object_id AND t.is_ms_shipped = 0
    JOIN sys.schemas sc ON sc.schema_id = t.schema_id AND sc.name NOT IN $S
    WHERE i.type IN (1, 2) AND i.is_disabled = 0 AND i.is_hypothetical = 0
), idxsz AS (
    SELECT object_id, type,
           CASE WHEN sampled = 1
                THEN (CEILING(CEILING(irows / FLOOR(8152 * @btree_fill / entry_b)) * 1.01) + 1) * 8192.0 + CASE WHEN irows = 0 THEN 8192 ELSE 0 END
                ELSE ISNULL(sql_b, 0) END AS pg_b   -- unsampled: the SQL Server index size stands in
    FROM idx WHERE irows IS NOT NULL
), per AS (
    SELECT h.object_id, h.sch, h.tbl, h.rows_, h.sampled, h.sampled_w, h.tuple_b, h.sql_data_b, h.sql_idx_b, h.compression,
           CEILING(h.rows_ / CASE WHEN FLOOR(8168 / h.tuple_b) > 291 THEN 291 ELSE FLOOR(8168 / h.tuple_b) END) * 8192.0
             + CASE WHEN h.rows_ > 0 THEN 3 * 8192 ELSE 0 END AS pg_heap_b,                          -- + FSM and VM forks
           h.rows_ * h.toastw AS pg_toast_b,
           ISNULL((SELECT SUM(pg_b) FROM idxsz x WHERE x.object_id = h.object_id AND x.type = 1), 0) AS pg_clustered_b,
           ISNULL((SELECT SUM(pg_b) FROM idxsz x WHERE x.object_id = h.object_id AND x.type = 2), 0) AS pg_other_idx_b,
           (SELECT STRING_AGG(i.type_desc, ', ') FROM sys.indexes i WHERE i.object_id = h.object_id AND i.type NOT IN (0, 1, 2)) AS skipped_idx,
           (SELECT MAX(message) FROM #err e WHERE e.object_id = h.object_id) AS sample_error
    FROM heap h
)
SELECT sch AS table_schema, tbl AS table_name, rows_ AS row_count, sampled AS sampled_rows,
       CAST(tuple_b AS decimal(10, 1)) AS pg_tuple_bytes,
       CAST(sql_data_b + sql_idx_b AS bigint) AS sql_used_bytes,
       CAST(pg_heap_b AS bigint) AS pg_heap_bytes,
       CAST(pg_toast_b AS bigint) AS pg_toast_bytes,
       CAST(pg_clustered_b AS bigint) AS pg_pk_index_bytes,
       CAST(pg_other_idx_b AS bigint) AS pg_other_index_bytes,
       CAST(pg_heap_b + pg_toast_b + pg_clustered_b + pg_other_idx_b AS bigint) AS pg_total_bytes,
       -- Every arm in the database's collation: catalog strings and #err would otherwise conflict
       -- on a server whose collation differs from the database's (common on Azure).
       CONCAT_WS('; ', CASE WHEN compression IS NOT NULL THEN CONCAT('source compression ', compression, ': PostgreSQL larger') COLLATE DATABASE_DEFAULT END,
                       CASE WHEN skipped_idx IS NOT NULL THEN CONCAT('not modelled: ', skipped_idx) COLLATE DATABASE_DEFAULT END,
                       CASE WHEN sample_error IS NOT NULL THEN CONCAT('not sampled: ', sample_error) COLLATE DATABASE_DEFAULT END,
                       CASE WHEN sample_error IS NULL AND sampled = 0 AND rows_ > 0
                            THEN 'not sampled: no row visible to the login (row-level security?); SQL Server row size used' COLLATE DATABASE_DEFAULT END,
                       CASE WHEN sampled > 0 AND ISNULL(sampled_w, 0) <= 0
                            THEN 'sampled width unusable (masked columns?); SQL Server row size used, UNMASK gives a measured width' COLLATE DATABASE_DEFAULT END) AS notes
INTO #per FROM per;

SELECT * FROM #per ORDER BY pg_total_bytes DESC;

DROP TABLE #per; DROP TABLE #pad; DROP TABLE #err; DROP TABLE #w; DROP TABLE #cols;
"@
}

# ── T-SQL constructs counted in code objects ──────────────────────────────────
# pattern_id -> substring searched (case- and accent-insensitive) in each module
# definition. Substrings, not regular expressions: counts are an effort indicator,
# the analysis side decides what each one means. Only the counts leave the server.
$Script:CodePatterns = [ordered]@{
    CURSOR            = ' CURSOR'
    DYNAMIC_SQL       = 'sp_executesql'
    EXEC_STRING       = 'EXEC('
    TEMP_TABLE        = ' #'
    GLOBAL_TEMP_TABLE = '##'
    TABLE_VARIABLE    = ' TABLE ('
    MERGE             = 'MERGE '
    TOP               = ' TOP '
    ISNULL            = 'ISNULL('
    GETDATE           = 'GETDATE('
    SYSDATETIME       = 'SYSDATETIME('
    GETUTCDATE        = 'GETUTCDATE('
    IDENTITY_FUNC     = '@@IDENTITY'
    SCOPE_IDENTITY    = 'SCOPE_IDENTITY('
    IDENT_CURRENT     = 'IDENT_CURRENT('
    TRY_CATCH         = 'BEGIN TRY'
    RAISERROR         = 'RAISERROR'
    THROW             = 'THROW '
    OUTPUT_CLAUSE     = 'OUTPUT INSERTED'
    OUTPUT_DELETED    = 'OUTPUT DELETED'
    INSERTED_DELETED  = 'DELETED.'
    NEWID             = 'NEWID('
    NEWSEQUENTIALID   = 'NEWSEQUENTIALID('
    ROWCOUNT          = '@@ROWCOUNT'
    ERROR_VAR         = '@@ERROR'
    IIF               = 'IIF('
    CHOOSE            = 'CHOOSE('
    COLLATE           = ' COLLATE '
    PIVOT             = ' PIVOT'
    APPLY             = ' APPLY '
    OPENQUERY         = 'OPENQUERY('
    OPENROWSET        = 'OPENROWSET('
    OPENDATASOURCE    = 'OPENDATASOURCE('
    OPENXML           = 'OPENXML('
    XP_CMDSHELL       = 'xp_cmdshell'
    SEND_DBMAIL       = 'sp_send_dbmail'
    SYSTEM_PROC       = 'sp_'
    WAITFOR           = 'WAITFOR '
    NOLOCK            = 'NOLOCK'
    TABLE_HINT        = 'WITH ('
    XML_METHOD_VALUE  = '.value('
    XML_METHOD_NODES  = '.nodes('
    XML_METHOD_QUERY  = '.query('
    XML_METHOD_EXIST  = '.exist('
    XML_METHOD_MODIFY = '.modify('
    FOR_XML           = 'FOR XML'
    FOR_JSON          = 'FOR JSON'
    OPENJSON          = 'OPENJSON('
    JSON_VALUE        = 'JSON_VALUE('
    JSON_QUERY        = 'JSON_QUERY('
    ISJSON            = 'ISJSON('
    STRING_AGG        = 'STRING_AGG('
    STRING_SPLIT      = 'STRING_SPLIT('
    FORMAT            = 'FORMAT('
    CONVERT           = 'CONVERT('
    CAST              = 'CAST('
    DATEADD           = 'DATEADD('
    DATEDIFF          = 'DATEDIFF('
    DATEPART          = 'DATEPART('
    DATENAME          = 'DATENAME('
    CHARINDEX         = 'CHARINDEX('
    PATINDEX          = 'PATINDEX('
    STUFF             = 'STUFF('
    LEN               = 'LEN('
    AT_TIME_ZONE      = 'AT TIME ZONE'
    HIERARCHYID       = 'hierarchyid'
    GEOGRAPHY         = 'geography'
    GEOMETRY          = 'geometry'
    SQL_VARIANT       = 'sql_variant'
    GOTO              = 'GOTO '
    WHILE_LOOP        = 'WHILE '
    INSERT_EXEC       = 'INSERT INTO #'
    BEGIN_TRAN        = 'BEGIN TRAN'
    SAVE_TRAN         = 'SAVE TRAN'
    XACT_ABORT        = 'XACT_ABORT'
    SET_NOCOUNT       = 'SET NOCOUNT'
    SET_ANSI          = 'SET ANSI_'
    SET_QUOTED        = 'SET QUOTED_IDENTIFIER'
    WITH_CTE          = 'WITH '
    WINDOW_OVER       = 'OVER ('
    CONTAINS_FREETEXT = 'CONTAINS('
    FREETEXT          = 'FREETEXT('
    SQUARE_BRACKET    = '['
    PLUS_CONCAT       = "+ '"
    FOUR_PART_DBO     = '.dbo.'
    LINKED_4PART      = '].['
    TEXTPTR           = 'TEXTPTR('
    WRITETEXT         = 'WRITETEXT'
    UPDATETEXT        = 'UPDATETEXT'
    FILESTREAM_PATH   = '.PathName('
    SEQUENCE_NEXT     = 'NEXT VALUE FOR'
    TABLESAMPLE       = 'TABLESAMPLE'
    CLR_CALL          = 'EXTERNAL NAME'
    EXECUTE_AS        = 'EXECUTE AS'
    SESSION_CONTEXT   = 'SESSION_CONTEXT('
    CONTEXT_INFO      = 'CONTEXT_INFO'
    TRIGGER_UPDATE    = 'UPDATE('
    COLUMNS_UPDATED   = 'COLUMNS_UPDATED('
    TRANCOUNT         = '@@TRANCOUNT'
    SPID              = '@@SPID'
    SERVERNAME        = '@@SERVERNAME'
    HOST_NAME         = 'HOST_NAME('
    SUSER_SNAME       = 'SUSER_SNAME('
    ORIGINAL_LOGIN    = 'ORIGINAL_LOGIN('
    FN_SPLIT_UDF      = 'dbo.fn_'
}

# ── Engine feature detection ───────────────────────────────────────────────────
# Which catalog columns exist. Gated on the engine edition first (Azure SQL
# Database and Managed Instance always run the latest engine but report
# ProductMajorVersion 12), then on the product major version.
function Get-EngineFeatures([int]$engineEdition, [int]$majorVersion) {
    $azure = $engineEdition -in 5, 8
    return @{
        MemoryOptimized = $azure -or $majorVersion -ge 12   # SQL Server 2014
        Temporal        = $azure -or $majorVersion -ge 13   # 2016: temporal, stretch, RLS, masking
        Masking         = $azure -or $majorVersion -ge 13
        AlwaysEncrypted = $azure -or $majorVersion -ge 13
        QueryStore      = $azure -or $majorVersion -ge 13
        External        = $azure -or $majorVersion -ge 13   # PolyBase external tables
        Graph           = $azure -or $majorVersion -ge 14   # 2017
        Ledger          = $azure -or $majorVersion -ge 16   # 2022
        PgSizeEstimate  = $azure -or $majorVersion -ge 15   # 2019: UTF-8 collations, STRING_AGG
    }
}

$Script:EngineEditionNames = @{
    1 = 'Personal/Desktop'; 2 = 'Standard'; 3 = 'Enterprise'; 4 = 'Express'
    5 = 'Azure SQL Database'; 6 = 'Azure Synapse Analytics'; 8 = 'Azure SQL Managed Instance'
    9 = 'Azure SQL Edge'; 11 = 'Azure Synapse serverless SQL pool'
}

# ── Derived workload rates (in-shell, from performance_counters.csv + sys_info.csv) ──
# Cumulative counters are meaningless without their time window, so they are paired
# with the uptime and emitted as per-second rates, like the other collectors do.
function Write-WorkloadRates([string]$dir) {
    $pc = Join-Path $dir "performance_counters.csv"
    $si = Join-Path $dir "sys_info.csv"
    $out = Join-Path $dir "workload_rates.csv"
    $header = '"uptime_seconds","batch_requests_per_sec","transactions_per_sec","compilations_per_sec","recompilations_per_sec","logins_per_sec","lock_waits_per_sec","deadlocks_per_sec","user_connections","page_life_expectancy","buffer_cache_hit_pct","total_server_memory_kb","target_server_memory_kb"'
    if (-not (Test-Path $pc) -or (Get-Content $pc -First 1) -like 'ERROR*' -or
        -not (Test-Path $si) -or (Get-Content $si -First 1) -like 'ERROR*') {
        Write-TextFile $out "ERROR: performance_counters.csv or sys_info.csv unavailable`n"
        Write-Skip "Workload rates (per-second)"
        return
    }
    $counters = Import-Csv $pc
    $uptime = [double](Import-Csv $si | Select-Object -First 1 -ExpandProperty uptime_seconds)
    function V([string]$name, [string]$instance = '') {
        $row = $counters | Where-Object { $_.counter_name -eq $name -and ($instance -eq '*' -or $_.instance_name -eq $instance) } | Select-Object -First 1
        if ($null -eq $row) { return $null }
        return [double]$row.cntr_value
    }
    function Rate($v) { if ($null -eq $v -or $uptime -le 0) { return '' } return ([math]::Round($v / $uptime, 2)).ToString([cultureinfo]::InvariantCulture) }
    function Num($v) { if ($null -eq $v) { return '' } return ([long]$v).ToString([cultureinfo]::InvariantCulture) }
    $hit = V 'Buffer cache hit ratio'; $hitBase = V 'Buffer cache hit ratio base'
    $hitPct = if ($null -ne $hit -and $hitBase -gt 0) { ([math]::Round(100.0 * $hit / $hitBase, 2)).ToString([cultureinfo]::InvariantCulture) } else { '' }
    $values = @(
        Num $uptime; Rate (V 'Batch Requests/sec'); Rate (V 'Transactions/sec' '_Total'); Rate (V 'SQL Compilations/sec')
        Rate (V 'SQL Re-Compilations/sec'); Rate (V 'Logins/sec'); Rate (V 'Lock Waits/sec' '_Total'); Rate (V 'Number of Deadlocks/sec' '_Total')
        Num (V 'User Connections'); Num (V 'Page life expectancy'); $hitPct; Num (V 'Total Server Memory (KB)'); Num (V 'Target Server Memory (KB)')
    )
    $line = ($values | ForEach-Object { '"' + $_ + '"' }) -join ','
    Write-TextFile $out ($header + "`n" + $line + "`n")
    Write-Ok "Workload rates (per-second)"
}

# ── Main ──────────────────────────────────────────────────────────────────────
function Invoke-Collection {
    $Script:Token = if ($AccessToken) { $AccessToken } else { $env:MSSQL_ACCESS_TOKEN }
    $Script:ConnString = New-ConnectionString

    Write-Host ""
    Write-Host "Lakebase Pre-Migration Data Collector (SQL Server)  v$Script:ScriptVersion"
    Write-Host ""
    $shown = New-Object System.Data.SqlClient.SqlConnectionStringBuilder($Script:ConnString)
    $who = if ($shown['Integrated Security'] -eq $true) { 'Windows identity' } elseif ($Script:Token) { 'access token' } else { $shown['User ID'] }
    Write-Step "Connecting to $($shown['Data Source']) (database $($shown['Initial Catalog'])) as $who ..."

    try {
        $conn = Open-Connection $null
    } catch {
        Write-Host ""
        Write-Host "Connection failed: $($_.Exception.Message)" -ForegroundColor Red
        Write-Host "  1. Verify the server name, port and login (set MSSQL_PWD or use -Credential)"
        Write-Host "  2. Check the firewall / security group allows TCP $(if ($Port) { $Port } else { 1433 }) from this machine"
        Write-Host "  3. Try -TrustServerCertificate if the TLS handshake fails, or -NoEncrypt for an old server"
        Write-Host "  4. On Azure SQL Database pass -Database <name>; on a named instance use -Server host\instance"
        exit 1
    }
    Write-Ok "Connected"

    # Engine identity drives feature gating and the database enumeration mode.
    $engineEdition = [int](Get-Scalar $conn "SELECT CONVERT(int, SERVERPROPERTY('EngineEdition'));")
    $productVersion = [string](Get-Scalar $conn "SELECT CONVERT(nvarchar(128), SERVERPROPERTY('ProductVersion'));")
    $majorVersion = [int]($productVersion.Split('.')[0])
    $edition = [string](Get-Scalar $conn "SELECT CONVERT(nvarchar(128), SERVERPROPERTY('Edition'));")
    $serverCollation = [string](Get-Scalar $conn "SELECT CONVERT(nvarchar(128), SERVERPROPERTY('Collation'));")
    $connectionDb = [string](Get-Scalar $conn "SELECT DB_NAME();")
    $features = Get-EngineFeatures $engineEdition $majorVersion
    $engineName = $Script:EngineEditionNames[$engineEdition]
    if (-not $engineName) { $engineName = "engine edition $engineEdition" }
    Write-Ok "SQL Server $productVersion — $edition ($engineName)"

    # Output folder
    $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $bundleName = "$($Script:BundlePrefix)_$stamp"
    $root = Join-Path (Resolve-Path $OutputDir).Path $bundleName
    New-Item -ItemType Directory -Path $root -Force | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $root "databases") -Force | Out-Null
    $Script:ErrorLog = Join-Path $root "error.log"
    New-Item -ItemType File -Path $Script:ErrorLog -Force | Out-Null

    # Discover databases
    Write-Host ""
    Write-Step "Discovering databases on the instance ..."
    # @(...) keeps an empty result an array: a function returning @() unrolls to nothing.
    $include = @(Split-CsvList $IncludeDatabases)
    $exclude = @(Split-CsvList $ExcludeDatabases)
    $candidates = @()
    if ($engineEdition -eq 5 -and $include.Count -gt 0) {
        # Azure SQL Database: one database per connection; assess the ones named.
        $candidates = $include
    } elseif ($engineEdition -eq 5 -and $connectionDb -ne 'master') {
        # Connected straight to a user database: assess that one.
        $candidates = @($connectionDb)
    } else {
        # Every online database the login can see. On Azure SQL Database (connected to
        # master) each one is then opened through its own connection; the ones the
        # login cannot open are skipped and logged.
        try {
            $t = Invoke-SqlQuery $conn @"
SELECT name FROM sys.databases
WHERE database_id > 4 AND state_desc = 'ONLINE' AND ($engineEdition = 5 OR HAS_DBACCESS(name) = 1)
ORDER BY name;
"@
            $candidates = @($t.Rows | ForEach-Object { [string]$_['name'] })
        } catch {
            Write-Fail "Could not enumerate databases — falling back to '$connectionDb' only"
            Add-Content -Path $Script:ErrorLog -Value "databases: $($_.Exception.Message)" -Encoding UTF8
            $candidates = @($connectionDb)
        }
    }
    $selected = @()
    $skipped = @()
    foreach ($db in $candidates) {
        if ($Script:SystemDatabases -contains $db) { continue }
        if ($include.Count -gt 0 -and $include -notcontains $db) { continue }
        if ($exclude -contains $db) { $skipped += $db; continue }
        $selected += $db
    }
    if ($selected.Count -eq 0) {
        if ($include.Count -gt 0 -or $exclude.Count -gt 0) {
            Write-Host "Error: no database matched the selection filters." -ForegroundColor Red
            exit 1
        }
        Write-Fail "No user database found; collecting instance-wide data only"
    } else {
        Write-Ok "Found $($selected.Count) database(s): $($selected -join ', ')"
    }

    # Instance-wide
    Write-Host ""
    Write-Step "Collecting instance-wide metadata (read-only, no row data copied) ..."
    Write-Host ""
    Collect-Instance $conn $root $engineEdition
    Write-WorkloadRates $root
    $conn.Close()

    # Per database
    $collected = @()   # @{ name; path }
    $usedDirs = @{}
    foreach ($db in $selected) {
        Write-Host ""
        Write-Step "Database: $db"
        $safe = Get-SafeName $db
        $dirName = $safe; $i = 1
        while ($usedDirs.ContainsKey($dirName)) { $dirName = "${safe}_$i"; $i++ }
        $usedDirs[$dirName] = $true
        $dbDir = Join-Path (Join-Path $root "databases") $dirName
        New-Item -ItemType Directory -Path $dbDir -Force | Out-Null
        try {
            $dbConn = Open-Connection $db
        } catch {
            $reason = $_.Exception
            while ($reason.InnerException) { $reason = $reason.InnerException }
            Write-Fail "Could not connect to '$db' — skipped ($($reason.Message -replace '\s+', ' '))"
            Add-Content -Path $Script:ErrorLog -Value "database ${db}: $($reason.Message)" -Encoding UTF8
            Remove-Item -Path $dbDir -Recurse -Force
            $skipped += $db
            continue
        }
        try {
            Collect-Database $dbConn $dbDir $db $features
        } finally {
            $dbConn.Close()
        }
        $collected += @{ name = $db; path = "databases/$dirName" }
    }

    # metadata.json
    $dbJson = ($collected | ForEach-Object {
        "    { `"name`": $(ConvertTo-JsonString $_.name), `"path`": $(ConvertTo-JsonString $_.path) }" }) -join ",`n"
    $skippedJson = ($skipped | ForEach-Object { ConvertTo-JsonString $_ }) -join ', '
    $portValue = if ($Port -gt 0) { $Port } elseif ($Server -match ',(\d+)$') { [int]$Matches[1] } else { 1433 }
    $versionFull = ''
    try { $versionFull = (Get-Content (Join-Path $root "version.txt") -Raw).Trim() } catch { }
    $metadata = @"
{
  "assessment_date": "$((Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ'))",
  "script_version": "$Script:ScriptVersion",
  "source_engine": "sqlserver",
  "bundle_layout": "multi-database",
  "db_type": $(ConvertTo-JsonString $DbType),
  "engine_edition": $engineEdition,
  "engine_edition_name": $(ConvertTo-JsonString $engineName),
  "edition": $(ConvertTo-JsonString $edition),
  "product_version": $(ConvertTo-JsonString $productVersion),
  "product_major_version": $majorVersion,
  "version_full": $(ConvertTo-JsonString $versionFull),
  "server_collation": $(ConvertTo-JsonString $serverCollation),
  "port": $portValue,
  "connection_database": $(ConvertTo-JsonString $connectionDb),
  "database_count": $($collected.Count),
  "databases": [
$dbJson
  ],
  "databases_skipped": [$skippedJson]
}
"@
    Write-TextFile (Join-Path $root "metadata.json") $metadata
    Write-Host ""
    Write-Ok "Metadata file"

    # Package
    Write-Step "Creating bundle ..."
    $zip = "$root.zip"
    if (Test-Path $zip) { Remove-Item $zip -Force }
    Compress-Archive -Path $root -DestinationPath $zip -CompressionLevel Optimal
    Write-Ok "Bundle created: $zip"

    $errors = @(Get-Content $Script:ErrorLog)
    Write-Host ""
    Write-Host "═══════════════════════════════════════════════════════════"
    Write-Host "  Assessment data collected successfully"
    Write-Host "═══════════════════════════════════════════════════════════"
    Write-Host ""
    Write-Host "  Upload this file to the Lakebase Toolkit, or send it to your Databricks Solution Architect:" -ForegroundColor Cyan
    Write-Host "    $zip"
    Write-Host ""
    Write-Host "  SQL Server     : $productVersion — $edition"
    Write-Host "  Engine         : $engineName"
    Write-Host "  Databases      : $($collected.Count) collected$(if ($skipped.Count) { ", $($skipped.Count) skipped" })"
    Write-Host "  Source type    : $DbType"
    Write-Host "  Output dir     : $root"
    if ($errors.Count -gt 0) {
        Write-Host ""
        Write-Host "  $($errors.Count) query(ies) were skipped — see $Script:ErrorLog" -ForegroundColor Yellow
        Write-Host "  (Usually a permission or version issue; the bundle is still usable.)" -ForegroundColor Yellow
    }
    Write-Host ""
}

if ($Help) { Show-Usage; exit 0 }
if ($MyInvocation.InvocationName -ne '.') {
    if (-not $Server -and -not $ConnectionString) { Show-Usage; exit 0 }
    Invoke-Collection
}
