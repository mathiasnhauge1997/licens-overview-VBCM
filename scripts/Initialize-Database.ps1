#Requires -Version 7.0

<#
.SYNOPSIS
    Initializes the SQLite database with the required schema for MS License data.

.DESCRIPTION
    Creates the SQLite database file and all required tables for storing:
    - User information
    - User-license relationships
    - Subscribed SKU information

.PARAMETER DatabasePath
    Path to the SQLite database file. Defaults to licenses.db in the database directory.

.EXAMPLE
    .\Initialize-Database.ps1
    .\Initialize-Database.ps1 -DatabasePath "C:\Data\licenses.db"
#>

param(
    [string]$DatabasePath = (Join-Path $PSScriptRoot "..\database\licenses.db")
)

# Ensure database directory exists
$dbDir = Split-Path -Path $DatabasePath -Parent
if (-not (Test-Path $dbDir)) {
    New-Item -ItemType Directory -Path $dbDir -Force | Out-Null
}

# SQL schema
$schema = @"
CREATE TABLE IF NOT EXISTS users (
    id TEXT PRIMARY KEY,
    displayName TEXT,
    userPrincipalName TEXT,
    mail TEXT,
    department TEXT,
    jobTitle TEXT,
    accountEnabled BOOLEAN,
    createdDateTime TEXT,
    lastPasswordChangeDateTime TEXT,
    onPremisesLastSyncDateTime TEXT,
    userType TEXT,
    extractionDate TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS user_licenses (
    userId TEXT NOT NULL,
    skuId TEXT NOT NULL,
    extractionDate TEXT NOT NULL,
    PRIMARY KEY (userId, skuId, extractionDate)
);

CREATE TABLE IF NOT EXISTS subscribed_skus (
    id TEXT PRIMARY KEY,
    skuId TEXT,
    skuPartNumber TEXT,
    capabilityStatus TEXT,
    consumedUnits INTEGER,
    appliesTo TEXT,
    subscriptionIds TEXT,
    Enabled_PrepaidUnits INTEGER,
    Suspended_PrepaidUnits INTEGER,
    Warning_PrepaidUnits INTEGER,
    LockedOut_PrepaidUnits INTEGER,
    servicePlans TEXT,
    extractionDate TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS idx_users_extractionDate ON users(extractionDate);
CREATE INDEX IF NOT EXISTS idx_user_licenses_extractionDate ON user_licenses(extractionDate);
CREATE INDEX IF NOT EXISTS idx_user_licenses_userId ON user_licenses(userId);
CREATE INDEX IF NOT EXISTS idx_subscribed_skus_extractionDate ON subscribed_skus(extractionDate);
"@

# Try multiple SQLite methods
$success = $false

# Method 1: Try sqlite3 command-line tool (most cross-platform)
$sqlite3Cmd = Get-Command sqlite3 -ErrorAction SilentlyContinue
if ($sqlite3Cmd) {
    try {
        Write-Host "Using sqlite3 command-line tool..." -ForegroundColor Gray
        $schema | & $sqlite3Cmd.Path $DatabasePath
        $success = $true
        Write-Host "Database initialized successfully using sqlite3 CLI" -ForegroundColor Green
    } catch {
        Write-Warning "Failed to use sqlite3 command-line tool: $_"
    }
}

# Method 2: Try System.Data.SQLite (Windows/.NET)
if (-not $success) {
    try {
        Add-Type -Path "System.Data.SQLite.dll" -ErrorAction Stop
        $connectionString = "Data Source=$DatabasePath;Version=3;"
        $connection = New-Object System.Data.SQLite.SQLiteConnection($connectionString)
        $connection.Open()
        $command = $connection.CreateCommand()
        $command.CommandText = $schema
        $command.ExecuteNonQuery() | Out-Null
        $connection.Close()
        $success = $true
        Write-Host "Database initialized successfully using System.Data.SQLite" -ForegroundColor Green
    } catch {
        Write-Warning "System.Data.SQLite not available: $_"
    }
}

# Method 3: Try PSSQLite module
if (-not $success) {
    try {
        Import-Module PSSQLite -ErrorAction Stop
        $connection = New-SQLiteConnection -DataSource $DatabasePath
        Invoke-SqliteQuery -SQLiteConnection $connection -Query $schema | Out-Null
        Close-SQLiteConnection -SQLiteConnection $connection
        $success = $true
        Write-Host "Database initialized successfully using PSSQLite module" -ForegroundColor Green
    } catch {
        Write-Warning "PSSQLite module not available: $_"
    }
}

if (-not $success) {
    Write-Warning "Could not initialize database. SQLite is not available."
    Write-Warning "Please install one of the following:"
    Write-Warning "  - sqlite3 command-line tool (recommended for cross-platform)"
    Write-Warning "  - System.Data.SQLite library"
    Write-Warning "  - PSSQLite PowerShell module: Install-Module -Name PSSQLite"
    Write-Warning ""
    Write-Warning "The script will continue with CSV-only mode."
    Write-Warning "Database file location: $DatabasePath"
    exit 0
}

Write-Host "`nDatabase created at: $DatabasePath" -ForegroundColor Green
