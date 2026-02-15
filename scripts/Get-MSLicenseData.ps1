#Requires -Version 7.0

<#
.SYNOPSIS
    Extracts Microsoft 365 license data from Graph API and stores it in SQLite and CSV files.

.DESCRIPTION
    This script:
    - Authenticates to Microsoft Graph API using app registration credentials
    - Retrieves user data with assigned licenses
    - Retrieves subscribed SKU information
    - Stores data in SQLite database and CSV files
    - Prevents duplicate imports for the same day

.PARAMETER ConfigPath
    Path to the .env configuration file. Defaults to .env in the parent directory.

.PARAMETER DatabasePath
    Path to the SQLite database file. Defaults to licenses.db in the database directory.

.EXAMPLE
    .\Get-MSLicenseData.ps1
    .\Get-MSLicenseData.ps1 -ConfigPath "C:\Config\.env" -DatabasePath "C:\Data\licenses.db"
#>

param(
    [string]$ConfigPath = (Join-Path $PSScriptRoot "..\.env"),
    [string]$DatabasePath = (Join-Path $PSScriptRoot "..\database\licenses.db")
)

# Set error action preference
$ErrorActionPreference = "Stop"

# Get script root for relative paths
$scriptRoot = $PSScriptRoot
$projectRoot = Split-Path -Path $scriptRoot -Parent

# Load environment variables
function Load-EnvironmentVariables {
    param([string]$EnvPath)
    
    if (-not (Test-Path $EnvPath)) {
        Write-Error "Configuration file not found: $EnvPath. Please copy .env.template to .env and populate with your values."
        exit 1
    }
    
    $envVars = @{}
    Get-Content $EnvPath | ForEach-Object {
        if ($_ -match '^\s*([^#][^=]+)=(.*)$') {
            $key = $matches[1].Trim()
            $value = $matches[2].Trim()
            $envVars[$key] = $value
        }
    }
    
    return $envVars
}

# Authenticate to Graph API
function Connect-GraphAPI {
    param(
        [string]$TenantId,
        [string]$ClientId,
        [string]$ClientSecret
    )
    
    $tokenEndpoint = "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token"
    
    $body = @{
        client_id     = $ClientId
        scope         = "https://graph.microsoft.com/.default"
        client_secret = $ClientSecret
        grant_type    = "client_credentials"
    }
    
    try {
        $response = Invoke-RestMethod -Uri $tokenEndpoint -Method Post -Body $body -ContentType "application/x-www-form-urlencoded"
        return $response.access_token
    } catch {
        Write-Error "Failed to authenticate to Graph API: $_"
        throw
    }
}

# Invoke Graph API with pagination support
function Invoke-GraphAPI {
    param(
        [string]$AccessToken,
        [string]$Endpoint,
        [string]$ApiVersion = "v1.0"
    )
    
    $baseUrl = "https://graph.microsoft.com/$ApiVersion"
    $uri = "$baseUrl/$Endpoint"
    $allResults = @()
    
    do {
        try {
            $headers = @{
                "Authorization" = "Bearer $AccessToken"
                "Content-Type" = "application/json"
            }
            
            $response = Invoke-RestMethod -Uri $uri -Method Get -Headers $headers
            
            if ($response.value) {
                $allResults += $response.value
            } else {
                $allResults += $response
            }
            
            # Check for next page
            $uri = $response.'@odata.nextLink'
        } catch {
            Write-Error "Failed to call Graph API endpoint: $_"
            throw
        }
    } while ($uri)
    
    return $allResults
}

# Check if data for today already exists
function Test-DataExistsForToday {
    param(
        [string]$DbPath,
        [string]$Date
    )
    
    if (-not (Test-Path $DbPath)) {
        return $false
    }
    
    # Try to check database first
    try {
        Add-Type -Path "System.Data.SQLite.dll" -ErrorAction SilentlyContinue
        [System.Reflection.Assembly]::LoadWithPartialName("System.Data.SQLite") | Out-Null
        
        $connectionString = "Data Source=$DbPath;Version=3;"
        $connection = New-Object System.Data.SQLite.SQLiteConnection($connectionString)
        $connection.Open()
        
        $command = $connection.CreateCommand()
        $command.CommandText = "SELECT COUNT(*) FROM users WHERE extractionDate = @date"
        $command.Parameters.AddWithValue("@date", $Date) | Out-Null
        
        $count = [int]$command.ExecuteScalar()
        $connection.Close()
        
        if ($count -gt 0) {
            return $true
        }
    } catch {
        # Database check failed, continue to CSV check
    }
    
    # Fall back to CSV check - derive project root from database path
    $dbDir = Split-Path -Path $DbPath -Parent
    $projectRoot = Split-Path -Path $dbDir -Parent
    $csvPath = Join-Path $projectRoot "csv\users\users_$Date.csv"
    return (Test-Path $csvPath)
}

# Get all users with assigned licenses
function Get-AllUsers {
    param(
        [string]$AccessToken,
        [string]$ApiVersion
    )
    
    $selectFields = "id,displayName,userPrincipalName,mail,department,jobTitle,accountEnabled,createdDateTime,lastPasswordChangeDateTime,onPremisesLastSyncDateTime,userType,assignedLicenses"
    $endpoint = "users?`$select=$selectFields"
    
    return Invoke-GraphAPI -AccessToken $AccessToken -Endpoint $endpoint -ApiVersion $ApiVersion
}

# Process user licenses - expand to one row per user-SKU pair
function Process-UserLicenses {
    param(
        [array]$Users
    )
    
    $userLicenses = @()
    
    foreach ($user in $Users) {
        if ($user.assignedLicenses -and $user.assignedLicenses.Count -gt 0) {
            foreach ($license in $user.assignedLicenses) {
                $userLicenses += [PSCustomObject]@{
                    userId = $user.id
                    skuId = $license.skuId
                }
            }
        }
    }
    
    return $userLicenses
}

# Get subscribed SKUs
function Get-SubscribedSkus {
    param(
        [string]$AccessToken,
        [string]$ApiVersion
    )
    
    return Invoke-GraphAPI -AccessToken $AccessToken -Endpoint "subscribedSkus" -ApiVersion $ApiVersion
}

# Write data to SQLite database
function Write-ToDatabase {
    param(
        [string]$DbPath,
        [array]$Users,
        [array]$UserLicenses,
        [array]$SubscribedSkus,
        [string]$ExtractionDate
    )
    
    if (-not (Test-Path $DbPath)) {
        Write-Host "Database not found. Please run Initialize-Database.ps1 first." -ForegroundColor Yellow
        return
    }
    
    $sqliteMethod = $null
    
    # Try to determine available SQLite method
    try {
        Add-Type -Path "System.Data.SQLite.dll" -ErrorAction Stop
        $sqliteMethod = "System.Data.SQLite"
    } catch {
        try {
            [System.Reflection.Assembly]::LoadWithPartialName("System.Data.SQLite") | Out-Null
            $sqliteMethod = "System.Data.SQLite"
        } catch {
            try {
                Import-Module PSSQLite -ErrorAction Stop
                $sqliteMethod = "PSSQLite"
            } catch {
                # Will fall back to CSV-only
            }
        }
    }
    
    if (-not $sqliteMethod) {
        Write-Warning "SQLite library not available. Skipping database write. Data will be written to CSV files only."
        return
    }
    
    try {
        if ($sqliteMethod -eq "PSSQLite") {
            $connection = New-SQLiteConnection -DataSource $DbPath
        } else {
            $connectionString = "Data Source=$DbPath;Version=3;"
            $connection = New-Object System.Data.SQLite.SQLiteConnection($connectionString)
            $connection.Open()
        }
        
        if ($sqliteMethod -eq "System.Data.SQLite") {
            $transaction = $connection.BeginTransaction()
        }
        
        try {
            if ($sqliteMethod -eq "PSSQLite") {
                # Insert users using PSSQLite
                foreach ($user in $Users) {
                    $query = "INSERT INTO users (id, displayName, userPrincipalName, mail, department, jobTitle, accountEnabled, createdDateTime, lastPasswordChangeDateTime, onPremisesLastSyncDateTime, userType, extractionDate) VALUES ('$($user.id -replace "'", "''")', '$($user.displayName -replace "'", "''")', '$($user.userPrincipalName -replace "'", "''")', '$($user.mail -replace "'", "''")', '$($user.department -replace "'", "''")', '$($user.jobTitle -replace "'", "''")', $([bool]$user.accountEnabled), '$($user.createdDateTime)', '$($user.lastPasswordChangeDateTime)', '$($user.onPremisesLastSyncDateTime)', '$($user.userType)', '$ExtractionDate')"
                    Invoke-SqliteQuery -SQLiteConnection $connection -Query $query | Out-Null
                }
                
                # Insert user licenses
                foreach ($license in $UserLicenses) {
                    $query = "INSERT INTO user_licenses (userId, skuId, extractionDate) VALUES ('$($license.userId -replace "'", "''")', '$($license.skuId -replace "'", "''")', '$ExtractionDate')"
                    Invoke-SqliteQuery -SQLiteConnection $connection -Query $query | Out-Null
                }
                
                # Insert subscribed SKUs
                foreach ($sku in $SubscribedSkus) {
                    if ($sku.prepaidUnits) {
                        $enabled = if ($null -ne $sku.prepaidUnits.enabled) { $sku.prepaidUnits.enabled } else { 0 }
                        $suspended = if ($null -ne $sku.prepaidUnits.suspended) { $sku.prepaidUnits.suspended } else { 0 }
                        $warning = if ($null -ne $sku.prepaidUnits.warning) { $sku.prepaidUnits.warning } else { 0 }
                        $lockedOut = if ($null -ne $sku.prepaidUnits.lockedOut) { $sku.prepaidUnits.lockedOut } else { 0 }
                    } else {
                        $enabled = 0
                        $suspended = 0
                        $warning = 0
                        $lockedOut = 0
                    }
                    $subscriptionIds = ($sku.subscriptionIds | ConvertTo-Json -Compress) -replace "'", "''"
                    $servicePlans = ($sku.servicePlans | ConvertTo-Json -Compress) -replace "'", "''"
                    
                    $query = "INSERT INTO subscribed_skus (id, skuId, skuPartNumber, capabilityStatus, consumedUnits, appliesTo, subscriptionIds, Enabled_PrepaidUnits, Suspended_PrepaidUnits, Warning_PrepaidUnits, LockedOut_PrepaidUnits, servicePlans, extractionDate) VALUES ('$($sku.id -replace "'", "''")', '$($sku.skuId -replace "'", "''")', '$($sku.skuPartNumber -replace "'", "''")', '$($sku.capabilityStatus -replace "'", "''")', $($sku.consumedUnits), '$($sku.appliesTo -replace "'", "''")', '$subscriptionIds', $enabled, $suspended, $warning, $lockedOut, '$servicePlans', '$ExtractionDate')"
                    Invoke-SqliteQuery -SQLiteConnection $connection -Query $query | Out-Null
                }
            } else {
                # Use System.Data.SQLite
                $command = $connection.CreateCommand()
                
                # Insert users
                $command.CommandText = @"
INSERT INTO users (id, displayName, userPrincipalName, mail, department, jobTitle, accountEnabled, createdDateTime, lastPasswordChangeDateTime, onPremisesLastSyncDateTime, userType, extractionDate)
VALUES (@id, @displayName, @userPrincipalName, @mail, @department, @jobTitle, @accountEnabled, @createdDateTime, @lastPasswordChangeDateTime, @onPremisesLastSyncDateTime, @userType, @extractionDate)
"@
                
                foreach ($user in $Users) {
                    $command.Parameters.Clear()
                    $command.Parameters.AddWithValue("@id", $user.id) | Out-Null
                    $command.Parameters.AddWithValue("@displayName", $user.displayName) | Out-Null
                    $command.Parameters.AddWithValue("@userPrincipalName", $user.userPrincipalName) | Out-Null
                    $command.Parameters.AddWithValue("@mail", $user.mail) | Out-Null
                    $command.Parameters.AddWithValue("@department", $user.department) | Out-Null
                    $command.Parameters.AddWithValue("@jobTitle", $user.jobTitle) | Out-Null
                    $command.Parameters.AddWithValue("@accountEnabled", [bool]$user.accountEnabled) | Out-Null
                    $command.Parameters.AddWithValue("@createdDateTime", $user.createdDateTime) | Out-Null
                    $command.Parameters.AddWithValue("@lastPasswordChangeDateTime", $user.lastPasswordChangeDateTime) | Out-Null
                    $command.Parameters.AddWithValue("@onPremisesLastSyncDateTime", $user.onPremisesLastSyncDateTime) | Out-Null
                    $command.Parameters.AddWithValue("@userType", $user.userType) | Out-Null
                    $command.Parameters.AddWithValue("@extractionDate", $ExtractionDate) | Out-Null
                    $command.ExecuteNonQuery() | Out-Null
                }
                
                # Insert user licenses
                $command.CommandText = @"
INSERT INTO user_licenses (userId, skuId, extractionDate)
VALUES (@userId, @skuId, @extractionDate)
"@
                
                foreach ($license in $UserLicenses) {
                    $command.Parameters.Clear()
                    $command.Parameters.AddWithValue("@userId", $license.userId) | Out-Null
                    $command.Parameters.AddWithValue("@skuId", $license.skuId) | Out-Null
                    $command.Parameters.AddWithValue("@extractionDate", $ExtractionDate) | Out-Null
                    $command.ExecuteNonQuery() | Out-Null
                }
                
                # Insert subscribed SKUs
                $command.CommandText = @"
INSERT INTO subscribed_skus (id, skuId, skuPartNumber, capabilityStatus, consumedUnits, appliesTo, subscriptionIds, Enabled_PrepaidUnits, Suspended_PrepaidUnits, Warning_PrepaidUnits, LockedOut_PrepaidUnits, servicePlans, extractionDate)
VALUES (@id, @skuId, @skuPartNumber, @capabilityStatus, @consumedUnits, @appliesTo, @subscriptionIds, @enabled, @suspended, @warning, @lockedOut, @servicePlans, @extractionDate)
"@
                
                foreach ($sku in $SubscribedSkus) {
                    $command.Parameters.Clear()
                    $command.Parameters.AddWithValue("@id", $sku.id) | Out-Null
                    $command.Parameters.AddWithValue("@skuId", $sku.skuId) | Out-Null
                    $command.Parameters.AddWithValue("@skuPartNumber", $sku.skuPartNumber) | Out-Null
                    $command.Parameters.AddWithValue("@capabilityStatus", $sku.capabilityStatus) | Out-Null
                    $command.Parameters.AddWithValue("@consumedUnits", $sku.consumedUnits) | Out-Null
                    $command.Parameters.AddWithValue("@appliesTo", $sku.appliesTo) | Out-Null
                    $command.Parameters.AddWithValue("@subscriptionIds", ($sku.subscriptionIds | ConvertTo-Json -Compress)) | Out-Null
                    
                    # Extract prepaidUnits
                    $enabled = 0
                    $suspended = 0
                    $warning = 0
                    $lockedOut = 0
                    
                    if ($sku.prepaidUnits) {
                        $enabled = if ($null -ne $sku.prepaidUnits.enabled) { $sku.prepaidUnits.enabled } else { 0 }
                        $suspended = if ($null -ne $sku.prepaidUnits.suspended) { $sku.prepaidUnits.suspended } else { 0 }
                        $warning = if ($null -ne $sku.prepaidUnits.warning) { $sku.prepaidUnits.warning } else { 0 }
                        $lockedOut = if ($null -ne $sku.prepaidUnits.lockedOut) { $sku.prepaidUnits.lockedOut } else { 0 }
                    }
                    
                    $command.Parameters.AddWithValue("@enabled", $enabled) | Out-Null
                    $command.Parameters.AddWithValue("@suspended", $suspended) | Out-Null
                    $command.Parameters.AddWithValue("@warning", $warning) | Out-Null
                    $command.Parameters.AddWithValue("@lockedOut", $lockedOut) | Out-Null
                    $command.Parameters.AddWithValue("@servicePlans", ($sku.servicePlans | ConvertTo-Json -Compress)) | Out-Null
                    $command.Parameters.AddWithValue("@extractionDate", $ExtractionDate) | Out-Null
                    $command.ExecuteNonQuery() | Out-Null
                }
                
                $transaction.Commit()
            }
            
            Write-Host "Data written to database successfully." -ForegroundColor Green
        } catch {
            if ($sqliteMethod -eq "System.Data.SQLite" -and $transaction) {
                $transaction.Rollback()
            }
            throw
        }
    } catch {
        Write-Warning "Failed to write to database: $_"
        Write-Warning "Data will only be written to CSV files."
    } finally {
        if ($connection) {
            if ($sqliteMethod -eq "PSSQLite") {
                Close-SQLiteConnection -SQLiteConnection $connection
            } else {
                $connection.Close()
            }
        }
    }
}

# Write data to CSV files
function Write-ToCSV {
    param(
        [string]$ProjectRoot,
        [array]$Users,
        [array]$UserLicenses,
        [array]$SubscribedSkus,
        [string]$ExtractionDate
    )
    
    $dateStr = $ExtractionDate
    
    # Ensure CSV directories exist
    $csvDirs = @(
        (Join-Path $ProjectRoot "csv\users"),
        (Join-Path $ProjectRoot "csv\user_licenses"),
        (Join-Path $ProjectRoot "csv\subscribed_skus")
    )
    
    foreach ($dir in $csvDirs) {
        if (-not (Test-Path $dir)) {
            New-Item -ItemType Directory -Path $dir -Force | Out-Null
        }
    }
    
    # Write users CSV
    if ($Users.Count -gt 0) {
        $usersPath = Join-Path $ProjectRoot "csv\users\users_$dateStr.csv"
        $Users | Select-Object id, displayName, userPrincipalName, mail, department, jobTitle, accountEnabled, createdDateTime, lastPasswordChangeDateTime, onPremisesLastSyncDateTime, userType | 
            ForEach-Object { 
                $_ | Add-Member -NotePropertyName "extractionDate" -NotePropertyValue $ExtractionDate -Force
                $_
            } | Export-Csv -Path $usersPath -NoTypeInformation -Encoding UTF8
        Write-Host "Users CSV written: $usersPath" -ForegroundColor Gray
    }
    
    # Write user licenses CSV
    if ($UserLicenses.Count -gt 0) {
        $licensesPath = Join-Path $ProjectRoot "csv\user_licenses\user_licenses_$dateStr.csv"
        $UserLicenses | ForEach-Object { 
            $_ | Add-Member -NotePropertyName "extractionDate" -NotePropertyValue $ExtractionDate -Force
            $_
        } | Export-Csv -Path $licensesPath -NoTypeInformation -Encoding UTF8
        Write-Host "User licenses CSV written: $licensesPath" -ForegroundColor Gray
    }
    
    # Write subscribed SKUs CSV
    if ($SubscribedSkus.Count -gt 0) {
        $skusPath = Join-Path $ProjectRoot "csv\subscribed_skus\subscribed_skus_$dateStr.csv"
        $SubscribedSkus | ForEach-Object {
            $sku = $_
            $prepaidUnits = $sku.prepaidUnits
            
            [PSCustomObject]@{
                id = $sku.id
                skuId = $sku.skuId
                skuPartNumber = $sku.skuPartNumber
                capabilityStatus = $sku.capabilityStatus
                consumedUnits = $sku.consumedUnits
                appliesTo = $sku.appliesTo
                subscriptionIds = ($sku.subscriptionIds | ConvertTo-Json -Compress)
                Enabled_PrepaidUnits = if ($null -ne $prepaidUnits.enabled) { $prepaidUnits.enabled } else { 0 }
                Suspended_PrepaidUnits = if ($null -ne $prepaidUnits.suspended) { $prepaidUnits.suspended } else { 0 }
                Warning_PrepaidUnits = if ($null -ne $prepaidUnits.warning) { $prepaidUnits.warning } else { 0 }
                LockedOut_PrepaidUnits = if ($null -ne $prepaidUnits.lockedOut) { $prepaidUnits.lockedOut } else { 0 }
                servicePlans = ($sku.servicePlans | ConvertTo-Json -Compress)
                extractionDate = $ExtractionDate
            }
        } | Export-Csv -Path $skusPath -NoTypeInformation -Encoding UTF8
        Write-Host "Subscribed SKUs CSV written: $skusPath" -ForegroundColor Gray
    }
}

# Main execution
try {
    Write-Host "Microsoft 365 License Data Extraction Script" -ForegroundColor Cyan
    Write-Host "============================================`n" -ForegroundColor Cyan
    
    # Load configuration
    Write-Host "Loading configuration..." -ForegroundColor Yellow
    $config = Load-EnvironmentVariables -EnvPath $ConfigPath
    
    $tenantId = $config['TENANT_ID']
    $clientId = $config['CLIENT_ID']
    $clientSecret = $config['CLIENT_SECRET']
    $apiVersion = if ($config['GRAPH_API_VERSION']) { $config['GRAPH_API_VERSION'] } else { "v1.0" }
    
    if (-not $tenantId -or -not $clientId -or -not $clientSecret) {
        Write-Error "Missing required configuration values. Please check your .env file."
        exit 1
    }
    
    # Get today's date in ISO format
    $extractionDate = (Get-Date).ToString("yyyy-MM-dd")
    
    # Check if data already exists for today
    Write-Host "Checking for existing data..." -ForegroundColor Yellow
    if (Test-DataExistsForToday -DbPath $DatabasePath -Date $extractionDate) {
        Write-Host "Data already imported today" -ForegroundColor Yellow
        exit 0
    }
    
    # Authenticate
    Write-Host "Authenticating to Microsoft Graph API..." -ForegroundColor Yellow
    $accessToken = Connect-GraphAPI -TenantId $tenantId -ClientId $clientId -ClientSecret $clientSecret
    Write-Host "Authentication successful.`n" -ForegroundColor Green
    
    # Get users with assigned licenses
    Write-Host "Fetching users with assigned licenses..." -ForegroundColor Yellow
    $users = Get-AllUsers -AccessToken $accessToken -ApiVersion $apiVersion
    Write-Host "  Found $($users.Count) users" -ForegroundColor Gray
    
    # Process user licenses
    Write-Host "Processing user licenses..." -ForegroundColor Yellow
    $userLicenses = Process-UserLicenses -Users $users
    Write-Host "  Found $($userLicenses.Count) user-license assignments" -ForegroundColor Gray
    
    # Get subscribed SKUs
    Write-Host "Fetching subscribed SKUs..." -ForegroundColor Yellow
    $subscribedSkus = Get-SubscribedSkus -AccessToken $accessToken -ApiVersion $apiVersion
    Write-Host "  Found $($subscribedSkus.Count) subscribed SKUs`n" -ForegroundColor Gray
    
    # Write to database
    Write-Host "Writing data to database..." -ForegroundColor Yellow
    Write-ToDatabase -DbPath $DatabasePath -Users $users -UserLicenses $userLicenses -SubscribedSkus $subscribedSkus -ExtractionDate $extractionDate
    
    # Write to CSV
    Write-Host "Writing data to CSV files..." -ForegroundColor Yellow
    Write-ToCSV -ProjectRoot $projectRoot -Users $users -UserLicenses $userLicenses -SubscribedSkus $subscribedSkus -ExtractionDate $extractionDate
    
    Write-Host "`nData extraction completed successfully!" -ForegroundColor Green
    
} catch {
    Write-Error "Script execution failed: $_"
    exit 1
}
