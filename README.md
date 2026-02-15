# Microsoft 365 License Overview System

A cross-platform PowerShell-based system that extracts Microsoft 365 license data from Microsoft Graph API and stores it in SQLite database and CSV files for Power BI reporting.

## Features

- **Cross-platform**: Works on Windows, Linux, and macOS with PowerShell Core
- **Dual storage**: Data stored in both SQLite database and CSV files
- **Duplicate prevention**: Prevents importing data multiple times on the same day
- **Automated extraction**: Single script call extracts users, licenses, and SKU information
- **Git-enabled**: Ready for version control with proper `.gitignore` configuration

## Prerequisites

1. **PowerShell Core 7.0+**
   - Download from: https://github.com/PowerShell/PowerShell/releases
   - Verify installation: `pwsh --version`

2. **Azure App Registration**
   - Create an app registration in Azure AD
   - Grant the following API permissions:
     - `User.Read.All` (Application permission)
     - `Organization.Read.All` (Application permission)
   - Create a client secret
   - Note down: Tenant ID, Client ID, and Client Secret

3. **SQLite** (optional, for database functionality)
   - **Option 1 (Recommended)**: Install `sqlite3` command-line tool
     - Windows: Download from https://www.sqlite.org/download.html
     - Linux: `sudo apt-get install sqlite3` (Debian/Ubuntu) or `sudo yum install sqlite` (RHEL/CentOS)
     - macOS: `brew install sqlite3`
   - **Option 2**: Install `PSSQLite` PowerShell module
     - `Install-Module -Name PSSQLite -Scope CurrentUser`
   - **Option 3**: Use `System.Data.SQLite` library (Windows/.NET)
   
   Note: If SQLite is not available, the script will work in CSV-only mode.

## Setup Instructions

1. **Clone the repository**
   ```powershell
   git clone <repository-url>
   cd MS_Licenses
   ```

2. **Create environment configuration**
   ```powershell
   # Copy the template
   Copy-Item .env.template .env
   
   # Edit .env and populate with your values
   # Use your preferred text editor
   ```

3. **Configure `.env` file**
   Open `.env` and set the following values:
   ```
   TENANT_ID=your-tenant-id-here
   CLIENT_ID=your-client-id-here
   CLIENT_SECRET=your-client-secret-here
   GRAPH_API_VERSION=v1.0
   ```

4. **Initialize the database** (optional, if using SQLite)
   ```powershell
   .\scripts\Initialize-Database.ps1
   ```

## Usage

### Running the Data Extraction Script

```powershell
# Basic usage (uses default paths)
.\scripts\Get-MSLicenseData.ps1

# With custom configuration file
.\scripts\Get-MSLicenseData.ps1 -ConfigPath "C:\Config\.env"

# With custom database path
.\scripts\Get-MSLicenseData.ps1 -DatabasePath "C:\Data\licenses.db"
```

### Script Behavior

- The script checks if data for today's date already exists
- If data exists, it displays: **"Data already imported today"** and exits
- If no data exists, it:
  1. Authenticates to Microsoft Graph API
  2. Fetches all users with assigned licenses
  3. Fetches all subscribed SKUs
  4. Writes data to SQLite database (if available)
  5. Writes data to CSV files organized by date

### Output Files

**CSV Files** (always created):
- `csv/users/users_YYYY-MM-DD.csv` - User information
- `csv/user_licenses/user_licenses_YYYY-MM-DD.csv` - User-license relationships
- `csv/subscribed_skus/subscribed_skus_YYYY-MM-DD.csv` - SKU information

**Database** (if SQLite is available):
- `database/licenses.db` - SQLite database with all tables

## Database Schema

### users Table
- `id` (TEXT PRIMARY KEY) - User ID
- `displayName` (TEXT) - Display name
- `userPrincipalName` (TEXT) - UPN
- `mail` (TEXT) - Email address
- `department` (TEXT) - Department
- `jobTitle` (TEXT) - Job title
- `accountEnabled` (BOOLEAN) - Account status
- `createdDateTime` (TEXT) - Account creation date
- `lastPasswordChangeDateTime` (TEXT) - Last password change
- `onPremisesLastSyncDateTime` (TEXT) - Last sync time
- `userType` (TEXT) - User type
- `extractionDate` (TEXT) - Date when data was extracted

### user_licenses Table
- `userId` (TEXT) - User ID
- `skuId` (TEXT) - SKU ID
- `extractionDate` (TEXT) - Date when data was extracted
- PRIMARY KEY (userId, skuId, extractionDate)

### subscribed_skus Table
- `id` (TEXT PRIMARY KEY) - SKU ID
- `skuId` (TEXT) - SKU identifier
- `skuPartNumber` (TEXT) - SKU part number
- `capabilityStatus` (TEXT) - Capability status
- `consumedUnits` (INTEGER) - Consumed units
- `appliesTo` (TEXT) - Applies to
- `subscriptionIds` (TEXT) - Subscription IDs (JSON)
- `Enabled_PrepaidUnits` (INTEGER) - Enabled prepaid units
- `Suspended_PrepaidUnits` (INTEGER) - Suspended prepaid units
- `Warning_PrepaidUnits` (INTEGER) - Warning prepaid units
- `LockedOut_PrepaidUnits` (INTEGER) - Locked out prepaid units
- `servicePlans` (TEXT) - Service plans (JSON)
- `extractionDate` (TEXT) - Date when data was extracted

## Power BI Connection

### Connecting to SQLite Database

1. Open Power BI Desktop
2. Click **Get Data** > **More...**
3. Search for **"SQLite database"** or use **"Other"** > **"SQLite database"**
4. Browse to `database/licenses.db`
5. Select the tables you want to import:
   - `users`
   - `user_licenses`
   - `subscribed_skus`

### Connecting to CSV Files

1. Open Power BI Desktop
2. Click **Get Data** > **Text/CSV**
3. Browse to the CSV file you want (e.g., `csv/users/users_2024-01-15.csv`)
4. Repeat for other CSV files as needed

### Recommended Power BI Model

Create relationships:
- `users.id` → `user_licenses.userId`
- `user_licenses.skuId` → `subscribed_skus.skuId`

Use `extractionDate` to filter data by date or create time-based reports.

## Troubleshooting

### "Configuration file not found"
- Ensure `.env` file exists in the project root
- Copy `.env.template` to `.env` if missing

### "Failed to authenticate to Graph API"
- Verify your Tenant ID, Client ID, and Client Secret in `.env`
- Check that the app registration has the required permissions
- Ensure the client secret has not expired

### "SQLite is not available"
- Install one of the SQLite options listed in Prerequisites
- The script will continue in CSV-only mode if SQLite is unavailable

### "Data already imported today"
- This is expected behavior to prevent duplicate imports
- To import again on the same day, you would need to manually delete the data or modify the script

### "Database not found"
- Run `.\scripts\Initialize-Database.ps1` first
- Or the script will work in CSV-only mode

### Permission Errors
- Ensure the app registration has `User.Read.All` and `Organization.Read.All` permissions
- Grant admin consent for the permissions in Azure AD

## Project Structure

```
MS_Licenses/
├── .env.template                 # Environment variables template
├── .env                          # Your actual configuration (gitignored)
├── .gitignore                    # Git ignore rules
├── README.md                      # This file
├── scripts/
│   ├── Get-MSLicenseData.ps1     # Main extraction script
│   └── Initialize-Database.ps1   # Database initialization script
├── database/
│   └── licenses.db               # SQLite database (gitignored)
└── csv/
    ├── users/                    # User CSV files by date
    ├── user_licenses/            # User-license CSV files by date
    └── subscribed_skus/          # SKU CSV files by date
```

## API Permissions Required

The Azure App Registration needs the following Microsoft Graph API permissions:

- **User.Read.All** (Application permission)
  - Read all users' full profiles
  - Required to fetch user data and assigned licenses

- **Organization.Read.All** (Application permission)
  - Read organization information
  - Required to fetch subscribed SKUs

Both permissions require **Admin Consent**.

## License

This project is provided as-is for internal use.

## Support

For issues or questions, please refer to the troubleshooting section or check the script error messages for specific guidance.
