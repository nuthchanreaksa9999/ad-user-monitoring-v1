
#Requires -Modules ActiveDirectory

# ==========================================================
# ACTIVE DIRECTORY USER MONITORING
# ==========================================================
#
# OUTPUT:
#   TXT and Excel (.xlsx) ONLY
#
# FEATURES:
#   1. Read AD users and OU hierarchy
#   2. Separate Head Office and Branch users
#   3. Separate users by branch
#   4. Identify missing employee information
#   5. Export master and individual reports
#   6. Include enabled and disabled accounts
#
# READ-ONLY: Does not modify Active Directory.
#
# ==========================================================

# ================= CONFIGURATION ==========================

$ExportPath = "C:\AD-User-Monitoring"

# Set the name of the OU containing the monitored OU hierarchy.
$RootOUName = "CPB_Users"

$HeadOfficeName = "Head Office"

$UserGroupsName = "User Groups"

$BranchContainerName = "Branches"

# Excel module is required.
$ExcelModule = "ImportExcel"

# ==========================================================

$ErrorActionPreference = "Stop"

$Date = Get-Date -Format "yyyyMMdd_HHmmss"

$ReportPath = Join-Path $ExportPath $Date

New-Item -Path $ReportPath -ItemType Directory -Force |
    Out-Null

# ================= CHECK MODULES ==========================

Write-Host "[INFO] Checking required modules..." -ForegroundColor Cyan

Import-Module ActiveDirectory -ErrorAction Stop

if (-not (Get-Module -ListAvailable -Name $ExcelModule)) {

    Write-Host "[ERROR] ImportExcel module is missing." -ForegroundColor Red

    Write-Host "Run this command:" -ForegroundColor Yellow

    Write-Host "Install-Module ImportExcel -Scope CurrentUser -Force"

    return
}

Import-Module ImportExcel -ErrorAction Stop

Write-Host "[SUCCESS] Required modules loaded." -ForegroundColor Green

# ================= HELPER FUNCTIONS =======================

function Get-SafeFolderName {

    param(
        [string]$Name
    )

    if ([string]::IsNullOrWhiteSpace($Name)) {
        return "_Unknown"
    }

    $InvalidCharacters = [IO.Path]::GetInvalidFileNameChars()

    foreach ($Character in $InvalidCharacters) {

        $Name = $Name.Replace(
            [string]$Character,
            "_"
        )
    }

    return $Name.Trim()
}

function Get-OUInformation {

    param(
        [string]$DistinguishedName
    )

    # Extract OU names from the user's DistinguishedName.
    # Reverse the result to get root-to-child order.

    $OUList = @(
        [regex]::Matches(
            $DistinguishedName,
            '(?i)(?:^|,)OU=((?:\\.|[^,])*)'
        ) | ForEach-Object {
            $_.Groups[1].Value -replace '\\,', ','
        }
    )

    [array]::Reverse($OUList)

    $MainOU = ""
    $SubOU = ""
    $Location = "Other"
    $Branch = ""
    $OUDepartment = ""
    $OUCategory = "Other"

    if ($OUList.Count -gt 0) {
        $MainOU = $OUList[0]
    }

    if ($OUList.Count -gt 1) {
        $SubOU = $OUList[1]
    }

    $RootOUIndex = -1
    if (-not [string]::IsNullOrWhiteSpace($RootOUName)) {
        for ($Index = 0; $Index -lt $OUList.Count; $Index++) {
            if ($OUList[$Index] -ieq $RootOUName) {
                $RootOUIndex = $Index
                break
            }
        }
    }

    $CategoryIndex = if ($RootOUIndex -ge 0) {
        $RootOUIndex + 1
    } else {
        0
    }

    $CategoryName = ""
    if ($CategoryIndex -lt $OUList.Count) {
        $CategoryName = $OUList[$CategoryIndex]
    }

    # Classify OUs below the configured root, while retaining support for
    # legacy domains where the category OUs are directly under the domain.
    if ($CategoryName -ieq $HeadOfficeName) {

        $OUCategory = $HeadOfficeName
        $Location = "Head Office"

        if ($OUList.Count -gt ($CategoryIndex + 1)) {
            $OUDepartment = $OUList[$CategoryIndex + 1]
        }
    }

    elseif ($CategoryName -ieq $UserGroupsName) {

        $OUCategory = $UserGroupsName
        $Location = "User Groups"

        if ($OUList.Count -gt ($CategoryIndex + 1)) {
            $OUDepartment = $OUList[$OUList.Count - 1]
        }
    }

    # Branch structure:
    #
    # Branches
    #   Phnom Penh
    #       IT Department
    #       Finance Department
    #
    #   Siem Reap
    #       IT Department
    #       Finance Department

    elseif ($CategoryName -ieq $BranchContainerName) {

        $OUCategory = $BranchContainerName

        if ($OUList.Count -gt ($CategoryIndex + 1)) {

            $Branch = $OUList[$CategoryIndex + 1]

            $Location = $Branch

        } else {

            $Location = "Branch"
        }

        if ($OUList.Count -gt ($CategoryIndex + 2)) {
            $OUDepartment = $OUList[$CategoryIndex + 2]
        }
    }

    # Other OU structures

    elseif (-not [string]::IsNullOrWhiteSpace($CategoryName)) {

        # Preserve unconfigured OU branches using their actual AD names.
        $OUCategory = $CategoryName
        $Location = $CategoryName

        if ($OUList.Count -gt ($CategoryIndex + 1)) {
            $OUDepartment = $OUList[$CategoryIndex + 1]
        }
    }

    else {

        $Location = "Other"
    }

    [PSCustomObject]@{

        MainOU = $MainOU

        SubOU = $SubOU

        Location = $Location

        Branch = $Branch

        OUCategory = $OUCategory

        Department = $OUDepartment

        FullOUPath = $OUList -join " / "
    }
}

function Export-TxtReport {

    param(
        [object[]]$Data,
        [string]$FilePath,
        [string]$Title
    )

    $Lines = @()

    $Lines += "=================================================="
    $Lines += " $Title"
    $Lines += " Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
    $Lines += " Total Records: $($Data.Count)"
    $Lines += "=================================================="
    $Lines += ""

    if ($Data.Count -eq 0) {

        $Lines += "No records found."

    } else {

        foreach ($Record in $Data) {

            $Lines += "--------------------------------------------------"

            $Lines += (
                $Record |
                Format-List |
                Out-String -Width 500
            )
        }
    }

    $Lines |
        Set-Content -Path $FilePath -Encoding UTF8
}

# ================= GET ACTIVE DIRECTORY USERS ==============

Write-Host ""
Write-Host "[INFO] Retrieving Active Directory users..." -ForegroundColor Cyan

$Properties = @(
    "DisplayName",
    "GivenName",
    "Surname",
    "EmailAddress",
    "Department",
    "Title",
    "Company",
    "Office",
    "OfficePhone",
    "Manager",
    "Enabled",
    "LastLogonDate",
    "PasswordLastSet",
    "AccountExpirationDate",
    "Created",
    "Modified",
    "DistinguishedName"
)

$Users = @(
    Get-ADUser -Filter * -Properties $Properties
)

Write-Host "[SUCCESS] Found $($Users.Count) users." -ForegroundColor Green

# ================= MANAGER LOOKUP ==========================

$ManagerLookup = @{}

foreach ($User in $Users) {

    $ManagerLookup[$User.DistinguishedName] = $User.DisplayName
}

# ================= BUILD USER REPORT =======================

Write-Host "[INFO] Processing user information..." -ForegroundColor Cyan

$Report = @(
    foreach ($User in $Users) {

        $OUInfo = Get-OUInformation `
            -DistinguishedName $User.DistinguishedName

        $ManagerName = ""

        if (
            $User.Manager -and
            $ManagerLookup.ContainsKey($User.Manager)
        ) {

            $ManagerName = $ManagerLookup[$User.Manager]
        }

        # Identify missing information.

        $Issues = @()

        if ([string]::IsNullOrWhiteSpace($User.Department)) {
            $Issues += "Missing AD Department"
        }

        if ([string]::IsNullOrWhiteSpace($User.Title)) {
            $Issues += "Missing Job Title"
        }

        if ([string]::IsNullOrWhiteSpace($User.Manager)) {
            $Issues += "Missing Manager"
        }

        if ($OUInfo.Location -eq "Other") {
            $Issues += "Unclassified OU"
        }

        [PSCustomObject]@{

            Username = $User.SamAccountName

            FullName = $User.DisplayName

            FirstName = $User.GivenName

            LastName = $User.Surname

            Department = $User.Department

            OUDepartment = $OUInfo.Department

            JobTitle = $User.Title

            Company = $User.Company

            Location = $OUInfo.Location

            Branch = $OUInfo.Branch

            Office = $User.Office

            Email = $User.EmailAddress

            Phone = $User.OfficePhone

            Manager = $ManagerName

            AccountStatus = if ($User.Enabled) {
                "Enabled"
            } else {
                "Disabled"
            }

            LastLogon = $User.LastLogonDate

            PasswordLastSet = $User.PasswordLastSet

            AccountExpiration = $User.AccountExpirationDate

            CreatedDate = $User.Created

            ModifiedDate = $User.Modified

            MainOU = $OUInfo.MainOU

            SubOU = $OUInfo.SubOU

            OUCategory = $OUInfo.OUCategory

            FullOUPath = $OUInfo.FullOUPath

            DistinguishedName = $User.DistinguishedName

            MonitoringIssues = $Issues -join "; "

            # Manager verification columns.

            DepartmentConfirmed = ""

            LocationConfirmed = ""

            EmploymentConfirmed = ""

            VerifiedBy = ""

            VerificationDate = ""

            Remarks = ""
        }
    }
)

# ================= CREATE SUMMARY ==========================

$Summary = @(
    [PSCustomObject]@{
        Category = "Total Users"
        Count = $Report.Count
    }

    [PSCustomObject]@{
        Category = "Enabled Users"
        Count = @($Report | Where-Object AccountStatus -eq "Enabled").Count
    }

    [PSCustomObject]@{
        Category = "Disabled Users"
        Count = @($Report | Where-Object AccountStatus -eq "Disabled").Count
    }

    [PSCustomObject]@{
        Category = "Head Office Users"
        Count = @($Report | Where-Object Location -eq "Head Office").Count
    }

    [PSCustomObject]@{
        Category = "User Groups Users"
        Count = @($Report | Where-Object Location -eq "User Groups").Count
    }

    [PSCustomObject]@{
        Category = "Branch Users"
        Count = @($Report | Where-Object OUCategory -eq $BranchContainerName).Count
    }

    [PSCustomObject]@{
        Category = "Other OU Users"
        Count = @($Report | Where-Object Location -eq "Other").Count
    }

    [PSCustomObject]@{
        Category = "Users With Monitoring Issues"
        Count = @($Report | Where-Object {
            $_.MonitoringIssues -ne ""
        }).Count
    }
)

# ================= EXPORT MASTER TXT =======================

Write-Host "[INFO] Exporting master TXT..." -ForegroundColor Yellow

Export-TxtReport `
    -Data $Report `
    -FilePath "$ReportPath\AD-User-Monitoring.txt" `
    -Title "ACTIVE DIRECTORY USER MONITORING"

# ================= EXPORT MASTER EXCEL ====================

Write-Host "[INFO] Exporting master Excel..." -ForegroundColor Yellow

$ExcelFile = "$ReportPath\AD-User-Monitoring.xlsx"

$Summary |
    Export-Excel `
        -Path $ExcelFile `
        -WorksheetName "Summary" `
        -AutoSize `
        -BoldTopRow

$Report |
    Export-Excel `
        -Path $ExcelFile `
        -WorksheetName "All Users" `
        -AutoSize `
        -AutoFilter `
        -FreezeTopRow `
        -BoldTopRow `
        -Append

$Report |
    Where-Object Location -eq "Head Office" |
    Export-Excel `
        -Path $ExcelFile `
        -WorksheetName "Head Office" `
        -AutoSize `
        -AutoFilter `
        -FreezeTopRow `
        -BoldTopRow `
        -Append

$Report |
    Where-Object OUCategory -eq $BranchContainerName |
    Export-Excel `
        -Path $ExcelFile `
        -WorksheetName "Branches" `
        -AutoSize `
        -AutoFilter `
        -FreezeTopRow `
        -BoldTopRow `
        -Append

$Report |
    Where-Object Location -eq "User Groups" |
    Export-Excel `
        -Path $ExcelFile `
        -WorksheetName "User Groups" `
        -AutoSize `
        -AutoFilter `
        -FreezeTopRow `
        -BoldTopRow `
        -Append

$Report |
    Where-Object Location -eq "Other" |
    Export-Excel `
        -Path $ExcelFile `
        -WorksheetName "Other OU" `
        -AutoSize `
        -AutoFilter `
        -FreezeTopRow `
        -BoldTopRow `
        -Append

$Report |
    Where-Object MonitoringIssues -ne "" |
    Export-Excel `
        -Path $ExcelFile `
        -WorksheetName "Monitoring Issues" `
        -AutoSize `
        -AutoFilter `
        -FreezeTopRow `
        -BoldTopRow `
        -Append

# ================= EXPORT SEPARATE LOCATIONS ===============

Write-Host "[INFO] Exporting individual location reports..." -ForegroundColor Cyan

$Groups = $Report | Group-Object -Property Location

foreach ($Group in $Groups) {

    $LocationName = Get-SafeFolderName $Group.Name

    $LocationFolder = Join-Path $ReportPath $LocationName

    New-Item `
        -Path $LocationFolder `
        -ItemType Directory `
        -Force |
        Out-Null

    $LocationUsers = @($Group.Group)

    # TXT report

    Export-TxtReport `
        -Data $LocationUsers `
        -FilePath "$LocationFolder\Users.txt" `
        -Title "$LocationName USER REPORT"

    # Excel report

    $LocationUsers |
        Export-Excel `
            -Path "$LocationFolder\Users.xlsx" `
            -WorksheetName "Users" `
            -AutoSize `
            -AutoFilter `
            -FreezeTopRow `
            -BoldTopRow

    Write-Host "[SUCCESS] $LocationName : $($LocationUsers.Count) users" -ForegroundColor Green
}

# ================= FINISHED ================================

Write-Host ""
Write-Host "==================================================" -ForegroundColor Green
Write-Host " ACTIVE DIRECTORY USER MONITORING COMPLETED"
Write-Host "==================================================" -ForegroundColor Green

$Summary | Format-Table -AutoSize

Write-Host ""
Write-Host "[OUTPUT] $ReportPath" -ForegroundColor Cyan

Write-Host ""
Write-Host "Generated report files:" -ForegroundColor Yellow

Get-ChildItem -Path $ReportPath -Recurse -File |
    Select-Object FullName, Length |
    Format-Table -AutoSize

Write-Host ""
Write-Host "[DONE] Only TXT and XLSX reports were generated." -ForegroundColor Green