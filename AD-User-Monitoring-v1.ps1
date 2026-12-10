
#Requires -Modules ActiveDirectory

# ==========================================================
# ACTIVE DIRECTORY USER MONITORING SYSTEM
# ==========================================================
# Features:
# 1. Read actual AD OU hierarchy
# 2. Separate Head Office and Branch users
# 3. Export CSV and TXT reports
# 4. Export XLSX if ImportExcel is installed
# 5. Generate HTML monitoring dashboard
# 6. Include employee verification columns
#
# READ-ONLY: Does not modify Active Directory.
# ==========================================================

Import-Module ActiveDirectory -ErrorAction Stop

# ================= CONFIGURATION ==========================

$ExportPath = "C:\AD-User-Monitoring"

# Set the name of the OU containing the monitored OU hierarchy.
$RootOUName = "CPB_Users"

# Set the name of your main branch container OU.
$BranchContainerName = "Branches"

# Set the name of your Head Office OU.
$HeadOfficeName = "Head Office"

# Set the name of your User Groups OU.
$UserGroupsName = "User Groups"

# Optional Excel support.
$UseExcel = $true

# ==========================================================

$Date = Get-Date -Format "yyyyMMdd_HHmmss"

$ReportRoot = Join-Path $ExportPath $Date

New-Item -Path $ReportRoot -ItemType Directory -Force |
    Out-Null

# Check Excel module
$ExcelAvailable = $false

if ($UseExcel) {
    if (Get-Module -ListAvailable -Name ImportExcel) {
        try {
            Import-Module ImportExcel -ErrorAction Stop
            Get-Command Export-Excel -ErrorAction Stop | Out-Null
            $ExcelAvailable = $true
        } catch {
            Write-Warning "ImportExcel could not be loaded; Excel exports will be skipped. $($_.Exception.Message)"
        }
    }
}

# ================= HELPER FUNCTIONS =======================

function Get-SafeFolderName {
    param([string]$Name)

    if ([string]::IsNullOrWhiteSpace($Name)) {
        return "_Unknown"
    }

    $Invalid = [IO.Path]::GetInvalidFileNameChars()

    foreach ($Char in $Invalid) {
        $Name = $Name.Replace([string]$Char, "_")
    }

    return $Name.Trim()
}

function Get-OUInformation {

    param(
        [string]$DistinguishedName
    )

    # Extract OU names from DistinguishedName.
    # The values are initially ordered from nearest
    # to the user to the root OU.

    $OUList = @(
        [regex]::Matches(
            $DistinguishedName,
            '(?i)(?:^|,)OU=((?:\\.|[^,])*)'
        ) | ForEach-Object {
            $_.Groups[1].Value -replace '\\,', ','
        }
    )

    # Reverse to get root-to-child order.
    [array]::Reverse($OUList)

    $MainOU = ""
    $SubOU = ""
    $Location = "Other"
    $Department = ""
    $Branch = ""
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
            $Department = $OUList[$CategoryIndex + 1]
        }

    }
    elseif ($CategoryName -ieq $UserGroupsName) {

        $OUCategory = $UserGroupsName
        $Location = "User Groups"

        if ($OUList.Count -gt ($CategoryIndex + 1)) {
            $Department = $OUList[$OUList.Count - 1]
        }

    }
    elseif ($CategoryName -ieq $BranchContainerName) {

        $OUCategory = $BranchContainerName

        if ($OUList.Count -gt ($CategoryIndex + 1)) {
            $Branch = $OUList[$CategoryIndex + 1]
            $Location = $Branch
        } else {
            $Location = "Branch"
        }

        if ($OUList.Count -gt ($CategoryIndex + 2)) {
            $Department = $OUList[$CategoryIndex + 2]
        }

    }
    elseif (-not [string]::IsNullOrWhiteSpace($CategoryName)) {

        # Preserve unconfigured OU branches using their actual AD names.
        $OUCategory = $CategoryName
        $Location = $CategoryName

        if ($OUList.Count -gt ($CategoryIndex + 1)) {
            $Department = $OUList[$CategoryIndex + 1]
        }

    }
    else {

        $Location = "Other"
    }

    [PSCustomObject]@{
        OUList     = $OUList
        MainOU     = $MainOU
        SubOU      = $SubOU
        Location   = $Location
        Branch     = $Branch
        OUCategory = $OUCategory
        Department = $Department
        FullOUPath = ($OUList -join " / ")
    }
}

# ================= GET AD USERS ===========================

Write-Host "[INFO] Connecting to Active Directory..." -ForegroundColor Cyan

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

$Users = @(Get-ADUser -Filter * -Properties $Properties -ErrorAction Stop)

Write-Host "[INFO] Found $($Users.Count) AD users." -ForegroundColor Green

# Manager lookup
$ManagerLookup = @{}

foreach ($User in $Users) {
    $ManagerLookup[$User.DistinguishedName] = $User.DisplayName
}

# ================= BUILD REPORT ===========================

$Report = foreach ($User in $Users) {

    $OUInfo = Get-OUInformation `
        -DistinguishedName $User.DistinguishedName

    $ManagerName = ""

    if ($User.Manager -and $ManagerLookup.ContainsKey($User.Manager)) {
        $ManagerName = $ManagerLookup[$User.Manager]
    }

    $Issues = @()

    if (-not $User.Department) {
        $Issues += "Missing Department Attribute"
    }

    if (-not $User.Title) {
        $Issues += "Missing Job Title"
    }

    if (-not $User.Manager) {
        $Issues += "Missing Manager"
    }

    if ($OUInfo.Location -eq "Other") {
        $Issues += "Other OU Structure"
    }

    [PSCustomObject]@{

        Username = $User.SamAccountName

        FullName = $User.DisplayName

        Department = if ($User.Department) {
            $User.Department
        } else {
            $OUInfo.Department
        }

        ADDepartment = $User.Department

        OUDepartment = $OUInfo.Department

        JobTitle = $User.Title

        Company = $User.Company

        Location = $OUInfo.Location

        MainOU = $OUInfo.MainOU

        SubOU = $OUInfo.SubOU

        OUCategory = $OUInfo.OUCategory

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

        FullOUPath = $OUInfo.FullOUPath

        DistinguishedName = $User.DistinguishedName

        MonitoringIssues = $Issues -join "; "

        DepartmentConfirmed = ""

        LocationConfirmed = ""

        EmploymentConfirmed = ""

        VerifiedBy = ""

        VerificationDate = ""

        Remarks = ""
    }
}

# ================= EXPORT ALL USERS =======================

$Report |
    Export-Csv `
        -Path "$ReportRoot\All-AD-Users.csv" `
        -NoTypeInformation `
        -Encoding UTF8

$Report |
    Format-Table Username, FullName, Location, Department, AccountStatus |
    Out-String -Width 300 |
    Set-Content "$ReportRoot\All-AD-Users.txt" -Encoding UTF8

# ================= EXPORT BY LOCATION =====================

$Groups = $Report | Group-Object -Property Location

foreach ($Group in $Groups) {

    $LocationName = Get-SafeFolderName $Group.Name

    $LocationFolder = Join-Path $ReportRoot $LocationName

    New-Item -Path $LocationFolder -ItemType Directory -Force |
        Out-Null

    $Group.Group |
        Export-Csv `
            -Path "$LocationFolder\Users.csv" `
            -NoTypeInformation `
            -Encoding UTF8

    $Group.Group |
        Format-Table Username, FullName, Department, JobTitle, AccountStatus |
        Out-String -Width 300 |
        Set-Content "$LocationFolder\Users.txt" -Encoding UTF8

    if ($ExcelAvailable) {

        $Group.Group |
            Export-Excel `
                -Path "$LocationFolder\Users.xlsx" `
                -WorksheetName "AD Users" `
                -AutoSize `
                -AutoFilter `
                -FreezeTopRow `
                -BoldTopRow
    }
}

# ================= EXPORT MAIN EXCEL ======================

if ($ExcelAvailable) {

    $Report |
        Export-Excel `
            -Path "$ReportRoot\AD-User-Monitoring.xlsx" `
            -WorksheetName "All Users" `
            -AutoSize `
            -AutoFilter `
            -FreezeTopRow `
            -BoldTopRow

    $Report |
        Where-Object { $_.Location -eq "Head Office" } |
        Export-Excel `
            -Path "$ReportRoot\AD-User-Monitoring.xlsx" `
            -WorksheetName "Head Office" `
            -AutoSize `
            -Append

    $Report |
        Where-Object {
            $_.OUCategory -ne $HeadOfficeName -and
            $_.OUCategory -ne $UserGroupsName
        } |
        Export-Excel `
            -Path "$ReportRoot\AD-User-Monitoring.xlsx" `
            -WorksheetName "Branches and Other" `
            -AutoSize `
            -Append

    $Report |
        Where-Object { $_.Location -eq "User Groups" } |
        Export-Excel `
            -Path "$ReportRoot\AD-User-Monitoring.xlsx" `
            -WorksheetName "User Groups" `
            -AutoSize `
            -Append
}

# ================= HTML DASHBOARD =========================

$Json = ConvertTo-Json -InputObject @($Report) -Depth 5
$BranchContainerJson = ConvertTo-Json -InputObject $BranchContainerName -Compress

# Keep the JSON valid inside the raw-text script element and prevent
# embedded data from terminating that element.
$Json = $Json.Replace('<', '\u003c')

$Html = @'
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">

<title>Active Directory User Monitoring</title>

<style>

* {
    box-sizing: border-box;
}

body {
    margin: 0;
    padding: 25px;
    font-family: Arial, sans-serif;
    background: #f4f6fa;
    color: #202938;
}

.container {
    max-width: 1500px;
    margin: auto;
}

.header {
    background: #172554;
    color: white;
    padding: 25px;
    border-radius: 12px;
    margin-bottom: 25px;
}

.header h1 {
    margin: 0 0 10px;
}

.cards {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
    gap: 15px;
    margin-bottom: 25px;
}

.card {
    background: white;
    padding: 20px;
    border-radius: 10px;
    box-shadow: 0 2px 8px #0000000d;
}

.card h3 {
    color: #64748b;
    font-size: 14px;
}

.card p {
    font-size: 28px;
    font-weight: bold;
    margin: 10px 0 0;
}

.panel {
    background: white;
    padding: 20px;
    border-radius: 10px;
    margin-bottom: 20px;
}

.filters {
    display: flex;
    gap: 10px;
    flex-wrap: wrap;
    margin-bottom: 20px;
}

input, select {
    padding: 11px;
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    min-width: 180px;
}

.table-wrapper {
    overflow-x: auto;
}

table {
    width: 100%;
    border-collapse: collapse;
    min-width: 1100px;
}

th, td {
    text-align: left;
    padding: 12px;
    border-bottom: 1px solid #e2e8f0;
    font-size: 13px;
}

th {
    background: #f1f5f9;
    position: sticky;
    top: 0;
}

tr:hover {
    background: #f8fafc;
}

.badge {
    padding: 5px 9px;
    border-radius: 20px;
    font-size: 11px;
    font-weight: bold;
}

.enabled {
    background: #dcfce7;
    color: #166534;
}

.disabled {
    background: #fee2e2;
    color: #991b1b;
}

.footer {
    text-align: center;
    color: #64748b;
    padding: 20px;
}

</style>
</head>

<body>

<div class="container">

<div class="header">
    <h1>Active Directory Monitoring</h1>
    <p>Employee, Department and Branch Verification Dashboard</p>
    <p>Generated: <span id="generated"></span></p>
</div>

<div class="cards">

    <div class="card">
        <h3>Total Users</h3>
        <p id="total">0</p>
    </div>

    <div class="card">
        <h3>Head Office</h3>
        <p id="headOffice">0</p>
    </div>

    <div class="card">
        <h3>User Groups</h3>
        <p id="userGroups">0</p>
    </div>

    <div class="card">
        <h3>Branches</h3>
        <p id="branches">0</p>
    </div>

    <div class="card">
        <h3>Other OU</h3>
        <p id="other">0</p>
    </div>

    <div class="card">
        <h3>Enabled</h3>
        <p id="enabled">0</p>
    </div>

    <div class="card">
        <h3>Disabled</h3>
        <p id="disabled">0</p>
    </div>

</div>

<div class="panel">

<h2>Employee Monitoring</h2>

<div class="filters">

    <input
        type="text"
        id="search"
        placeholder="Search username or employee..."
    >

    <select id="location">
        <option value="">All Locations</option>
    </select>

    <select id="ouPath">
        <option value="">All OU Paths</option>
    </select>

    <select id="department">
        <option value="">All Departments</option>
    </select>

    <select id="status">
        <option value="">All Account Status</option>
        <option value="Enabled">Enabled</option>
        <option value="Disabled">Disabled</option>
    </select>

</div>

<div class="table-wrapper">

<table>

<thead>
<tr>
    <th>Username</th>
    <th>Full Name</th>
    <th>Location</th>
    <th>Department</th>
    <th>Job Title</th>
    <th>Email</th>
    <th>Manager</th>
    <th>Account Status</th>
    <th>Last Logon</th>
    <th>OU Path</th>
</tr>
</thead>

<tbody id="userTable"></tbody>

</table>

</div>

<p id="resultCount"></p>

</div>

<div class="footer">
    Active Directory User Monitoring System
</div>

</div>

<script>

const users = JSON.parse(document.getElementById("data").textContent);
const branchContainerName = __BRANCH_CONTAINER__;

document.getElementById("generated").textContent =
    new Date().toLocaleString();

const total = users.length;

const count = (fn) => users.filter(fn).length;

document.getElementById("total").textContent = total;
document.getElementById("headOffice").textContent =
    count(u => u.Location === "Head Office");

document.getElementById("userGroups").textContent =
    count(u => u.Location === "User Groups");

document.getElementById("branches").textContent =
    count(u => u.OUCategory === branchContainerName);

document.getElementById("other").textContent =
    count(u => u.Location === "Other");

document.getElementById("enabled").textContent =
    count(u => u.AccountStatus === "Enabled");

document.getElementById("disabled").textContent =
    count(u => u.AccountStatus === "Disabled");

const locationSelect = document.getElementById("location");
const ouPathSelect = document.getElementById("ouPath");
const departmentSelect = document.getElementById("department");

[...new Set(users.map(u => u.Location))].sort().forEach(value => {
    locationSelect.add(new Option(value, value));
});

[...new Set(users.map(u => u.Department).filter(Boolean))].sort().forEach(value => {
    departmentSelect.add(new Option(value, value));
});

const ouPaths = new Set();
users.forEach(user => {
    let path = "";
    String(user.FullOUPath || "").split(" / ").filter(Boolean).forEach(part => {
        path = path ? `${path} / ${part}` : part;
        ouPaths.add(path);
    });
});

[...ouPaths].sort().forEach(value => {
    ouPathSelect.add(new Option(value, value));
});

function render() {

    const search = document.getElementById("search").value.toLowerCase();
    const location = locationSelect.value;
    const ouPath = ouPathSelect.value;
    const department = departmentSelect.value;
    const status = document.getElementById("status").value;

    const filtered = users.filter(u => {

        const matchesSearch =
            (u.Username || "").toLowerCase().includes(search) ||
            (u.FullName || "").toLowerCase().includes(search) ||
            (u.Email || "").toLowerCase().includes(search);

        const userOUPath = u.FullOUPath || "";
        const matchesOUPath = !ouPath || userOUPath === ouPath ||
            userOUPath.startsWith(ouPath + " / ");

        return matchesSearch &&
            (!location || u.Location === location) &&
            matchesOUPath &&
            (!department || u.Department === department) &&
            (!status || u.AccountStatus === status);
    });

    document.getElementById("userTable").innerHTML =
        filtered.map(u => {

            const safe = value => String(value ?? "")
                .replace(/[&<>"']/g, c => ({
                    "&": "&amp;",
                    "<": "&lt;",
                    ">": "&gt;",
                    '"': "&quot;",
                    "'": "&#39;"
                }[c]));

            const badge = u.AccountStatus === "Enabled"
                ? "enabled" : "disabled";

            return `
                <tr>
                    <td>${safe(u.Username)}</td>
                    <td>${safe(u.FullName)}</td>
                    <td>${safe(u.Location)}</td>
                    <td>${safe(u.Department)}</td>
                    <td>${safe(u.JobTitle)}</td>
                    <td>${safe(u.Email)}</td>
                    <td>${safe(u.Manager)}</td>
                    <td>
                        <span class="badge ${badge}">
                            ${safe(u.AccountStatus)}
                        </span>
                    </td>
                    <td>${safe(u.LastLogon)}</td>
                    <td>${safe(u.FullOUPath)}</td>
                </tr>
            `;
        }).join("");

    document.getElementById("resultCount").textContent =
        "Showing " + filtered.length + " of " + users.length + " users";
}

document.querySelectorAll("input, select").forEach(element => {
    element.addEventListener("input", render);
    element.addEventListener("change", render);
});

render();

</script>

<script id="data" type="application/json">__DATA__</script>

</body>
</html>
'@

$Html = $Html.Replace("__BRANCH_CONTAINER__", $BranchContainerJson)
$Html = $Html.Replace("__DATA__", $Json)

$Html |
    Set-Content "$ReportRoot\AD-Monitoring-Dashboard.html" -Encoding UTF8

# ================= MONITORING SUMMARY =====================

$Report |
    Group-Object Location |
    Select-Object @{
        Name = "Location"
        Expression = { $_.Name }
    }, @{
        Name = "TotalUsers"
        Expression = { $_.Count }
    } |
    Export-Csv "$ReportRoot\Location-Summary.csv" `
        -NoTypeInformation -Encoding UTF8

# ================= FINISHED ================================

Write-Host ""
Write-Host "============================================" -ForegroundColor Green
Write-Host " AD USER MONITORING COMPLETED"
Write-Host "============================================" -ForegroundColor Green

Write-Host "Total Users      : $($Report.Count)"
Write-Host "Head Office      : $(($Report | Where-Object Location -eq 'Head Office').Count)"
Write-Host "User Groups      : $(($Report | Where-Object Location -eq 'User Groups').Count)"
Write-Host "Branches         : $(($Report | Where-Object { $_.OUCategory -eq $BranchContainerName }).Count)"
Write-Host "Other OU         : $(($Report | Where-Object Location -eq 'Other').Count)"
Write-Host "Excel Available  : $ExcelAvailable"
Write-Host "Output           : $ReportRoot"

Write-Host ""
Write-Host "Opening HTML Dashboard..." -ForegroundColor Cyan

Start-Process "$ReportRoot\AD-Monitoring-Dashboard.html"