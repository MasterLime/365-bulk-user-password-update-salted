<#
The purpose of this script is to be able to use it for a vairiety of companies without needing to modify the script itself.
What's required are the following:
Global admin to the M365 tenant
A list of users in a CSV file. Format the first cell with UserPrincipalName
#>

# User input validation
$answer = Read-Host "Do you have a CSV with the correct format (UserPrincipalName column)? (y/n)"

# Asks user if they have a CSV with the correct format
if ($answer -eq "y") {
    Write-Host "Proceeding" -ForegroundColor Green
} else {
    Write-Host "Please prepare a CSV file with a column named UserPrincipalName and have all users who need a password reset listed in that column and run this script again." -ForegroundColor Red
    exit
}

# Paths
$projectTitle = Read-Host "Company Name: eg March_field"
$inputCsv = Read-Host "Input file path of CSV. Eg: C:\temppath\userList.csv"
#$inputCsv  = 'C:\TempPath\temp\RivcommPassReset.csv'  # Must contain a column named: UserPrincipalName
$timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$outputCsv = "C:\TempPath\Scripts\Output\$projectTitle-PasswordReset_Results_$timestamp.csv"
$outputPath = "C:\TempPath\Scripts\Output\"

# Base password (the "salt" will be the last 3 random digits)
$basePassword = Read-Host "Enter the base of the password" 

# Load users
$users = Import-Csv -Path $inputCsv

# Checks to see if MG-Graph module is installed, if not it will install it
Write-Host "Checking for Graph Module..." -ForegroundColor Green
if (-not (Get-Module -ListAvailable -Name Microsoft.Graph)) {
    Write-Host "Microsoft.Graph module not found. Installing..." -ForegroundColor Yellow
    Install-Module Microsoft.Graph -Scope CurrentUser -Force
} else {
    Write-Host "Microsoft.Graph module is already installed." -ForegroundColor Yellow
}

# Disconnects any existing connections to Graph
Write-Host "Disconnecting any existing Graph connections..." -ForegroundColor Yellow
Disconnect-MgGraph 2>$null -erroraction silentlycontinue

# Connect to MgGraph module
Write-Host "Connecting to Graph..." -ForegroundColor Yellow
Connect-MgGraph -Scopes "User.ReadWrite.All","Directory.AccessAsUser.All" -noWelcome

$results = foreach ($row in $users) {
    $upn = $row.UserPrincipalName

    if ([string]::IsNullOrWhiteSpace($upn)) {
        [pscustomobject]@{
            UserPrincipalName = $null
            TemporaryPassword = $null
            Status            = 'Skipped - Missing UPN'
            Error             = 'No UserPrincipalName value in CSV row.'
        }
        continue
    }

    # Generate 3 random digits (keeps leading zeros, e.g. 007)
    $suffix = "{0:D3}" -f (Get-Random -Minimum 0 -Maximum 1000)
    $tempPwd = "$basePassword$suffix"
    
    # Required syntax for Graph 
    $pwdProfile = @{
    Password = $tempPwd
    ForceChangePasswordNextSignIn = $true
}


    try {
        Update-MgUser -UserId $upn -PasswordProfile $pwdProfile -ErrorAction Stop

        [pscustomobject]@{
            UserPrincipalName = $upn
            TemporaryPassword = $tempPwd
            Status            = 'Success'
            Error             = $null
        }
    }
    catch {
        [pscustomobject]@{
            UserPrincipalName = $upn
            TemporaryPassword = $tempPwd   # included so you know what was attempted
            Status            = 'Failed'
            Error             = $_.Exception.Message
        }
    }
}

# Export results
# Check to see if path exists
if (Test-Path $outputPath){
} else {
    mkdir $outputPath
    Write-Host "Created $outputPath" -ForegroundColor Yellow
}

$results | Export-Csv -Path $outputCsv -NoTypeInformation -Encoding UTF8

Write-Host "Done! Results exported to: $outputCsv" -ForegroundColor Green
explorer "C:\TempPath\Scripts\Output\" # Opens the output folder