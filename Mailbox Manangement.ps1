#==============================================================================
# Script: Grant-MailboxAndCalendarAccess-MultiUser.ps1
# Description: Interactive script to grant mailbox AND calendar permissions
# Version: 2.2 - Corrected $error variable conflict
#==============================================================================

# Display script header
Write-Host "============================================" -ForegroundColor Cyan
Write-Host "  Mailbox & Calendar Access Grant Script" -ForegroundColor Cyan
Write-Host "============================================" -ForegroundColor Cyan
Write-Host ""

#----- STEP 1: Check and Install Exchange Online Management Module -----#
Write-Host "[1/6] Checking Exchange Online Management Module..." -ForegroundColor Yellow

if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
    Write-Host "Module not found. Installing Exchange Online Management..." -ForegroundColor Yellow
    try {
        Install-Module -Name ExchangeOnlineManagement -Force -Scope CurrentUser
        Write-Host "Module installed successfully!" -ForegroundColor Green
    } catch {
        Write-Host "ERROR: Failed to install module. Please run as Administrator." -ForegroundColor Red
        exit
    }
} else {
    Write-Host "Module already installed." -ForegroundColor Green
}

Import-Module ExchangeOnlineManagement
Write-Host ""

#----- STEP 2: Set Execution Policy (if needed) -----#
Write-Host "[2/6] Checking PowerShell Execution Policy..." -ForegroundColor Yellow
$currentPolicy = Get-ExecutionPolicy

if ($currentPolicy -eq "Restricted") {
    Write-Host "Current policy is Restricted. Changing to RemoteSigned..." -ForegroundColor Yellow
    try {
        Set-ExecutionPolicy RemoteSigned -Scope CurrentUser -Force
        Write-Host "Execution policy updated." -ForegroundColor Green
    } catch {
        Write-Host "Warning: Could not change execution policy. Script may have issues." -ForegroundColor Yellow
    }
} else {
    Write-Host "Execution policy is already set to: $currentPolicy" -ForegroundColor Green
}
Write-Host ""

#----- STEP 3: Connect to Exchange Online -----#
Write-Host "[3/6] Connecting to Exchange Online..." -ForegroundColor Yellow
Write-Host ""

# Offer choice for authentication method
Write-Host "Authentication Options:" -ForegroundColor Cyan
Write-Host "  1. Use default authentication (recommended)" -ForegroundColor White
Write-Host "  2. Specify admin email address" -ForegroundColor White
Write-Host ""

$authChoice = Read-Host "Enter your choice (1 or 2)"

try {
    if ($authChoice -eq "2") {
        $AdminUPN = Read-Host "Enter your admin email address (e.g., admin@company.com)"
        Connect-ExchangeOnline -UserPrincipalName $AdminUPN -ShowBanner:$false
    } else {
        Connect-ExchangeOnline -ShowBanner:$false
    }
    Write-Host "Successfully connected to Exchange Online!" -ForegroundColor Green
} catch {
    Write-Host "ERROR: Failed to connect to Exchange Online." -ForegroundColor Red
    Write-Host $_.Exception.Message -ForegroundColor Red
    exit
}
Write-Host ""

#----- STEP 4: Get Mailbox and User Information -----#
Write-Host "[4/6] Gathering mailbox access details..." -ForegroundColor Yellow
Write-Host ""

# Prompt for target mailbox
$TargetMailbox = Read-Host "Enter the mailbox to grant access TO (e.g., reports@company.com)"

# Verify the mailbox exists
Write-Host ""
Write-Host "Verifying mailbox and displaying current settings..." -ForegroundColor Yellow
try {
    $mailboxInfo = Get-Mailbox -Identity $TargetMailbox -ErrorAction Stop
    Write-Host ""
    Write-Host "=== CURRENT MAILBOX SETTINGS ===" -ForegroundColor Cyan
    Write-Host "Display Name: $($mailboxInfo.DisplayName)" -ForegroundColor White
    Write-Host "Primary Email: $($mailboxInfo.PrimarySmtpAddress)" -ForegroundColor White
    Write-Host ""
    
    # Show current mailbox permissions
    Write-Host "Current Mailbox Permissions:" -ForegroundColor Cyan
    $currentPerms = Get-MailboxPermission -Identity $TargetMailbox | 
        Where-Object {$_.User -notlike "NT AUTHORITY\*" -and $_.User -notlike "*\Domain Admins" -and $_.IsInherited -eq $false}
    
    if ($currentPerms) {
        $currentPerms | Select-Object User, @{Name="AccessRights";Expression={$_.AccessRights -join ", "}} | Format-Table -AutoSize
    } else {
        Write-Host "  No custom permissions currently set" -ForegroundColor Gray
    }
    
    # Show current calendar permissions
    Write-Host ""
    Write-Host "Current Calendar Permissions:" -ForegroundColor Cyan
    try {
        # Try different calendar path formats
        $calendarPath = $TargetMailbox + ":\Calendar"
        $calendarPerms = $null
        
        try {
            $calendarPerms = Get-MailboxFolderPermission -Identity $calendarPath -ErrorAction Stop
        } catch {
            # Try alternative format
            $calendarPath = $TargetMailbox + ":\Kalender"  # For non-English
            $calendarPerms = Get-MailboxFolderPermission -Identity $calendarPath -ErrorAction SilentlyContinue
        }
        
        if ($calendarPerms) {
            $filteredPerms = $calendarPerms | Where-Object {$_.User -notlike "Default" -and $_.User -notlike "Anonymous"}
            if ($filteredPerms) {
                $filteredPerms | Select-Object User, AccessRights | Format-Table -AutoSize
            } else {
                Write-Host "  No custom calendar permissions currently set" -ForegroundColor Gray
            }
        } else {
            Write-Host "  No custom calendar permissions currently set" -ForegroundColor Gray
        }
    } catch {
        Write-Host "  Unable to retrieve calendar permissions" -ForegroundColor Gray
    }
    Write-Host ""
} catch {
    Write-Host "ERROR: Mailbox '$TargetMailbox' not found or inaccessible." -ForegroundColor Red
    Write-Host $_.Exception.Message -ForegroundColor Red
    Disconnect-ExchangeOnline -Confirm:$false
    exit
}

# Prompt for multiple users
Write-Host "Enter users who need access (you can add multiple users):" -ForegroundColor Cyan
Write-Host "  Enter emails separated by commas" -ForegroundColor White
Write-Host "  Example: john@company.com, jane@company.com, bob@company.com" -ForegroundColor Gray
Write-Host ""

$UsersInput = Read-Host "Enter user email address(es)"

# Split and clean up the user list
$UsersNeedingAccess = $UsersInput -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne "" }

# Validate that users were entered
if ($UsersNeedingAccess.Count -eq 0) {
    Write-Host "ERROR: No valid users entered. Exiting script." -ForegroundColor Red
    Disconnect-ExchangeOnline -Confirm:$false
    exit
}

# Validate each user exists
Write-Host ""
Write-Host "=== VALIDATING USERS ===" -ForegroundColor Cyan
$validUsers = @()
foreach ($user in $UsersNeedingAccess) {
    try {
        $userMailbox = Get-Mailbox $user -ErrorAction Stop
        Write-Host "  ✓ $($userMailbox.DisplayName) ($($userMailbox.PrimarySmtpAddress))" -ForegroundColor Green
        $validUsers += $userMailbox.PrimarySmtpAddress.ToString()
    } catch {
        Write-Host "  ✗ $user - User not found or invalid" -ForegroundColor Red
    }
}

if ($validUsers.Count -eq 0) {
    Write-Host ""
    Write-Host "ERROR: No valid users found. Exiting script." -ForegroundColor Red
    Disconnect-ExchangeOnline -Confirm:$false
    exit
}

$UsersNeedingAccess = $validUsers
Write-Host ""

#----- STEP 5: Select Permission Types -----#
Write-Host "[5/6] Select Permission Types..." -ForegroundColor Yellow
Write-Host ""
Write-Host "=== MAILBOX ACCESS RIGHTS ===" -ForegroundColor Cyan
Write-Host "  1. FullAccess         - Complete mailbox control" -ForegroundColor White
Write-Host "  2. ReadPermission     - Read items only" -ForegroundColor White
Write-Host "  3. SendAs             - Send emails AS the mailbox" -ForegroundColor White
Write-Host "  4. SendOnBehalf       - Send emails ON BEHALF OF mailbox" -ForegroundColor White
Write-Host "  5. Custom Combination - Select multiple permissions" -ForegroundColor Yellow
Write-Host ""

$accessChoice = Read-Host "Enter your choice (1-5)"

$selectedPermissions = @()

if ($accessChoice -eq "5") {
    # Custom combination
    Write-Host ""
    Write-Host "Select all that apply (separate with commas, e.g., 1,3,4):" -ForegroundColor Cyan
    Write-Host "  1. FullAccess"
    Write-Host "  2. ReadPermission" 
    Write-Host "  3. SendAs"
    Write-Host "  4. SendOnBehalf"
    $customChoices = (Read-Host "Enter choices").Split(',') | ForEach-Object { $_.Trim() }
    
    foreach ($choice in $customChoices) {
        switch ($choice) {
            "1" { $selectedPermissions += "FullAccess" }
            "2" { $selectedPermissions += "ReadPermission" }
            "3" { $selectedPermissions += "SendAs" }
            "4" { $selectedPermissions += "SendOnBehalf" }
        }
    }
} else {
    switch ($accessChoice) {
        "1" { $selectedPermissions += "FullAccess" }
        "2" { $selectedPermissions += "ReadPermission" }
        "3" { $selectedPermissions += "SendAs" }
        "4" { $selectedPermissions += "SendOnBehalf" }
        default { 
            Write-Host "Invalid choice. Defaulting to FullAccess" -ForegroundColor Yellow
            $selectedPermissions += "FullAccess"
        }
    }
}

if ($selectedPermissions.Count -eq 0) {
    Write-Host "No valid permissions selected. Defaulting to FullAccess" -ForegroundColor Yellow
    $selectedPermissions += "FullAccess"
}

# Calendar permissions prompt
Write-Host ""
Write-Host "=== CALENDAR PERMISSIONS ===" -ForegroundColor Cyan
$calendarChoice = Read-Host "Grant calendar access? [Y/N]"

$calendarPermission = $null
if ($calendarChoice -eq "Y" -or $calendarChoice -eq "y") {
    Write-Host ""
    Write-Host "Select Calendar Permission Level:" -ForegroundColor Cyan
    Write-Host "  1. Owner              - Full control" -ForegroundColor White
    Write-Host "  2. PublishingEditor   - Create, read, modify, delete all" -ForegroundColor White
    Write-Host "  3. Editor             - Create, read, modify, delete all" -ForegroundColor White
    Write-Host "  4. PublishingAuthor   - Create, read all; modify, delete own" -ForegroundColor White
    Write-Host "  5. Author             - Create, read all; modify, delete own" -ForegroundColor White
    Write-Host "  6. NonEditingAuthor   - Create, read all; delete own" -ForegroundColor White
    Write-Host "  7. Reviewer           - Read only" -ForegroundColor White
    Write-Host "  8. Contributor        - Create only" -ForegroundColor White
    Write-Host "  9. AvailabilityOnly   - View free/busy only" -ForegroundColor White
    Write-Host ""
    
    $calChoice = Read-Host "Enter your choice (1-9)"
    
    switch ($calChoice) {
        "1" { $calendarPermission = "Owner" }
        "2" { $calendarPermission = "PublishingEditor" }
        "3" { $calendarPermission = "Editor" }
        "4" { $calendarPermission = "PublishingAuthor" }
        "5" { $calendarPermission = "Author" }
        "6" { $calendarPermission = "NonEditingAuthor" }
        "7" { $calendarPermission = "Reviewer" }
        "8" { $calendarPermission = "Contributor" }
        "9" { $calendarPermission = "AvailabilityOnly" }
        default { 
            Write-Host "Invalid choice. Defaulting to Reviewer" -ForegroundColor Yellow
            $calendarPermission = "Reviewer"
        }
    }
}

# Auto-mapping preference
$AutoMapping = $false
if ($selectedPermissions -contains "FullAccess" -or $selectedPermissions -contains "ReadPermission") {
    Write-Host ""
    $autoMapResponse = Read-Host "Enable auto-mapping? (Mailbox appears in Outlook automatically) [Y/N]"
    $AutoMapping = ($autoMapResponse -eq "Y" -or $autoMapResponse -eq "y")
}

#----- STEP 6: Grant Permissions -----#
Write-Host ""
Write-Host "[6/6] Granting permissions..." -ForegroundColor Yellow
Write-Host ""
Write-Host "=== PERMISSION SUMMARY ===" -ForegroundColor Cyan
Write-Host "  Target Mailbox        : $TargetMailbox" -ForegroundColor White
Write-Host "  Number of Users       : $($UsersNeedingAccess.Count)" -ForegroundColor White
Write-Host "  Mailbox Permissions   : $($selectedPermissions -join ', ')" -ForegroundColor White
if ($calendarPermission) {
    Write-Host "  Calendar Permission   : $calendarPermission" -ForegroundColor White
}
if ($selectedPermissions -contains "FullAccess" -or $selectedPermissions -contains "ReadPermission") {
    Write-Host "  Auto-Mapping          : $AutoMapping" -ForegroundColor White
}
Write-Host ""

# Confirm before proceeding
$confirm = Read-Host "Proceed with granting access to all users? [Y/N]"

if ($confirm -eq "Y" -or $confirm -eq "y") {
    
    $detailedResults = @()
    
    # Process SendOnBehalf separately if selected (batch operation)
    if ($selectedPermissions -contains "SendOnBehalf") {
        Write-Host "Processing SendOnBehalf permissions for all users..." -ForegroundColor Yellow
        try {
            # Get current SendOnBehalf list
            $currentMailbox = Get-Mailbox -Identity $TargetMailbox
            $currentSendOnBehalf = $currentMailbox.GrantSendOnBehalfTo
            
            # Add new users to the list
            $updatedList = @()
            if ($currentSendOnBehalf) {
                $updatedList += $currentSendOnBehalf
            }
            $updatedList += $UsersNeedingAccess
            
            # Update the mailbox
            Set-Mailbox -Identity $TargetMailbox -GrantSendOnBehalfTo $updatedList -Confirm:$false
            Write-Host "  ✓ SendOnBehalf permissions granted to all users" -ForegroundColor Green
        } catch {
            Write-Host "  ✗ Failed to grant SendOnBehalf permissions" -ForegroundColor Red
            Write-Host "    Error: $($_.Exception.Message)" -ForegroundColor Red
        }
    }
    
    # Process each user for other permissions
    foreach ($User in $UsersNeedingAccess) {
        Write-Host ""
        Write-Host "Processing: $User" -ForegroundColor Cyan
        Write-Host "----------------------------------------" -ForegroundColor Gray
        
        $userResult = [PSCustomObject]@{
            User = $User
            MailboxPermissions = @()
            CalendarPermission = ""
            Status = "Success"
            Errors = @()
        }
        
        # Process each mailbox permission (except SendOnBehalf which was done above)
        foreach ($permission in $selectedPermissions) {
            if ($permission -eq "SendOnBehalf") {
                $userResult.MailboxPermissions += "SendOnBehalf (send on behalf)"
                Write-Host "  ✓ SendOnBehalf - Already processed" -ForegroundColor Green
                continue
            }
            
            try {
                switch ($permission) {
                    "SendAs" {
                        Add-RecipientPermission -Identity $TargetMailbox -Trustee $User -AccessRights SendAs -Confirm:$false -ErrorAction Stop | Out-Null
                        Write-Host "  ✓ SendAs permission granted" -ForegroundColor Green
                        Write-Host "    → Can send emails AS $TargetMailbox" -ForegroundColor Gray
                        $userResult.MailboxPermissions += "SendAs (send as mailbox)"
                    }
                    "FullAccess" {
                        Add-MailboxPermission -Identity $TargetMailbox -User $User -AccessRights FullAccess -AutoMapping:$AutoMapping -Confirm:$false -ErrorAction Stop | Out-Null
                        Write-Host "  ✓ FullAccess permission granted" -ForegroundColor Green
                        Write-Host "    → Can read, delete, and manage ALL items" -ForegroundColor Gray
                        if ($AutoMapping) {
                            Write-Host "    → Mailbox will auto-appear in Outlook" -ForegroundColor Gray
                        }
                        $userResult.MailboxPermissions += "FullAccess (complete control)"
                    }
                    "ReadPermission" {
                        Add-MailboxPermission -Identity $TargetMailbox -User $User -AccessRights ReadPermission -AutoMapping:$AutoMapping -Confirm:$false -ErrorAction Stop | Out-Null
                        Write-Host "  ✓ ReadPermission granted" -ForegroundColor Green
                        Write-Host "    → Can read all items (no modify/delete)" -ForegroundColor Gray
                        $userResult.MailboxPermissions += "ReadPermission (read-only)"
                    }
                }
            } catch {
                Write-Host "  ✗ Failed to grant $permission" -ForegroundColor Red
                Write-Host "    Error: $($_.Exception.Message)" -ForegroundColor Red
                $userResult.Errors += "${permission}: $($_.Exception.Message)"
                $userResult.Status = "Partial"
            }
        }
        
        # Process calendar permission if requested
        if ($calendarPermission) {
            try {
                # Determine calendar path
                $calendarPath = $TargetMailbox + ":\Calendar"
                
                # Check if permission already exists
                $existingPerm = Get-MailboxFolderPermission -Identity $calendarPath -ErrorAction SilentlyContinue | 
                    Where-Object { $_.User -like "*$User*" }
                
                if ($existingPerm) {
                    # Update existing permission
                    Set-MailboxFolderPermission -Identity $calendarPath -User $User -AccessRights $calendarPermission -Confirm:$false -ErrorAction Stop | Out-Null
                    Write-Host "  ✓ Calendar: Updated to $calendarPermission" -ForegroundColor Green
                } else {
                    # Add new permission
                    Add-MailboxFolderPermission -Identity $calendarPath -User $User -AccessRights $calendarPermission -Confirm:$false -ErrorAction Stop | Out-Null
                    Write-Host "  ✓ Calendar: $calendarPermission permission granted" -ForegroundColor Green
                }
                
                # Show what this permission allows
                switch ($calendarPermission) {
                    "Owner" { 
                        Write-Host "    → Full control of calendar" -ForegroundColor Gray
                    }
                    "PublishingEditor" {
                        Write-Host "    → Can create, read, modify, delete ALL items" -ForegroundColor Gray
                    }
                    "Editor" {
                        Write-Host "    → Can create, read, modify, delete ALL items" -ForegroundColor Gray
                    }
                    "Author" {
                        Write-Host "    → Can create/read ALL; modify/delete OWN" -ForegroundColor Gray
                    }
                    "Reviewer" {
                        Write-Host "    → Can read ALL calendar items" -ForegroundColor Gray
                    }
                }
                $userResult.CalendarPermission = $calendarPermission
            } catch {
                Write-Host "  ✗ Failed to grant calendar permission" -ForegroundColor Red
                Write-Host "    Error: $($_.Exception.Message)" -ForegroundColor Red
                $userResult.Errors += "Calendar: $($_.Exception.Message)"
                $userResult.Status = if ($userResult.Status -eq "Success") { "Partial" } else { $userResult.Status }
            }
        }
        
        $detailedResults += $userResult
    }
    
    # Final Report
    Write-Host ""
    Write-Host "============================================" -ForegroundColor Cyan
    Write-Host "  DETAILED PERMISSION REPORT" -ForegroundColor Cyan
    Write-Host "============================================" -ForegroundColor Cyan
    Write-Host ""
    
    $successCount = 0
    $partialCount = 0
    $failedCount = 0
    
    foreach ($result in $detailedResults) {
        $statusColor = switch ($result.Status) {
            "Success" { $successCount++; "Green" }
            "Partial" { $partialCount++; "Yellow" }
            "Failed" { $failedCount++; "Red" }
        }
        
        Write-Host "User: $($result.User)" -ForegroundColor $statusColor
        Write-Host "  Status: $($result.Status)" -ForegroundColor $statusColor
        
        if ($result.MailboxPermissions.Count -gt 0) {
            Write-Host "  Mailbox Permissions Granted:" -ForegroundColor White
            foreach ($perm in $result.MailboxPermissions) {
                Write-Host "    • $perm" -ForegroundColor Green
            }
        }
        
        if ($result.CalendarPermission) {
            Write-Host "  Calendar Permission Granted:" -ForegroundColor White
            Write-Host "    • $($result.CalendarPermission)" -ForegroundColor Green
        }
        
        if ($result.Errors.Count -gt 0) {
            Write-Host "  Errors:" -ForegroundColor Red
            foreach ($err in $result.Errors) {
                Write-Host "    • $err" -ForegroundColor Red
            }
        }
        Write-Host ""
    }
    
    # Summary Stats
    Write-Host "=== SUMMARY ===" -ForegroundColor Cyan
    Write-Host "  Total Users     : $($detailedResults.Count)" -ForegroundColor White
    Write-Host "  Successful      : $successCount" -ForegroundColor Green
    Write-Host "  Partial Success : $partialCount" -ForegroundColor Yellow
    Write-Host "  Failed          : $failedCount" -ForegroundColor Red
    Write-Host ""
    
    # Usage Instructions
    if ($successCount -gt 0 -or $partialCount -gt 0) {
        Write-Host "=== HOW TO USE THESE PERMISSIONS ===" -ForegroundColor Cyan
        Write-Host ""
        
        if ($selectedPermissions -contains "FullAccess" -or $selectedPermissions -contains "ReadPermission") {
            Write-Host "ACCESSING THE MAILBOX IN OUTLOOK:" -ForegroundColor Yellow
            if ($AutoMapping) {
                Write-Host "  • Mailbox will appear automatically (may take up to 60 minutes)" -ForegroundColor White
                Write-Host "  • Restart Outlook to force refresh" -ForegroundColor White
            } else {
                Write-Host "  • File → Account Settings → Account Settings" -ForegroundColor White
                Write-Host "  • Email tab → Change → More Settings → Advanced" -ForegroundColor White
                Write-Host "  • Add → Enter: $TargetMailbox" -ForegroundColor White
            }
            Write-Host ""
        }
        
        if ($selectedPermissions -contains "SendAs" -or $selectedPermissions -contains "SendOnBehalf") {
            Write-Host "SENDING EMAILS:" -ForegroundColor Yellow
            Write-Host "  • Click 'From' field in new email" -ForegroundColor White
            Write-Host "  • Select or type: $TargetMailbox" -ForegroundColor White
            Write-Host "  • If 'From' not visible: Options → Show From" -ForegroundColor White
            Write-Host ""
        }
        
        if ($calendarPermission) {
            Write-Host "ACCESSING THE CALENDAR:" -ForegroundColor Yellow
            Write-Host "  • File → Open → Other User's Folder" -ForegroundColor White
            Write-Host "  • Name: $TargetMailbox" -ForegroundColor White
            Write-Host "  • Folder type: Calendar" -ForegroundColor White
            Write-Host ""
        }
    }
    
} else {
    Write-Host "Operation cancelled. No changes were made." -ForegroundColor Yellow
}

#----- Cleanup -----#
Write-Host "============================================" -ForegroundColor Cyan
Write-Host "  Script Execution Complete" -ForegroundColor Cyan
Write-Host "============================================" -ForegroundColor Cyan
Write-Host ""

# Disconnect from Exchange Online
Write-Host "Disconnecting from Exchange Online..." -ForegroundColor Yellow
try {
    Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null
    Write-Host "Disconnected successfully." -ForegroundColor Green
} catch {
    # Silently ignore disconnect errors
}

Write-Host ""
Write-Host "Press any key to exit..." -ForegroundColor White
$null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")