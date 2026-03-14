# Comprehensive Distribution List Management Tool
# Combines membership management, user addition/removal, and DL renaming functionality
# Version: 2.2
# Features: Add/Remove MULTIPLE users (comma-separated), Check memberships, Rename DLs, Export reports

#region Helper Functions

function Connect-ExchangeOnlineIfNeeded {
    try {
        # Check if already connected to Exchange Online
        $testConnection = Get-DistributionGroup -ResultSize 1 -ErrorAction SilentlyContinue
        if (-not $testConnection) {
            Write-Host "Not connected to Exchange Online. Connecting now..." -ForegroundColor Yellow
            
            # Prompt for user principal name if not provided
            $upn = Read-Host "Enter your admin email address (e.g., admin@yourdomain.com)"
            Connect-ExchangeOnline -UserPrincipalName $upn
        } else {
            Write-Host "Already connected to Exchange Online." -ForegroundColor Green
        }
    } catch {
        Write-Host "Connecting to Exchange Online..." -ForegroundColor Yellow
        $upn = Read-Host "Enter your admin email address (e.g., admin@yourdomain.com)"
        Connect-ExchangeOnline -UserPrincipalName $upn
    }
}

function Ensure-ExchangeModule {
    # Check if the module is installed, if not, install it
    if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
        Write-Host "ExchangeOnlineManagement module not found. Installing..." -ForegroundColor Yellow
        Install-Module -Name ExchangeOnlineManagement -Force -Scope CurrentUser
        Import-Module ExchangeOnlineManagement
    } else {
        Import-Module ExchangeOnlineManagement -ErrorAction SilentlyContinue
    }
    
    # Set execution policy if needed
    if ((Get-ExecutionPolicy) -ne 'RemoteSigned' -and (Get-ExecutionPolicy) -ne 'Unrestricted') {
        try {
            Set-ExecutionPolicy RemoteSigned -Scope CurrentUser -Force
        } catch {
            Write-Host "Could not set execution policy. Running with current policy." -ForegroundColor Yellow
        }
    }
}

#endregion

#region User Search Functions

function Find-UserBySearch {
    param (
        [string]$SearchTerm
    )
    
    $users = @()
    
    # Try to find user by different methods
    try {
        # Search by email (exact match first)
        $userByEmail = Get-User -Identity $SearchTerm -ErrorAction SilentlyContinue
        if ($userByEmail) { $users += $userByEmail }
        
        # Search by name
        $usersByName = Get-User -Filter "Name -like '*$SearchTerm*'" -ErrorAction SilentlyContinue
        if ($usersByName) { $users += $usersByName }
        
        # Search by display name
        $usersByDisplayName = Get-User -Filter "DisplayName -like '*$SearchTerm*'" -ErrorAction SilentlyContinue
        if ($usersByDisplayName) { $users += $usersByDisplayName }
        
        # Search by alias
        $usersByAlias = Get-User -Filter "Alias -like '*$SearchTerm*'" -ErrorAction SilentlyContinue
        if ($usersByAlias) { $users += $usersByAlias }
        
    } catch {
        # Silently continue
    }
    
    # Remove duplicates based on Identity
    $uniqueUsers = $users | Sort-Object -Property Identity -Unique
    
    return $uniqueUsers
}

function Get-UserByIdentifier {
    <#
    .SYNOPSIS
    Gets a single user by email or name, returns the best match
    #>
    param (
        [string]$Identifier
    )
    
    $Identifier = $Identifier.Trim()
    
    if ([string]::IsNullOrWhiteSpace($Identifier)) {
        return $null
    }
    
    # Try exact match first (email)
    try {
        $user = Get-User -Identity $Identifier -ErrorAction SilentlyContinue
        if ($user) { return $user }
    } catch {}
    
    # Try search
    $results = Find-UserBySearch -SearchTerm $Identifier
    
    if ($results.Count -eq 1) {
        return $results[0]
    } elseif ($results.Count -gt 1) {
        # Return the closest match (prefer exact name match)
        $exactMatch = $results | Where-Object { $_.Name -eq $Identifier -or $_.DisplayName -eq $Identifier }
        if ($exactMatch) { return $exactMatch[0] }
        return $results[0]
    }
    
    return $null
}

function Show-UserSelectionMenu {
    param (
        [array]$Users
    )
    
    if ($Users.Count -eq 0) {
        Write-Host "`nNo users found matching your search criteria." -ForegroundColor Red
        return $null
    }
    
    Write-Host "`n===== USER SEARCH RESULTS =====" -ForegroundColor Yellow
    Write-Host "Found $($Users.Count) user(s):" -ForegroundColor Green
    Write-Host ""
    
    for ($i = 0; $i -lt $Users.Count; $i++) {
        $user = $Users[$i]
        Write-Host "[$($i + 1)] $($user.DisplayName)" -ForegroundColor Cyan
        Write-Host "    Email: $($user.UserPrincipalName)" -ForegroundColor White
        Write-Host ""
    }
    
    Write-Host "[Q] Quit/Cancel" -ForegroundColor Red
    Write-Host ""
    
    if ($Users.Count -eq 1) {
        $selection = Read-Host "Press Enter to select this user or 'Q' to quit"
        if ($selection -eq 'Q' -or $selection -eq 'q') {
            return $null
        }
        return $Users[0]
    }
    
    do {
        $selection = Read-Host "Enter the number of the user (1-$($Users.Count)) or 'Q' to quit"
        
        if ($selection -eq 'Q' -or $selection -eq 'q') {
            return $null
        }
        
        $selectionNum = 0
        if ([int]::TryParse($selection, [ref]$selectionNum)) {
            if ($selectionNum -ge 1 -and $selectionNum -le $Users.Count) {
                return $Users[$selectionNum - 1]
            }
        }
        
        Write-Host "Invalid selection. Please try again." -ForegroundColor Red
    } while ($true)
}

function Get-MultipleUsersByInput {
    <#
    .SYNOPSIS
    Gets multiple users from comma-separated input (emails or names)
    #>
    param (
        [string]$InputString
    )
    
    $foundUsers = @()
    $notFoundUsers = @()
    
    # Split by comma
    $identifiers = $InputString -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' }
    
    Write-Host "`nSearching for $($identifiers.Count) user(s)..." -ForegroundColor Cyan
    
    foreach ($identifier in $identifiers) {
        Write-Host "  Looking up: $identifier... " -NoNewline
        
        $user = Get-UserByIdentifier -Identifier $identifier
        
        if ($user) {
            Write-Host "✓ Found: $($user.DisplayName)" -ForegroundColor Green
            
            # Check if already in list (avoid duplicates)
            if ($user.UserPrincipalName -notin $foundUsers.UserPrincipalName) {
                $foundUsers += $user
            } else {
                Write-Host "    (Already in list - skipping duplicate)" -ForegroundColor Yellow
            }
        } else {
            Write-Host "✗ Not found" -ForegroundColor Red
            $notFoundUsers += $identifier
        }
    }
    
    # Summary
    Write-Host ""
    if ($foundUsers.Count -gt 0) {
        Write-Host "===== USERS FOUND ($($foundUsers.Count)) =====" -ForegroundColor Green
        foreach ($user in $foundUsers) {
            Write-Host "  • $($user.DisplayName) ($($user.UserPrincipalName))" -ForegroundColor White
        }
    }
    
    if ($notFoundUsers.Count -gt 0) {
        Write-Host "`n===== NOT FOUND ($($notFoundUsers.Count)) =====" -ForegroundColor Red
        foreach ($nf in $notFoundUsers) {
            Write-Host "  • $nf" -ForegroundColor Yellow
        }
    }
    
    return $foundUsers
}

#endregion

#region Distribution List Search Functions

function Search-DistributionList {
    param (
        [string]$SearchTerm
    )
    
    Write-Host "`nSearching for distribution lists matching '$SearchTerm'..." -ForegroundColor Cyan
    
    $searchResults = @()
    
    if ($SearchTerm -eq 'ALL') {
        Write-Host "Loading all distribution lists... This may take a moment." -ForegroundColor Cyan
        $searchResults = Get-DistributionGroup -ResultSize Unlimited
    } else {
        # Try different search approaches
        $searchResults += Get-DistributionGroup -Filter "Name -like '*$SearchTerm*'" -ErrorAction SilentlyContinue
        $searchResults += Get-DistributionGroup -Filter "DisplayName -like '*$SearchTerm*'" -ErrorAction SilentlyContinue
        $searchResults += Get-DistributionGroup -Filter "PrimarySmtpAddress -like '*$SearchTerm*'" -ErrorAction SilentlyContinue
        $searchResults += Get-DistributionGroup -Filter "Alias -like '*$SearchTerm*'" -ErrorAction SilentlyContinue
    }
    
    # Remove duplicates
    $uniqueResults = $searchResults | Sort-Object -Property Identity -Unique
    
    return $uniqueResults
}

function Show-DistributionListMenu {
    param (
        [array]$DistributionLists,
        [array]$ExcludeList = @(),
        [switch]$MultiSelect,
        [switch]$ShowMembers
    )
    
    # Filter out excluded lists if provided
    if ($ExcludeList.Count -gt 0) {
        $availableLists = $DistributionLists | Where-Object { 
            $_.Identity -notin $ExcludeList.Identity 
        }
    } else {
        $availableLists = $DistributionLists
    }
    
    if ($availableLists.Count -eq 0) {
        Write-Host "`nNo distribution lists found." -ForegroundColor Yellow
        return $null
    }
    
    Write-Host "`n===== DISTRIBUTION LISTS =====" -ForegroundColor Yellow
    Write-Host "Found $($availableLists.Count) distribution list(s):" -ForegroundColor Green
    Write-Host ""
    
    for ($i = 0; $i -lt $availableLists.Count; $i++) {
        $dl = $availableLists[$i]
        Write-Host "[$($i + 1)] $($dl.Name)" -ForegroundColor Cyan
        Write-Host "    Email: $($dl.PrimarySmtpAddress)" -ForegroundColor White
        if ($ShowMembers) {
            $memberCount = (Get-DistributionGroupMember -Identity $dl.Identity -ErrorAction SilentlyContinue).Count
            Write-Host "    Members: $memberCount users" -ForegroundColor Gray
        }
        Write-Host ""
    }
    
    if ($MultiSelect) {
        Write-Host "[A] Select ALL distribution lists" -ForegroundColor Yellow
        Write-Host "Or enter numbers separated by commas (e.g., 1,3,5)" -ForegroundColor Yellow
    }
    Write-Host "[Q] Quit/Cancel" -ForegroundColor Red
    Write-Host ""
    
    $selection = Read-Host "Enter your choice"
    
    if ($selection -eq 'Q' -or $selection -eq 'q') {
        return $null
    }
    
    if ($MultiSelect) {
        if ($selection -eq 'A' -or $selection -eq 'a') {
            return $availableLists
        }
        
        # Check if input contains commas or is a single number
        if ($selection -match ',' -or $selection -match '^\d+$') {
            $selectedIndexes = $selection -split ',' | ForEach-Object { $_.Trim() }
            
            $selectedLists = @()
            foreach ($index in $selectedIndexes) {
                $indexNum = 0
                if ([int]::TryParse($index, [ref]$indexNum)) {
                    if ($indexNum -ge 1 -and $indexNum -le $availableLists.Count) {
                        $selectedLists += $availableLists[$indexNum - 1]
                    }
                }
            }
            
            if ($selectedLists.Count -gt 0) {
                return $selectedLists
            }
        }
    } else {
        # Single selection
        $selectionNum = 0
        if ([int]::TryParse($selection, [ref]$selectionNum)) {
            if ($selectionNum -ge 1 -and $selectionNum -le $availableLists.Count) {
                return @($availableLists[$selectionNum - 1])
            }
        }
    }
    
    Write-Host "Invalid selection." -ForegroundColor Red
    return $null
}

#endregion

#region Membership Functions

function Get-UserDistributionLists {
    param (
        [object]$User
    )
    
    Write-Host "Finding distribution lists for $($User.DisplayName)..." -ForegroundColor Cyan
    
    $distributionLists = @()
    
    try {
        # Get all distribution groups and check membership
        $allGroups = Get-DistributionGroup -ResultSize Unlimited
        
        foreach ($group in $allGroups) {
            $members = Get-DistributionGroupMember -Identity $group.Identity -ErrorAction SilentlyContinue
            if ($members | Where-Object { 
                $_.PrimarySmtpAddress -eq $User.UserPrincipalName -or 
                $_.Name -eq $User.Name -or 
                $_.Alias -eq $User.Alias 
            }) {
                $distributionLists += $group
            }
        }
    } catch {
        Write-Host "Error retrieving distribution lists: $_" -ForegroundColor Red
    }
    
    return $distributionLists
}

function Show-UserMemberships {
    param (
        [object]$User,
        [array]$DistributionLists,
        [switch]$ShowTimestamp
    )
    
    Write-Host "`n----- $($User.DisplayName) ($($User.UserPrincipalName)) -----" -ForegroundColor Cyan
    
    if ($DistributionLists.Count -eq 0) {
        Write-Host "  Not a member of any distribution lists." -ForegroundColor Yellow
    } else {
        Write-Host "  Member of $($DistributionLists.Count) distribution list(s):" -ForegroundColor Green
        foreach ($dl in $DistributionLists | Sort-Object Name) {
            Write-Host "    • $($dl.Name) ($($dl.PrimarySmtpAddress))" -ForegroundColor White
        }
    }
}

function Add-UsersToDistributionLists {
    param (
        [array]$Users,
        [array]$DistributionLists
    )
    
    Write-Host "`n===== ADDING USERS TO DISTRIBUTION LISTS =====" -ForegroundColor Yellow
    
    $totalSuccess = 0
    $totalFailed = 0
    $results = @()
    
    foreach ($user in $Users) {
        Write-Host "`n--- $($user.DisplayName) ---" -ForegroundColor Cyan
        $userSuccess = 0
        $userFailed = 0
        
        foreach ($dl in $DistributionLists) {
            try {
                Write-Host "  Adding to $($dl.Name)... " -NoNewline
                Add-DistributionGroupMember -Identity $dl.Identity -Member $user.UserPrincipalName -ErrorAction Stop
                Write-Host "✓" -ForegroundColor Green
                $userSuccess++
                $totalSuccess++
            } catch {
                if ($_.Exception.Message -like "*already a member*") {
                    Write-Host "⚠ Already member" -ForegroundColor Yellow
                } else {
                    Write-Host "✗ Failed" -ForegroundColor Red
                    $userFailed++
                    $totalFailed++
                }
            }
        }
        
        $results += [PSCustomObject]@{
            User = $user.DisplayName
            Success = $userSuccess
            Failed = $userFailed
        }
    }
    
    # Summary
    Write-Host "`n===== SUMMARY =====" -ForegroundColor Yellow
    Write-Host "Total successful: $totalSuccess" -ForegroundColor Green
    if ($totalFailed -gt 0) {
        Write-Host "Total failed: $totalFailed" -ForegroundColor Red
    }
    
    return ($totalSuccess -gt 0)
}

function Remove-UsersFromDistributionLists {
    param (
        [array]$Users,
        [array]$DistributionLists
    )
    
    Write-Host "`n===== REMOVING USERS FROM DISTRIBUTION LISTS =====" -ForegroundColor Yellow
    
    $totalSuccess = 0
    $totalFailed = 0
    
    foreach ($user in $Users) {
        Write-Host "`n--- $($user.DisplayName) ---" -ForegroundColor Cyan
        
        foreach ($dl in $DistributionLists) {
            try {
                Write-Host "  Removing from $($dl.Name)... " -NoNewline
                Remove-DistributionGroupMember -Identity $dl.Identity -Member $user.UserPrincipalName -Confirm:$false -ErrorAction Stop
                Write-Host "✓" -ForegroundColor Green
                $totalSuccess++
            } catch {
                if ($_.Exception.Message -like "*not a member*") {
                    Write-Host "⚠ Not a member" -ForegroundColor Yellow
                } else {
                    Write-Host "✗ Failed" -ForegroundColor Red
                    $totalFailed++
                }
            }
        }
    }
    
    # Summary
    Write-Host "`n===== SUMMARY =====" -ForegroundColor Yellow
    Write-Host "Total successful: $totalSuccess" -ForegroundColor Green
    if ($totalFailed -gt 0) {
        Write-Host "Total failed: $totalFailed" -ForegroundColor Red
    }
    
    return ($totalSuccess -gt 0)
}

#endregion

#region Distribution List Management Functions

function Rename-DistributionList {
    param (
        [object]$DistributionList,
        [string]$NewName,
        [string]$NewPrimaryEmail
    )
    
    Write-Host "`n===== RENAMING DISTRIBUTION LIST =====" -ForegroundColor Yellow
    
    try {
        $oldPrimaryEmail = $DistributionList.PrimarySmtpAddress
        $newAlias = $NewPrimaryEmail.Split('@')[0]
        
        Write-Host "Updating Name and Display Name..." -ForegroundColor Cyan
        
        # Update Name, DisplayName, and Alias
        Set-DistributionGroup -Identity $DistributionList.Identity `
            -Name $NewName `
            -DisplayName $NewName `
            -Alias $newAlias `
            -ErrorAction Stop
        
        Write-Host "✓ Name updated" -ForegroundColor Green
        
        if ($NewPrimaryEmail -ne $oldPrimaryEmail) {
            Write-Host "Managing email addresses..." -ForegroundColor Cyan
            
            # Get current email addresses
            $currentEmails = (Get-DistributionGroup -Identity $newAlias).EmailAddresses
            
            # Build new email address list
            $newEmailAddresses = @()
            $newEmailAddresses += "SMTP:$NewPrimaryEmail"  # New primary
            $newEmailAddresses += "smtp:$oldPrimaryEmail"  # Old as alias
            
            # Add existing aliases
            foreach ($email in $currentEmails) {
                $emailAddr = $email.ToString()
                if ($emailAddr -like "smtp:*" -and $emailAddr -ne "smtp:$oldPrimaryEmail") {
                    $newEmailAddresses += $emailAddr
                }
            }
            
            # Remove duplicates
            $newEmailAddresses = $newEmailAddresses | Select-Object -Unique
            
            # Update email addresses
            Set-DistributionGroup -Identity $newAlias `
                -EmailAddresses $newEmailAddresses `
                -ErrorAction Stop
            
            Write-Host "✓ Email addresses updated (old email kept as alias)" -ForegroundColor Green
        }
        
        Write-Host "`n✓ Distribution list renamed successfully!" -ForegroundColor Green
        return $true
        
    } catch {
        Write-Host "`n✗ Error: $_" -ForegroundColor Red
        return $false
    }
}

function Get-DistributionListMembers {
    param (
        [object]$DistributionList
    )
    
    try {
        $members = Get-DistributionGroupMember -Identity $DistributionList.Identity
        return $members
    } catch {
        Write-Host "Error retrieving members: $_" -ForegroundColor Red
        return @()
    }
}

function Show-DistributionListMembers {
    param (
        [object]$DistributionList,
        [array]$Members
    )
    
    Write-Host "`n===== MEMBERS OF: $($DistributionList.Name) =====" -ForegroundColor Yellow
    Write-Host "Email: $($DistributionList.PrimarySmtpAddress)" -ForegroundColor Cyan
    Write-Host ""
    
    if ($Members.Count -eq 0) {
        Write-Host "This distribution list has no members." -ForegroundColor Yellow
    } else {
        Write-Host "Total members: $($Members.Count)" -ForegroundColor Green
        Write-Host ""
        
        foreach ($member in $Members | Sort-Object Name) {
            Write-Host "  • $($member.Name) - $($member.PrimarySmtpAddress)" -ForegroundColor White
        }
    }
}

#endregion

#region Export Functions

function Export-MembershipReport {
    param (
        [array]$Users = @(),
        [array]$MembershipData = @(),
        [array]$DistributionLists = @(),
        [string]$ReportType = "UserMembership"
    )
    
    $exportChoice = Read-Host "`nExport to CSV? (Y/N)"
    
    if ($exportChoice -ne 'Y' -and $exportChoice -ne 'y') {
        return
    }
    
    $timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $filePath = ""
    $exportData = @()
    
    switch ($ReportType) {
        "UserMembership" {
            $fileName = "DL_Memberships_$timestamp.csv"
            $filePath = Join-Path -Path $env:USERPROFILE\Desktop -ChildPath $fileName
            $exportData = $MembershipData
        }
        "AllDistributionLists" {
            $fileName = "All_Distribution_Lists_$timestamp.csv"
            $filePath = Join-Path -Path $env:USERPROFILE\Desktop -ChildPath $fileName
            
            $exportData = $DistributionLists | Select-Object Name, DisplayName, PrimarySmtpAddress, Alias, @{
                Name = 'MemberCount'; Expression = { 
                    (Get-DistributionGroupMember -Identity $_.Identity -ErrorAction SilentlyContinue).Count 
                }
            }, @{
                Name = 'ExportDate'; Expression = { Get-Date -Format 'yyyy-MM-dd HH:mm:ss' }
            }
        }
    }
    
    if ($exportData.Count -gt 0) {
        $exportData | Export-Csv -Path $filePath -NoTypeInformation
        Write-Host "Report exported to: $filePath" -ForegroundColor Green
    }
}

#endregion

#region Main Menu Functions

function Show-MainMenu {
    Clear-Host
    Write-Host "================================================" -ForegroundColor Cyan
    Write-Host "   DISTRIBUTION LIST MANAGEMENT TOOL v2.2" -ForegroundColor Cyan
    Write-Host "================================================" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "USER MANAGEMENT:" -ForegroundColor Yellow
    Write-Host "[1] Check user memberships (single or multiple)" -ForegroundColor White
    Write-Host "[2] Add user(s) to distribution lists" -ForegroundColor White
    Write-Host "[3] Remove user(s) from distribution lists" -ForegroundColor White
    Write-Host ""
    Write-Host "DISTRIBUTION LIST MANAGEMENT:" -ForegroundColor Yellow
    Write-Host "[4] View distribution list members" -ForegroundColor White
    Write-Host "[5] Rename distribution list" -ForegroundColor White
    Write-Host "[6] List all distribution lists" -ForegroundColor White
    Write-Host ""
    Write-Host "SYSTEM:" -ForegroundColor Yellow
    Write-Host "[D] Disconnect from Exchange Online" -ForegroundColor White
    Write-Host "[0] Exit" -ForegroundColor White
    Write-Host ""
    
    $choice = Read-Host "Enter your choice"
    return $choice
}

function Process-CheckMemberships {
    Write-Host "`n===== CHECK USER MEMBERSHIPS =====" -ForegroundColor Yellow
    Write-Host "Enter user email(s) or name(s)" -ForegroundColor Cyan
    Write-Host "For multiple users, separate with commas" -ForegroundColor Gray
    Write-Host "Example: user1@yourdomain.com, user2@yourdomain.com" -ForegroundColor Gray
    Write-Host ""
    
    $userInput = Read-Host "User(s)"
    
    if ([string]::IsNullOrWhiteSpace($userInput)) {
        Write-Host "No input provided." -ForegroundColor Red
        return
    }
    
    # Check if single or multiple users
    if ($userInput -match ',') {
        # Multiple users
        $users = Get-MultipleUsersByInput -InputString $userInput
    } else {
        # Single user - search and select
        Write-Host "`nSearching for '$userInput'..." -ForegroundColor Cyan
        $foundUsers = Find-UserBySearch -SearchTerm $userInput
        
        if ($foundUsers.Count -eq 0) {
            Write-Host "No users found." -ForegroundColor Red
            return
        }
        
        $selectedUser = Show-UserSelectionMenu -Users $foundUsers
        if ($null -eq $selectedUser) {
            return
        }
        $users = @($selectedUser)
    }
    
    if ($users.Count -eq 0) {
        Write-Host "`nNo valid users to process." -ForegroundColor Red
        return
    }
    
    # Get and show memberships for each user
    Write-Host "`n===== MEMBERSHIP REPORT =====" -ForegroundColor Yellow
    Write-Host "Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')" -ForegroundColor Gray
    
    $allMembershipData = @()
    
    foreach ($user in $users) {
        $memberships = Get-UserDistributionLists -User $user
        Show-UserMemberships -User $user -DistributionLists $memberships
        
        # Collect data for export
        foreach ($dl in $memberships) {
            $allMembershipData += [PSCustomObject]@{
                UserName = $user.DisplayName
                UserEmail = $user.UserPrincipalName
                DistributionList = $dl.Name
                DLEmail = $dl.PrimarySmtpAddress
                ExportDate = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
            }
        }
    }
    
    # Export option
    if ($allMembershipData.Count -gt 0) {
        Export-MembershipReport -MembershipData $allMembershipData -ReportType "UserMembership"
    }
}

function Process-AddUsers {
    Write-Host "`n===== ADD USER(S) TO DISTRIBUTION LISTS =====" -ForegroundColor Yellow
    Write-Host "Enter user email(s) or name(s)" -ForegroundColor Cyan
    Write-Host "For multiple users, separate with commas" -ForegroundColor Gray
    Write-Host "Example: user1@yourdomain.com, user2@yourdomain.com" -ForegroundColor Gray
    Write-Host ""
    
    $userInput = Read-Host "User(s) to add"
    
    if ([string]::IsNullOrWhiteSpace($userInput)) {
        Write-Host "No input provided." -ForegroundColor Red
        return
    }
    
    # Get users
    if ($userInput -match ',') {
        $users = Get-MultipleUsersByInput -InputString $userInput
    } else {
        Write-Host "`nSearching for '$userInput'..." -ForegroundColor Cyan
        $foundUsers = Find-UserBySearch -SearchTerm $userInput
        
        if ($foundUsers.Count -eq 0) {
            Write-Host "No users found." -ForegroundColor Red
            return
        }
        
        $selectedUser = Show-UserSelectionMenu -Users $foundUsers
        if ($null -eq $selectedUser) {
            return
        }
        $users = @($selectedUser)
    }
    
    if ($users.Count -eq 0) {
        Write-Host "`nNo valid users to process." -ForegroundColor Red
        return
    }
    
    # Search for distribution lists
    Write-Host "`n===== SELECT DISTRIBUTION LISTS =====" -ForegroundColor Yellow
    $dlSearch = Read-Host "Search for DL (or 'ALL' to see all)"
    
    if ([string]::IsNullOrWhiteSpace($dlSearch)) {
        Write-Host "No search term provided." -ForegroundColor Red
        return
    }
    
    $dls = Search-DistributionList -SearchTerm $dlSearch
    
    if ($dls.Count -eq 0) {
        Write-Host "No distribution lists found." -ForegroundColor Red
        return
    }
    
    $selectedDLs = Show-DistributionListMenu -DistributionLists $dls -MultiSelect -ShowMembers
    
    if ($null -eq $selectedDLs -or $selectedDLs.Count -eq 0) {
        Write-Host "No distribution lists selected." -ForegroundColor Yellow
        return
    }
    
    # Confirmation
    Write-Host "`n===== CONFIRMATION =====" -ForegroundColor Yellow
    Write-Host "Adding $($users.Count) user(s) to $($selectedDLs.Count) distribution list(s)" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "Users:" -ForegroundColor White
    foreach ($u in $users) {
        Write-Host "  • $($u.DisplayName)" -ForegroundColor Gray
    }
    Write-Host ""
    Write-Host "Distribution Lists:" -ForegroundColor White
    foreach ($dl in $selectedDLs) {
        Write-Host "  • $($dl.Name)" -ForegroundColor Gray
    }
    
    $confirm = Read-Host "`nProceed? (Y/N)"
    if ($confirm -eq 'Y' -or $confirm -eq 'y') {
        Add-UsersToDistributionLists -Users $users -DistributionLists $selectedDLs
    }
}

function Process-RemoveUsers {
    Write-Host "`n===== REMOVE USER(S) FROM DISTRIBUTION LISTS =====" -ForegroundColor Yellow
    Write-Host "Enter user email(s) or name(s)" -ForegroundColor Cyan
    Write-Host "For multiple users, separate with commas" -ForegroundColor Gray
    Write-Host "Example: user1@yourdomain.com, user2@yourdomain.com" -ForegroundColor Gray
    Write-Host ""
    
    $userInput = Read-Host "User(s) to remove"
    
    if ([string]::IsNullOrWhiteSpace($userInput)) {
        Write-Host "No input provided." -ForegroundColor Red
        return
    }
    
    # Get users
    if ($userInput -match ',') {
        $users = Get-MultipleUsersByInput -InputString $userInput
    } else {
        Write-Host "`nSearching for '$userInput'..." -ForegroundColor Cyan
        $foundUsers = Find-UserBySearch -SearchTerm $userInput
        
        if ($foundUsers.Count -eq 0) {
            Write-Host "No users found." -ForegroundColor Red
            return
        }
        
        $selectedUser = Show-UserSelectionMenu -Users $foundUsers
        if ($null -eq $selectedUser) {
            return
        }
        $users = @($selectedUser)
    }
    
    if ($users.Count -eq 0) {
        Write-Host "`nNo valid users to process." -ForegroundColor Red
        return
    }
    
    # Search for distribution lists
    Write-Host "`n===== SELECT DISTRIBUTION LISTS =====" -ForegroundColor Yellow
    $dlSearch = Read-Host "Search for DL (or 'ALL' to see all)"
    
    if ([string]::IsNullOrWhiteSpace($dlSearch)) {
        Write-Host "No search term provided." -ForegroundColor Red
        return
    }
    
    $dls = Search-DistributionList -SearchTerm $dlSearch
    
    if ($dls.Count -eq 0) {
        Write-Host "No distribution lists found." -ForegroundColor Red
        return
    }
    
    $selectedDLs = Show-DistributionListMenu -DistributionLists $dls -MultiSelect -ShowMembers
    
    if ($null -eq $selectedDLs -or $selectedDLs.Count -eq 0) {
        Write-Host "No distribution lists selected." -ForegroundColor Yellow
        return
    }
    
    # Confirmation
    Write-Host "`n===== CONFIRMATION =====" -ForegroundColor Yellow
    Write-Host "Removing $($users.Count) user(s) from $($selectedDLs.Count) distribution list(s)" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "Users:" -ForegroundColor White
    foreach ($u in $users) {
        Write-Host "  • $($u.DisplayName)" -ForegroundColor Gray
    }
    Write-Host ""
    Write-Host "Distribution Lists:" -ForegroundColor White
    foreach ($dl in $selectedDLs) {
        Write-Host "  • $($dl.Name)" -ForegroundColor Gray
    }
    
    $confirm = Read-Host "`nProceed? (Y/N)"
    if ($confirm -eq 'Y' -or $confirm -eq 'y') {
        Remove-UsersFromDistributionLists -Users $users -DistributionLists $selectedDLs
    }
}

#endregion

#region Main Execution

# Ensure Exchange module is installed
Ensure-ExchangeModule

Clear-Host
Write-Host "================================================" -ForegroundColor Cyan
Write-Host "   DISTRIBUTION LIST MANAGEMENT TOOL v2.2" -ForegroundColor Cyan
Write-Host "================================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "Features:" -ForegroundColor White
Write-Host "• Check user distribution list memberships" -ForegroundColor Gray
Write-Host "• Add/remove users (single or multiple)" -ForegroundColor Gray
Write-Host "• Rename distribution lists" -ForegroundColor Gray
Write-Host "• Export membership reports" -ForegroundColor Gray
Write-Host ""
Write-Host "TIP: For multiple users, enter emails separated by commas" -ForegroundColor Yellow
Write-Host ""

# Connect to Exchange Online
Connect-ExchangeOnlineIfNeeded

# Main menu loop
do {
    $choice = Show-MainMenu
    
    switch ($choice) {
        "1" {
            Process-CheckMemberships
        }
        "2" {
            Process-AddUsers
        }
        "3" {
            Process-RemoveUsers
        }
        "4" {
            # View DL members
            Write-Host "`n===== VIEW DISTRIBUTION LIST MEMBERS =====" -ForegroundColor Yellow
            $searchTerm = Read-Host "Search for DL (name or email)"
            
            if (-not [string]::IsNullOrWhiteSpace($searchTerm)) {
                $dls = Search-DistributionList -SearchTerm $searchTerm
                $selectedDL = Show-DistributionListMenu -DistributionLists $dls
                
                if ($selectedDL) {
                    $members = Get-DistributionListMembers -DistributionList $selectedDL[0]
                    Show-DistributionListMembers -DistributionList $selectedDL[0] -Members $members
                }
            }
        }
        "5" {
            # Rename distribution list
            Write-Host "`n===== RENAME DISTRIBUTION LIST =====" -ForegroundColor Yellow
            $searchTerm = Read-Host "Search for DL to rename"
            
            if (-not [string]::IsNullOrWhiteSpace($searchTerm)) {
                $dls = Search-DistributionList -SearchTerm $searchTerm
                $selectedDL = Show-DistributionListMenu -DistributionLists $dls
                
                if ($selectedDL) {
                    $dl = $selectedDL[0]
                    Write-Host "`nCurrent Name: $($dl.Name)" -ForegroundColor Yellow
                    Write-Host "Current Email: $($dl.PrimarySmtpAddress)" -ForegroundColor Yellow
                    
                    $newName = Read-Host "`nEnter new name"
                    $newEmail = Read-Host "Enter new email (or press Enter to keep current)"
                    
                    if ([string]::IsNullOrWhiteSpace($newEmail)) {
                        $newEmail = $dl.PrimarySmtpAddress
                    }
                    
                    if (-not [string]::IsNullOrWhiteSpace($newName)) {
                        $confirm = Read-Host "`nRename '$($dl.Name)' to '$newName'? (Y/N)"
                        if ($confirm -eq 'Y' -or $confirm -eq 'y') {
                            Rename-DistributionList -DistributionList $dl -NewName $newName -NewPrimaryEmail $newEmail
                        }
                    }
                }
            }
        }
        "6" {
            # List all DLs
            Write-Host "`n===== ALL DISTRIBUTION LISTS =====" -ForegroundColor Yellow
            $allDLs = Get-DistributionGroup -ResultSize Unlimited
            
            Write-Host "Total: $($allDLs.Count) distribution lists" -ForegroundColor Green
            Write-Host ""
            
            foreach ($dl in $allDLs | Sort-Object Name | Select-Object -First 50) {
                Write-Host "• $($dl.Name) - $($dl.PrimarySmtpAddress)" -ForegroundColor White
            }
            
            if ($allDLs.Count -gt 50) {
                Write-Host "`n... and $($allDLs.Count - 50) more" -ForegroundColor Gray
            }
            
            Export-MembershipReport -DistributionLists $allDLs -ReportType "AllDistributionLists"
        }
        {$_ -eq "D" -or $_ -eq "d"} {
            Write-Host "`nDisconnecting from Exchange Online..." -ForegroundColor Yellow
            Disconnect-ExchangeOnline -Confirm:$false
            Write-Host "Disconnected." -ForegroundColor Green
            Start-Sleep -Seconds 2
        }
        "0" {
            Write-Host "`n================================================" -ForegroundColor Cyan
            Write-Host "   Thank you for using this tool!" -ForegroundColor Cyan
            Write-Host "================================================" -ForegroundColor Cyan
            
            $disconnect = Read-Host "`nDisconnect from Exchange Online? (Y/N)"
            if ($disconnect -eq 'Y' -or $disconnect -eq 'y') {
                Disconnect-ExchangeOnline -Confirm:$false
                Write-Host "Disconnected." -ForegroundColor Green
            }
            break
        }
        default {
            Write-Host "`nInvalid choice." -ForegroundColor Red
            Start-Sleep -Seconds 1
        }
    }
    
    if ($choice -ne "0") {
        Write-Host "`nPress any key to continue..."
        $null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
    }
    
} while ($choice -ne "0")

#endregion