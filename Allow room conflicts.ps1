#==============================================================================
# Script: Allow-Room-Conflicts.ps1
# Description: Configure calendar processing settings for room mailboxes
#              to allow or prevent double-booking (conflicts)
# Version: 2.1 - Enhanced conflict enforcement with multiple parameters
#              - Added ConflictPercentageAllowed and MaximumConflictInstances
#              - Added AutomateProcessing to enforce rules automatically
#              - Added detection of weak vs. enforced blocking
#==============================================================================

# Display script header
Write-Host "============================================" -ForegroundColor Cyan
Write-Host "  Room Conflict Management Script" -ForegroundColor Cyan
Write-Host "============================================" -ForegroundColor Cyan
Write-Host ""

#----- STEP 1: Check and Install Exchange Online Management Module -----#
Write-Host "[1/4] Checking Exchange Online Management Module..." -ForegroundColor Yellow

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

#----- STEP 2: Connect to Exchange Online (Microsoft 365 Admin Center) -----#
Write-Host "[2/4] Connecting to Microsoft 365 Exchange Online..." -ForegroundColor Yellow
Write-Host ""

# Offer choice for authentication method
Write-Host "Authentication Options:" -ForegroundColor Cyan
Write-Host "  1. Use default authentication (recommended)" -ForegroundColor White
Write-Host "  2. Specify admin email address" -ForegroundColor White
Write-Host ""

$authChoice = Read-Host "Enter your choice (1 or 2)"

try {
    if ($authChoice -eq "2") {
        $AdminUPN = Read-Host "Enter your admin email address (e.g., admin@yourdomain.com)"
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

#----- STEP 3: Get Room Mailbox Information -----#
Write-Host "[3/4] Getting room mailbox information..." -ForegroundColor Yellow
Write-Host ""

# Get all room mailboxes
try {
    $allRooms = Get-Mailbox -RecipientTypeDetails RoomMailbox -ResultSize Unlimited | Sort-Object DisplayName

    if (-not $allRooms -or $allRooms.Count -eq 0) {
        Write-Host "No room mailboxes found in this tenant." -ForegroundColor Yellow
        Disconnect-ExchangeOnline -Confirm:$false
        exit
    }

    Write-Host "Found $($allRooms.Count) room mailbox(es):" -ForegroundColor Green
    Write-Host ""

    # Display all rooms with their current conflict settings
    $roomList = @()
    $index = 1

    foreach ($room in $allRooms) {
        try {
            $calSettings = Get-CalendarProcessing -Identity $room.PrimarySmtpAddress -ErrorAction Stop
            $roomList += [PSCustomObject]@{
                Index = $index
                DisplayName = $room.DisplayName
                Email = $room.PrimarySmtpAddress
                AllowConflicts = $calSettings.AllowConflicts
                ConflictPercentageAllowed = $calSettings.ConflictPercentageAllowed
                MaximumConflictInstances = $calSettings.MaximumConflictInstances
                BookingWindowInDays = $calSettings.BookingWindowInDays
                MaximumDurationInMinutes = $calSettings.MaximumDurationInMinutes
                AutomateProcessing = $calSettings.AutomateProcessing
            }

            $conflictStatus = if ($calSettings.AllowConflicts) { "ALLOWED" } else { "BLOCKED" }
            $conflictColor = if ($calSettings.AllowConflicts) { "Yellow" } else { "Green" }

            # Check if conflict blocking is properly enforced
            $isProperlyBlocked = (-not $calSettings.AllowConflicts) -and
                                 ($calSettings.ConflictPercentageAllowed -eq 0) -and
                                 ($calSettings.MaximumConflictInstances -eq 0)

            $enforcementStatus = if ($isProperlyBlocked) { " [ENFORCED]" } elseif (-not $calSettings.AllowConflicts) { " [WEAK]" } else { "" }

            Write-Host "  $index. " -NoNewline
            Write-Host "$($room.DisplayName)" -ForegroundColor Cyan -NoNewline
            Write-Host " - Conflicts: " -NoNewline
            Write-Host "$conflictStatus$enforcementStatus" -ForegroundColor $conflictColor
            Write-Host "     Email: $($room.PrimarySmtpAddress)" -ForegroundColor Gray
            if (-not $calSettings.AllowConflicts -and -not $isProperlyBlocked) {
                Write-Host "     ⚠ Warning: Blocking not fully enforced (Max: $($calSettings.MaximumConflictInstances), %: $($calSettings.ConflictPercentageAllowed))" -ForegroundColor Yellow
            }

            $index++
        } catch {
            Write-Host "  ✗ Failed to get settings for $($room.DisplayName)" -ForegroundColor Red
        }
    }

    Write-Host ""

} catch {
    Write-Host "ERROR: Failed to retrieve room mailboxes." -ForegroundColor Red
    Write-Host $_.Exception.Message -ForegroundColor Red
    Disconnect-ExchangeOnline -Confirm:$false
    exit
}

#----- STEP 4: Select Room and Configure Settings -----#
Write-Host "[4/4] Configure room conflict settings..." -ForegroundColor Yellow
Write-Host ""

# Room selection
Write-Host "Room Selection:" -ForegroundColor Cyan
Write-Host "  • Enter a room number from the list above" -ForegroundColor White
Write-Host "  • Enter 'ALL' to configure all rooms at once" -ForegroundColor White
Write-Host "  • Enter a room name (e.g., 'Huddle Room')" -ForegroundColor White
Write-Host ""

$roomSelection = Read-Host "Enter your selection"

# Determine which rooms to configure
$roomsToConfig = @()

if ($roomSelection -eq "ALL" -or $roomSelection -eq "all") {
    $roomsToConfig = $roomList
    Write-Host "Selected: All $($roomsToConfig.Count) rooms" -ForegroundColor Green
} elseif ($roomSelection -match '^\d+$') {
    # Numeric selection
    $selectedIndex = [int]$roomSelection
    $selectedRoom = $roomList | Where-Object { $_.Index -eq $selectedIndex }

    if ($selectedRoom) {
        $roomsToConfig = @($selectedRoom)
        Write-Host "Selected: $($selectedRoom.DisplayName)" -ForegroundColor Green
    } else {
        Write-Host "ERROR: Invalid room number." -ForegroundColor Red
        Disconnect-ExchangeOnline -Confirm:$false
        exit
    }
} else {
    # Search by name
    $selectedRoom = $roomList | Where-Object { $_.DisplayName -like "*$roomSelection*" }

    if ($selectedRoom) {
        if ($selectedRoom.Count -gt 1) {
            Write-Host "Multiple rooms found matching '$roomSelection':" -ForegroundColor Yellow
            foreach ($r in $selectedRoom) {
                Write-Host "  $($r.Index). $($r.DisplayName)" -ForegroundColor Cyan
            }
            $roomIndex = Read-Host "Enter the room number to configure"
            $selectedRoom = $roomList | Where-Object { $_.Index -eq [int]$roomIndex }
        }
        $roomsToConfig = @($selectedRoom)
        Write-Host "Selected: $($selectedRoom.DisplayName)" -ForegroundColor Green
    } else {
        Write-Host "ERROR: No room found matching '$roomSelection'." -ForegroundColor Red
        Disconnect-ExchangeOnline -Confirm:$false
        exit
    }
}

Write-Host ""

# Configure conflict setting
Write-Host "Conflict Setting Options:" -ForegroundColor Cyan
Write-Host "  1. Block Conflicts (Recommended) - Prevent double-booking" -ForegroundColor White
Write-Host "  2. Allow Conflicts - Allow double-booking" -ForegroundColor White
Write-Host ""

$conflictChoice = Read-Host "Enter your choice (1 or 2)"

$allowConflicts = switch ($conflictChoice) {
    "1" { $false }
    "2" { $true }
    default {
        Write-Host "Invalid choice. Defaulting to Block Conflicts." -ForegroundColor Yellow
        $false
    }
}

$settingDescription = if ($allowConflicts) { "ALLOW conflicts (double-booking enabled)" } else { "BLOCK conflicts (double-booking prevented)" }
Write-Host ""
Write-Host "=== CONFIGURATION SUMMARY ===" -ForegroundColor Cyan
Write-Host "  Rooms to Configure: $($roomsToConfig.Count)" -ForegroundColor White
Write-Host "  Setting: $settingDescription" -ForegroundColor White
Write-Host ""

# Show which command will be executed
Write-Host "Commands to be executed:" -ForegroundColor Gray
foreach ($room in $roomsToConfig) {
    if ($allowConflicts) {
        Write-Host "  Set-CalendarProcessing -Identity `"$($room.DisplayName)`" -AllowConflicts `$true" -ForegroundColor Gray
    } else {
        Write-Host "  Set-CalendarProcessing -Identity `"$($room.DisplayName)`" \" -ForegroundColor Gray
        Write-Host "    -AllowConflicts `$false \" -ForegroundColor Gray
        Write-Host "    -ConflictPercentageAllowed 0 \" -ForegroundColor Gray
        Write-Host "    -MaximumConflictInstances 0 \" -ForegroundColor Gray
        Write-Host "    -AutomateProcessing AutoAccept" -ForegroundColor Gray
    }
}
Write-Host ""

# Confirm before proceeding
$confirm = Read-Host "Proceed with these changes? [Y/N]"

if ($confirm -eq "Y" -or $confirm -eq "y") {
    Write-Host ""
    Write-Host "Applying changes..." -ForegroundColor Yellow
    Write-Host ""

    $successCount = 0
    $failedCount = 0

    foreach ($room in $roomsToConfig) {
        Write-Host "Processing: $($room.DisplayName)..." -ForegroundColor Cyan

        try {
            # Apply the calendar processing settings
            if ($allowConflicts) {
                # Allow conflicts
                Set-CalendarProcessing -Identity $room.Email `
                    -AllowConflicts $true `
                    -Confirm:$false `
                    -ErrorAction Stop

                Write-Host "  Applied: AllowConflicts = TRUE" -ForegroundColor Yellow
            } else {
                # Block conflicts - use comprehensive settings to ENFORCE blocking
                Set-CalendarProcessing -Identity $room.Email `
                    -AllowConflicts $false `
                    -ConflictPercentageAllowed 0 `
                    -MaximumConflictInstances 0 `
                    -AutomateProcessing AutoAccept `
                    -Confirm:$false `
                    -ErrorAction Stop

                Write-Host "  Applied settings:" -ForegroundColor Green
                Write-Host "    • AllowConflicts = FALSE" -ForegroundColor Green
                Write-Host "    • ConflictPercentageAllowed = 0" -ForegroundColor Green
                Write-Host "    • MaximumConflictInstances = 0" -ForegroundColor Green
                Write-Host "    • AutomateProcessing = AutoAccept" -ForegroundColor Green
            }

            # Verify the change
            Start-Sleep -Seconds 2
            $updatedSettings = Get-CalendarProcessing -Identity $room.Email -ErrorAction Stop

            $beforeStatus = if ($room.AllowConflicts) { "ALLOWED" } else { "BLOCKED" }
            $afterStatus = if ($updatedSettings.AllowConflicts) { "ALLOWED" } else { "BLOCKED" }

            Write-Host "  ✓ Successfully updated" -ForegroundColor Green
            Write-Host "    Before: Conflicts $beforeStatus" -ForegroundColor Gray
            Write-Host "    After:  Conflicts $afterStatus" -ForegroundColor Gray
            Write-Host "    Conflict % Allowed: $($updatedSettings.ConflictPercentageAllowed)" -ForegroundColor Gray
            Write-Host "    Max Conflict Instances: $($updatedSettings.MaximumConflictInstances)" -ForegroundColor Gray

            $successCount++
        } catch {
            Write-Host "  ✗ Failed to update $($room.DisplayName)" -ForegroundColor Red
            Write-Host "    Error: $($_.Exception.Message)" -ForegroundColor Red
            $failedCount++
        }
        Write-Host ""
    }

    # Final summary
    Write-Host "============================================" -ForegroundColor Cyan
    Write-Host "  CONFIGURATION COMPLETE" -ForegroundColor Cyan
    Write-Host "============================================" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "Summary:" -ForegroundColor Cyan
    Write-Host "  Total Rooms     : $($roomsToConfig.Count)" -ForegroundColor White
    Write-Host "  Successful      : $successCount" -ForegroundColor Green
    Write-Host "  Failed          : $failedCount" -ForegroundColor Red
    Write-Host ""

    if ($successCount -gt 0) {
        Write-Host "=== WHAT THIS MEANS ===" -ForegroundColor Cyan
        if (-not $allowConflicts) {
            Write-Host "  • The room(s) will now REJECT conflicting meeting requests" -ForegroundColor Green
            Write-Host "  • Users cannot double-book the room" -ForegroundColor Green
            Write-Host "  • Only one meeting can be scheduled per time slot" -ForegroundColor Green
            Write-Host ""
            Write-Host "=== IMPORTANT NOTES ===" -ForegroundColor Cyan
            Write-Host "  • Users may still see a warning 'Location unavailable' when attempting" -ForegroundColor White
            Write-Host "    to double-book, but the room will AUTOMATICALLY DECLINE the request" -ForegroundColor White
            Write-Host "  • If AutomateProcessing is set to AutoAccept, the room will enforce" -ForegroundColor White
            Write-Host "    the conflict rules without manual intervention" -ForegroundColor White
            Write-Host "  • Changes may take a few minutes to propagate through the system" -ForegroundColor White
            Write-Host "  • To verify: Try booking a conflicting meeting - it should be DECLINED" -ForegroundColor White
        } else {
            Write-Host "  • The room(s) will now ALLOW conflicting meeting requests" -ForegroundColor Yellow
            Write-Host "  • Multiple meetings can be booked at the same time" -ForegroundColor Yellow
            Write-Host "  • Use with caution - may cause scheduling conflicts" -ForegroundColor Yellow
        }
        Write-Host ""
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
