# Connect to Exchange Online
Connect-ExchangeOnline

# Prompt for the mailbox and user information
Write-Host "`n=== SEND ON BEHALF PERMISSION SETUP ===" -ForegroundColor Cyan
$targetMailbox = Read-Host "Enter the mailbox email address to grant permissions ON (e.g., sharedmailbox@yourdomain.com)"
$userToAdd = Read-Host "Enter the user email address to grant permissions TO (e.g., jsmith@yourdomain.com)"

# Display CURRENT settings for the mailbox
Write-Host "`n=== CURRENT MAILBOX SETTINGS ===" -ForegroundColor Cyan
Get-Mailbox $targetMailbox | Select-Object DisplayName, PrimarySmtpAddress, @{Name="CurrentGrantSendOnBehalfTo";Expression={$_.GrantSendOnBehalfTo -join ", "}} | Format-List

# Display information about the user being added
Write-Host "`n=== USER TO BE ADDED ===" -ForegroundColor Cyan
Get-Mailbox $userToAdd -ErrorAction SilentlyContinue | Select-Object DisplayName, PrimarySmtpAddress | Format-List

# Prompt for confirmation
Write-Host "`n=== READY TO ADD PERMISSIONS ===" -ForegroundColor Yellow
$confirmation = Read-Host "Do you want to proceed with adding this user? (Y/N)"

if ($confirmation -eq 'Y' -or $confirmation -eq 'y') {
    # Grant Send on Behalf permissions
    Set-Mailbox $targetMailbox -GrantSendOnBehalfTo @{Add=$userToAdd}
    
    Write-Host "`nPermissions added successfully!" -ForegroundColor Green
    
    # Display UPDATED settings
    Write-Host "`n=== UPDATED MAILBOX SETTINGS ===" -ForegroundColor Cyan
    Get-Mailbox $targetMailbox | Select-Object DisplayName, @{Name="UpdatedGrantSendOnBehalfTo";Expression={$_.GrantSendOnBehalfTo -join ", "}} | Format-List
} else {
    Write-Host "`nOperation cancelled. No changes were made." -ForegroundColor Red
}

# Disconnect from Exchange Online
Disconnect-ExchangeOnline -Confirm:$false