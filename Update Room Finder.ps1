# Update-Rooms-Interactive-Autodiscover.ps1
# Requires: ExchangeOnlineManagement

Import-Module ExchangeOnlineManagement -ErrorAction Stop
Connect-ExchangeOnline -ShowBanner:$false

function Get-PlaceSafe {
    param([string]$Identity)
    try { return Get-Place -Identity $Identity -ErrorAction Stop }
    catch { return $null }
}

$rooms = Get-Mailbox -RecipientTypeDetails RoomMailbox -ResultSize Unlimited | Sort-Object DisplayName

if (-not $rooms) {
    Write-Host "No room mailboxes found in this tenant." -ForegroundColor Yellow
    Disconnect-ExchangeOnline
    return
}

foreach ($mbx in $rooms) {
    $id = $mbx.PrimarySmtpAddress
    Write-Host "----- Updating room: $($mbx.DisplayName) [$id] -----" -ForegroundColor Cyan

    $usr   = Get-User  -Identity $id
    $place = Get-PlaceSafe -Identity $id

    $currentDisplay = $mbx.DisplayName
    $currentLoc     = $usr.Office
    $currentPhone   = $usr.Phone
    $currentCap     = $mbx.ResourceCapacity
    $currentNotes   = if ($place) { $place.Notes } else { $null }

    # Prompts (Enter keeps current)
    $displayName = Read-Host "Display Name [$currentDisplay]"
    if ([string]::IsNullOrWhiteSpace($displayName)) { $displayName = $currentDisplay }

    $location = Read-Host "Location [$currentLoc]"
    if ([string]::IsNullOrWhiteSpace($location)) { $location = $currentLoc }

    $phone = Read-Host "Business Phone [$currentPhone]"
    if ([string]::IsNullOrWhiteSpace($phone)) { $phone = $currentPhone }

    $capInput = Read-Host "Capacity [$currentCap]"
    if ([string]::IsNullOrWhiteSpace($capInput)) { $capacity = $currentCap }
    elseif ($capInput -match '^\d+$') { $capacity = [int]$capInput }
    else { Write-Host "Invalid capacity entry. Skipping capacity." -ForegroundColor Yellow; $capacity = $currentCap }

    $desc = Read-Host "Description/Notes [$currentNotes]"
    if ([string]::IsNullOrWhiteSpace($desc)) { $desc = $currentNotes }

    # Apply changes only if different
    if ($displayName -ne $currentDisplay) {
        Set-Mailbox -Identity $id -DisplayName $displayName
    }

    if ($location -ne $currentLoc) {
        Set-User  -Identity $id -Office  $location
        Set-Place -Identity $id -Building $location
    }

    if ($phone -ne $currentPhone) {
        Set-User  -Identity $id -Phone $phone
        Set-Place -Identity $id -Phone $phone
    }

    if ($null -ne $capacity -and $capacity -ne $currentCap) {
        Set-Place   -Identity $id -Capacity $capacity
        Set-Mailbox -Identity $id -ResourceCapacity $capacity
    }

    if ($desc -ne $currentNotes) {
        Set-Place -Identity $id -Notes $desc
    }

    Write-Host "Finished: $($mbx.DisplayName)" -ForegroundColor Green
}

Disconnect-ExchangeOnline
