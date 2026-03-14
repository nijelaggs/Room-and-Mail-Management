# Rooms-Inventory.ps1
# Requires: ExchangeOnlineManagement
# Outputs:
#   RoomsReport.csv         -> one row per room with Place details
#   RoomListsMembers.csv    -> one row per (room list, member) pair

param(
    [string]$ExportFolder = "$PWD"
)

Import-Module ExchangeOnlineManagement -ErrorAction Stop
Connect-ExchangeOnline -ShowBanner:$false

function Get-PlaceSafe {
    param([string]$Identity)
    try   { return Get-Place -Identity $Identity -ErrorAction Stop }
    catch { return $null }
}

Write-Host "Collecting room mailboxes..."
$rooms = Get-Mailbox -RecipientTypeDetails RoomMailbox -ResultSize Unlimited | Sort-Object DisplayName

if (-not $rooms) {
    Write-Host "No room mailboxes found." -ForegroundColor Yellow
} else {
    Write-Host "Building room report..."
    $roomReport = foreach ($m in $rooms) {
        $p = Get-PlaceSafe -Identity $m.PrimarySmtpAddress
        [pscustomobject]@{
            DisplayName = $m.DisplayName
            Email       = $m.PrimarySmtpAddress
            Alias       = $m.Alias
            Capacity    = $m.ResourceCapacity
            Building    = $p.Building
            Floor       = $p.Floor
            City        = $p.City
            State       = $p.State
            Country     = $p.CountryOrRegion
            Phone       = $p.Phone
            GeoCoord    = $p.GeoCoordinates
            Tags        = ($p.Tags -join ";")
        }
    }

    $roomCsv = Join-Path $ExportFolder "RoomsReport.csv"
    $roomReport | Export-Csv -Path $roomCsv -NoTypeInformation -Encoding UTF8
    Write-Host "Rooms exported -> $roomCsv" -ForegroundColor Green

    # On-screen summary
    $roomReport | Format-Table DisplayName,Email,Capacity,Building,Floor -Auto
}

Write-Host "Collecting room lists..."
$lists = Get-DistributionGroup -RecipientTypeDetails RoomList -ResultSize Unlimited | Sort-Object Name

if ($lists) {
    $listRows = foreach ($list in $lists) {
        $members = @()
        try { $members = Get-DistributionGroupMember -Identity $list.Identity -ResultSize Unlimited }
        catch { $members = @() }

        if ($members.Count -eq 0) {
            [pscustomobject]@{
                RoomListName = $list.Name
                RoomListSMTP = $list.PrimarySmtpAddress
                MemberName   = ""
                MemberSMTP   = ""
            }
        } else {
            foreach ($m in $members) {
                [pscustomobject]@{
                    RoomListName = $list.Name
                    RoomListSMTP = $list.PrimarySmtpAddress
                    MemberName   = $m.DisplayName
                    MemberSMTP   = $m.PrimarySmtpAddress
                }
            }
        }
    }

    $listsCsv = Join-Path $ExportFolder "RoomListsMembers.csv"
    $listRows | Export-Csv -Path $listsCsv -NoTypeInformation -Encoding UTF8
    Write-Host "Room lists exported -> $listsCsv" -ForegroundColor Green

    # On-screen summary
    $lists | Format-Table Name,PrimarySmtpAddress -Auto
} else {
    Write-Host "No room lists found." -ForegroundColor Yellow
}

Disconnect-ExchangeOnline
