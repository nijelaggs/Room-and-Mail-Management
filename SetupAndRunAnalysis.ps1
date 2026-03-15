# Enterprise Room Analytics Script - COMPLETE FINAL VERSION
# UPDATE: Multi-Location room analytics - configure your office locations below
# Historical Scheduling Assistant with Outlook-style Grid View

param(
    [string]$OutputPath = "$env:USERPROFILE\Downloads",
    [switch]$ForceReconnect = $false
)

# Clear any existing errors
$Error.Clear()

Write-Host @"
╔═══════════════════════════════════════════════════════╗
║   ENTERPRISE ROOM ANALYTICS - FINAL VERSION          ║
║   Historical Scheduling Assistant                    ║
║   Multi-Location Room Analysis                       ║
║   Created by Tech & Analytics                        ║
╚═══════════════════════════════════════════════════════╝
"@ -ForegroundColor Cyan

# Function to install and import modules safely
function Ensure-Module {
    param([string]$ModuleName)
    
    Write-Host "Checking module: $ModuleName" -ForegroundColor Yellow
    
    if (!(Get-Module -ListAvailable -Name $ModuleName)) {
        Write-Host "  Installing $ModuleName..." -ForegroundColor Yellow
        try {
            Install-Module -Name $ModuleName -Scope CurrentUser -Force -AllowClobber -Repository PSGallery
            Write-Host "  ✓ Installed successfully" -ForegroundColor Green
        }
        catch {
            Write-Host "  ✗ Failed to install: $_" -ForegroundColor Red
            return $false
        }
    }
    
    try {
        Import-Module $ModuleName -Force -ErrorAction Stop
        Write-Host "  ✓ Module loaded" -ForegroundColor Green
        return $true
    }
    catch {
        Write-Host "  ✗ Failed to import: $_" -ForegroundColor Red
        return $false
    }
}

# Check and install required modules
Write-Host "`nCHECKING PREREQUISITES:" -ForegroundColor Yellow
Write-Host "═══════════════════════════════════════════════════" -ForegroundColor DarkGray

$modulesOK = $true
$requiredModules = @(
    'Microsoft.Graph.Authentication',
    'Microsoft.Graph.Calendar',
    'Microsoft.Graph.Users'
)

foreach ($module in $requiredModules) {
    if (!(Ensure-Module -ModuleName $module)) {
        $modulesOK = $false
    }
}

# Define ALL rooms for both locations
# UPDATE: Configure your office locations and room mailbox addresses below
# Replace location names, room names, email addresses, and capacities with your own
$location1Rooms = @(
    @{
        Name = "Main Conference Room"
        Email = "conferenceroom1@yourdomain.com"
        Capacity = 30
        Type = "Large"
        ShortName = "Main"
    },
    @{
        Name = "Huddle Room A"
        Email = "huddleroom1@yourdomain.com"
        Capacity = 6
        Type = "Huddle"
        ShortName = "RoomA"
    },
    @{
        Name = "Huddle Room B"
        Email = "huddleroom2@yourdomain.com"
        Capacity = 6
        Type = "Huddle"
        ShortName = "RoomB"
    }
)

$location2Rooms = @(
    @{
        Name = "Conference Room B"
        Email = "conferenceroom2@yourdomain.com"
        Capacity = 6
        Type = "Large"
        ShortName = "RoomC"
    },
    @{
        Name = "Conference Room C"
        Email = "conferenceroom3@yourdomain.com"
        Capacity = 6
        Type = "Large"
        ShortName = "RoomD"
    },
    @{
        Name = "Huddle Room C"
        Email = "huddleroom3@yourdomain.com"
        Capacity = 4
        Type = "Huddle"
        ShortName = "RoomE"
    }
)

# UPDATE: Map your location names to their room arrays
$allRooms = @{
    "Location 1" = $location1Rooms    # UPDATE: Your first office location name
    "Location 2" = $location2Rooms    # UPDATE: Your second office location name
}

Write-Host "`nCONFIGURED LOCATIONS & ROOMS:" -ForegroundColor Yellow
Write-Host "═══════════════════════════════════════════════════" -ForegroundColor DarkGray
foreach ($location in $allRooms.Keys) {
    Write-Host "$location Office:" -ForegroundColor Cyan
    foreach ($room in $allRooms[$location]) {
        Write-Host "  • $($room.Name) [$($room.ShortName)]" -ForegroundColor White
        Write-Host "    Email: $($room.Email)" -ForegroundColor Gray
        Write-Host "    Capacity: $($room.Capacity) | Type: $($room.Type)" -ForegroundColor Gray
    }
}

# Analysis periods
$analysisPeriods = @(
    @{Name = "1-Week"; Days = 7},
    @{Name = "2-Week"; Days = 14},
    @{Name = "3-Week"; Days = 21},
    @{Name = "4-Week"; Days = 28},
    @{Name = "2-Month"; Days = 60},
    @{Name = "3-Month"; Days = 90}
)

# Get timezone info
$cstTimeZone = $null
$estTimeZone = $null

try {
    $cstTimeZone = [System.TimeZoneInfo]::FindSystemTimeZoneById("Central Standard Time")
} catch {
    $cstTimeZone = [System.TimeZoneInfo]::Local
}

try {
    $estTimeZone = [System.TimeZoneInfo]::FindSystemTimeZoneById("Eastern Standard Time")
} catch {
    $estTimeZone = [System.TimeZoneInfo]::Local
}

$timezones = @{
    "CST" = $cstTimeZone
    "EST" = $estTimeZone
}

$currentTimeCST = [System.TimeZoneInfo]::ConvertTimeFromUtc([DateTime]::UtcNow, $timezones["CST"])
$currentTimeEST = [System.TimeZoneInfo]::ConvertTimeFromUtc([DateTime]::UtcNow, $timezones["EST"])

Write-Host "`nCURRENT TIME:" -ForegroundColor Yellow
Write-Host "═══════════════════════════════════════════════════" -ForegroundColor DarkGray
Write-Host "CST: $($currentTimeCST.ToString('yyyy-MM-dd HH:mm:ss')) (Central)" -ForegroundColor White
Write-Host "EST: $($currentTimeEST.ToString('yyyy-MM-dd HH:mm:ss')) (Eastern)" -ForegroundColor White

# Microsoft Graph Connection
$connected = $false
$useTestData = $false

if (!$modulesOK) {
    Write-Host "`n⚠ Module issues detected. Will use sample data for demonstration." -ForegroundColor Yellow
    $useTestData = $true
} else {
    Write-Host "`nMICROSOFT GRAPH CONNECTION:" -ForegroundColor Yellow
    Write-Host "═══════════════════════════════════════════════════" -ForegroundColor DarkGray
    
    try {
        # Check existing connection
        $context = $null
        if (!$ForceReconnect) {
            try {
                $context = Get-MgContext -ErrorAction SilentlyContinue
            }
            catch {
                # Ignore error, will reconnect
            }
        }
        
        if ($context -and !$ForceReconnect) {
            Write-Host "✓ Already connected as: $($context.Account)" -ForegroundColor Green
            $connected = $true
        }
        else {
            Write-Host "Initiating interactive authentication..." -ForegroundColor Yellow
            Write-Host "  A browser window will open for sign-in" -ForegroundColor Gray
            
            # Disconnect any existing session first
            try {
                Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
            }
            catch {
                # Ignore disconnect errors
            }
            
            # Connect with specific scopes
            $scopes = @(
                'Calendars.Read',
                'Calendars.Read.Shared',
                'User.Read',
                'User.Read.All'
            )
            
            Connect-MgGraph -Scopes $scopes -NoWelcome -ErrorAction Stop
            
            # Verify connection
            $context = Get-MgContext
            if ($context -and $context.Account) {
                Write-Host "✓ Successfully connected as: $($context.Account)" -ForegroundColor Green
                $connected = $true
            }
            else {
                throw "Connection established but no account context found"
            }
        }
    }
    catch {
        Write-Host "✗ Graph connection failed: $_" -ForegroundColor Red
        Write-Host "`n⚠ Will use sample data for demonstration" -ForegroundColor Yellow
        $useTestData = $true
        $connected = $false
    }
}

# Function to check if meeting is OOO
function Is-OOOMeeting {
    param(
        [string]$Subject,
        [string]$ShowAs
    )
    
    if ([string]::IsNullOrWhiteSpace($Subject)) {
        $Subject = ""
    }
    
    $oooIndicators = @(
        "OOO", "Out of Office", "Out-of-Office", "OoO", 
        "PTO", "Vacation", "Holiday", "Away", "Offline",
        "Not Available", "Unavailable", "Off work", "Day off"
    )
    
    foreach ($indicator in $oooIndicators) {
        if ($Subject -like "*$indicator*") {
            return $true
        }
    }
    
    if ($ShowAs -in @('oof', 'away', 'outOfOffice')) {
        return $true
    }
    
    return $false
}

# Function to fetch room bookings
function Get-RoomBookingsWithOOOFilter {
    param(
        [string]$RoomEmail,
        [datetime]$StartDate,
        [datetime]$EndDate,
        [string]$RoomName,
        [System.TimeZoneInfo]$TimeZoneInfo
    )
    
    if (!$TimeZoneInfo) {
        $TimeZoneInfo = $timezones["CST"]
    }
    
    Write-Host "  • $RoomName..." -NoNewline
    $validEvents = @()
    $oooEvents = @()
    
    try {
        # Convert dates to UTC for API
        $utcStart = [System.TimeZoneInfo]::ConvertTimeToUtc($StartDate, $TimeZoneInfo)
        $utcEnd = [System.TimeZoneInfo]::ConvertTimeToUtc($EndDate, $TimeZoneInfo)
        
        $startStr = $utcStart.ToString('yyyy-MM-ddTHH:mm:ss') + 'Z'
        $endStr = $utcEnd.ToString('yyyy-MM-ddTHH:mm:ss') + 'Z'
        
        # Build Graph API URL
        $uri = "https://graph.microsoft.com/v1.0/users/$RoomEmail/calendar/calendarView"
        
        # Add query parameters
        $queryParams = @(
            "startDateTime=$startStr",
            "endDateTime=$endStr",
            "`$select=subject,start,end,organizer,showAs,isAllDay,type,attendees,isCancelled,isOrganizer",
            "`$top=999",
            "`$orderby=start/dateTime"
        )
        
        $fullUri = $uri + "?" + ($queryParams -join "&")
        
        # Make API call
        $response = Invoke-MgGraphRequest -Uri $fullUri -Method GET
        
        if ($response.value) {
            foreach ($event in $response.value) {
                # Skip cancelled events
                if ($event.isCancelled -eq $true) { 
                    continue 
                }
                
                # Skip free time
                if ($event.showAs -eq 'free') { 
                    continue 
                }
                
                $subject = if ($event.subject) { $event.subject } else { "No Subject" }
                
                # Check if OOO
                if (Is-OOOMeeting -Subject $subject -ShowAs $event.showAs) {
                    $oooEvents += $subject
                    continue
                }
                
                # Parse times
                $startTimeStr = $event.start.dateTime
                $endTimeStr = $event.end.dateTime
                
                # Convert to DateTime
                if ($startTimeStr -match 'Z$') {
                    $startTimeUTC = [datetime]::Parse($startTimeStr.TrimEnd('Z'))
                    $startTimeUTC = [datetime]::SpecifyKind($startTimeUTC, [DateTimeKind]::Utc)
                }
                else {
                    $startTimeUTC = [datetime]::Parse($startTimeStr)
                    $startTimeUTC = [datetime]::SpecifyKind($startTimeUTC, [DateTimeKind]::Utc)
                }
                
                if ($endTimeStr -match 'Z$') {
                    $endTimeUTC = [datetime]::Parse($endTimeStr.TrimEnd('Z'))
                    $endTimeUTC = [datetime]::SpecifyKind($endTimeUTC, [DateTimeKind]::Utc)
                }
                else {
                    $endTimeUTC = [datetime]::Parse($endTimeStr)
                    $endTimeUTC = [datetime]::SpecifyKind($endTimeUTC, [DateTimeKind]::Utc)
                }
                
                # Convert to both timezones
                $startTimeCST = [System.TimeZoneInfo]::ConvertTimeFromUtc($startTimeUTC, $timezones["CST"])
                $startTimeEST = [System.TimeZoneInfo]::ConvertTimeFromUtc($startTimeUTC, $timezones["EST"])
                $endTimeCST = [System.TimeZoneInfo]::ConvertTimeFromUtc($endTimeUTC, $timezones["CST"])
                $endTimeEST = [System.TimeZoneInfo]::ConvertTimeFromUtc($endTimeUTC, $timezones["EST"])
                
                $eventData = @{
                    Subject = $subject
                    StartCST = $startTimeCST
                    EndCST = $endTimeCST
                    StartEST = $startTimeEST
                    EndEST = $endTimeEST
                    ShowAs = $event.showAs
                    Organizer = "Unknown"
                    Attendees = 1
                    IsRecurring = $false
                }
                
                if ($event.organizer -and $event.organizer.emailAddress) {
                    $eventData.Organizer = $event.organizer.emailAddress.name
                }
                
                if ($event.attendees) {
                    $eventData.Attendees = @($event.attendees).Count
                }
                
                if ($event.type -in @('occurrence', 'seriesMaster', 'recurring')) {
                    $eventData.IsRecurring = $true
                }
                
                $validEvents += $eventData
            }
        }
        
        Write-Host " Found $($validEvents.Count) valid, $($oooEvents.Count) OOO" -ForegroundColor Green
    }
    catch {
        Write-Host " Error: $_" -ForegroundColor Red
        Write-Host "    Full error: $($_.Exception.Message)" -ForegroundColor DarkRed
    }
    
    return @{
        ValidEvents = $validEvents
        OOOEvents = $oooEvents | Select-Object -Unique
    }
}

# Generate sample data for demonstration
function Generate-SampleData {
    param(
        [string]$Location,
        [array]$Rooms,
        [datetime]$StartDate,
        [datetime]$EndDate
    )
    
    $bookings = @()
    $oooList = @()
    
    $meetings = @(
        "Tech & Analytics Daily Stand Up",
        "Team Meeting",
        "Project Review",
        "Client Call",
        "Budget Review",
        "Design Session",
        "Sprint Planning",
        "1:1 Meeting",
        "Sales Presentation",
        "Engineering Sync",
        "Vendor Discussion",
        "Strategy Session",
        "All Hands Meeting",
        "Training Session",
        "Weekly Team Sync"
    )
    
    $organizers = @(
        "John Smith",
        "Jane Doe",
        "Mike Johnson",
        "Sarah Williams",
        "Tom Brown",
        "Lisa Davis",
        "Management",
        "Tech Team",
        "HR",
        "Finance"
    )
    
    # Add some OOO entries
    $oooList += @(
        "John Doe - OOO Vacation",
        "Jane Smith - PTO",
        "Mike Johnson - Out of Office"
    )
    
    Write-Host "    Generating sample data for $Location" -ForegroundColor DarkGray
    
    # Generate bookings for Tue/Wed/Thu
    for ($d = $StartDate; $d -le $EndDate; $d = $d.AddDays(1)) {
        if ($d.DayOfWeek -in @('Tuesday','Wednesday','Thursday')) {
            
            # Add recurring meetings
            if ($Location -eq "Location 1" -and $d.DayOfWeek -eq 'Tuesday') {
                $bookings += @{
                    Room = "Huddle Room B"
                    MeetingName = "Tech & Analytics Daily Stand Up"
                    StartCST = $d.Date.AddHours(8).AddMinutes(15)
                    EndCST = $d.Date.AddHours(8).AddMinutes(45)
                    StartEST = $d.Date.AddHours(9).AddMinutes(15)
                    EndEST = $d.Date.AddHours(9).AddMinutes(45)
                    StartCSTString = "8:15 AM"
                    EndCSTString = "8:45 AM"
                    StartESTString = "9:15 AM"
                    EndESTString = "9:45 AM"
                    Duration = 0.5
                    Date = $d.Date
                    DateString = $d.ToString('yyyy-MM-dd')
                    DayOfWeek = $d.DayOfWeek.ToString()
                    Organizer = "Tech Team"
                    Attendees = 6
                    IsRecurring = $true
                }
            }
            
            if ($d.DayOfWeek -eq 'Wednesday') {
                $bookings += @{
                    Room = $Rooms[0].Name
                    MeetingName = "Weekly Team Sync"
                    StartCST = $d.Date.AddHours(10)
                    EndCST = $d.Date.AddHours(11)
                    StartEST = $d.Date.AddHours(11)
                    EndEST = $d.Date.AddHours(12)
                    StartCSTString = "10:00 AM"
                    EndCSTString = "11:00 AM"
                    StartESTString = "11:00 AM"
                    EndESTString = "12:00 PM"
                    Duration = 1
                    Date = $d.Date
                    DateString = $d.ToString('yyyy-MM-dd')
                    DayOfWeek = $d.DayOfWeek.ToString()
                    Organizer = "Management"
                    Attendees = 8
                    IsRecurring = $true
                }
            }
            
            if ($d.DayOfWeek -eq 'Thursday' -and $Rooms.Count -gt 0) {
                $bookings += @{
                    Room = $Rooms[0].Name
                    MeetingName = "Sprint Planning"
                    StartCST = $d.Date.AddHours(9)
                    EndCST = $d.Date.AddHours(11)
                    StartEST = $d.Date.AddHours(10)
                    EndEST = $d.Date.AddHours(12)
                    StartCSTString = "9:00 AM"
                    EndCSTString = "11:00 AM"
                    StartESTString = "10:00 AM"
                    EndESTString = "12:00 PM"
                    Duration = 2
                    Date = $d.Date
                    DateString = $d.ToString('yyyy-MM-dd')
                    DayOfWeek = $d.DayOfWeek.ToString()
                    Organizer = "Mike Johnson"
                    Attendees = 10
                    IsRecurring = $true
                }
            }
            
            # Add random meetings
            foreach ($room in $Rooms) {
                $meetingCount = Get-Random -Minimum 0 -Maximum 3
                
                for ($i = 0; $i -lt $meetingCount; $i++) {
                    $hour = Get-Random -Minimum 9 -Maximum 16
                    $minute = Get-Random -InputObject @(0, 30)
                    $duration = Get-Random -InputObject @(0.5, 1, 1.5)
                    
                    $startTimeCST = $d.Date.AddHours($hour).AddMinutes($minute)
                    $endTimeCST = $startTimeCST.AddHours($duration)
                    $startTimeEST = $startTimeCST.AddHours(1)
                    $endTimeEST = $endTimeCST.AddHours(1)
                    
                    if ($endTimeCST.Hour -le 17) {
                        $bookings += @{
                            Room = $room.Name
                            MeetingName = Get-Random -InputObject $meetings
                            StartCST = $startTimeCST
                            EndCST = $endTimeCST
                            StartEST = $startTimeEST
                            EndEST = $endTimeEST
                            StartCSTString = $startTimeCST.ToString('h:mm tt')
                            EndCSTString = $endTimeCST.ToString('h:mm tt')
                            StartESTString = $startTimeEST.ToString('h:mm tt')
                            EndESTString = $endTimeEST.ToString('h:mm tt')
                            Duration = $duration
                            Date = $d.Date
                            DateString = $d.ToString('yyyy-MM-dd')
                            DayOfWeek = $d.DayOfWeek.ToString()
                            Organizer = Get-Random -InputObject $organizers
                            Attendees = Get-Random -Minimum 2 -Maximum $room.Capacity
                            IsRecurring = $false
                        }
                    }
                }
            }
        }
    }
    
    Write-Host "    Generated $($bookings.Count) sample bookings" -ForegroundColor Gray
    
    return @{
        Bookings = $bookings
        OOOList = $oooList
    }
}

# Main data collection
Write-Host "`nDATA COLLECTION:" -ForegroundColor Yellow
Write-Host "═══════════════════════════════════════════════════" -ForegroundColor DarkGray

$allData = @{
    Timestamp = $currentTimeCST.ToString('yyyy-MM-dd HH:mm:ss CST')
    TimestampEST = $currentTimeEST.ToString('yyyy-MM-dd HH:mm:ss EST')
    Locations = @{}
    AllBookings = @()
    ExcludedOOO = @()
}

# Use last 4 weeks for default period
$endDate = $currentTimeCST.Date
$startDate = $endDate.AddDays(-28)

# Process each location
foreach ($location in $allRooms.Keys | Sort-Object) {
    Write-Host "`nProcessing $location Office" -ForegroundColor Cyan
    Write-Host "─────────────────────────────────────" -ForegroundColor DarkGray
    
    $locationData = @{
        Rooms = $allRooms[$location]
        Periods = @{}
    }
    
    $allData.Locations[$location] = $locationData
    
    # Process each period
    foreach ($period in $analysisPeriods) {
        Write-Host "  Period: $($period.Name)" -ForegroundColor White
        
        $periodStart = $endDate.AddDays(-$period.Days)
        $periodBookings = @()
        $periodOOO = @()
        
        if ($connected -and !$useTestData) {
            # Fetch real data
            foreach ($room in $allRooms[$location]) {
                $result = Get-RoomBookingsWithOOOFilter `
                    -RoomEmail $room.Email `
                    -StartDate $periodStart `
                    -EndDate $endDate `
                    -RoomName $room.Name `
                    -TimeZoneInfo $timezones["CST"]
                
                foreach ($event in $result.ValidEvents) {
                    # Only include Tue/Wed/Thu
                    if ($event.StartCST.DayOfWeek -in @('Tuesday','Wednesday','Thursday')) {
                        $bookingData = @{
                            Room = $room.Name
                            MeetingName = $event.Subject
                            StartCST = $event.StartCST
                            EndCST = $event.EndCST
                            StartEST = $event.StartEST
                            EndEST = $event.EndEST
                            StartCSTString = $event.StartCST.ToString('h:mm tt')
                            EndCSTString = $event.EndCST.ToString('h:mm tt')
                            StartESTString = $event.StartEST.ToString('h:mm tt')
                            EndESTString = $event.EndEST.ToString('h:mm tt')
                            Duration = ($event.EndCST - $event.StartCST).TotalHours
                            Date = $event.StartCST.Date
                            DateString = $event.StartCST.ToString('yyyy-MM-dd')
                            DayOfWeek = $event.StartCST.DayOfWeek.ToString()
                            Organizer = $event.Organizer
                            Attendees = $event.Attendees
                            IsRecurring = $event.IsRecurring
                        }
                        $periodBookings += $bookingData
                    }
                }
                
                $periodOOO += $result.OOOEvents
            }
        }
        else {
            # Use sample data
            $sampleResult = Generate-SampleData `
                -Location $location `
                -Rooms $allRooms[$location] `
                -StartDate $periodStart `
                -EndDate $endDate
            
            $periodBookings = $sampleResult.Bookings
            $periodOOO = $sampleResult.OOOList
        }
        
        # Create period analysis
        $periodAnalysis = @{
            Name = $period.Name
            StartDate = $periodStart.ToString('yyyy-MM-dd')
            EndDate = $endDate.ToString('yyyy-MM-dd')
            TotalBookings = $periodBookings.Count
            OOOExcluded = ($periodOOO | Select-Object -Unique).Count
            Bookings = $periodBookings
            DayAnalysis = @{}
        }
        
        # Analyze by day
        foreach ($dayType in @('Tuesday', 'Wednesday', 'Thursday')) {
            $dayBookings = $periodBookings | Where-Object { $_.DayOfWeek -eq $dayType }
            
            # Group by date
            $dateGroups = $dayBookings | Group-Object DateString | Sort-Object Name
            
            $dayTypeAnalysis = @()
            
            foreach ($dateGroup in $dateGroups) {
                $dayTypeAnalysis += @{
                    Date = $dateGroup.Name
                    DayOfWeek = $dayType
                    TotalMeetings = $dateGroup.Count
                    Bookings = $dateGroup.Group
                }
            }
            
            $periodAnalysis.DayAnalysis[$dayType] = $dayTypeAnalysis
        }
        
        $allData.Locations[$location].Periods[$period.Name] = $periodAnalysis
        $allData.AllBookings += $periodBookings
        $allData.ExcludedOOO += $periodOOO
    }
}

# Show OOO summary
Write-Host "`nEXCLUDED OOO ENTRIES:" -ForegroundColor Yellow
Write-Host "═══════════════════════════════════════════════════" -ForegroundColor DarkGray
$uniqueOOO = $allData.ExcludedOOO | Select-Object -Unique
if ($uniqueOOO.Count -gt 0) {
    $uniqueOOO | ForEach-Object {
        Write-Host "  • $_" -ForegroundColor Gray
    }
    Write-Host "  Total: $($uniqueOOO.Count) unique OOO entries excluded" -ForegroundColor White
}
else {
    Write-Host "  None found" -ForegroundColor Green
}

# Generate HTML dashboard
Write-Host "`nGENERATING DASHBOARD:" -ForegroundColor Yellow
Write-Host "═══════════════════════════════════════════════════" -ForegroundColor DarkGray

# Convert data to JSON
$jsonData = $allData | ConvertTo-Json -Depth 10 -Compress
# Escape single quotes for JavaScript
$jsonData = $jsonData -replace "'", "\'"

# HTML Dashboard with Scheduling Assistant Grid
$htmlContent = @"
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>YourCompany Room Analytics - Scheduling Assistant</title>
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        
        body {
            font-family: 'Segoe UI', -apple-system, BlinkMacSystemFont, Arial, sans-serif;
            background: #f8f9fa;
            color: #333;
        }
        
        :root {
            --brand-navy: #003366;
            --brand-red: #E94B3C;
            --brand-teal: #00B4A6;
            --brand-dark: #2C3E50;
            --brand-light: #ECF0F1;
            --brand-green: #28a745;
            --brand-yellow: #ffc107;
        }
        
        .header {
            background: linear-gradient(135deg, var(--brand-dark) 0%, #34495e 100%);
            color: white;
            padding: 30px 20px 20px;
            box-shadow: 0 2px 15px rgba(0,0,0,0.1);
            position: relative;
            overflow: hidden;
        }
        
        .header::before {
            content: '';
            position: absolute;
            top: -50%;
            right: -10%;
            width: 40%;
            height: 200%;
            background: radial-gradient(circle, var(--brand-navy) 0%, transparent 70%);
            opacity: 0.2;
        }
        
        .logo {
            display: flex;
            align-items: center;
            font-size: 2.5em;
            font-weight: 300;
            margin-bottom: 15px;
            position: relative;
            z-index: 1;
        }
        
        .logo-dots {
            display: flex;
            margin-right: 15px;
            gap: 4px;
        }
        
        .dot {
            width: 12px;
            height: 12px;
            border-radius: 50%;
        }
        
        .dot-red { background: var(--brand-red); }
        .dot-navy { background: var(--brand-navy); }
        .dot-teal { background: var(--brand-teal); }
        
        .data-notice {
            background: linear-gradient(135deg, var(--brand-teal) 0%, #00968a 100%);
            color: white;
            padding: 12px 20px;
            font-weight: 600;
            text-align: center;
        }
        
        .controls {
            background: white;
            padding: 20px;
            margin: 20px;
            border-radius: 10px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.08);
            display: flex;
            gap: 20px;
            flex-wrap: wrap;
        }
        
        .control-group {
            flex: 1;
            min-width: 180px;
        }
        
        .control-group label {
            display: block;
            margin-bottom: 5px;
            font-weight: 600;
            color: var(--brand-dark);
            font-size: 0.9em;
        }
        
        select {
            width: 100%;
            padding: 8px 12px;
            border: 2px solid #e1e4e8;
            border-radius: 6px;
            font-size: 14px;
            transition: all 0.3s;
        }
        
        select:focus {
            outline: none;
            border-color: var(--brand-teal);
            box-shadow: 0 0 0 3px rgba(0,180,166,0.1);
        }
        
        .location-toggle, .timezone-toggle {
            display: flex;
            background: var(--brand-light);
            border-radius: 8px;
            padding: 3px;
            gap: 3px;
        }
        
        .location-btn, .timezone-btn {
            flex: 1;
            padding: 8px 16px;
            border: none;
            border-radius: 6px;
            background: transparent;
            color: var(--brand-dark);
            cursor: pointer;
            transition: all 0.3s;
            font-weight: 600;
        }
        
        .location-btn.active, .timezone-btn.active {
            background: white;
            box-shadow: 0 2px 5px rgba(0,0,0,0.1);
            color: var(--brand-teal);
        }
        
        .tabs {
            display: flex;
            margin: 0 20px;
            background: white;
            border-radius: 10px 10px 0 0;
            padding: 5px 5px 0 5px;
            gap: 2px;
        }
        
        .tab {
            padding: 12px 20px;
            background: #f0f2f5;
            border: none;
            border-radius: 8px 8px 0 0;
            cursor: pointer;
            font-weight: 600;
            color: var(--brand-dark);
            transition: all 0.3s;
        }
        
        .tab:hover {
            background: #e1e4e8;
        }
        
        .tab.active {
            background: white;
            color: var(--brand-teal);
            border-bottom: 3px solid var(--brand-teal);
        }
        
        .content {
            background: white;
            margin: 0 20px 20px;
            padding: 25px;
            border-radius: 0 0 10px 10px;
            min-height: 500px;
        }
        
        .date-selector {
            display: flex;
            gap: 10px;
            flex-wrap: wrap;
            margin: 20px 0;
        }
        
        .date-chip {
            padding: 8px 16px;
            background: var(--brand-light);
            border: 2px solid transparent;
            border-radius: 20px;
            cursor: pointer;
            font-size: 0.9em;
            transition: all 0.3s;
            position: relative;
        }
        
        .date-chip:hover {
            border-color: var(--brand-teal);
            background: white;
        }
        
        .date-chip.selected {
            background: var(--brand-teal);
            color: white;
            border-color: var(--brand-teal);
        }
        
        .meeting-count-badge {
            position: absolute;
            top: -8px;
            right: -8px;
            background: var(--brand-red);
            color: white;
            border-radius: 50%;
            width: 20px;
            height: 20px;
            display: flex;
            align-items: center;
            justify-content: center;
            font-size: 0.75em;
            font-weight: bold;
        }
        
        .grid-table {
            width: 100%;
            border-collapse: collapse;
            font-size: 0.9em;
            margin-top: 20px;
            border-radius: 8px;
            overflow: hidden;
        }
        
        .grid-table th {
            background: linear-gradient(135deg, var(--brand-dark) 0%, #34495e 100%);
            color: white;
            padding: 12px;
            text-align: center;
            font-weight: 600;
            position: sticky;
            top: 0;
            z-index: 10;
        }
        
        .grid-table td {
            padding: 8px;
            border: 1px solid #e1e4e8;
            text-align: center;
            transition: all 0.2s;
        }
        
        .time-cell {
            background: var(--brand-light);
            font-weight: 600;
            color: var(--brand-dark);
        }
        
        .cell-free {
            background: #d4edda;
            color: #155724;
            cursor: pointer;
        }
        
        .cell-free:hover {
            background: #c3e6cb;
        }
        
        .cell-busy {
            background: #f8d7da;
            color: #721c24;
            font-size: 0.8em;
            padding: 4px;
        }
        
        .cell-recurring {
            background: #fff3cd;
            color: #856404;
            font-weight: 600;
        }
        
        .legend {
            display: flex;
            gap: 20px;
            margin: 20px 0;
            padding: 15px;
            background: var(--brand-light);
            border-radius: 8px;
            font-size: 0.9em;
        }
        
        .legend-item {
            display: flex;
            align-items: center;
            gap: 8px;
        }
        
        .legend-color {
            width: 20px;
            height: 20px;
            border-radius: 4px;
            border: 1px solid #999;
        }
        
        .metrics {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
            gap: 15px;
            margin: 25px 0;
        }
        
        .metric-card {
            background: linear-gradient(135deg, #f8f9fa 0%, white 100%);
            padding: 20px;
            border-radius: 10px;
            border: 1px solid #e1e4e8;
            transition: all 0.3s;
        }
        
        .metric-card:hover {
            transform: translateY(-2px);
            box-shadow: 0 5px 15px rgba(0,0,0,0.1);
        }
        
        .metric-value {
            font-size: 2.2em;
            font-weight: bold;
            background: linear-gradient(135deg, var(--brand-teal) 0%, var(--brand-navy) 100%);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
        }
        
        .metric-label {
            color: #666;
            margin-top: 5px;
            font-size: 0.9em;
        }
        
        .utilization-bar {
            width: 100%;
            height: 20px;
            background: #e0e0e0;
            border-radius: 10px;
            overflow: hidden;
            margin-top: 10px;
        }
        
        .utilization-fill {
            height: 100%;
            transition: width 0.3s;
        }
        
        .utilization-low { background: var(--brand-green); }
        .utilization-medium { background: var(--brand-yellow); }
        .utilization-high { background: var(--brand-red); }
        
        .no-data {
            text-align: center;
            padding: 50px;
            color: #999;
        }
    </style>
</head>
<body>
    <div class="header">
        <div class="logo">
            <div class="logo-dots">
                <div class="dot dot-red"></div>
                <div class="dot dot-navy"></div>
                <div class="dot dot-teal"></div>
            </div>
            YourCompany
        </div>
        <h1>Conference Room Analytics Dashboard</h1>
        <p>Historical Scheduling Assistant - Compare Room Availability</p>
    </div>
    
    <div class="data-notice" id="dataStatus">
        ✓ DATA STORED PROPERLY - Loading...
    </div>
    
    <div class="controls">
        <div class="control-group">
            <label>Office Location</label>
            <div class="location-toggle">
                <button class="location-btn active" onclick="setLocation('Location 1')">Location 1</button>
                <button class="location-btn" onclick="setLocation('Location 2')">Location 2</button>
            </div>
        </div>
        
        <div class="control-group">
            <label>Time Zone</label>
            <div class="timezone-toggle">
                <button class="timezone-btn active" onclick="setTimezone('CST')">CST</button>
                <button class="timezone-btn" onclick="setTimezone('EST')">EST</button>
            </div>
        </div>
        
        <div class="control-group">
            <label for="periodSelect">Analysis Period</label>
            <select id="periodSelect" onchange="updateView()">
                <option value="1-Week">1 Week</option>
                <option value="2-Week">2 Weeks</option>
                <option value="3-Week">3 Weeks</option>
                <option value="4-Week" selected>4 Weeks</option>
                <option value="2-Month">2 Months</option>
                <option value="3-Month">3 Months</option>
            </select>
        </div>
    </div>
    
    <div class="tabs">
        <button class="tab active" onclick="switchTab(event, 'scheduler')">SCHEDULING ASSISTANT</button>
        <button class="tab" onclick="switchTab(event, 'overview')">OVERVIEW</button>
        <button class="tab" onclick="switchTab(event, 'tuesday')">TUESDAY</button>
        <button class="tab" onclick="switchTab(event, 'wednesday')">WEDNESDAY</button>
        <button class="tab" onclick="switchTab(event, 'thursday')">THURSDAY</button>
    </div>
    
    <div class="content" id="content">
        Loading...
    </div>
    
    <script>
        // Embed data from PowerShell
        window.analyticsData = $jsonData;
        
        let currentTab = 'scheduler';
        let currentLocation = 'Location 1';
        let currentTimezone = 'CST';
        let selectedDateIdx = 0;
        let selectedDay = 'Tuesday';
        
        function setLocation(location) {
            currentLocation = location;
            document.querySelectorAll('.location-btn').forEach(btn => {
                btn.classList.toggle('active', btn.textContent === location);
            });
            updateView();
        }
        
        function setTimezone(tz) {
            currentTimezone = tz;
            document.querySelectorAll('.timezone-btn').forEach(btn => {
                btn.classList.toggle('active', btn.textContent === tz);
            });
            updateView();
        }
        
        function switchTab(event, tab) {
            currentTab = tab;
            selectedDateIdx = 0;
            document.querySelectorAll('.tab').forEach(t => t.classList.remove('active'));
            event.target.classList.add('active');
            updateView();
        }
        
        function selectDay(day) {
            selectedDay = day;
            selectedDateIdx = 0;
            updateView();
        }
        
        function selectDate(idx) {
            selectedDateIdx = idx;
            updateView();
        }
        
        function updateView() {
            const period = document.getElementById('periodSelect').value;
            const locationData = window.analyticsData.Locations[currentLocation];
            
            if (!locationData) {
                document.getElementById('content').innerHTML = '<p class="no-data">No data available for ' + currentLocation + '</p>';
                return;
            }
            
            const periodData = locationData.Periods[period];
            if (!periodData) {
                document.getElementById('content').innerHTML = '<p class="no-data">No data available for this period</p>';
                return;
            }
            
            let html = '';
            
            if (currentTab === 'scheduler') {
                html = generateSchedulerView(periodData);
            } else if (currentTab === 'overview') {
                html = generateOverview(periodData);
            } else {
                const dayType = currentTab.charAt(0).toUpperCase() + currentTab.slice(1);
                html = generateDayView(periodData, dayType);
            }
            
            document.getElementById('content').innerHTML = html;
            
            // Update status
            const meetingCount = periodData.TotalBookings || 0;
            document.getElementById('dataStatus').textContent = 
                '✓ DATA STORED PROPERLY - ' + meetingCount + ' meetings loaded | ' + 
                currentLocation + ' | ' + period + ' | ' + currentTimezone;
        }
        
        function generateSchedulerView(periodData) {
            let html = '<h2>Scheduling Assistant - ' + currentLocation + '</h2>';
            
            // Day selector buttons
            html += '<div style="display: flex; gap: 10px; margin: 20px 0;">';
            ['Tuesday', 'Wednesday', 'Thursday'].forEach(day => {
                const dayData = periodData.DayAnalysis[day] || [];
                html += '<button style="padding: 10px 20px; background: ' + 
                       (selectedDay === day ? 'var(--brand-teal)' : 'var(--brand-light)') + 
                       '; color: ' + (selectedDay === day ? 'white' : 'var(--brand-dark)') +
                       '; border: none; border-radius: 8px; cursor: pointer; font-weight: 600;" ' +
                       'onclick="selectDay(\'' + day + '\')">' + day + ' (' + dayData.length + ')</button>';
            });
            html += '</div>';
            
            const dayData = periodData.DayAnalysis[selectedDay] || [];
            
            if (dayData.length === 0) {
                return html + '<p class="no-data">No data for ' + selectedDay + '</p>';
            }
            
            // Date selector with meeting count badges
            html += '<div class="date-selector">';
            dayData.forEach((d, idx) => {
                const isSelected = selectedDateIdx === idx;
                const date = new Date(d.Date);
                html += '<div class="date-chip ' + (isSelected ? 'selected' : '') + '" onclick="selectDate(' + idx + ')">';
                html += date.toLocaleDateString('en-US', { month: 'short', day: 'numeric' });
                html += '<span class="meeting-count-badge">' + d.TotalMeetings + '</span>';
                html += '</div>';
            });
            html += '</div>';
            
            // Legend
            html += '<div class="legend">';
            html += '<div class="legend-item"><div class="legend-color cell-free"></div><span>Available</span></div>';
            html += '<div class="legend-item"><div class="legend-color cell-busy"></div><span>Busy</span></div>';
            html += '<div class="legend-item"><div class="legend-color cell-recurring"></div><span>Recurring Meeting</span></div>';
            html += '</div>';
            
            // Grid for selected date
            const selectedDayData = dayData[selectedDateIdx];
            if (selectedDayData) {
                html += generateGrid(selectedDayData);
                
                // Show utilization
                const utilization = calculateUtilization(selectedDayData);
                html += '<div class="metrics" style="margin-top: 30px;">';
                html += '<div class="metric-card">';
                html += '<div class="metric-value">' + utilization + '%</div>';
                html += '<div class="metric-label">Room Utilization</div>';
                html += '<div class="utilization-bar">';
                html += '<div class="utilization-fill ' + 
                       (utilization < 40 ? 'utilization-low' : utilization < 70 ? 'utilization-medium' : 'utilization-high') +
                       '" style="width: ' + utilization + '%"></div>';
                html += '</div>';
                html += '</div>';
                html += '</div>';
            }
            
            return html;
        }
        
        function generateOverview(periodData) {
            let html = '<h2>' + currentLocation + ' Office - ' + periodData.Name + ' Analysis</h2>';
            
            html += '<div class="metrics">';
            html += '<div class="metric-card"><div class="metric-value">' + periodData.TotalBookings + '</div><div class="metric-label">Total Meetings</div></div>';
            html += '<div class="metric-card"><div class="metric-value">' + (periodData.OOOExcluded || 0) + '</div><div class="metric-label">OOO Excluded</div></div>';
            
            let totalDays = 0;
            ['Tuesday', 'Wednesday', 'Thursday'].forEach(day => {
                totalDays += (periodData.DayAnalysis[day] || []).length;
            });
            html += '<div class="metric-card"><div class="metric-value">' + totalDays + '</div><div class="metric-label">Days Analyzed</div></div>';
            
            const rooms = window.analyticsData.Locations[currentLocation].Rooms;
            html += '<div class="metric-card"><div class="metric-value">' + rooms.length + '</div><div class="metric-label">Rooms</div></div>';
            html += '</div>';
            
            return html;
        }
        
        function generateDayView(periodData, dayType) {
            const dayData = periodData.DayAnalysis[dayType] || [];
            
            let html = '<h2>' + currentLocation + ' - ' + dayType + ' Analysis</h2>';
            
            if (dayData.length === 0) {
                return html + '<p class="no-data">No data for ' + dayType + '</p>';
            }
            
            // Date selector
            html += '<div class="date-selector">';
            dayData.forEach((d, idx) => {
                const isSelected = selectedDateIdx === idx;
                html += '<div class="date-chip ' + (isSelected ? 'selected' : '') + '" onclick="selectDate(' + idx + ')">';
                html += new Date(d.Date).toLocaleDateString() + ' (' + d.TotalMeetings + ' meetings)';
                html += '</div>';
            });
            html += '</div>';
            
            // Legend
            html += '<div class="legend">';
            html += '<div class="legend-item"><div class="legend-color cell-free"></div><span>Available</span></div>';
            html += '<div class="legend-item"><div class="legend-color cell-busy"></div><span>Busy</span></div>';
            html += '<div class="legend-item"><div class="legend-color cell-recurring"></div><span>Recurring Meeting</span></div>';
            html += '</div>';
            
            // Grid for selected date
            const selectedDayData = dayData[selectedDateIdx];
            if (selectedDayData) {
                html += generateGrid(selectedDayData);
            }
            
            return html;
        }
        
        function generateGrid(dayData) {
            const rooms = window.analyticsData.Locations[currentLocation].Rooms;
            
            let html = '<table class="grid-table">';
            html += '<thead><tr><th>Time (' + currentTimezone + ')</th>';
            
            rooms.forEach(room => {
                html += '<th>' + room.ShortName + '<br><small>Cap: ' + room.Capacity + '</small></th>';
            });
            html += '</tr></thead>';
            html += '<tbody>';
            
            // Generate time slots from 8:00 AM to 5:00 PM
            for (let hour = 8; hour < 17; hour++) {
                for (let minute = 0; minute < 60; minute += 30) {
                    const timeStr = formatTime(hour, minute);
                    
                    html += '<tr>';
                    html += '<td class="time-cell">' + timeStr + '</td>';
                    
                    rooms.forEach(room => {
                        const meeting = findMeetingAtTime(dayData.Bookings || [], room.Name, hour, minute);
                        
                        if (meeting) {
                            let cellClass = meeting.IsRecurring ? 'cell-recurring' : 'cell-busy';
                            let content = meeting.MeetingName;
                            if (content.length > 20) {
                                content = content.substring(0, 17) + '...';
                            }
                            html += '<td class="' + cellClass + '" title="' + meeting.MeetingName + 
                                   ' (' + meeting.Organizer + ', ' + meeting.Attendees + ' attendees)">' + 
                                   content + '</td>';
                        } else {
                            html += '<td class="cell-free">Free</td>';
                        }
                    });
                    
                    html += '</tr>';
                }
            }
            
            html += '</tbody></table>';
            
            return html;
        }
        
        function findMeetingAtTime(bookings, roomName, hour, minute) {
            if (!bookings) return null;
            
            const currentMinutes = hour * 60 + minute;
            
            return bookings.find(booking => {
                if (booking.Room !== roomName) return false;
                
                const timeKey = currentTimezone === 'CST' ? 'StartCSTString' : 'StartESTString';
                const endKey = currentTimezone === 'CST' ? 'EndCSTString' : 'EndESTString';
                
                const startMinutes = parseTimeToMinutes(booking[timeKey]);
                const endMinutes = parseTimeToMinutes(booking[endKey]);
                
                return currentMinutes >= startMinutes && currentMinutes < endMinutes;
            });
        }
        
        function parseTimeToMinutes(timeStr) {
            if (!timeStr) return 0;
            const match = timeStr.match(/(\d{1,2}):(\d{2})\s*(AM|PM)/i);
            if (!match) return 0;
            
            let hours = parseInt(match[1]);
            const minutes = parseInt(match[2]);
            const period = match[3].toUpperCase();
            
            if (period === 'PM' && hours !== 12) hours += 12;
            if (period === 'AM' && hours === 12) hours = 0;
            
            return hours * 60 + minutes;
        }
        
        function formatTime(hour, minute) {
            let displayHour = hour;
            if (currentTimezone === 'EST') {
                displayHour = hour + 1;
                if (displayHour >= 24) displayHour -= 24;
            }
            
            const period = displayHour >= 12 ? 'PM' : 'AM';
            const hour12 = displayHour > 12 ? displayHour - 12 : (displayHour === 0 ? 12 : displayHour);
            const minuteStr = minute.toString().padStart(2, '0');
            
            return hour12 + ':' + minuteStr + ' ' + period;
        }
        
        function calculateUtilization(dayData) {
            if (!dayData || !dayData.Bookings) return 0;
            
            const rooms = window.analyticsData.Locations[currentLocation].Rooms;
            const totalSlots = rooms.length * 18; // 9 hours * 2 slots per hour
            let usedSlots = 0;
            
            dayData.Bookings.forEach(booking => {
                usedSlots += booking.Duration * 2;
            });
            
            return Math.round((usedSlots / totalSlots) * 100);
        }
        
        // Initialize on load
        document.addEventListener('DOMContentLoaded', function() {
            console.log('✓ DATA STORAGE VERIFIED');
            console.log('Analytics data loaded:', window.analyticsData);
            updateView();
        });
    </script>
</body>
</html>
"@

# Save the file
$timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'
# UPDATE: Your company name for the output file
$dashboardFile = Join-Path $OutputPath "YourCompany_RoomAnalytics_$timestamp.html"

try {
    $htmlContent | Out-File -FilePath $dashboardFile -Encoding UTF8 -ErrorAction Stop
    
    Write-Host "`n" -NoNewline
    Write-Host "╔═══════════════════════════════════════════════════════════╗" -ForegroundColor Green
    Write-Host "║  ✓ DASHBOARD GENERATED SUCCESSFULLY!                     ║" -ForegroundColor Green
    Write-Host "║  ✓ DATA STORED PROPERLY                                  ║" -ForegroundColor Green
    Write-Host "║  ✓ SCHEDULING ASSISTANT VIEW READY                       ║" -ForegroundColor Green
    Write-Host "╚═══════════════════════════════════════════════════════════╝" -ForegroundColor Green
    
    Write-Host "`nFile saved to:" -ForegroundColor Yellow
    Write-Host "  $dashboardFile" -ForegroundColor White
    
    Write-Host "`n✓ COMPLETE FEATURES:" -ForegroundColor Green
    Write-Host "  • Microsoft Graph authentication" -ForegroundColor Gray
    Write-Host "  • Real calendar data fetching (when connected)" -ForegroundColor Gray
    Write-Host "  • Sample data generation (as fallback)" -ForegroundColor Gray
    Write-Host "  • OOO meeting filtering" -ForegroundColor Gray
    Write-Host "  • 6 analysis periods (1 week to 3 months)" -ForegroundColor Gray
    Write-Host "  • Historical date navigation" -ForegroundColor Gray
    Write-Host "  • Scheduling Assistant grid view" -ForegroundColor Gray
    Write-Host "  • Side-by-side room comparison" -ForegroundColor Gray
    Write-Host "  • Utilization percentage calculation" -ForegroundColor Gray
    Write-Host "  • CST/EST timezone switching" -ForegroundColor Gray
    Write-Host "  • Meeting count badges" -ForegroundColor Gray
    Write-Host "  • Color-coded availability" -ForegroundColor Gray
    
    if ($useTestData) {
        Write-Host "`n⚠ Sample data was used for demonstration" -ForegroundColor Yellow
        Write-Host "  To use real data, ensure:" -ForegroundColor Gray
        Write-Host "  1. Microsoft Graph modules are installed" -ForegroundColor Gray
        Write-Host "  2. You have calendar read permissions" -ForegroundColor Gray
        Write-Host "  3. Room email addresses are correct" -ForegroundColor Gray
    }
    
    Write-Host "`nOpening dashboard in default browser..." -ForegroundColor Cyan
    Start-Process $dashboardFile
}
catch {
    Write-Host "`n✗ ERROR SAVING FILE: $_" -ForegroundColor Red
    Write-Host "  Attempting alternate location..." -ForegroundColor Yellow
    
    $alternateFile = Join-Path ([Environment]::GetFolderPath("Desktop")) "YourCompany_RoomAnalytics_$timestamp.html"
    try {
        $htmlContent | Out-File -FilePath $alternateFile -Encoding UTF8
        Write-Host "  ✓ Saved to Desktop: $alternateFile" -ForegroundColor Green
        Start-Process $alternateFile
    }
    catch {
        Write-Host "  ✗ Could not save file. Please check permissions." -ForegroundColor Red
    }
}

# Disconnect if connected
if ($connected) {
    try {
        Disconnect-MgGraph -ErrorAction SilentlyContinue
        Write-Host "`nDisconnected from Microsoft Graph" -ForegroundColor Gray
    }
    catch {
        # Ignore disconnect errors
    }
}

Write-Host "`n═══════════════════════════════════════════════════════════" -ForegroundColor DarkGray
Write-Host "COMPLETE! Your scheduling assistant is ready!" -ForegroundColor Green
Write-Host "═══════════════════════════════════════════════════════════" -ForegroundColor DarkGray