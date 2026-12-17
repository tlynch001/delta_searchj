#Requires -Version 5.1
<#
.SYNOPSIS
  Checks Delta round-trip fares from Jacksonville (JAX) to Tucson (TUS) and appends matches to a CSV file.

.DESCRIPTION
  Looks up two round trips in Google Flights, using Microsoft Edge or Google Chrome on this PC:

    Depart 2027-02-27, return 2027-03-06
    Depart 2027-02-28, return 2027-03-07

  A row is saved only when every one of these is true:

    - Every flight is marketed by Delta
    - The round-trip price is under $600
    - Each direction connects only in Atlanta (ATL)
    - Each Atlanta layover is under 2 hours

  Google Flights lists these as economy fares and does not say whether a fare is Delta Main or
  Basic Economy. The Cabin column says that. Confirm Main on delta.com before you buy.

  Each run adds rows to the CSV. It does not replace the file. A matching check is recorded again even
  when the price did not change, so a scheduled task builds a history.

  The sibling log file records near-misses and errors:
    I:\OneDrive\Delta_Arizona_Price_Tracking.log

.PARAMETER CsvPath
  CSV file to append to. The folder must already be reachable (the I: drive, for the default path).

.PARAMETER BrowserPath
  Full path to msedge.exe or chrome.exe. The default is Edge, then Chrome.

.PARAMETER MaxPrice
  Save fares strictly below this many US dollars. The default is 600.

.PARAMETER MaxLayoverMinutes
  Save Atlanta layovers strictly shorter than this. The default is 120.

.PARAMETER DepartureDate
  Outbound dates, yyyy-MM-dd. The return date is seven days later.

.PARAMETER SelfTest
  Check the fare rules and the search-link encoder, then exit. No browser and no CSV.
#>
[CmdletBinding()]
param(
    [string]$CsvPath = 'I:\OneDrive\Delta_Arizona_Price_Tracking.csv',
    [string]$BrowserPath,
    [int]$MaxPrice = 600,
    [int]$MaxLayoverMinutes = 120,
    [string[]]$DepartureDate = @('2027-02-27', '2027-02-28'),
    [string]$Origin = 'JAX',
    [string]$Destination = 'TUS',
    [switch]$SelfTest
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$script:Origin = $Origin.ToUpperInvariant()
$script:Destination = $Destination.ToUpperInvariant()
$script:LogPath = $null
$script:CdpSocket = $null
$script:CdpCancel = $null
$script:CdpNextId = 0
$script:CdpInbox = New-Object System.Collections.Generic.List[object]
$script:CdpQueue = $null
$script:CdpReaderPs = $null
$script:CdpReaderHandle = $null

function Write-RunLog {
    param([string]$Message)
    $line = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss zzz') + '  ' + $Message
    Write-Host $line
    if (-not $script:LogPath) { return }
    $dir = Split-Path -Parent $script:LogPath
    if (-not $dir -or -not (Test-Path -LiteralPath $dir)) { return }
    $encoding = New-Object System.Text.UTF8Encoding $false
    $stream = New-Object System.IO.FileStream -ArgumentList $script:LogPath, ([System.IO.FileMode]::Append), ([System.IO.FileAccess]::Write), ([System.IO.FileShare]::Read)
    $writer = New-Object System.IO.StreamWriter -ArgumentList $stream, $encoding
    try {
        $writer.WriteLine($line)
    }
    finally {
        $writer.Dispose()
    }
}

function Add-Varint {
    param($List, [int]$Number)
    $n = [uint32]$Number
    do {
        [byte]$byte = [byte]($n -band 0x7F)
        $n = [uint32]($n -shr 7)
        if ($n -gt 0) { $byte = [byte]($byte -bor 0x80) }
        $List.Add($byte)
    } while ($n -gt 0)
}

function Add-Key {
    param($List, [int]$Field, [int]$Wire)
    Add-Varint -List $List -Number (($Field -shl 3) -bor $Wire)
}

function Add-ProtoString {
    param($List, [int]$Field, [string]$Value)
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($Value)
    Add-Key -List $List -Field $Field -Wire 2
    Add-Varint -List $List -Number $bytes.Length
    foreach ($b in $bytes) { $List.Add([byte]$b) }
}

function Add-ProtoMessage {
    param($List, [int]$Field, [byte[]]$Inner)
    Add-Key -List $List -Field $Field -Wire 2
    Add-Varint -List $List -Number $Inner.Length
    foreach ($b in $Inner) { $List.Add([byte]$b) }
}

function New-AirportBytes {
    param([string]$Code)
    $list = New-Object System.Collections.Generic.List[byte]
    Add-ProtoString -List $list -Field 2 -Value $Code
    return ,$list.ToArray()
}

function New-LegBytes {
    param([string]$Date, [string]$FromCode, [string]$ToCode)
    $list = New-Object System.Collections.Generic.List[byte]
    Add-ProtoString -List $list -Field 2 -Value $Date
    Add-ProtoMessage -List $list -Field 13 -Inner (New-AirportBytes -Code $FromCode)
    Add-ProtoMessage -List $list -Field 14 -Inner (New-AirportBytes -Code $ToCode)
    return ,$list.ToArray()
}

function Get-SearchTfs {
    param([string]$Depart, [string]$ReturnDate)
    $list = New-Object System.Collections.Generic.List[byte]
    Add-ProtoMessage -List $list -Field 3 -Inner (New-LegBytes -Date $Depart -FromCode $script:Origin -ToCode $script:Destination)
    Add-ProtoMessage -List $list -Field 3 -Inner (New-LegBytes -Date $ReturnDate -FromCode $script:Destination -ToCode $script:Origin)
    # Packed repeated passenger enum: one adult.
    Add-Key -List $list -Field 8 -Wire 2
    Add-Varint -List $list -Number 1
    Add-Varint -List $list -Number 1
    # Economy seat, round trip.
    Add-Key -List $list -Field 9 -Wire 0
    Add-Varint -List $list -Number 1
    Add-Key -List $list -Field 19 -Wire 0
    Add-Varint -List $list -Number 1
    return [Convert]::ToBase64String($list.ToArray())
}

function Get-SearchUrl {
    param([string]$Depart, [string]$ReturnDate)
    $tfs = Get-SearchTfs -Depart $Depart -ReturnDate $ReturnDate
    $tfsUrl = $tfs.Replace('+', '%2B').Replace('/', '%2F')
    return "https://www.google.com/travel/flights/search?tfs=$tfsUrl&hl=en&curr=USD"
}

function Test-IsList {
    param($Node)
    return ($null -ne $Node -and $Node -isnot [string] -and $Node -is [System.Collections.IEnumerable])
}

function Get-ListItem {
    param($Node, [int]$Index)
    if (-not (Test-IsList $Node)) { return $null }
    $items = @($Node)
    if ($Index -lt 0 -or $Index -ge $items.Count) { return $null }
    return $items[$Index]
}

function Test-FlightEntry {
    param($Node)
    if (-not (Test-IsList $Node)) { return $false }
    if (@($Node).Count -lt 2) { return $false }
    $flight = Get-ListItem -Node $Node -Index 0
    $priceWrap = Get-ListItem -Node $Node -Index 1
    $segments = Get-ListItem -Node $flight -Index 2
    if (-not (Test-IsList $segments) -or @($segments).Count -lt 1) { return $false }
    $first = Get-ListItem -Node $segments -Index 0
    $fromCode = [string](Get-ListItem -Node $first -Index 3)
    $toCode = [string](Get-ListItem -Node $first -Index 6)
    if ($fromCode -notmatch '^[A-Z]{3}$' -or $toCode -notmatch '^[A-Z]{3}$') { return $false }
    $priceCell = Get-ListItem -Node (Get-ListItem -Node $priceWrap -Index 0) -Index 1
    $price = 0.0
    return [double]::TryParse([string]$priceCell, [ref]$price) -and $price -gt 0
}

function Find-FlightEntries {
    param($Node, $Found)
    if ($null -eq $Node) { return }
    if (Test-FlightEntry -Node $Node) {
        $Found.Add($Node)
        return
    }
    if (Test-IsList $Node) {
        foreach ($child in @($Node)) {
            Find-FlightEntries -Node $child -Found $Found
        }
    }
}

function Get-ClockParts {
    param($Pair)
    $hour = 0
    $minute = 0
    if ($null -ne $Pair) {
        $hourItem = Get-ListItem -Node $Pair -Index 0
        $minuteItem = Get-ListItem -Node $Pair -Index 1
        if ($null -ne $hourItem -and "$hourItem" -ne '') { $hour = [int]$hourItem }
        if ($null -ne $minuteItem -and "$minuteItem" -ne '') { $minute = [int]$minuteItem }
    }
    return @{ Hour = $hour; Minute = $minute }
}

function Get-DateParts {
    param($Triple)
    return @{
        Year  = [int](Get-ListItem -Node $Triple -Index 0)
        Month = [int](Get-ListItem -Node $Triple -Index 1)
        Day   = [int](Get-ListItem -Node $Triple -Index 2)
    }
}

function ConvertTo-LocalStamp {
    param($DateParts, $Clock)
    $stamp = Get-Date -Year $DateParts.Year -Month $DateParts.Month -Day $DateParts.Day -Hour $Clock.Hour -Minute $Clock.Minute -Second 0
    return $stamp
}

function Format-GoogleClock {
    param($Stamp)
    $hour = $Stamp.Hour
    $suffix = 'AM'
    if ($hour -ge 12) { $suffix = 'PM' }
    $hour12 = $hour % 12
    if ($hour12 -eq 0) { $hour12 = 12 }
    return ('{0}:{1:d2} {2}' -f $hour12, $Stamp.Minute, $suffix)
}

function Format-GoogleLayover {
    param([int]$Minutes)
    $hours = [int][math]::Floor($Minutes / 60)
    $mins = $Minutes % 60
    if ($hours -le 0) { return "$mins min" }
    if ($mins -eq 0) { return "$hours hr" }
    return "$hours hr $mins min"
}

function ConvertTo-Segment {
    param($Raw)
    $carrier = Get-ListItem -Node (Get-ListItem -Node $Raw -Index 22) -Index 0
    $number = Get-ListItem -Node (Get-ListItem -Node $Raw -Index 22) -Index 1
    $depart = ConvertTo-LocalStamp -DateParts (Get-DateParts (Get-ListItem -Node $Raw -Index 20)) -Clock (Get-ClockParts (Get-ListItem -Node $Raw -Index 8))
    $arrive = ConvertTo-LocalStamp -DateParts (Get-DateParts (Get-ListItem -Node $Raw -Index 21)) -Clock (Get-ClockParts (Get-ListItem -Node $Raw -Index 10))
    $flightNumber = ''
    if ($null -ne $carrier -and $null -ne $number) {
        $flightNumber = ('{0}{1}' -f $carrier, $number)
    }
    return [pscustomobject]@{
        From          = [string](Get-ListItem -Node $Raw -Index 3)
        To            = [string](Get-ListItem -Node $Raw -Index 6)
        Departure     = $depart
        Arrival       = $arrive
        Carrier       = [string]$carrier
        FlightNumber  = $flightNumber
    }
}

function ConvertTo-Itinerary {
    param($Entry)
    $flight = Get-ListItem -Node $Entry -Index 0
    $segments = @()
    foreach ($raw in @(Get-ListItem -Node $flight -Index 2)) {
        $segments += ConvertTo-Segment -Raw $raw
    }
    $names = @()
    $nameNode = Get-ListItem -Node $flight -Index 1
    if (Test-IsList $nameNode) {
        foreach ($name in @($nameNode)) {
            if ($name) { $names += [string]$name }
        }
    }
    $price = [double](Get-ListItem -Node (Get-ListItem -Node (Get-ListItem -Node $Entry -Index 1) -Index 0) -Index 1)
    $layovers = @()
    for ($i = 0; $i -lt ($segments.Count - 1); $i++) {
        $mins = [int]($segments[$i + 1].Departure - $segments[$i].Arrival).TotalMinutes
        $layovers += [pscustomobject]@{
            Airport = $segments[$i].To
            Minutes = $mins
        }
    }
    return [pscustomobject]@{
        Price     = [int][math]::Round($price)
        Airlines  = $names
        Segments  = $segments
        Layovers  = $layovers
    }
}

function Test-DeltaAtlantaItinerary {
    param($Itinerary)
    $reasons = @()
    if ($Itinerary.Price -ge $MaxPrice) {
        $reasons += ('price ${0} is not under ${1}' -f $Itinerary.Price, $MaxPrice)
    }
    if ($Itinerary.Segments.Count -lt 2) {
        $reasons += 'nonstop, no Atlanta layover'
    }
    foreach ($segment in $Itinerary.Segments) {
        if ($segment.Carrier -ne 'DL') {
            $reasons += ('segment {0} is not marketed by Delta' -f $segment.FlightNumber)
        }
    }
    if ($Itinerary.Layovers.Count -ne 1 -or $Itinerary.Layovers[0].Airport -ne 'ATL') {
        $via = @($Itinerary.Layovers | ForEach-Object { $_.Airport }) -join ','
        if (-not $via) { $via = 'none' }
        $reasons += "connection is $via, not a single Atlanta stop"
    }
    elseif ($Itinerary.Layovers[0].Minutes -ge $MaxLayoverMinutes -or $Itinerary.Layovers[0].Minutes -lt 0) {
        $reasons += ('Atlanta layover is {0}, not under {1} minutes' -f (Format-GoogleLayover $Itinerary.Layovers[0].Minutes), $MaxLayoverMinutes)
    }
    return $reasons
}

function Get-RouteText {
    param($Segments)
    $stops = @($Segments[0].From)
    foreach ($segment in $Segments) { $stops += $segment.To }
    return ($stops -join '-')
}

function Get-FlightText {
    param($Segments)
    return (($Segments | ForEach-Object { $_.FlightNumber }) -join ' / ')
}

function ConvertFrom-JsonDeep {
    param([string]$Text)
    $command = Get-Command ConvertFrom-Json
    if ($command.Parameters.ContainsKey('Depth')) {
        return $Text | ConvertFrom-Json -Depth 200
    }
    return $Text | ConvertFrom-Json
}

function Get-ShoppingItineraries {
    param([string]$Raw)
    if ([string]::IsNullOrWhiteSpace($Raw)) { return @() }
    $jsonLine = $null
    foreach ($line in ($Raw -split "`n")) {
        if ($line.Trim().StartsWith('[[')) {
            $jsonLine = $line.Trim()
            break
        }
    }
    if (-not $jsonLine) { return @() }
    $outer = ConvertFrom-JsonDeep -Text $jsonLine
    $innerJson = $null
    if ((Test-IsList $outer) -and ([string](Get-ListItem -Node $outer -Index 0)) -eq 'wrb.fr') {
        $innerJson = Get-ListItem -Node $outer -Index 2
    }
    else {
        $innerJson = Get-ListItem -Node (Get-ListItem -Node $outer -Index 0) -Index 2
    }
    if ([string]::IsNullOrWhiteSpace([string]$innerJson)) { return @() }
    $payload = ConvertFrom-JsonDeep -Text ([string]$innerJson)
    $found = New-Object System.Collections.Generic.List[object]
    Find-FlightEntries -Node $payload -Found $found
    $itineraries = @()
    foreach ($entry in $found) {
        try {
            $itineraries += ConvertTo-Itinerary -Entry $entry
        }
        catch {
            $script:skippedResults += 1
            Write-RunLog ("Skipped one result that could not be read: {0}" -f $_.Exception.Message)
        }
    }
    return $itineraries
}

function Format-Itinerary {
    param($Itinerary)
    $lay = 'nonstop'
    if ($Itinerary.Layovers.Count -gt 0) {
        $lay = (($Itinerary.Layovers | ForEach-Object { '{0} {1}' -f $_.Airport, (Format-GoogleLayover $_.Minutes) }) -join ', ')
    }
    return ('{0} ${1} {2} layover {3}' -f (Get-FlightText $Itinerary.Segments), $Itinerary.Price, (Get-RouteText $Itinerary.Segments), $lay)
}

function ConvertTo-CsvField {
    param([string]$Value)
    if ($null -eq $Value) { return '' }
    if ($Value -match '[",\r\n]') {
        return '"' + ($Value.Replace('"', '""')) + '"'
    }
    return $Value
}

function Add-CsvRecords {
    param([string]$Path, $Records)
    $columns = @(
        'CheckedAt', 'DepartureDate', 'ReturnDate', 'PriceUsd', 'Airline', 'Cabin',
        'OutboundFlights', 'OutboundRoute', 'OutboundDepartLocal', 'OutboundArriveLocal', 'OutboundAtlLayoverMinutes',
        'ReturnFlights', 'ReturnRoute', 'ReturnDepartLocal', 'ReturnArriveLocal', 'ReturnAtlLayoverMinutes',
        'SearchUrl', 'Source'
    )
    $directory = Split-Path -Parent $Path
    if ($directory -and -not (Test-Path -LiteralPath $directory)) {
        New-Item -ItemType Directory -Path $directory -Force | Out-Null
    }
    $exists = (Test-Path -LiteralPath $Path) -and ((Get-Item -LiteralPath $Path).Length -gt 0)
    $encoding = New-Object System.Text.UTF8Encoding $false
    if (-not $exists) {
        $encoding = New-Object System.Text.UTF8Encoding $true
    }
    $stream = New-Object System.IO.FileStream -ArgumentList $Path, ([System.IO.FileMode]::Append), ([System.IO.FileAccess]::Write), ([System.IO.FileShare]::Read)
    $writer = $null
    try {
        $writer = New-Object System.IO.StreamWriter -ArgumentList $stream, $encoding
        if (-not $exists) {
            $header = @($columns | ForEach-Object { ConvertTo-CsvField $_ }) -join ','
            $writer.WriteLine($header)
        }
        foreach ($record in @($Records)) {
            $fields = New-Object System.Collections.Generic.List[string]
            foreach ($column in $columns) {
                $fields.Add((ConvertTo-CsvField ([string]$record.$column)))
            }
            $writer.WriteLine($fields -join ',')
        }
    }
    finally {
        if ($writer) { $writer.Dispose() }
        else { $stream.Dispose() }
    }
}

function Resolve-BrowserPath {
    param([string]$Explicit)
    if ($Explicit) {
        if (Test-Path -LiteralPath $Explicit) { return (Resolve-Path -LiteralPath $Explicit).Path }
        throw "Browser not found at $Explicit"
    }
    $candidates = @(
        (Join-Path $env:ProgramFiles 'Microsoft\Edge\Application\msedge.exe'),
        (Join-Path ${env:ProgramFiles(x86)} 'Microsoft\Edge\Application\msedge.exe'),
        (Join-Path $env:ProgramFiles 'Google\Chrome\Application\chrome.exe'),
        (Join-Path ${env:ProgramFiles(x86)} 'Google\Chrome\Application\chrome.exe'),
        (Join-Path $env:LOCALAPPDATA 'Google\Chrome\Application\chrome.exe')
    )
    foreach ($candidate in $candidates) {
        if ($candidate -and (Test-Path -LiteralPath $candidate)) { return $candidate }
    }
    foreach ($name in @('msedge', 'microsoft-edge', 'google-chrome-stable', 'google-chrome', 'chromium')) {
        $command = Get-Command $name -ErrorAction SilentlyContinue
        if ($command) { return $command.Source }
    }
    throw 'Microsoft Edge or Google Chrome is required. Install Edge, or pass -BrowserPath.'
}

function Quote-ProcessArg {
    param([string]$Value)
    if ($Value -match '[\s"]') {
        return '"' + ($Value.Replace('"', '\"')) + '"'
    }
    return $Value
}

function Get-FreeTcpPort {
    $listener = New-Object System.Net.Sockets.TcpListener ([System.Net.IPAddress]::Loopback, 0)
    $listener.Start()
    $port = ([System.Net.IPEndPoint]$listener.LocalEndpoint).Port
    $listener.Stop()
    return $port
}

function Start-FareBrowser {
    param([string]$Path)
    $port = Get-FreeTcpPort
    $profile = Join-Path ([System.IO.Path]::GetTempPath()) ('delta-fare-browser-' + [guid]::NewGuid().ToString('n'))
    New-Item -ItemType Directory -Path $profile -Force | Out-Null
    $argList = @(
        '--headless=new',
        '--disable-gpu',
        '--no-first-run',
        '--no-default-browser-check',
        '--disable-extensions',
        '--disable-background-networking',
        '--remote-allow-origins=*',
        "--remote-debugging-port=$port",
        "--user-data-dir=$profile",
        '--window-size=1440,1400',
        '--log-level=3',
        '--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36',
        'about:blank'
    )
    if ($env:OS -ne 'Windows_NT') {
        $argList += '--no-sandbox'
        $argList += '--disable-dev-shm-usage'
    }
    $quoted = @($argList | ForEach-Object { Quote-ProcessArg $_ })
    $startInfo = New-Object System.Diagnostics.ProcessStartInfo
    $startInfo.FileName = $Path
    $startInfo.Arguments = ($quoted -join ' ')
    $startInfo.UseShellExecute = $false
    $startInfo.CreateNoWindow = $true
    $startInfo.RedirectStandardOutput = $true
    $startInfo.RedirectStandardError = $true
    $process = New-Object System.Diagnostics.Process
    $process.StartInfo = $startInfo
    if (-not $process.Start()) {
        throw "Could not start browser: $Path"
    }
    $process.BeginOutputReadLine()
    $process.BeginErrorReadLine()
    return [pscustomobject]@{
        Process     = $process
        Port        = $port
        ProfilePath = $profile
    }
}

function Stop-FareBrowser {
    param($Session)
    if (-not $Session) { return }
    if ($script:CdpSocket) {
        try { $script:CdpSocket.Dispose() } catch { }
        $script:CdpSocket = $null
    }
    if ($script:CdpReaderPs) {
        try {
            if (-not $script:CdpReaderHandle.IsCompleted) {
                [void]$script:CdpReaderHandle.AsyncWaitHandle.WaitOne(2000)
            }
            $script:CdpReaderPs.EndInvoke($script:CdpReaderHandle)
        }
        catch { }
        try { $script:CdpReaderPs.Runspace.Close() } catch { }
        $script:CdpReaderPs.Dispose()
        $script:CdpReaderPs = $null
    }
    if ($Session.Process -and -not $Session.Process.HasExited) {
        if ($env:OS -eq 'Windows_NT') {
            & taskkill.exe /PID $Session.Process.Id /T /F 2>$null | Out-Null
        }
        else {
            try { Stop-Process -Id $Session.Process.Id -Force -ErrorAction SilentlyContinue } catch { }
        }
    }
    if ($Session.ProfilePath -and (Test-Path -LiteralPath $Session.ProfilePath)) {
        Remove-Item -LiteralPath $Session.ProfilePath -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Wait-DevTools {
    param([int]$Port)
    $deadline = (Get-Date).AddSeconds(20)
    $lastError = $null
    while ((Get-Date) -lt $deadline) {
        try {
            $version = Invoke-RestMethod -Uri "http://127.0.0.1:$Port/json/version" -TimeoutSec 2
            if ($version.webSocketDebuggerUrl) { return }
        }
        catch {
            $lastError = $_.Exception.Message
        }
        Start-Sleep -Milliseconds 250
    }
    throw "Browser debugging port did not open. $lastError"
}

function Send-CdpText {
    param([string]$Text)
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($Text)
    $segment = New-Object System.ArraySegment[byte] -ArgumentList (,$bytes)
    $script:CdpSocket.SendAsync($segment, [System.Net.WebSockets.WebSocketMessageType]::Text, $true, $script:CdpCancel.Token).GetAwaiter().GetResult() | Out-Null
}

function Start-CdpReader {
    $script:CdpQueue = New-Object System.Collections.Concurrent.ConcurrentQueue[string]
    $reader = [powershell]::Create()
    $reader.Runspace = [runspacefactory]::CreateRunspace()
    $reader.Runspace.Open()
    [void]$reader.AddScript({
        param($Socket, $Queue)
        try {
            while ($Socket.State -eq [System.Net.WebSockets.WebSocketState]::Open) {
                $stream = New-Object System.IO.MemoryStream
                $buffer = New-Object byte[] 131072
                do {
                    $segment = New-Object System.ArraySegment[byte] -ArgumentList (,$buffer)
                    $result = $Socket.ReceiveAsync($segment, [System.Threading.CancellationToken]::None).GetAwaiter().GetResult()
                    if ($result.MessageType -eq [System.Net.WebSockets.WebSocketMessageType]::Close) { return }
                    $stream.Write($buffer, 0, $result.Count)
                } while (-not $result.EndOfMessage)
                $Queue.Enqueue([System.Text.Encoding]::UTF8.GetString($stream.ToArray()))
            }
        }
        catch {
            $safe = $_.Exception.Message.Replace('\', '/').Replace('"', "'")
            $Queue.Enqueue(('{"__readerError":"' + $safe + '"}'))
        }
    })
    [void]$reader.AddArgument($script:CdpSocket)
    [void]$reader.AddArgument($script:CdpQueue)
    $script:CdpReaderPs = $reader
    $script:CdpReaderHandle = $reader.BeginInvoke()
}

function Read-CdpObject {
    param([int]$TimeoutMs)
    if ($script:CdpInbox.Count -gt 0) {
        $next = $script:CdpInbox[0]
        $script:CdpInbox.RemoveAt(0)
        return $next
    }
    $deadline = (Get-Date).AddMilliseconds($TimeoutMs)
    $text = $null
    while ((Get-Date) -lt $deadline) {
        if ($script:CdpQueue.TryDequeue([ref]$text)) { break }
        Start-Sleep -Milliseconds 40
    }
    if (-not $text) { return $null }
    return ConvertFrom-JsonDeep -Text $text
}

function Invoke-Cdp {
    param([string]$Method, $Params)
    $script:CdpNextId += 1
    $id = $script:CdpNextId
    $message = @{ id = $id; method = $Method }
    if ($null -ne $Params) { $message.params = $Params }
    $command = Get-Command ConvertTo-Json
    if ($command.Parameters.ContainsKey('Depth')) {
        $json = $message | ConvertTo-Json -Compress -Depth 30
    }
    else {
        $json = $message | ConvertTo-Json -Compress
    }
    Send-CdpText -Text $json
    $deferred = New-Object System.Collections.Generic.List[object]
    $deadline = (Get-Date).AddSeconds(30)
    $response = $null
    try {
        while ((Get-Date) -lt $deadline) {
            $obj = $null
            $fromInbox = $false
            if ($script:CdpInbox.Count -gt 0) {
                $obj = $script:CdpInbox[0]
                $script:CdpInbox.RemoveAt(0)
                $fromInbox = $true
            }
            else {
                $obj = Read-CdpObject -TimeoutMs 1000
            }
            if ($null -eq $obj) { continue }
            $gotId = 0
            $hasId = $obj.PSObject.Properties.Name -contains 'id'
            if ($hasId) { $gotId = [int]$obj.id }
            if ($hasId -and $gotId -eq $id) {
                $response = $obj
                break
            }
            if (-not $fromInbox) { $deferred.Add($obj) }
            else { $deferred.Add($obj) }
        }
    }
    finally {
        for ($i = $deferred.Count - 1; $i -ge 0; $i--) {
            $script:CdpInbox.Insert(0, $deferred[$i])
        }
    }
    if ($null -eq $response) { throw "No reply from the browser for $Method" }
    if ($response.PSObject.Properties.Name -contains 'error') {
        throw ("Browser refused {0}: {1}" -f $Method, ($response.error | ConvertTo-Json -Compress))
    }
    return $response
}

function Connect-Cdp {
    param([int]$Port)
    $list = Invoke-RestMethod -Uri "http://127.0.0.1:$Port/json/list" -TimeoutSec 5
    $page = @($list | Where-Object { $_.type -eq 'page' } | Select-Object -First 1)
    if (-not $page -or -not $page[0].webSocketDebuggerUrl) {
        throw 'The browser did not open a page to control.'
    }
    $socket = [System.Net.WebSockets.ClientWebSocket]::new()
    $socket.Options.KeepAliveInterval = [TimeSpan]::FromSeconds(20)
    $cancel = New-Object System.Threading.CancellationTokenSource
    $socket.ConnectAsync([Uri]$page[0].webSocketDebuggerUrl, $cancel.Token).GetAwaiter().GetResult() | Out-Null
    $script:CdpSocket = $socket
    $script:CdpCancel = $cancel
    $script:CdpInbox.Clear()
    Start-CdpReader
    Invoke-Cdp -Method 'Network.enable' -Params @{ } | Out-Null
    Invoke-Cdp -Method 'Network.setUserAgentOverride' -Params @{
        userAgent      = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36'
        acceptLanguage = 'en-US,en;q=0.9'
        platform       = 'Win32'
    } | Out-Null
    Invoke-Cdp -Method 'Page.enable' -Params @{ } | Out-Null
}

function Wait-ShoppingBody {
    param([int]$Seconds, [string[]]$IgnoreRequestIds)
    $seen = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($id in @($IgnoreRequestIds)) { [void]$seen.Add([string]$id) }
    $pending = New-Object 'System.Collections.Generic.HashSet[string]'
    $deadline = (Get-Date).AddSeconds($Seconds)
    while ((Get-Date) -lt $deadline) {
        $remaining = [int]($deadline - (Get-Date)).TotalMilliseconds
        if ($remaining -lt 1) { break }
        $slice = $remaining
        if ($slice -gt 2000) { $slice = 2000 }
        $obj = Read-CdpObject -TimeoutMs $slice
        if ($null -eq $obj) { continue }
        $method = ''
        if ($obj.PSObject.Properties.Name -contains 'method') { $method = [string]$obj.method }
        if ($method -eq 'Network.responseReceived') {
            $url = [string]$obj.params.response.url
            $requestId = [string]$obj.params.requestId
            if ($url -like '*GetShoppingResults*' -and -not $seen.Contains($requestId)) {
                [void]$pending.Add($requestId)
            }
        }
        elseif ($method -eq 'Network.loadingFinished') {
            $requestId = [string]$obj.params.requestId
            if ($pending.Contains($requestId)) {
                $response = $null
                try {
                    $response = Invoke-Cdp -Method 'Network.getResponseBody' -Params @{ requestId = $requestId }
                }
                catch {
                    Write-RunLog ("Could not read a fare reply ({0})." -f $_.Exception.Message)
                    return $null
                }
                $body = ''
                if ($response.result -and $response.result.PSObject.Properties.Name -contains 'body' -and $response.result.body) {
                    if ($response.result.base64Encoded -eq $true) {
                        $body = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String([string]$response.result.body))
                    }
                    else {
                        $body = [string]$response.result.body
                    }
                }
                [void]$pending.Remove($requestId)
                [void]$seen.Add($requestId)
                if ($body.Length -gt 1000 -and $body -notlike '*ErrorResponse*') {
                    return @{ Body = $body; RequestId = $requestId }
                }
                Write-RunLog ("Google Flights reply was not usable (request {0}, {1} characters)." -f $requestId, $body.Length)
                return $null
            }
        }
    }
    return $null
}

function Open-SearchPage {
    param([string]$Url)
    Invoke-Cdp -Method 'Page.navigate' -Params @{ url = $Url } | Out-Null
    $loaded = $null
    for ($attempt = 1; $attempt -le 4; $attempt++) {
        $loaded = Wait-ShoppingBody -Seconds 12
        if ($loaded) { return $loaded }
        Write-RunLog "Google Flights did not return fares (attempt $attempt). Retrying."
        Start-Sleep -Seconds 2
        Invoke-Cdp -Method 'Page.navigate' -Params @{ url = $Url } | Out-Null
    }
    return $null
}

function Invoke-PageScript {
    param([string]$Expression)
    $response = Invoke-Cdp -Method 'Runtime.evaluate' -Params @{
        expression    = $Expression
        returnByValue = $true
    }
    if ($response.result -and $response.result.result) {
        return $response.result.result.value
    }
    return $null
}

function Select-ItineraryCard {
    param($Itinerary)
    $layover = Format-GoogleLayover -Minutes $Itinerary.Layovers[0].Minutes
    $time = Format-GoogleClock -Stamp $Itinerary.Segments[0].Departure
    $price = '$' + $Itinerary.Price.ToString('N0', [Globalization.CultureInfo]::GetCultureInfo('en-US'))
    $payload = @{ airline = 'Delta'; time = $time; price = $price; layover = $layover } | ConvertTo-Json -Compress
    $expression = @"
(() => {
  const want = $payload;
  const items = Array.from(document.querySelectorAll('li'));
  const hits = items.filter(item => {
    const text = item.innerText || '';
    return text.includes(want.airline) && text.includes(want.time) && text.includes(want.price) && text.includes(want.layover);
  }).sort((a, b) => a.innerText.length - b.innerText.length);
  if (!hits.length) return 'not-found';
  const card = hits[0];
  card.scrollIntoView({ block: 'center' });
  const rect = card.getBoundingClientRect();
  const pointed = document.elementFromPoint(rect.left + Math.min(rect.width / 2, 280), rect.top + Math.min(rect.height / 2, 36));
  const target = (pointed && card.contains(pointed) && pointed !== card) ? pointed : (card.querySelector('a, button') || card);
  target.click();
  return 'clicked';
})()
"@
    return Invoke-PageScript -Expression $expression
}

function New-FareRow {
    param($Outbound, $ReturnTrip, [string]$Depart, [string]$ReturnDate, [string]$SearchUrl, [string]$Cabin)
    $checked = Get-Date -Format 'yyyy-MM-dd HH:mm:ss zzz'
    return [pscustomobject]@{
        CheckedAt                    = $checked
        DepartureDate                = $Depart
        ReturnDate                   = $ReturnDate
        PriceUsd                     = $ReturnTrip.Price
        Airline                      = 'Delta'
        Cabin                        = $Cabin
        OutboundFlights              = Get-FlightText $Outbound.Segments
        OutboundRoute                = Get-RouteText $Outbound.Segments
        OutboundDepartLocal          = $Outbound.Segments[0].Departure.ToString('yyyy-MM-dd HH:mm')
        OutboundArriveLocal          = $Outbound.Segments[-1].Arrival.ToString('yyyy-MM-dd HH:mm')
        OutboundAtlLayoverMinutes    = $Outbound.Layovers[0].Minutes
        ReturnFlights                = Get-FlightText $ReturnTrip.Segments
        ReturnRoute                  = Get-RouteText $ReturnTrip.Segments
        ReturnDepartLocal            = $ReturnTrip.Segments[0].Departure.ToString('yyyy-MM-dd HH:mm')
        ReturnArriveLocal            = $ReturnTrip.Segments[-1].Arrival.ToString('yyyy-MM-dd HH:mm')
        ReturnAtlLayoverMinutes      = $ReturnTrip.Layovers[0].Minutes
        SearchUrl                    = $SearchUrl
        Source                       = 'Google Flights'
    }
}

function Get-QualifyingDirections {
    param($Itineraries)
    $matched = @()
    foreach ($itinerary in @($Itineraries)) {
        $reasons = @(Test-DeltaAtlantaItinerary -Itinerary $itinerary)
        if ($reasons.Count -eq 0) {
            $matched += $itinerary
        }
        elseif (@($itinerary.Segments | Where-Object { $_.Carrier -eq 'DL' }).Count -gt 0) {
            Write-RunLog ('  skipped {0}: {1}' -f (Format-Itinerary $itinerary), ($reasons -join '; '))
        }
    }
    return $matched
}

function Assert-SearchComplete {
    param([int]$Failures, [int]$Skipped, [int]$SavedCount)
    if ($Failures -gt 0 -or $Skipped -gt 0) {
        throw ("Incomplete fare check: {0} search failure(s), {1} unreadable result(s), {2} row(s) saved. See earlier log entries." -f $Failures, $Skipped, $SavedCount)
    }
}

function Invoke-SelfTest {
    # A complete search with no deals succeeds. Partial results must fail even after a save.
    Assert-SearchComplete 0 0 0
    Assert-SearchComplete 0 0 2
    foreach ($case in @('one date failed', 'return failed after save', 'unreadable result')) {
        $failed = $false
        try {
            switch ($case) {
                'one date failed' { Assert-SearchComplete 1 0 0 }
                'return failed after save' { Assert-SearchComplete 1 0 1 }
                'unreadable result' { Assert-SearchComplete 0 1 1 }
            }
        }
        catch {
            if ($_.Exception.Message -notlike 'Incomplete fare check*') { throw }
            $failed = $true
        }
        if (-not $failed) { throw "Missing failure status for $case" }
    }

    $expected = 'GhoSCjIwMjctMDItMjdqBRIDSkFYcgUSA1RVUxoaEgoyMDI3LTAzLTA2agUSA1RVU3IFEgNKQVhCAQFIAZgBAQ=='
    $actual = Get-SearchTfs -Depart '2027-02-27' -ReturnDate '2027-03-06'
    if ($actual -ne $expected) {
        throw "Search link encoder mismatch.`nExpected $expected`nActual   $actual"
    }
    $returnDate = ([datetime]'2027-02-28').AddDays(7).ToString('yyyy-MM-dd')
    if ($returnDate -ne '2027-03-07') { throw "Return date for 2027-02-28 was $returnDate" }

    $keep = [pscustomobject]@{
        Price = 556
        Segments = @(
            [pscustomobject]@{ Carrier = 'DL'; FlightNumber = 'DL2720'; From = 'JAX'; To = 'ATL' },
            [pscustomobject]@{ Carrier = 'DL'; FlightNumber = 'DL1251'; From = 'ATL'; To = 'TUS' }
        )
        Layovers = @([pscustomobject]@{ Airport = 'ATL'; Minutes = 110 })
    }
    $dropPrice = [pscustomobject]@{
        Price = 600
        Segments = $keep.Segments
        Layovers = $keep.Layovers
    }
    $dropLayover = [pscustomobject]@{
        Price = 480
        Segments = $keep.Segments
        Layovers = @([pscustomobject]@{ Airport = 'ATL'; Minutes = 120 })
    }
    $dropCity = [pscustomobject]@{
        Price = 450
        Segments = @(
            [pscustomobject]@{ Carrier = 'DL'; FlightNumber = 'DL1'; From = 'JAX'; To = 'DTW' },
            [pscustomobject]@{ Carrier = 'DL'; FlightNumber = 'DL2'; From = 'DTW'; To = 'TUS' }
        )
        Layovers = @([pscustomobject]@{ Airport = 'DTW'; Minutes = 50 })
    }
    if (@(Test-DeltaAtlantaItinerary $keep).Count -ne 0) { throw 'Expected the sample Delta fare to match.' }
    if (@(Test-DeltaAtlantaItinerary $dropPrice).Count -eq 0) { throw 'A $600 fare should be excluded.' }
    if (@(Test-DeltaAtlantaItinerary $dropLayover).Count -eq 0) { throw 'A 2 hour layover should be excluded.' }
    if (@(Test-DeltaAtlantaItinerary $dropCity).Count -eq 0) { throw 'A Detroit connection should be excluded.' }
    Write-Host 'Self-test passed.'
}

if ($SelfTest) {
    Invoke-SelfTest
    exit 0
}

$mutex = New-Object System.Threading.Mutex($false, 'DeltaArizonaPriceTracking')
$hasMutex = $false
$browser = $null
try {
    try {
        $hasMutex = $mutex.WaitOne([TimeSpan]::FromMinutes(2))
    }
    catch [System.Threading.AbandonedMutexException] {
        $hasMutex = $true
    }
    if (-not $hasMutex) {
        throw 'Another price check is still running.'
    }

    $csvDirectory = Split-Path -Parent $CsvPath
    if ($csvDirectory -and -not (Test-Path -LiteralPath $csvDirectory)) {
        $drive = $null
        if ($CsvPath -match '^(?<drive>[A-Za-z]:)\\') { $drive = $Matches.drive + '\' }
        if ($drive -and -not (Test-Path -LiteralPath $drive)) {
            throw "Cannot reach $CsvPath because $drive is not available. Connect that drive, or pass -CsvPath."
        }
        New-Item -ItemType Directory -Path $csvDirectory -Force | Out-Null
    }
    $script:LogPath = [System.IO.Path]::ChangeExtension($CsvPath, '.log')

    $browserPath = Resolve-BrowserPath -Explicit $BrowserPath
    Write-RunLog "Starting Delta fare check. Results append to $CsvPath"
    Write-RunLog "Using browser $browserPath"
    $browser = Start-FareBrowser -Path $browserPath
    Wait-DevTools -Port $browser.Port
    Connect-Cdp -Port $browser.Port

    $saved = @()
    $searchFailures = 0
    $script:skippedResults = 0
    foreach ($depart in $DepartureDate) {
        $parsedDepart = [datetime]::MinValue
        if (-not [datetime]::TryParse($depart, [ref]$parsedDepart)) {
            throw "Departure date '$depart' is not a date. Use yyyy-MM-dd."
        }
        $depart = $parsedDepart.ToString('yyyy-MM-dd')
        $returnDate = $parsedDepart.AddDays(7).ToString('yyyy-MM-dd')
        $searchUrl = Get-SearchUrl -Depart $depart -ReturnDate $returnDate
        Write-RunLog "Searching $script:Origin to $script:Destination, depart $depart, return $returnDate."

        try {
            $first = Open-SearchPage -Url $searchUrl
            if (-not $first) {
                $searchFailures += 1
                Write-RunLog "No fare data for $depart. Google Flights did not answer."
                continue
            }

            $cabin = 'Economy (confirm Main on delta.com)'
            $outboundAll = @(Get-ShoppingItineraries -Raw $first.Body)
            if ($outboundAll.Count -eq 0) {
                Write-RunLog 'The fare list was empty. Trying once more.'
                $first = Open-SearchPage -Url $searchUrl
                if ($first) { $outboundAll = @(Get-ShoppingItineraries -Raw $first.Body) }
            }
            if ($outboundAll.Count -eq 0) { throw 'No readable outbound results after retry.' }
            Write-RunLog ("{0} outbound itineraries read." -f $outboundAll.Count)
            $outboundMatches = @(Get-QualifyingDirections -Itineraries $outboundAll)
            if ($outboundMatches.Count -eq 0) {
                Write-RunLog "No outbound Delta itinerary under `$$MaxPrice with an Atlanta layover under $MaxLayoverMinutes minutes."
                continue
            }

            $reload = $false
            foreach ($outbound in $outboundMatches) {
                try {
                    Write-RunLog ('Outbound candidate: {0}' -f (Format-Itinerary $outbound))
                    # Start from the outbound page even when the previous return timed out.
                    if ($reload) {
                        $first = Open-SearchPage -Url $searchUrl
                        if (-not $first) { throw 'Could not reload outbound results.' }
                    }
                    $reload = $true
                    $clicked = Select-ItineraryCard -Itinerary $outbound
                    if ($clicked -ne 'clicked') { throw "Could not open return choices ($clicked)." }
                    $returnLoad = Wait-ShoppingBody -Seconds 20 -IgnoreRequestIds @($first.RequestId)
                    if (-not $returnLoad) { throw 'Return flights did not load.' }
                    $returnAll = @(Get-ShoppingItineraries -Raw $returnLoad.Body)
                    if ($returnAll.Count -eq 0) { throw 'No readable return results.' }
                    $returnMatches = @(Get-QualifyingDirections -Itineraries $returnAll)
                    if ($returnMatches.Count -eq 0) {
                        Write-RunLog 'No matching Delta return with a short Atlanta layover under the price cap.'
                    }
                    foreach ($returnTrip in $returnMatches) {
                        $row = New-FareRow -Outbound $outbound -ReturnTrip $returnTrip -Depart $depart -ReturnDate $returnDate -SearchUrl $searchUrl -Cabin $cabin
                        Add-CsvRecords -Path $CsvPath -Records @($row)
                        $saved += $row
                        Write-RunLog ('MATCH ${0}: {1} out, {2} back ({3}). Atlanta layovers {4} and {5} minutes.' -f $row.PriceUsd, $row.OutboundFlights, $row.ReturnFlights, $row.OutboundRoute, $row.OutboundAtlLayoverMinutes, $row.ReturnAtlLayoverMinutes)
                    }
                }
                catch {
                    $searchFailures += 1
                    Write-RunLog ("Incomplete search for {0} via {1}: {2}" -f $depart, (Get-FlightText $outbound.Segments), $_.Exception.Message)
                }
            }
        }
        catch {
            $searchFailures += 1
            Write-RunLog ("Search for {0} failed: {1}" -f $depart, $_.Exception.Message)
        }
    }

    Assert-SearchComplete -Failures $searchFailures -Skipped $script:skippedResults -SavedCount $saved.Count
    Write-RunLog ("Fare check complete. Appended {0} matching row(s)." -f $saved.Count)
}
catch {
    Write-RunLog ("FAILED: {0}" -f $_.Exception.Message)
    exit 1
}
finally {
    Stop-FareBrowser -Session $browser
    if ($hasMutex) {
        try { $mutex.ReleaseMutex() | Out-Null } catch { }
    }
    $mutex.Dispose()
}
