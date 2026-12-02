# Loads the worker's functions without its stdin loop and runs the calendar
# operations against fake Outlook objects. Prints one JSON object.
param([Parameter(Mandatory)][string]$Worker, [Parameter(Mandatory)][string]$Request)
$ErrorActionPreference = 'Stop'
$tokens = $null; $errors = $null
$ast = [Management.Automation.Language.Parser]::ParseFile($Worker, [ref]$tokens, [ref]$errors)
if ($errors.Count) { throw "worker parse failed: $($errors[0])" }
$source = ($ast.EndBlock.Statements | Where-Object { $_ -is [Management.Automation.Language.FunctionDefinitionAst] } | ForEach-Object { $_.Extent.Text }) -join "`n"
. ([ScriptBlock]::Create($source))
# The fake session below stands in for Outlook.
function Connect-Outlook { }

[TimeZoneInfo]::ClearCachedData()
function Method($Object, $Name, [ScriptBlock]$Body) { $Object | Add-Member -MemberType ScriptMethod -Name $Name -Value $Body; $Object }
function Collection($Values) {
    $list = [object[]]$Values
    $c = [pscustomobject]@{ Count = $list.Count; Values = $list }
    Method $c 'Item' { param($i) $this.Values[$i - 1] } | Out-Null
    return $c
}
function Appointment($Subject, $StartUtc, $EndUtc, $Extra = @{}) {
    $start = [DateTime]::Parse($StartUtc, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AdjustToUniversal)
    $end = [DateTime]::Parse($EndUtc, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AdjustToUniversal)
    $values = @{
        Class = 26; Subject = $Subject; EntryID = 'E-' + $Subject
        StartUTC = [DateTime]::SpecifyKind($start, 'Unspecified'); EndUTC = [DateTime]::SpecifyKind($end, 'Unspecified')
        Start = $start.ToLocalTime(); End = $end.ToLocalTime()
        AllDayEvent = $false; IsRecurring = $false; MeetingStatus = 0; Location = ''; Body = ''
        StartTimeZone = [pscustomobject]@{ ID = 'China Standard Time' }; Recipients = (Collection @())
    }
    foreach ($key in $Extra.Keys) { $values[$key] = $Extra[$key] }
    return [pscustomobject]$values
}
function Recipient($Name, $Address) {
    $r = [pscustomobject]@{ Type = 1; Name = $Name; Address = $Address; AddressEntry = $null }
    return $r
}
function CalendarFolder($Name, $EntryID, $Appointments, $Children = @()) {
    $items = [pscustomobject]@{ IncludeRecurrences = $false; Sorted = $null; Appointments = [object[]]$Appointments; Log = $script:log }
    Method $items 'Sort' { param($key) $this.Sorted = $key; $this.Log.Add("sort:$key") } | Out-Null
    Method $items 'Restrict' { param($filter)
        $this.Log.Add("restrict:recurrences=$($this.IncludeRecurrences):sorted=$($this.Sorted)")
        $view = [pscustomobject]@{ Position = 0; Values = $this.Appointments }
        Method $view 'GetFirst' { $this.Position = 0; if ($this.Values.Count) { $this.Values[0] } else { $null } } | Out-Null
        Method $view 'GetNext' { $this.Position++; if ($this.Position -lt $this.Values.Count) { $this.Values[$this.Position] } else { $null } } | Out-Null
        return $view
    } | Out-Null
    return [pscustomobject]@{ Name = $Name; EntryID = $EntryID; DefaultItemType = 1; Items = $items; Folders = (Collection $Children) }
}

$script:log = [Collections.Generic.List[string]]::new()
$script:refs = [Collections.Generic.List[object]]::new()
$call = $Request | ConvertFrom-Json
$series = @(
    (Appointment 'Weekly sync' '2026-12-03T06:00:00Z' '2026-12-03T07:00:00Z' @{ IsRecurring = $true; Location = 'Room 5'; Body = 'Agenda notes'; Recipients = (Collection @((Recipient 'Ana' 'ana@example.com'), (Recipient 'Bo' '/o=ExchangeLabs/cn=bo'))) }),
    (Appointment 'Weekly sync' '2026-12-04T06:00:00Z' '2026-12-04T07:00:00Z' @{ IsRecurring = $true }),
    (Appointment 'Canceled review' '2026-12-03T08:00:00Z' '2026-12-03T09:00:00Z' @{ MeetingStatus = 5 }),
    (Appointment 'Before range' '2026-12-02T10:00:00Z' '2026-12-02T15:00:00Z'),
    (Appointment 'Holiday' '2026-12-02T16:00:00Z' '2026-12-03T16:00:00Z' @{ AllDayEvent = $true }),
    [pscustomobject]@{ Class = 53; Subject = 'Not an appointment' }
)
$team = CalendarFolder 'Team' 'T1' @((Appointment 'Team offsite' '2026-12-03T01:00:00Z' '2026-12-03T02:00:00Z' @{ Location = 'Lab' }))
$mail = [pscustomobject]@{ Name = 'Notes'; EntryID = 'N1'; DefaultItemType = 0; Folders = (Collection @()) }
$main = CalendarFolder 'Calendar' 'C1' $series @($team, $mail)
$store = [pscustomobject]@{ StoreID = 'S1'; DisplayName = 'user@example.com'; Main = $main }
Method $store 'GetDefaultFolder' { param($n) if ($n -ne 9) { throw 'unexpected folder' }; $this.Main } | Out-Null
$archive = [pscustomobject]@{ StoreID = 'S2'; DisplayName = 'Archive' }
Method $archive 'GetDefaultFolder' { param($n) throw 'no calendar' } | Out-Null
$script:session = [pscustomobject]@{ Stores = (Collection @($store, $archive)) }

try {
    $result = Run-Operation $call.method $call.params
    $output = @{ result = $result; log = @($script:log) }
} catch {
    $output = @{ error = $_.Exception.Message; log = @($script:log) }
}
[Console]::Out.Write(($output | ConvertTo-Json -Depth 12 -Compress))
