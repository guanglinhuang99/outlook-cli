# Synthetic harness for the worker's attachment reader. It never loads Outlook.
$ErrorActionPreference = 'Stop'

function Assert-True($Condition, $Message) {
    if (-not $Condition) { throw $Message }
}

$workerSource = Get-Content -LiteralPath (Join-Path $PSScriptRoot '../../powershell/worker.ps1') -Raw
$start = $workerSource.IndexOf('$script:attachmentCache = $null')
$end = $workerSource.IndexOf('function Get-RunningOutlook')
if ($start -lt 0 -or $end -le $start) { throw 'attachment reader boundaries not found' }
Invoke-Expression $workerSource.Substring($start, $end - $start)

$script:propertyReads = 0
$script:payload = [byte[]](1..250)
function Track($Value) { return ,$Value }
function Get-Mail($Id) {
    $accessor = [pscustomobject]@{}
    Add-Member -InputObject $accessor -MemberType ScriptMethod -Name GetProperty -Value {
        param($Tag); $script:propertyReads++; return ,$script:payload
    }
    # Attachment.Size (PR_ATTACH_SIZE) includes MAPI properties, so it is larger than the file.
    $attachment = [pscustomobject]@{ Type = 1; Size = $script:payload.Length + 300; FileName = 'report.pdf'; PropertyAccessor = $accessor }
    $attachments = [pscustomobject]@{ Count = 1; Attachment = $attachment }
    Add-Member -InputObject $attachments -MemberType ScriptMethod -Name Item -Value { param($Index); return ,$this.Attachment }
    return [pscustomobject]@{ Attachments = $attachments }
}

function Download($Id) {
    $parts = [Collections.Generic.List[byte]]::new()
    $offset = 0
    $first = $null
    do {
        $part = Read-Attachment @{ id = $Id; index = 1; max_bytes = 1000; chunk_bytes = 100; byte_offset = $offset }
        if ($null -eq $first) { $first = $part }
        Assert-True ($part.sha256 -eq $first.sha256) 'hash changed between chunks'
        $parts.AddRange([Convert]::FromBase64String($part.data))
        $offset = $part.next_offset
    } while ($null -ne $offset)
    return @{ bytes = $parts.ToArray(); first = $first }
}

$one = Download 'mail-a'
Assert-True ($script:propertyReads -eq 1) "a 3-chunk download read the attachment $($script:propertyReads) times"
Assert-True ([Convert]::ToBase64String($one.bytes) -eq [Convert]::ToBase64String($script:payload)) 'downloaded bytes differ'
Assert-True ($null -eq $script:attachmentCache) 'the last chunk did not release the cached bytes'
Assert-True ($one.first.size_bytes -eq 250 -and $one.first.mapi_size_bytes -eq 550) 'size_bytes must be the file and mapi_size_bytes the listed size'

# A file within max_bytes is read even though its MAPI size is a little over it.
$withinLimit = Read-Attachment @{ id = 'mail-c'; index = 1; max_bytes = 260; chunk_bytes = 1000; byte_offset = 0 }
Assert-True ($withinLimit.size_bytes -eq 250) 'MAPI overhead made a file within max_bytes fail'
$script:propertyReads = 1

# A new download starts at offset 0 and reads fresh bytes.
$script:payload = [byte[]](2..251)
$two = Download 'mail-a'
Assert-True ($script:propertyReads -eq 2) 'a new download reused old bytes'
Assert-True ($two.first.sha256 -ne $one.first.sha256) 'a new download returned the old hash'

# Later chunks of another attachment or an expired entry read again.
[void](Read-Attachment @{ id = 'mail-a'; index = 1; max_bytes = 1000; chunk_bytes = 100; byte_offset = 0 })
[void](Read-Attachment @{ id = 'mail-b'; index = 1; max_bytes = 1000; chunk_bytes = 100; byte_offset = 100 })
Assert-True ($script:propertyReads -eq 4) 'a chunk of another message reused cached bytes'
$script:attachmentCache.read_at = [DateTime]::UtcNow.AddSeconds(-1 - $script:attachmentCacheSeconds)
[void](Read-Attachment @{ id = 'mail-b'; index = 1; max_bytes = 1000; chunk_bytes = 100; byte_offset = 100 })
Assert-True ($script:propertyReads -eq 5) 'an expired entry was reused'

# The size limit still applies to cached bytes.
$limitError = $null
try { [void](Read-Attachment @{ id = 'mail-b'; index = 1; max_bytes = 10; chunk_bytes = 100; byte_offset = 100 }) } catch { $limitError = $_.Exception.Message }
Assert-True ($limitError -match '^ATTACHMENT_TOO_LARGE:') 'max_bytes was not enforced on cached bytes'

[pscustomobject]@{ pass = $true } | ConvertTo-Json -Compress
