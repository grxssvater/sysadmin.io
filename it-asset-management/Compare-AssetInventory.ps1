# Offline example of reconciling a device register against an inventory export.
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string] $Register,
    [Parameter(Mandatory)][string] $Observed
)

$ErrorActionPreference = 'Stop'

function Read-SerialCount([string] $Path) {
    $counts = @{}
    foreach ($row in (Import-Csv -LiteralPath $Path)) {
        if ($row.PSObject.Properties.Name -notcontains 'SerialNumber') {
            throw 'Expected a SerialNumber column.'
        }
        $serial = ([string]$row.SerialNumber).Trim().ToUpperInvariant()
        if ($serial) {
            $counts[$serial] = 1 + [int]$counts[$serial]
        }
    }
    return $counts
}

$expected = Read-SerialCount $Register
$actual = Read-SerialCount $Observed
$serials = @($expected.Keys) + @($actual.Keys) | Sort-Object -Unique

foreach ($serial in $serials) {
    $status = if ($expected[$serial] -gt 1 -or $actual[$serial] -gt 1) {
        'Duplicate'
    } elseif (!$expected.ContainsKey($serial)) {
        'Unregistered'
    } elseif (!$actual.ContainsKey($serial)) {
        'Not observed'
    } else {
        'Matched'
    }
    [pscustomobject]@{ SerialNumber = $serial; Status = $status }
}
