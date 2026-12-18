<#
.SYNOPSIS
	Unit test for Resolve_Sql_Connection with a fake probe seam (no SQL Server needed).

.DESCRIPTION
	Covers: first-candidate win, fallback chain when the ini server is dead, best-effort ini value
	when nothing opens, and de-duplication of candidates.

.EXAMPLE
	powershell -NoProfile -ExecutionPolicy Bypass -File .\TBS_Maintenance\tests\Resolve_Sql_Connection_Test.ps1
#>
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\src\Functions\Core\Resolve_Sql_Connection.ps1')

$script:Fail = 0
function Assert([bool]$Condition, [string]$Name)
{
	if ($Condition) { Write-Host "PASS: $Name" }
	else { Write-Host "FAIL: $Name"; $script:Fail++ }
}

$onlyGood = { param ($cs) $cs -match 'Server=GOOD' }
$r = Resolve_Sql_Connection -PrimaryConnectionString 'Server=GOOD;Database=STORESQL;Integrated Security=True' -FallbackServer '(local)' -Database 'STORESQL' -Probe $onlyGood
Assert $r.Resolved 'resolved with ini server'
Assert ($r.Server -eq 'GOOD') 'server is the ini server'
Assert ($r.Tried.Count -eq 1) 'stops probing at first success'

$goodUnlessBad = { param ($cs) $cs -notmatch 'Server=BAD' }
$r = Resolve_Sql_Connection -PrimaryConnectionString 'Server=BAD;Database=STORESQL;Integrated Security=True' -FallbackServer '(local)' -Database 'STORESQL' -Probe $goodUnlessBad
Assert $r.Resolved 'falls back when ini server is dead'
Assert ($r.Server -eq '(local)') 'fallback is Startup.ini DBSERVER'
Assert (($r.Tried -join ',') -eq 'BAD,(local)') 'tried ini server then fallback'

$never = { param ($cs) $false }
$r = Resolve_Sql_Connection -PrimaryConnectionString 'Server=BAD;Database=STORESQL;Integrated Security=True' -FallbackServer '(local)' -Database 'STORESQL' -Probe $never
Assert (-not $r.Resolved) 'nothing open -> Resolved=false'
Assert ($r.ConnectionString -match 'Server=BAD') 'best effort keeps the ini value'

$r = Resolve_Sql_Connection -PrimaryConnectionString 'Server=.\X;Database=STORESQL' -FallbackServer '.\X' -Database 'STORESQL' -Probe $never
$dupes = @($r.Tried | Group-Object | Where-Object { $_.Count -gt 1 })
Assert ($dupes.Count -eq 0) 'candidates de-duplicated'
Assert ($r.Tried[0] -eq '.\X') 'de-duplicated candidate keeps order'

if ($script:Fail -gt 0) { Write-Host "$($script:Fail) check(s) failed"; exit 1 }
Write-Host 'ALL CHECKS PASSED'