# ===================================================================================================
#                              FUNCTION: Resolve_Sql_Connection
# ---------------------------------------------------------------------------------------------------
# Description:
#   Single source of truth for the LOCAL store SQL connection. Builds an ordered list of candidate
#   server targets (SMSStart.ini server -> Startup.ini DBSERVER -> local aliases -> registry-installed
#   named instances), probes each with a short timeout and returns the first one that opens with the
#   store database. Every consumer uses the returned ConnectionString, so a machine whose SMS inis
#   name a stale or unreachable instance (store renumbered, box rebuilt, SQL 2022 migration) still
#   gets a working connection instead of "server was not found".
#
# Parameters:
#   - PrimaryConnectionString [string]: ini-derived connection string (its Server= may be stale)
#   - FallbackServer          [string]: Startup.ini DBSERVER (e.g. '(LOCAL)')
#   - Database                [string]: DBNAME (STORESQL), used as Initial Catalog
#   - TimeoutSec              [int]: per-candidate connect timeout (default 3)
#   - Probe                   [scriptblock]: test seam; param($cs) -> $true/$false
#
# Returns:
#   [pscustomobject] with ConnectionString, Server, Database, Resolved, Note, Tried.
#   Resolved=$false when nothing opened; ConnectionString then keeps the best-effort ini value so
#   existing callers and log messages stay meaningful.
# ===================================================================================================

function Resolve_Sql_Connection
{
	param (
		[Parameter(Mandatory = $false)]
		[string]$PrimaryConnectionString,
		[Parameter(Mandatory = $false)]
		[string]$FallbackServer,
		[Parameter(Mandatory = $false)]
		[string]$Database,
		[Parameter(Mandatory = $false)]
		[int]$TimeoutSec = 3,
		[Parameter(Mandatory = $false)]
		[scriptblock]$Probe
	)

	if (-not $Probe)
	{
		$Probe = {
			param ($cs)
			try
			{
				$c = New-Object System.Data.SqlClient.SqlConnection $cs
				$c.Open()
				$c.Dispose()
				return $true
			}
			catch
			{
				return $false
			}
		}
	}

	# Ordered, case-insensitively de-duplicated candidate server list
	$candidates = New-Object System.Collections.Generic.List[string]
	$seen = @{ }
	$add = {
		param ($name)
		if ($null -eq $name) { return }
		$n = ([string]$name).Trim()
		if (-not $n -or $n -eq 'N/A') { return }
		$k = $n.ToUpperInvariant()
		if (-not $seen.ContainsKey($k)) { $seen[$k] = $true; [void]$candidates.Add($n) }
	}

	# 1) server named by the ini-derived connection string
	$iniServer = $null
	if ($PrimaryConnectionString)
	{
		$m = [regex]::Match($PrimaryConnectionString, '(?i)(^|;)\s*(Server|Data\s+Source)\s*=\s*([^;]+)')
		if ($m.Success) { $iniServer = $m.Groups[3].Value.Trim() }
	}
	& $add $iniServer

	# 2) Startup.ini DBSERVER ('(LOCAL)' etc.)
	& $add $FallbackServer

	# 3) local aliases
	& $add '.'
	& $add '(local)'
	try { & $add $env:COMPUTERNAME } catch { }

	# 4) installed named instances from the registry (best effort; may not exist or may not be readable)
	try
	{
		$reg = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL' -ErrorAction Stop
		foreach ($p in $reg.PSObject.Properties)
		{
			if ($p.Name -match '^PS') { continue }
			& $add ".\$($p.Name)"
			try { & $add "$env:COMPUTERNAME\$($p.Name)" } catch { }
		}
	}
	catch { }

	# Probe in order; first open wins
	$tried = @()
	foreach ($srv in $candidates)
	{
		$cs = "Server=$srv;Database=$Database;Integrated Security=True;Encrypt=True;TrustServerCertificate=True;Connect Timeout=$TimeoutSec;Application Name=TBS_Maintenance_Script"
		$tried += $srv
		if (& $Probe $cs)
		{
			$note = "SQL instance resolved: '$srv'"
			if ($tried.Count -gt 1) { $note = "SQL instance '$srv' (unreachable before it: $($tried[0..($tried.Count - 2)] -join ', '))" }
			return [pscustomobject]@{ ConnectionString = $cs; Server = $srv; Database = $Database; Resolved = $true; Note = $note; Tried = $tried }
		}
	}

	$best = $PrimaryConnectionString
	$bestSrv = $iniServer
	if (-not $best)
	{
		$bestSrv = '.'
		$best = "Server=.;Database=$Database;Integrated Security=True;Encrypt=True;TrustServerCertificate=True;Connect Timeout=$TimeoutSec;Application Name=TBS_Maintenance_Script"
	}
	return [pscustomobject]@{ ConnectionString = $best; Server = $bestSrv; Database = $Database; Resolved = $false; Note = "No SQL instance reachable from this machine (tried: $($tried -join ', ')); keeping the ini value"; Tried = $tried }
}
