# ===================================================================================================
#                              FUNCTION: Select_Tax_Host_Stores
# ---------------------------------------------------------------------------------------------------
# Description:
#   Experimental direct SQL route from a Host. Active STO_TAB stores are matched to TER_TAB
#   terminal 901 using the @machine convention from Retrieve_Nodes. Each selected remote
#   store must expose a matching Startup.ini and native master load file. Native SMS uses existing local XF folders instead.
# ===================================================================================================

function Select_Tax_Host_Stores
{
	param ([string]$ConnectionString, [string]$HostStore, [switch]$SmsFile, [string]$OfficePath, [string[]]$SelectedStores = @())
	$ErrorActionPreference = 'Stop'
	$conn = New-Object System.Data.SqlClient.SqlConnection($ConnectionString)
	$cmd = $null
	$reader = $null
	$entries = @{}
	try
	{
		$conn.Open()
		if ($conn.Database -notin @('HOSTSQL', 'STORESQL')) { throw 'Invalid Host database.' }
		$cmd = $conn.CreateCommand()
		$cmd.CommandTimeout = 15
		$cmd.CommandText = @'
SELECT DISTINCT s.F1000, s.F1018, t.F1125
FROM dbo.STO_TAB s
JOIN dbo.TER_TAB t ON s.F1000=t.F1056
WHERE s.F1181=1 AND t.F1057='901'
ORDER BY s.F1000;
'@
		if ($SmsFile) { $cmd.CommandText = 'SELECT DISTINCT F1000, F1018 FROM dbo.STO_TAB WHERE F1181=1 ORDER BY F1000;' }
		$reader = $cmd.ExecuteReader()
		while ($reader.Read())
		{
			$id = ([string]$reader['F1000']).Trim()
			if ($id -notmatch '^\d{1,4}$') { continue }
			$id = ([int]$id).ToString('000')
			if ($id -eq '999' -or $id -eq $HostStore) { continue }
			if ($SmsFile)
			{
				if ($id -eq '000') { continue }
				$entries[$id] = @([pscustomobject]@{ Store = $id; Machine = ('XF' + $id + '901'); Label = ([string]$reader['F1018']).Trim() })
				continue
			}
			$path = ([string]$reader['F1125']).Trim()
			if ($path -notmatch '^@([A-Za-z0-9][A-Za-z0-9.-]{0,252})$') { continue }
			$machine = $Matches[1]
			if (-not $entries.ContainsKey($id)) { $entries[$id] = @() }
			$entries[$id] += [pscustomobject]@{ Store = $id; Machine = $machine; Label = ([string]$reader['F1018']).Trim() }
		}
	}
	finally
	{
		if ($reader) { $reader.Dispose() }
		if ($cmd) { $cmd.Dispose() }
		$conn.Dispose()
	}
	$choices = @{}
	foreach ($id in @($entries.Keys | Sort-Object))
	{
		$nodes = @($entries[$id])
		if ($nodes.Count -ne 1) { continue }
		$node = $nodes[0]
		$choices["$id | $($node.Label) | $($node.Machine)"] = $node
	}
	if (-not $choices.Count) { throw 'No unambiguous active store-server mappings found. Check active store records.' }
	$prompt = if ($SmsFile) { 'Select stores for native SMS outbound file deployment.' } else { 'Select stores for experimental direct SQL deployment.' }
	# Cancel is a normal return, not a deployment error. Normalize checklist output first.
	$prechecked = @($choices.Keys | Where-Object { $choices[$_].Store -in $SelectedStores })
	$selected = Show_CheckList_Form -Title 'Host mode - Select stores' -Prompt $prompt -Items @($choices.Keys | Sort-Object) -Width 550 -CheckedItems $prechecked
	$nodes = @(Resolve_Tax_Host_Selection -Selection $selected -Choices $choices)
	if ($nodes.Count -eq 0) { return }
	$result = @()
	foreach ($node in $nodes)
	{
		if ($SmsFile)
		{
			$queue = Get_Tax_Sms_Queue_Path -OfficePath $OfficePath -StoreNumber $node.Store
			$result += [pscustomobject]@{ Name = "Store $($node.Store) - $($node.Machine)"; Store = $node.Store; IsSource = $false; ConnectionString = ''; LoadPath = ''; QueuePath = $queue; State = 'Pending'; Original = @(); LastError = '' }
			continue
		}
		$share = '\\' + $node.Machine + '\storeman'
		$ini = Join-Path $share 'Startup.ini'
		$identity = @{}
		foreach ($line in [System.IO.File]::ReadAllLines($ini))
		{
			if ($line -match '^\s*(STORE|TER|DBNAME|DBSERVER)\s*=\s*(.*?)\s*$')
			{
				$key = $Matches[1].ToUpperInvariant()
				if ($identity.ContainsKey($key)) { throw "Duplicate $key in store $($node.Store) Startup.ini." }
				$identity[$key] = $Matches[2]
			}
		}
		if ($identity['STORE'] -notmatch '^\d{1,4}$' -or ([int]$identity['STORE']).ToString('000') -ne $node.Store -or (Get_Tax_Server_Role $identity['STORE'] $identity['TER'] $identity['DBNAME']) -ne 'Store')
		{
			throw "Store $($node.Store) Startup.ini does not match the selected store server."
		}
		$server = ([string]$identity['DBSERVER']).Trim().TrimEnd('\')
		if (-not $server -or $server -match '^(?:\(local\)|localhost|\.)(\\.*)?$')
		{
			$instance = if ($server -match '(\\.*)$') { $Matches[1] } else { '' }
			$server = $node.Machine + $instance
		}
		# Never guess a remote database on a different machine.
		if (($server -split '\\', 2)[0] -ine $node.Machine -or $server -notmatch '^[A-Za-z0-9.-]+(?:\\[A-Za-z0-9_]+)?$')
		{
			throw "Store $($node.Store) SQL route does not match its registered machine."
		}
		$builder = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
		$builder.PSBase.DataSource = $server
		$builder.PSBase.InitialCatalog = 'STORESQL'
		$builder.PSBase.IntegratedSecurity = $true
		$builder.PSBase.TrustServerCertificate = $true
		$builder.PSBase.ConnectTimeout = 5
		$load = Join-Path $share 'Office\Load\Tax_Det_Load.sql'
		$remote = New-Object System.Data.SqlClient.SqlConnection($builder.ConnectionString)
		try
		{
			$remote.Open()
			$data = Get_Tax_Deployment_Data -Connection $remote
			$null = ConvertTo_Tax_Det_Load -Rows $data.Rows -Template ([System.IO.File]::ReadAllText($load, [System.Text.Encoding]::GetEncoding(1252)))
		}
		finally { $remote.Dispose() }
		$result += [pscustomobject]@{ Name = "Store $($node.Store) - $($node.Machine)"; Store = $node.Store; IsSource = $false; ConnectionString = $builder.ConnectionString; LoadPath = $load; State = 'Pending'; Original = @(); LastError = ''; IdentityPath = $ini; IdentityServer = $identity['DBSERVER'] }
	}
	return $result
}
