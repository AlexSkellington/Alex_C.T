# ===================================================================================================
#                              FUNCTION: Update_SQL_Windows_Logins
# ---------------------------------------------------------------------------------------------------
# Description:
#   Brings SQL Server's Windows logins, database users and server name in line with this
#   machine's name after a rename (login POS001\Administrator -> POS005\Administrator).
#   SQL Server keeps the name a Windows login had when it was created; renaming the computer
#   does not change it.
#
# Parameters:
#   - ServerInstance [string]: SQL instance (default: the one MiniGhost connects to)
#   - MachineName    [string]: this computer's name (default: $env:COMPUTERNAME)
#
# Returns:
#   [pscustomobject] Success, Changes (what was renamed), Notes, Errors (string arrays)
#
# Notes:
#   - Matched by SID, not by guessing the old name: a login whose Windows account (SID) is now
#     named <this machine>\<user> is renamed to that name, and every database user of that
#     login that still has the old name follows. Domain and built-in accounts are left alone.
#   - Windows reports the new machine name only after the reboot that completes a rename, so
#     this does its work on the run after restarting; before that there is nothing to rename.
#   - A login whose account no longer exists (machine SID changed, e.g. sysprep), whose prefix is
#     an old name of this kind of machine (POS001 on POS005 - letters equal, number differs) and
#     whose user exists here gets a login for the local account with the same server roles and
#     default database, and its database users are moved to it. The old login is kept. Other
#     unresolvable logins (deleted users, unreachable domain) are only reported.
#   - @@SERVERNAME (stored server name) is reset with sp_dropserver / sp_addserver when it does
#     not match the machine; that takes effect when SQL Server restarts.
#   - Identifiers are quoted server-side with QUOTENAME from parameters.
# ===================================================================================================

function Update_SQL_Windows_Logins
{
	[CmdletBinding()]
	param (
		[string]$ServerInstance,
		[string]$MachineName = $env:COMPUTERNAME
	)

	$changes = New-Object System.Collections.Generic.List[string]
	$notes = New-Object System.Collections.Generic.List[string]
	$errors = New-Object System.Collections.Generic.List[string]
	$done = { [pscustomobject]@{ Success = ($errors.Count -eq 0); Changes = $changes.ToArray(); Notes = $notes.ToArray(); Errors = $errors.ToArray() } }

	if ([string]::IsNullOrWhiteSpace($ServerInstance))
	{
		try { $null = Ensure_Database_Connection_Context }
		catch { }
		if ($script:FunctionResults) { $ServerInstance = [string]$script:FunctionResults['RuntimeDBSERVER'] }
		if ([string]::IsNullOrWhiteSpace($ServerInstance) -and $script:FunctionResults) { $ServerInstance = [string]$script:FunctionResults['DBSERVER'] }
	}
	if ([string]::IsNullOrWhiteSpace($ServerInstance))
	{
		$errors.Add("SQL Server instance not known (Startup.ini DBSERVER).")
		return (& $done)
	}
	$machine = ([string]$MachineName).Trim().ToUpper()

	$cn = New-Object System.Data.SqlClient.SqlConnection ("Server=$ServerInstance;Database=master;Integrated Security=True;Connect Timeout=10;Application Name=MiniGhost")
	try { $cn.Open() }
	catch
	{
		$errors.Add("Cannot connect to $ServerInstance : $($_.Exception.Message)")
		$cn.Dispose()
		return (& $done)
	}

	$exec = {
		param ([string]$Sql,
			[hashtable]$Params)
		$c = $cn.CreateCommand()
		$c.CommandText = $Sql
		$c.CommandTimeout = 60
		if ($Params) { foreach ($k in $Params.Keys) { $null = $c.Parameters.AddWithValue($k, $Params[$k]) } }
		return $c
	}
	$skipPrefixes = @('NT AUTHORITY', 'NT SERVICE', 'BUILTIN', 'NT VIRTUAL MACHINE', 'WINDOW MANAGER', 'FONT DRIVER HOST', 'IIS APPPOOL')
	$sidKey = { param ([byte[]]$Sid) [System.BitConverter]::ToString($Sid) }
	$same = { param ($a, $b) [string]::Equals([string]$a, [string]$b, [System.StringComparison]::OrdinalIgnoreCase) }
	$letters = {
		param ($n)
		$m = [regex]::Match([string]$n, '^([A-Za-z]+)\d+$')
		if ($m.Success) { $m.Groups[1].Value.ToUpper() }
	}
	$myLetters = & $letters $machine

	try
	{
		# ---- 1) Windows logins ------------------------------------------------------------------
		$logins = New-Object System.Collections.Generic.List[object]
		$rd = (& $exec "SELECT principal_id, name, sid, ISNULL(default_database_name, N'master') FROM sys.server_principals WHERE type IN ('U', 'G') AND CHARINDEX(N'\', name) > 0").ExecuteReader()
		try { while ($rd.Read()) { $logins.Add([pscustomobject]@{ Id = [int]$rd[0]; Name = [string]$rd[1]; Sid = [byte[]]$rd[2]; DefaultDb = [string]$rd[3] }) } }
		finally { $rd.Close() }
		$loginNames = @{ }
		foreach ($l in $logins) { $loginNames[$l.Name.ToUpper()] = $true }

		$renamed = @{ }	# sid -> @{ Old; New }      login renamed in place (same SID)
		$moved = @{ }	# old sid -> @{ Old; New }  users moved to a new login (old account gone)
		foreach ($l in $logins)
		{
			$prefix = $l.Name.Substring(0, $l.Name.IndexOf('\'))
			$user = $l.Name.Substring($l.Name.IndexOf('\') + 1)
			if ($skipPrefixes -contains $prefix.ToUpper()) { continue }

			$current = $null
			try { $current = (New-Object System.Security.Principal.SecurityIdentifier($l.Sid, 0)).Translate([System.Security.Principal.NTAccount]).Value }
			catch { $current = $null }

			if ($current)
			{
				if (& $same $current $l.Name) { continue }	# same name (case-only differences are left alone)
				$slash = $current.IndexOf('\')
				if ($slash -lt 1 -or $current.Substring(0, $slash).ToUpper() -ne $machine) { continue } # not a local account of this machine
				$current = $machine + $current.Substring($slash)	# POS005\..., even when Windows reports it in lower case
				try
				{
					$null = (& $exec "DECLARE @s nvarchar(max) = N'ALTER LOGIN ' + QUOTENAME(@old) + N' WITH NAME = ' + QUOTENAME(@new); EXEC (@s);" @{ '@old' = $l.Name; '@new' = $current }).ExecuteNonQuery()
					$renamed[(& $sidKey $l.Sid)] = @{ Old = $l.Name; New = $current }
					$changes.Add("Login $($l.Name) -> $current")
				}
				catch { $errors.Add("Login $($l.Name) -> $current failed: $($_.Exception.Message)") }
				continue
			}

			# The account behind the login no longer exists. Only an old name of this kind of machine
			# (POS001 for POS005) qualifies: a domain account also fails to resolve while the domain
			# controller is unreachable, and its roles must not be handed to a local account.
			if ($prefix.ToUpper() -eq $machine -or -not $myLetters -or (& $letters $prefix) -ne $myLetters)
			{
				$notes.Add("Login $($l.Name): its Windows account no longer exists (left as is).")
				continue
			}
			$candidate = "$machine\$user"
			$candidateSid = $null
			try { $candidateSid = (New-Object System.Security.Principal.NTAccount($candidate)).Translate([System.Security.Principal.SecurityIdentifier]) }
			catch
			{
				$notes.Add("Login $($l.Name): no account $candidate on this machine (left as is).")
				continue
			}
			try
			{
				if (-not $loginNames.ContainsKey($candidate.ToUpper()))
				{
					$null = (& $exec "DECLARE @s nvarchar(max) = N'CREATE LOGIN ' + QUOTENAME(@new) + N' FROM WINDOWS WITH DEFAULT_DATABASE = ' + QUOTENAME(@db); EXEC (@s);" @{ '@new' = $candidate; '@db' = $l.DefaultDb }).ExecuteNonQuery()
					$loginNames[$candidate.ToUpper()] = $true
					$changes.Add("Login $candidate created (the account of $($l.Name) no longer exists)")
				}
				$roles = New-Object System.Collections.Generic.List[string]
				$rd = (& $exec "SELECT r.name FROM sys.server_role_members m JOIN sys.server_principals r ON r.principal_id = m.role_principal_id WHERE m.member_principal_id = @id" @{ '@id' = $l.Id }).ExecuteReader()
				try { while ($rd.Read()) { $roles.Add([string]$rd[0]) } }
				finally { $rd.Close() }
				foreach ($role in $roles)
				{
					$added = (& $exec "IF IS_SRVROLEMEMBER(@role, @new) = 1 SELECT 0 ELSE BEGIN EXEC sp_addsrvrolemember @loginame = @new, @rolename = @role; SELECT 1 END" @{ '@new' = $candidate; '@role' = $role }).ExecuteScalar()
					if ([string]$added -eq '1') { $changes.Add("  $candidate added to server role $role") }
				}
				$candidateSidBytes = New-Object byte[] ($candidateSid.BinaryLength)
				$candidateSid.GetBinaryForm($candidateSidBytes, 0)
				$moved[(& $sidKey $l.Sid)] = @{ Old = $l.Name; New = $candidate; NewSidKey = (& $sidKey $candidateSidBytes) }
			}
			catch { $errors.Add("Login $candidate (for $($l.Name)) failed: $($_.Exception.Message)") }
		}

		# ---- 2) Database users of those logins --------------------------------------------------
		if ($renamed.Count -gt 0 -or $moved.Count -gt 0)
		{
			$dbs = New-Object System.Collections.Generic.List[string]
			$rd = (& $exec "SELECT name FROM sys.databases WHERE state = 0 AND is_read_only = 0 AND HAS_DBACCESS(name) = 1").ExecuteReader()
			try { while ($rd.Read()) { $dbs.Add([string]$rd[0]) } }
			finally { $rd.Close() }
			foreach ($db in $dbs)
			{
				try
				{
					$cn.ChangeDatabase($db)
					$users = New-Object System.Collections.Generic.List[object]
					$rd = (& $exec "SELECT name, sid FROM sys.database_principals WHERE type IN ('U', 'G') AND sid IS NOT NULL").ExecuteReader()
					try { while ($rd.Read()) { $users.Add([pscustomobject]@{ Name = [string]$rd[0]; Sid = [byte[]]$rd[1] }) } }
					finally { $rd.Close() }
					$userSids = @{ }
					foreach ($u in $users) { $userSids[(& $sidKey $u.Sid)] = $u.Name }
					foreach ($u in $users)
					{
						$k = & $sidKey $u.Sid
						if ($renamed.ContainsKey($k) -and (& $same $u.Name $renamed[$k].Old))
						{
							$null = (& $exec "DECLARE @s nvarchar(max) = N'ALTER USER ' + QUOTENAME(@old) + N' WITH NAME = ' + QUOTENAME(@new); EXEC (@s);" @{ '@old' = $u.Name; '@new' = $renamed[$k].New }).ExecuteNonQuery()
							$changes.Add("[$db] user $($u.Name) -> $($renamed[$k].New)")
						}
						elseif ($moved.ContainsKey($k) -and $userSids.ContainsKey($moved[$k].NewSidKey))
						{
							$notes.Add("[$db] user $($u.Name) left as is: $($moved[$k].New) already has user $($userSids[$moved[$k].NewSidKey]) there.")
						}
						elseif ($moved.ContainsKey($k))
						{
							$newName = $u.Name
							if (& $same $u.Name $moved[$k].Old) { $newName = $moved[$k].New }
							$null = (& $exec "DECLARE @s nvarchar(max) = N'ALTER USER ' + QUOTENAME(@old) + N' WITH NAME = ' + QUOTENAME(@name) + N', LOGIN = ' + QUOTENAME(@login); EXEC (@s);" @{ '@old' = $u.Name; '@name' = $newName; '@login' = $moved[$k].New }).ExecuteNonQuery()
							$changes.Add("[$db] user $($u.Name) -> $newName (login $($moved[$k].New))")
						}
					}
				}
				catch { $errors.Add("[$db] users: $($_.Exception.Message)") }
			}
			try { $cn.ChangeDatabase('master') }
			catch { }
		}

		# ---- 3) @@SERVERNAME ---------------------------------------------------------------------
		try
		{
			$stored = $null; $actual = $null; $sqlMachine = $null
			$rd = (& $exec "SELECT @@SERVERNAME, CONVERT(nvarchar(256), SERVERPROPERTY('ServerName')), CONVERT(nvarchar(256), SERVERPROPERTY('MachineName'))").ExecuteReader()
			try { if ($rd.Read()) { $stored = [string]$rd[0]; $actual = [string]$rd[1]; $sqlMachine = [string]$rd[2] } }
			finally { $rd.Close() }
			if ($stored -and $actual -and $sqlMachine.ToUpper() -eq $machine -and -not (& $same $stored $actual))
			{
				$null = (& $exec "EXEC sp_dropserver @server = @old; EXEC sp_addserver @server = @new, @local = 'local';" @{ '@old' = $stored; '@new' = $actual }).ExecuteNonQuery()
				$changes.Add("SQL server name $stored -> $actual (takes effect when SQL Server restarts)")
			}
		}
		catch { $errors.Add("SQL server name: $($_.Exception.Message)") }

		if ($changes.Count -eq 0 -and $errors.Count -eq 0)
		{
			$notes.Add("SQL logins already match this machine's name. Right after a rename this stays so until the reboot - run the same-name sync again after restarting.")
		}
	}
	finally { $cn.Dispose() }

	return (& $done)
}
