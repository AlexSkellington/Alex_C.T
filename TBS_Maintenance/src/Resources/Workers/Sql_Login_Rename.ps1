# ---------------------------------------------------------------------------------------------------
# SQL Windows login rename - shared by both ways of running it:
#   - Invoke_SQL_Login_Rename: from this server, against its own SQL or a lane's SQL over the network
#   - Sql_Login_Rename_Lane_Worker.ps1: on a lane whose SQL this server cannot reach
#   Embedded at build time into both. Lanes can be as old as POSReady 2009 with SQL Server 2005:
#   PowerShell 2.0, .NET 2.0 and SQL 2005 syntax only.
#
#   & $RenameSqlWindowsLogins <connection strings> <machine name> <preview> [<SQL machine name>]
#     SQL Server keeps the name a Windows login had when it was created. After a machine rename
#     (POS001 -> POS005) or ghosting, this brings names back in line, like MiniGhost does:
#       1. POS001\Administrator whose account (SID) is now POS005\Administrator: login renamed.
#          The account does not exist any more (new machine SID), the prefix is an old name of the
#          same kind (same letters, other number) and the user exists on this machine: a login for
#          the current account gets the same server roles and default database, and the database
#          users move to it. The old login is kept.
#       2. Database users of those logins that still carry the old machine name: renamed.
#       3. The server name stored in SQL (@@SERVERNAME): reset (takes effect at the next SQL restart).
#     Never touched: domain accounts, built-in accounts, SQL logins (sa, Tecnica, ...), logins whose
#     account cannot be found. SQL Server itself refuses a rename to a name with another SID.
#     Uses the first connection string that opens. <preview> = $true only reports what would change.
#     <SQL machine name> replaces the name SQL reports for its computer (tests only).
#
#     Returns one object: Connected, Allowed (may change logins), Machine (as SQL reports it),
#     Changes, Notes, Errors (string arrays).
#
#   How an account is looked up: where SQL runs on this computer, Windows is asked by SID. Remotely
#   only SQL can ask its own Windows: SUSER_SID('POS005\Administrator') returns that account's SID.
#   SUSER_SNAME(sid) is no use here: it returns the stored (old) login name.
# ---------------------------------------------------------------------------------------------------
$RenameSqlWindowsLogins = {
	param ([string[]]$ConnectionStrings, [string]$MachineName, [bool]$Preview, [string]$SqlMachine)

	$changes = New-Object System.Collections.Generic.List[string]
	$notes = New-Object System.Collections.Generic.List[string]
	$errors = New-Object System.Collections.Generic.List[string]
	$state = @{ Connected = $false; Allowed = $false; Machine = '' }
	$done = {
		New-Object PSObject -Property @{
			Connected = $state.Connected; Allowed = $state.Allowed; Machine = $state.Machine
			Changes   = $changes.ToArray(); Notes = $notes.ToArray(); Errors = $errors.ToArray()
		}
	}

	$cn = $null
	$connectErrors = @()
	foreach ($cs in $ConnectionStrings)
	{
		if (-not $cs) { continue }
		try
		{
			$cn = New-Object System.Data.SqlClient.SqlConnection $cs
			$cn.Open()
			break
		}
		catch
		{
			$reason = $_.Exception
			while ($reason.InnerException) { $reason = $reason.InnerException }
			$connectErrors += $reason.Message
			if ($cn) { $cn.Dispose() }
			$cn = $null
		}
	}
	if (-not $cn)
	{
		$errors.Add('cannot connect to SQL: ' + (@($connectErrors | Select-Object -Unique) -join ' / '))
		return (& $done)
	}
	$state.Connected = $true

	$command = {
		param ([string]$Sql, [hashtable]$Params)
		$c = $cn.CreateCommand()
		$c.CommandText = $Sql
		$c.CommandTimeout = 60
		if ($Params) { foreach ($k in $Params.Keys) { $null = $c.Parameters.AddWithValue($k, $Params[$k]) } }
		$c
	}
	# Rows as arrays of column values
	$read = {
		param ([string]$Sql, [hashtable]$Params)
		$rows = New-Object System.Collections.Generic.List[object]
		$rd = (& $command $Sql $Params).ExecuteReader()
		try
		{
			while ($rd.Read())
			{
				$row = New-Object object[] ($rd.FieldCount)
				$null = $rd.GetValues($row)
				$rows.Add($row)
			}
		}
		finally { $rd.Close() }
		, $rows.ToArray()
	}
	# The real cause, without 'Exception calling "ExecuteNonQuery"...'
	$why = { param ($ErrorRecord) $x = $ErrorRecord.Exception; while ($x.InnerException) { $x = $x.InnerException }; $x.Message }
	$same = { param ($a, $b) [string]::Equals([string]$a, [string]$b, [System.StringComparison]::OrdinalIgnoreCase) }
	$sidKey = { param ($Sid) [System.BitConverter]::ToString([byte[]]$Sid) }
	$letters = {
		param ($Name)
		$m = [regex]::Match([string]$Name, '^([A-Za-z]+)\d+$')
		if ($m.Success) { $m.Groups[1].Value.ToUpper() } else { '' }
	}
	$builtIn = @('NT AUTHORITY', 'NT SERVICE', 'BUILTIN', 'NT VIRTUAL MACHINE', 'WINDOW MANAGER', 'FONT DRIVER HOST', 'IIS APPPOOL')
	$machine = ([string]$MachineName).Trim().ToUpper()
	$myLetters = & $letters $machine

	try
	{
		# ---- the right machine, and enough rights? ----------------------------------------------
		$facts = (& $read "SELECT CONVERT(nvarchar(256), SERVERPROPERTY('MachineName')), CONVERT(nvarchar(256), SERVERPROPERTY('ServerName')), @@SERVERNAME, ISNULL(IS_SRVROLEMEMBER('sysadmin'), 0), (SELECT TOP 1 name FROM sys.servers WHERE server_id = 0)")[0]
		$state.Machine = [string]$facts[0]
		if ($SqlMachine) { $state.Machine = $SqlMachine }
		if (-not (& $same $state.Machine $machine))
		{
			$errors.Add("SQL there runs on a machine named $($state.Machine), not $machine - nothing changed")
			return (& $done)
		}
		if ([int]$facts[3] -ne 1)
		{
			$errors.Add('connected, but this account is not a SQL administrator (sysadmin) there')
			return (& $done)
		}
		$state.Allowed = $true
		$askWindows = (& $same $state.Machine $env:COMPUTERNAME)

		# SIDs SQL cannot match to a Windows account any more. Used to tell "gone" from "somebody
		# else's account" when Windows cannot be asked directly.
		$gone = $null
		if (-not $askWindows)
		{
			try
			{
				$list = & $read 'EXEC sp_validatelogins'
				$gone = @{ }
				foreach ($row in $list) { $gone[(& $sidKey $row[0])] = $true }
			}
			catch { $gone = $null }
		}

		# ---- 1) Windows logins ------------------------------------------------------------------
		$logins = & $read "SELECT principal_id, name, sid, ISNULL(default_database_name, N'master') FROM sys.server_principals WHERE type IN ('U', 'G') AND CHARINDEX(N'\', name) > 0"
		$loginNames = @{ }
		foreach ($l in $logins) { $loginNames[([string]$l[1]).ToUpper()] = $true }
		$mine = @{ }	# login SID -> its name on this machine (after step 1)
		$moved = @{ }	# old SID -> Old, New, NewSid (users move to another login)

		foreach ($l in $logins)
		{
			$name = [string]$l[1]
			$prefix = $name.Substring(0, $name.IndexOf('\')).ToUpper()
			$user = $name.Substring($name.IndexOf('\') + 1)
			$key = & $sidKey $l[2]
			if ($builtIn -contains $prefix) { continue }

			$candidate = "$machine\$user"
			$candidateKey = ''
			try
			{
				$found = (& $command 'SELECT SUSER_SID(@n)' @{ '@n' = $candidate }).ExecuteScalar()
				if ($found -is [byte[]]) { $candidateKey = & $sidKey $found }
			}
			catch { }

			# The name Windows has for this login's account now ('' = not found)
			$current = ''
			if ($candidateKey -eq $key) { $current = $candidate }
			elseif ($askWindows)
			{
				try { $current = (New-Object System.Security.Principal.SecurityIdentifier([byte[]]$l[2], 0)).Translate([System.Security.Principal.NTAccount]).Value }
				catch { $current = '' }
			}

			if ($current)
			{
				$slash = $current.IndexOf('\')
				if ($slash -lt 1 -or $current.Substring(0, $slash).ToUpper() -ne $machine) { continue }	# not an account of this machine
				$current = $machine + $current.Substring($slash)
				if (& $same $current $name) { $mine[$key] = $name; continue }
				try
				{
					if (-not $Preview) { $null = (& $command "DECLARE @s nvarchar(max); SET @s = N'ALTER LOGIN ' + QUOTENAME(@old) + N' WITH NAME = ' + QUOTENAME(@new); EXEC (@s);" @{ '@old' = $name; '@new' = $current }).ExecuteNonQuery() }
					$mine[$key] = $current
					$loginNames[$current.ToUpper()] = $true
					$changes.Add("login $name -> $current")
				}
				catch { $errors.Add("login $name -> $current failed: " + (& $why $_)) }
				continue
			}

			# No account for this login on this machine
			if ($prefix -eq $machine) { $notes.Add("login ${name}: its Windows account no longer exists (left as is)"); continue }
			if (-not $askWindows -and $gone -and -not $gone.ContainsKey($key)) { continue }	# a working account from elsewhere (domain)
			# Only an old name of this kind of machine qualifies: a domain account also fails to
			# resolve while its domain controller is off, and its roles must not go to a local account
			if (-not $myLetters -or (& $letters $prefix) -ne $myLetters -or (-not $askWindows -and -not $gone))
			{
				$notes.Add("login ${name}: its Windows account was not found (left as is)")
				continue
			}
			if (-not $candidateKey) { $notes.Add("login ${name}: there is no account $candidate (left as is)"); continue }
			try
			{
				if (-not $loginNames.ContainsKey($candidate.ToUpper()))
				{
					if (-not $Preview) { $null = (& $command "DECLARE @s nvarchar(max); SET @s = N'CREATE LOGIN ' + QUOTENAME(@new) + N' FROM WINDOWS WITH DEFAULT_DATABASE = ' + QUOTENAME(@db); EXEC (@s);" @{ '@new' = $candidate; '@db' = [string]$l[3] }).ExecuteNonQuery() }
					$loginNames[$candidate.ToUpper()] = $true
					$changes.Add("login $candidate created (replaces $name, whose account no longer exists)")
				}
				$roles = & $read 'SELECT r.name FROM sys.server_role_members m JOIN sys.server_principals r ON r.principal_id = m.role_principal_id WHERE m.member_principal_id = @id' @{ '@id' = [int]$l[0] }
				foreach ($role in $roles)
				{
					$has = (& $command 'SELECT COUNT(*) FROM sys.server_role_members m JOIN sys.server_principals r ON r.principal_id = m.role_principal_id JOIN sys.server_principals p ON p.principal_id = m.member_principal_id WHERE r.name = @role AND p.name = @new' @{ '@role' = [string]$role[0]; '@new' = $candidate }).ExecuteScalar()
					if ([int]$has -gt 0) { continue }
					if (-not $Preview) { $null = (& $command 'EXEC sp_addsrvrolemember @loginame = @new, @rolename = @role' @{ '@new' = $candidate; '@role' = [string]$role[0] }).ExecuteNonQuery() }
					$changes.Add("login $candidate added to server role $($role[0])")
				}
				$moved[$key] = @{ Old = $name; New = $candidate; NewSid = $candidateKey }
			}
			catch { $errors.Add("login $candidate (for $name) failed: " + (& $why $_)) }
		}

		# ---- 2) Database users of those logins --------------------------------------------------
		if ($mine.Count -gt 0 -or $moved.Count -gt 0)
		{
			foreach ($dbRow in (& $read 'SELECT name FROM sys.databases WHERE state = 0 AND is_read_only = 0 AND HAS_DBACCESS(name) = 1'))
			{
				$db = [string]$dbRow[0]
				try
				{
					$cn.ChangeDatabase($db)
					$users = & $read "SELECT name, sid FROM sys.database_principals WHERE type IN ('U', 'G') AND sid IS NOT NULL AND CHARINDEX(N'\', name) > 0"
				}
				catch { $errors.Add("[$db] users: " + (& $why $_)); continue }
				$userSids = @{ }
				foreach ($u in (& $read 'SELECT name, sid FROM sys.database_principals WHERE sid IS NOT NULL')) { $userSids[(& $sidKey $u[1])] = [string]$u[0] }
				foreach ($u in $users)
				{
					$userName = [string]$u[0]
					$key = & $sidKey $u[1]
					try
					{
						if ($mine.ContainsKey($key))
						{
							$new = $mine[$key]
							# Only a name that is <another machine>\<account>; a name somebody chose stays
							if ((& $same $userName $new) -or $userName.Substring(0, $userName.IndexOf('\')).ToUpper() -eq $machine) { continue }
							if (-not $Preview) { $null = (& $command "DECLARE @s nvarchar(max); SET @s = N'ALTER USER ' + QUOTENAME(@old) + N' WITH NAME = ' + QUOTENAME(@new); EXEC (@s);" @{ '@old' = $userName; '@new' = $new }).ExecuteNonQuery() }
							$changes.Add("[$db] user $userName -> $new")
						}
						elseif ($moved.ContainsKey($key))
						{
							$to = $moved[$key]
							if ($userSids.ContainsKey($to.NewSid))
							{
								$notes.Add("[$db] user $userName left as is: $($to.New) already has user $($userSids[$to.NewSid]) there")
								continue
							}
							$new = $userName
							if (& $same $userName $to.Old) { $new = $to.New }
							if (-not $Preview) { $null = (& $command "DECLARE @s nvarchar(max); SET @s = N'ALTER USER ' + QUOTENAME(@old) + N' WITH NAME = ' + QUOTENAME(@new) + N', LOGIN = ' + QUOTENAME(@login); EXEC (@s);" @{ '@old' = $userName; '@new' = $new; '@login' = $to.New }).ExecuteNonQuery() }
							$changes.Add("[$db] user $userName -> $new (login $($to.New))")
						}
					}
					catch { $errors.Add("[$db] user ${userName}: " + (& $why $_)) }
				}
			}
			try { $cn.ChangeDatabase('master') }
			catch { }
		}

		# ---- 3) Stored server name --------------------------------------------------------------
		$actual = [string]$facts[1]
		$stored = [string]$facts[2]
		$listed = ''
		if ($facts[4] -isnot [DBNull]) { $listed = [string]$facts[4] }
		if ($actual -and $stored -and -not (& $same $stored $actual))
		{
			if (& $same $listed $actual) { $notes.Add("SQL server name is already set to $actual - it shows after the next SQL restart") }
			else
			{
				try
				{
					if (-not $Preview)
					{
						if ($listed) { $null = (& $command 'EXEC sp_dropserver @server = @old' @{ '@old' = $listed }).ExecuteNonQuery() }
						try { $null = (& $command "EXEC sp_addserver @server = @new, @local = 'local'" @{ '@new' = $actual }).ExecuteNonQuery() }
						catch
						{
							$addError = & $why $_
							# Never leave SQL without a local server entry
							if ($listed) { $null = (& $command "EXEC sp_addserver @server = @old, @local = 'local'" @{ '@old' = $listed }).ExecuteNonQuery() }
							throw $addError
						}
					}
					$changes.Add("SQL server name $stored -> $actual (shows after the next SQL restart)")
				}
				catch { $errors.Add("SQL server name $stored -> ${actual}: " + (& $why $_)) }
			}
		}
	}
	catch { $errors.Add((& $why $_)) }
	finally { $cn.Dispose() }

	& $done
}
