# ==============================================================================
#  Sql_Login_Rename_Test.ps1
# ------------------------------------------------------------------------------
#  Runs the REAL Update_SQL_Windows_Logins (taken from the built MiniGhost.ps1)
#  against SQL Server LocalDB:
#    - a local Windows account gets a login and a database user, then the account
#      is renamed (its SID stays, as with a machine rename after the reboot)
#    - the function must rename the login and the database user to the account's
#      new name, keep the user mapped to the login, and report it
#    - a second run changes nothing and reports no errors
#  Needs admin (creates a local user) and SqlLocalDB; skips (exit 0) without them.
#
#  Usage: powershell -NoProfile -ExecutionPolicy Bypass -File .\MiniGhost\tests\Sql_Login_Rename_Test.ps1
#  Exit codes: 0 = passed or skipped, 1 = failed, 2 = setup error
# ==============================================================================
param ([string]$ScriptPath = '')

$ErrorActionPreference = 'Stop'
if (-not $ScriptPath) { $ScriptPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'MiniGhost.ps1' }
if (-not (Test-Path -LiteralPath $ScriptPath)) { Write-Host "MiniGhost.ps1 not found: $ScriptPath" -ForegroundColor Red; exit 2 }

$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) { Write-Host 'SKIP: needs an elevated session (creates a local user)' -ForegroundColor DarkGray; exit 0 }
$localDb = Get-Command SqlLocalDB.exe -ErrorAction SilentlyContinue
if (-not $localDb)
{
	foreach ($p in @(Get-ChildItem "$env:ProgramFiles\Microsoft SQL Server\*\Tools\Binn\SqlLocalDB.exe" -ErrorAction SilentlyContinue | Sort-Object FullName -Descending)) { $localDb = $p; break }
}
if (-not $localDb) { Write-Host 'SKIP: SqlLocalDB is not installed here' -ForegroundColor DarkGray; exit 0 }
$localDbExe = if ($localDb -is [System.Management.Automation.CommandInfo]) { $localDb.Source } else { $localDb.FullName }
& $localDbExe start MSSQLLocalDB | Out-Null

$pass = 0; $fail = 0
function Check([string]$Name, $Cond, [string]$Note = '')
{
	if ([bool]$Cond) { $script:pass++; Write-Host "  PASS  $Name" -ForegroundColor Green }
	else { $script:fail++; Write-Host ("  FAIL  $Name" + $(if ($Note) { "  -- $Note" })) -ForegroundColor Red }
}

# The function, verbatim from the built script
$tokens = $null; $parseErrors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile((Resolve-Path -LiteralPath $ScriptPath).Path, [ref]$tokens, [ref]$parseErrors)
$fn = $ast.Find({ param ($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Update_SQL_Windows_Logins' }, $true)
if (-not $fn) { Write-Host 'Update_SQL_Windows_Logins not found in MiniGhost.ps1' -ForegroundColor Red; exit 2 }
. ([scriptblock]::Create($fn.Extent.Text))

$instance = '(localdb)\MSSQLLocalDB'
$master = "Server=$instance;Integrated Security=True;Connect Timeout=30"
function Query([string]$ConnStr, [string]$Sql)
{
	$cn = New-Object System.Data.SqlClient.SqlConnection $ConnStr
	$cn.Open()
	try { $c = $cn.CreateCommand(); $c.CommandText = $Sql; $c.CommandTimeout = 120; return $c.ExecuteScalar() }
	finally { $cn.Dispose() }
}

$machine = $env:COMPUTERNAME.ToUpper()
$suffix = [guid]::NewGuid().ToString('N').Substring(0, 6)
$oldUser = "mgold$suffix"; $newUser = "mgnew$suffix"
$oldName = "$machine\$oldUser"; $newName = "$machine\$newUser"
$db = "MgLogin_$suffix"
$password = 'Mg!' + [guid]::NewGuid().ToString('N').Substring(0, 8) + 'a1'	# <= 14 chars: longer makes net user ask Y/N

& net.exe user $oldUser $password /add | Out-Null
if ($LASTEXITCODE -ne 0) { Write-Host "Could not create local user $oldUser" -ForegroundColor Red; exit 2 }
try
{
	Query $master "CREATE LOGIN [$oldName] FROM WINDOWS; CREATE DATABASE [$db];" | Out-Null
	Query "$master;Database=$db" "CREATE USER [$oldName] FOR LOGIN [$oldName];" | Out-Null

	Rename-LocalUser -Name $oldUser -NewName $newUser
	$translated = (New-Object System.Security.Principal.NTAccount($newName)).Translate([System.Security.Principal.SecurityIdentifier]).Translate([System.Security.Principal.NTAccount]).Value
	Write-Host "  account renamed: $oldName -> $translated"
	Write-Host ("  @@SERVERNAME: " + (Query $master "SELECT @@SERVERNAME") + "  ServerName: " + (Query $master "SELECT CONVERT(nvarchar(256), SERVERPROPERTY('ServerName'))"))

	# --- first run: renames ---
	$r = Update_SQL_Windows_Logins -ServerInstance $instance -MachineName $machine
	Write-Host ("  changes: " + (@($r.Changes) -join ' | '))
	if (@($r.Notes).Count) { Write-Host ("  notes:   " + (@($r.Notes) -join ' | ')) }
	if (@($r.Errors).Count) { Write-Host ("  errors:  " + (@($r.Errors) -join ' | ')) }

	Check 'run reports success' $r.Success
	Check 'login renamed to the new account name' ([int](Query $master "SELECT COUNT(*) FROM sys.server_principals WHERE name = N'$newName'") -eq 1)
	Check 'old login name is gone' ([int](Query $master "SELECT COUNT(*) FROM sys.server_principals WHERE name = N'$oldName'") -eq 0)
	Check 'database user renamed' ([int](Query "$master;Database=$db" "SELECT COUNT(*) FROM sys.database_principals WHERE name = N'$newName'") -eq 1)
	Check 'database user still mapped to the login' ([int](Query "$master;Database=$db" "SELECT COUNT(*) FROM sys.database_principals d JOIN sys.server_principals s ON s.sid = d.sid WHERE d.name = N'$newName' AND s.name = N'$newName'") -eq 1)
	Check 'changes name the login' (@($r.Changes | Where-Object { $_.StartsWith("Login $oldName -> $newName", [System.StringComparison]::OrdinalIgnoreCase) }).Count -eq 1) (@($r.Changes) -join ' | ')
	Check 'changes name the database user' (@($r.Changes | Where-Object { $_.IndexOf("[$db] user $oldName -> $newName", [System.StringComparison]::OrdinalIgnoreCase) -ge 0 }).Count -eq 1) (@($r.Changes) -join ' | ')

	# --- second run: nothing left to do ---
	$r2 = Update_SQL_Windows_Logins -ServerInstance $instance -MachineName $machine
	Check 'second run reports success' $r2.Success (@($r2.Errors) -join ' | ')
	Check 'second run renames nothing' (@($r2.Changes | Where-Object { $_.StartsWith('Login ') -or $_.StartsWith('[') }).Count -eq 0) (@($r2.Changes) -join ' | ')

	# --- unreachable server: error, no throw ---
	$r3 = Update_SQL_Windows_Logins -ServerInstance '(localdb)\NoSuchInstance_MG' -MachineName $machine
	Check 'unreachable server reports an error instead of throwing' ((-not $r3.Success) -and @($r3.Errors).Count -eq 1)
}
finally
{
	try { Query $master "IF DB_ID(N'$db') IS NOT NULL BEGIN ALTER DATABASE [$db] SET SINGLE_USER WITH ROLLBACK IMMEDIATE; DROP DATABASE [$db]; END" | Out-Null } catch { }
	foreach ($n in @($newName, $oldName))
	{
		try { Query $master "IF SUSER_ID(N'$n') IS NOT NULL DROP LOGIN [$n]" | Out-Null } catch { }
	}
	$ErrorActionPreference = 'Continue'
	foreach ($u in @($newUser, $oldUser)) { & cmd.exe /c "net user $u /delete >nul 2>&1" }
}

Write-Host ""
Write-Host "Passed: $pass  Failed: $fail" -ForegroundColor $(if ($fail) { 'Red' } else { 'Green' })
if ($fail) { exit 1 }
exit 0
