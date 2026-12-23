# ==============================================================================
#  SQL_User_Rename_Test.ps1
# ------------------------------------------------------------------------------
#  Runs the REAL SQL user rename (taken from the built script) after a pretended
#  machine rename. Windows keeps the machine's own account prefix in the LSA
#  account domain name, which can be changed without a restart: logins are made
#  while this PC answers as POS001, then it answers as POS005.
#    - LocalDB: rename, move to a new account, preview, second run, protections,
#      with Windows asked directly and with only SQL asked (a remote lane)
#    - with -LaneTask: this PC as its own lane, through a Storeman share and a
#      SYSTEM task, as for a lane on the SQL File protocol; PowerShell 2.0 where
#      its engine is installed; the stored server name
#
#  CHANGES THE PC WHILE IT RUNS (account prefix, local users, share, tasks) and
#  puts it back: only for CI runners. Needs -AllowChanges and admin, else SKIP.
#
#  Usage: powershell -NoProfile -ExecutionPolicy Bypass -File .\TBS_Maintenance\tests\SQL_User_Rename_Test.ps1 -AllowChanges [-LaneTask]
#  Exit codes: 0 = passed or skipped, 1 = failed, 2 = setup error
# ==============================================================================
param ([string]$ScriptPath = '', [switch]$AllowChanges, [switch]$LaneTask)

$ErrorActionPreference = 'Stop'
if (-not $ScriptPath) { $ScriptPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'dist\TBS_Maintenance_Script.ps1' }
if (-not (Test-Path -LiteralPath $ScriptPath)) { Write-Host "Built script not found: $ScriptPath (run Build.ps1)" -ForegroundColor Red; exit 2 }
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $AllowChanges -or -not $isAdmin) { Write-Host 'SKIP: changes this PC - needs -AllowChanges and an elevated session (CI runners only)' -ForegroundColor DarkGray; exit 0 }

$pass = 0; $fail = 0
function Check([string]$Name, $Cond, [string]$Note = '')
{
	if ([bool]$Cond) { $script:pass++; Write-Host "  PASS  $Name" -ForegroundColor Green }
	else { $script:fail++; Write-Host ("  FAIL  $Name" + $(if ($Note) { "  -- $Note" })) -ForegroundColor Red }
}

# The functions, verbatim from the built script
$tokens = $null; $parseErrors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile((Resolve-Path -LiteralPath $ScriptPath).Path, [ref]$tokens, [ref]$parseErrors)
$invoke = $null
foreach ($f in $ast.EndBlock.Statements)
{
	if ($f -isnot [System.Management.Automation.Language.FunctionDefinitionAst]) { continue }
	if ($f.Name -in @('Get_Lane_Windows_Info', 'Get_Lane_Temp_Folder', 'New_Lane_System_Task', 'Invoke_SQL_Login_Rename', 'Wait_UI', 'Ensure_SQL_Enable_Scheduled_Task_For_File_Lane', 'Start_Lane_Protocol_Jobs')) { . ([scriptblock]::Create($f.Extent.Text)) }
	if ($f.Name -eq 'Invoke_SQL_Login_Rename') { $invoke = $f }
	# The menu tool, with its question answered by the test
	if ($f.Name -eq 'Rename_SQL_Users_To_Machine_Name') { . ([scriptblock]::Create($f.Extent.Text.Replace('[System.Windows.Forms.MessageBox]::Show(', '[TestQuestion]::Show('))) }
}
if (-not $invoke) { Write-Host 'Invoke_SQL_Login_Rename not found in the built script' -ForegroundColor Red; exit 2 }
$assign = $invoke.Find({ param ($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$RenameSqlWindowsLogins' }, $true)
. ([scriptblock]::Create($assign.Extent.Text))

Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class AccountPrefix
{
	[StructLayout(LayoutKind.Sequential)] struct LsaString { public ushort Length; public ushort Max; public IntPtr Buffer; }
	[StructLayout(LayoutKind.Sequential)] struct LsaAttributes { public int Length; public IntPtr Root; public IntPtr Name; public int Attributes; public IntPtr Descriptor; public IntPtr Quality; }
	[StructLayout(LayoutKind.Sequential)] struct DomainInfo { public LsaString Name; public IntPtr Sid; }
	[DllImport("advapi32")] static extern uint LsaOpenPolicy(IntPtr system, ref LsaAttributes attributes, uint access, out IntPtr handle);
	[DllImport("advapi32")] static extern uint LsaQueryInformationPolicy(IntPtr handle, int kind, out IntPtr buffer);
	[DllImport("advapi32")] static extern uint LsaSetInformationPolicy(IntPtr handle, int kind, IntPtr buffer);
	[DllImport("advapi32")] static extern uint LsaClose(IntPtr handle);
	public static string Set(string name)
	{
		LsaAttributes a = new LsaAttributes(); a.Length = Marshal.SizeOf(typeof(LsaAttributes));
		IntPtr h, b;
		if (LsaOpenPolicy(IntPtr.Zero, ref a, 0xF0FFF, out h) != 0) throw new Exception("LsaOpenPolicy");
		if (LsaQueryInformationPolicy(h, 5, out b) != 0) throw new Exception("LsaQueryInformationPolicy");
		DomainInfo d = (DomainInfo)Marshal.PtrToStructure(b, typeof(DomainInfo));
		string old = Marshal.PtrToStringUni(d.Name.Buffer, d.Name.Length / 2);
		d.Name.Buffer = Marshal.StringToHGlobalUni(name); d.Name.Length = (ushort)(name.Length * 2); d.Name.Max = (ushort)(name.Length * 2 + 2);
		IntPtr n = Marshal.AllocHGlobal(Marshal.SizeOf(typeof(DomainInfo)));
		Marshal.StructureToPtr(d, n, false);
		uint r = LsaSetInformationPolicy(h, 5, n);
		LsaClose(h);
		if (r != 0) throw new Exception("LsaSetInformationPolicy " + r.ToString("x"));
		return old;
	}
}
"@
$password = 'Tb!' + [guid]::NewGuid().ToString('N').Substring(0, 8) + 'a1'
function New-User([string]$Name)
{
	$ErrorActionPreference = 'Continue'
	$said = & net.exe user $Name $password /add 2>&1
	# While the PC pretends another name the account is made but not added to Users (error 3774): enough here
	$null = & net.exe user $Name 2>&1
	if ($LASTEXITCODE -ne 0) { throw "could not create local user ${Name}: $said" }
}
# This PC answers as <Name>\... from now on; net.exe reads the variable too
function Set-Prefix([string]$Name) { $env:COMPUTERNAME = $Name; [AccountPrefix]::Set($Name) }
function Remove-User([string]$Name) { & cmd.exe /c "net user $Name /delete >nul 2>&1" }
function Query([string]$ConnStr, [string]$Sql)
{
	$c = New-Object System.Data.SqlClient.SqlConnection $ConnStr
	$c.Open()
	try { $q = $c.CreateCommand(); $q.CommandText = $Sql; $q.CommandTimeout = 120; return $q.ExecuteScalar() }
	finally { $c.Dispose() }
}
function Show($r)
{
	Write-Host ('    changes: ' + (@($r.Changes) -join ' | '))
	if (@($r.Notes).Count) { Write-Host ('    notes:   ' + (@($r.Notes) -join ' | ')) }
	if (@($r.Errors).Count) { Write-Host ('    errors:  ' + (@($r.Errors) -join ' | ')) }
}

$realName = $env:COMPUTERNAME
$realPrefix = $null
$tag = [guid]::NewGuid().ToString('N').Substring(0, 5)
try
{
	if (-not $LaneTask)
	{
		$localDb = @(Get-ChildItem "$env:ProgramFiles\Microsoft SQL Server\*\Tools\Binn\SqlLocalDB.exe" -ErrorAction SilentlyContinue | Sort-Object FullName -Descending)[0]
		if (-not $localDb) { Write-Host 'SKIP: SqlLocalDB is not installed here' -ForegroundColor DarkGray; exit 0 }
		& $localDb.FullName start MSSQLLocalDB | Out-Null
		$master = 'Server=(localdb)\MSSQLLocalDB;Integrated Security=True;Connect Timeout=60;Pooling=False'
		foreach ($mode in @('remote', 'local'))
		{
			Write-Host "LocalDB, $mode ($(if ($mode -eq 'remote') { 'only SQL is asked, as for a lane' } else { 'Windows is asked, as on the server' }))"
			$kept = "kept$mode$tag"; $new = "new$mode$tag"; $lost = "lost$mode$tag"; $own = "own$mode$tag"; $db = "TbsRen_$mode$tag"
			$dbStr = "$master;Database=$db"
			$old = Set-Prefix 'POS001'
			if (-not $realPrefix) { $realPrefix = $old }
			foreach ($u in @($kept, $new, $lost)) { New-User $u }
			$null = Query $master "CREATE LOGIN [POS001\$kept] FROM WINDOWS; CREATE LOGIN [POS001\$new] FROM WINDOWS; CREATE LOGIN [POS001\$lost] FROM WINDOWS; EXEC sp_addsrvrolemember N'POS001\$new', N'dbcreator'; CREATE LOGIN [sql$own] WITH PASSWORD = N'$password'; CREATE DATABASE [$db];"
			$null = Query $dbStr "CREATE USER [POS001\$kept] FOR LOGIN [POS001\$kept]; CREATE USER [POS001\$new] FOR LOGIN [POS001\$new]; EXEC sp_addrolemember N'db_owner', N'POS001\$new'; CREATE USER [sql$own] FOR LOGIN [sql$own];"
			$null = Set-Prefix 'POS005'
			Remove-User $new; New-User $new	# same user, new SID: a reinstalled / ghosted machine
			Remove-User $lost
			$env:COMPUTERNAME = $(if ($mode -eq 'local') { 'POS005' } else { 'STORESERVER' })
			$count = { param ($View, $Name, $Cs = $master) [int](Query $Cs "SELECT COUNT(*) FROM $View WHERE name = N'$Name'") }

			$r = & $RenameSqlWindowsLogins @($master) 'POS005' $true 'POS005'
			Show $r
			Check 'preview lists changes and no errors' (@($r.Changes).Count -ge 5 -and @($r.Errors).Count -eq 0) ''
			Check 'preview changes nothing' ((& $count 'sys.server_principals' "POS001\$kept") -eq 1 -and (& $count 'sys.server_principals' "POS005\$new") -eq 0 -and (& $count 'sys.database_principals' "POS001\$kept" $dbStr) -eq 1) ''
			$planned = @($r.Changes) -join "`n"

			$r = & $RenameSqlWindowsLogins @($master) 'POS009' $false 'POS005'
			Check 'another machine name: refused, nothing changed' (-not $r.Allowed -and @($r.Changes).Count -eq 0 -and (& $count 'sys.server_principals' "POS001\$kept") -eq 1) ''

			$r = & $RenameSqlWindowsLogins @('Server=(localdb)\NoSuch_TBS;Integrated Security=True;Connect Timeout=2', $master) 'POS005' $false 'POS005'
			Show $r
			Check 'second connection string is used when the first fails' ($r.Connected -and $r.Allowed) ''
			Check 'does exactly what the preview said' ((@($r.Changes) -join "`n") -eq $planned -and @($r.Errors).Count -eq 0) ''
			Check 'login renamed' ((& $count 'sys.server_principals' "POS005\$kept") -eq 1 -and (& $count 'sys.server_principals' "POS001\$kept") -eq 0) ''
			Check 'its database user renamed and still mapped' ([int](Query $dbStr "SELECT COUNT(*) FROM sys.database_principals d JOIN sys.server_principals s ON s.sid = d.sid WHERE d.name = N'POS005\$kept' AND s.name = N'POS005\$kept'") -eq 1) ''
			Check 'reinstalled account: new login with the same server role' ([int](Query $master "SELECT COUNT(*) FROM sys.server_role_members m JOIN sys.server_principals p ON p.principal_id = m.member_principal_id WHERE p.name = N'POS005\$new'") -eq 1) ''
			Check 'its database user moved to the new login, roles kept' ([int](Query $dbStr "SELECT COUNT(*) FROM sys.database_principals d JOIN sys.server_principals s ON s.sid = d.sid JOIN sys.database_role_members m ON m.member_principal_id = d.principal_id WHERE d.name = N'POS005\$new' AND s.name = N'POS005\$new'") -eq 1) ''
			Check 'account that is gone: login left alone and reported' ((& $count 'sys.server_principals' "POS001\$lost") -eq 1 -and @($r.Notes | Where-Object { $_ -like "*$lost*" }).Count -eq 1) ''
			Check 'SQL login and its user untouched' ((& $count 'sys.server_principals' "sql$own") -eq 1 -and (& $count 'sys.database_principals' "sql$own" $dbStr) -eq 1) ''

			$r = & $RenameSqlWindowsLogins @($master) 'POS005' $false 'POS005'
			Show $r
			Check 'second run changes nothing' (@($r.Changes).Count -eq 0 -and @($r.Errors).Count -eq 0) ''

			# A database user left behind by an earlier run is caught up
			$asked = $env:COMPUTERNAME
			$null = Set-Prefix 'POS001'
			$null = Query $dbStr "ALTER USER [POS005\$kept] WITH NAME = [POS001\$kept]"
			$null = Set-Prefix 'POS005'
			$env:COMPUTERNAME = $asked
			$r = & $RenameSqlWindowsLogins @($master) 'POS005' $false 'POS005'
			Check 'leftover database user is renamed on a later run' (@($r.Changes).Count -eq 1 -and (& $count 'sys.database_principals' "POS005\$kept" $dbStr) -eq 1) (@($r.Changes) -join ' | ')

			$env:COMPUTERNAME = $realName
			$null = Query $master "ALTER DATABASE [$db] SET SINGLE_USER WITH ROLLBACK IMMEDIATE; DROP DATABASE [$db]; DROP LOGIN [POS005\$kept]; DROP LOGIN [POS005\$new]; DROP LOGIN [POS001\$new]; DROP LOGIN [POS001\$lost]; DROP LOGIN [sql$own];"
			foreach ($u in @($kept, $new)) { Remove-User $u }
		}
		$r = & $RenameSqlWindowsLogins @('Server=(localdb)\NoSuch_TBS;Integrated Security=True;Connect Timeout=2') 'POS005' $false
		Check 'no SQL: an error, not an exception' (-not $r.Connected -and @($r.Errors).Count -eq 1) ''
	}
	else
	{
		Write-Host 'This PC as its own lane, SQL reachable only on the lane'
		$localDb = @(Get-ChildItem "$env:ProgramFiles\Microsoft SQL Server\*\Tools\Binn\SqlLocalDB.exe" -ErrorAction SilentlyContinue | Sort-Object FullName -Descending)[0]
		if (-not $localDb) { Write-Host 'SKIP: SqlLocalDB is not installed here' -ForegroundColor DarkGray; exit 0 }
		# A shared LocalDB instance stands in for the lane's SQL Server: listed in the registry like an
		# installed instance, and an alias takes ".\TBSLANE" to its pipe
		& $localDb.FullName create TbsLane -s | Out-Null
		& $localDb.FullName share TbsLane TbsLaneShared | Out-Null
		& $localDb.FullName stop TbsLane | Out-Null
		& $localDb.FullName start TbsLane | Out-Null
		$pipe = [regex]::Match((& $localDb.FullName info TbsLane | Out-String), '\\\\\.\\pipe\\\S+').Value
		if (-not $pipe) { throw 'pipe name of the LocalDB instance not found' }
		$master = 'Server=(localdb)\TbsLane;Database=master;Integrated Security=True;Connect Timeout=60;Pooling=False'
		$regInstances = 'HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL'
		if (-not (Test-Path $regInstances)) { $null = New-Item -Path $regInstances -Force }
		Set-ItemProperty -Path $regInstances -Name 'TBSLANE' -Value 'MSSQL15.TBSLANE'
		$regAlias = 'HKLM:\SOFTWARE\Microsoft\MSSQLServer\Client\ConnectTo'
		if (-not (Test-Path $regAlias)) { $null = New-Item -Path $regAlias -Force }
		Set-ItemProperty -Path $regAlias -Name '.\TBSLANE' -Value "DBNMPNTW,$pipe"

		$user = "lane$tag"
		$realPrefix = Set-Prefix 'POS001'
		New-User $user
		$null = Query $master "CREATE LOGIN [POS001\$user] FROM WINDOWS;"
		$null = Set-Prefix $realPrefix
		$env:COMPUTERNAME = $realName

		$null = New-Item -ItemType Directory -Path 'C:\Storeman\Temp' -Force
		$null = & net.exe share 'Storeman=C:\Storeman' '/GRANT:Everyone,FULL'
		$info = Get_Lane_Windows_Info -MachineName $realName
		Check 'lane Windows recognised' ($info.Reachable -and $info.NtMajor -ge 6 -and -not $info.OldWindows) ($info | Out-String)
		$folder = Get_Lane_Temp_Folder -MachineName $realName
		Check 'lane Temp folder found on C:' ($folder.Local -eq 'C:\Storeman\Temp' -and $folder.Note -eq '') ($folder | Out-String)

		# SQL does not answer from the server (dead port), as on a File protocol lane
		$dead = @("Server=tcp:$realName,14998;Integrated Security=True;Connect Timeout=3")
		$r = Invoke_SQL_Login_Rename -MachineName $realName -ConnectionStrings $dead -LaneNumber '902' -Preview $true
		Show $r
		Check 'lane whose SYSTEM account is no SQL administrator: NotReached, both reasons given' ($r.Status -eq 'NotReached' -and @($r.Errors | Where-Object { $_ -like 'from the server:*' }).Count -eq 1 -and @($r.Errors | Where-Object { $_ -like 'on the lane:*' }).Count -ge 1) $r.Status
		$null = Query $master "IF SUSER_ID(N'NT AUTHORITY\SYSTEM') IS NULL CREATE LOGIN [NT AUTHORITY\SYSTEM] FROM WINDOWS; EXEC sp_addsrvrolemember N'NT AUTHORITY\SYSTEM', N'sysadmin';"

		$sw = [System.Diagnostics.Stopwatch]::StartNew()
		$r = Invoke_SQL_Login_Rename -MachineName $realName -ConnectionStrings $dead -LaneNumber '902' -Preview $true
		Show $r
		Write-Host ("    {0:N1} s" -f $sw.Elapsed.TotalSeconds)
		Check 'File lane: checked through a task on the lane' ($r.Status -eq 'Done' -and $r.Route -eq 'Lane task') "$($r.Status) / $($r.Route)"
		Check 'File lane: the login is listed' (@($r.Changes | Where-Object { $_ -like "*login POS001\$user -> *\$user" }).Count -eq 1) (@($r.Changes) -join ' | ')
		Check 'File lane: the check changed nothing' ([int](Query $master "SELECT COUNT(*) FROM sys.server_principals WHERE name = N'POS001\$user'") -eq 1) ''

		# The same lane script under PowerShell 2.0 / .NET 2.0 (POSReady 2009 lanes)
		$psExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
		$ErrorActionPreference = 'Continue'
		$ps2 = [string](& $psExe -Version 2 -NoProfile -Command '$PSVersionTable.PSVersion.Major' 2>$null | Select-Object -Last 1)
		if ($ps2.Trim() -eq '2')
		{
			$here = @($invoke.FindAll({ param ($x) $x -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $x.StringConstantType -eq 'SingleQuotedHereString' }, $true) | Sort-Object { $_.Value.Length } -Descending)[0].Value
			$lf = 'C:\Storeman\Temp\TBS_PS2_Check.ps1'
			[System.IO.File]::WriteAllText($lf, $here, [System.Text.Encoding]::ASCII)
			# Newer Windows ships a powershell.exe.config that .NET 2.0 cannot read: use an empty one
			$emptyConfig = Join-Path $env:TEMP "tbs-$tag.config"
			[System.IO.File]::WriteAllText($emptyConfig, '<configuration></configuration>')
			$null = & $psExe -Version 2 -NoProfile -ExecutionPolicy Bypass -Command "[AppDomain]::CurrentDomain.SetData('APP_CONFIG_FILE', '$emptyConfig'); & '$lf'" 2>&1
			Remove-Item -LiteralPath $emptyConfig -Force -ErrorAction SilentlyContinue
			$text = ''
			if (Test-Path -LiteralPath 'C:\Storeman\Temp\TBS_PS2_Check.result.txt') { $text = [System.IO.File]::ReadAllText('C:\Storeman\Temp\TBS_PS2_Check.result.txt') }
			Check 'PowerShell 2.0: the lane script finds the same login' ($text -match "C\|.*login POS001\\$user -> " -and $text -notmatch '(?m)^E\|' -and $text -match '(?m)^END') $text
			Remove-Item -LiteralPath 'C:\Storeman\Temp\TBS_PS2_Check.result.txt' -Force -ErrorAction SilentlyContinue
		}
		else { Write-Host '  SKIP  PowerShell 2.0: the 2.0 engine is not installed here' -ForegroundColor DarkGray }
		$ErrorActionPreference = 'Stop'

		$r = Invoke_SQL_Login_Rename -MachineName $realName -ConnectionStrings $dead -LaneNumber '902' -Preview $false
		Show $r
		Check 'File lane: applied through a task on the lane' ($r.Status -eq 'Done' -and @($r.Changes).Count -ge 1 -and @($r.Errors).Count -eq 0) ''
		Check 'File lane: login renamed' ([int](Query $master "SELECT COUNT(*) FROM sys.server_principals WHERE name = N'$realName\$user'") -eq 1) ''
		Check 'File lane: nothing left behind' (@(Get-ChildItem 'C:\Storeman\Temp' -Force).Count -eq 0) ((Get-ChildItem 'C:\Storeman\Temp' -Force | ForEach-Object { $_.Name }) -join ', ')
		$ErrorActionPreference = 'Continue'
		$null = & schtasks.exe /Query /TN 'TBS_SQL_Login_Rename_902' 2>&1
		Check 'File lane: task removed' ($LASTEXITCODE -ne 0) ''
		$ErrorActionPreference = 'Stop'
		$r = Invoke_SQL_Login_Rename -MachineName $realName -ConnectionStrings @($master) -LaneNumber '902' -Preview $true
		Check 'reachable lane: checked over SQL, nothing to do' ($r.Status -eq 'Done' -and $r.Route -eq 'SQL' -and @($r.Changes).Count -eq 0) "$($r.Status) / $($r.Route) / $(@($r.Errors) -join ' | ')"
		$r = Invoke_SQL_Login_Rename -MachineName 'tbsst-off.invalid' -ConnectionStrings $dead -LaneNumber '903' -Preview $false
		Check 'switched-off lane: Offline, nothing tried' ($r.Status -eq 'Offline' -and @($r.Changes).Count -eq 0) $r.Status

		# The menu tool itself: node picker, check, question, change (runspaces and all)
		Add-Type -AssemblyName System.Windows.Forms
		$script:logged = @()
		Add-Type -ReferencedAssemblies System.Windows.Forms -TypeDefinition @"
using System.Windows.Forms;
public static class TestQuestion
{
	public static string Asked = "";
	public static DialogResult Answer = DialogResult.No;
	public static DialogResult Show(string text, string title, MessageBoxButtons buttons, MessageBoxIcon icon) { Asked = text; return Answer; }
}
"@
		function Write_Log { param ($Message, $Color, [switch]$FileOnly) $script:logged += "[$Color] $Message" }
		function Show_Node_Selection_Form { @{ Lanes = @('902', '903') } }
		function Get_All_Lanes_Database_Info { param ($LaneNumber) if ($LaneNumber -eq '902') { @{ MachineName = $realName; TcpConnStr = $dead[0]; NamedPipesConnStr = "Server=np:\\$realName\pipe\tbs_none;Integrated Security=True" } } }
		$script:FunctionResults = @{ LaneNumToMachineName = @{ '902' = $realName; '903' = 'tbsst-off.invalid' }; ConnectionString = $master; DBSERVER = '.' }
		$script:LaneProtocols = @{ }
		$oldAgain = {
			$null = Set-Prefix 'POS001'
			$null = Query $master "ALTER LOGIN [$realName\$user] WITH NAME = [POS001\$user]"
			$null = Set-Prefix $realPrefix
			$env:COMPUTERNAME = $realName
		}
		$isOld = { [int](Query $master "SELECT COUNT(*) FROM sys.server_principals WHERE name = N'POS001\$user'") -eq 1 }
		& $oldAgain
		Rename_SQL_Users_To_Machine_Name -Target 'Lanes' -StoreNumber '001'
		Check 'menu tool, lanes: asks with the list' ([TestQuestion]::Asked -like "*Lane 902 ($realName)*through a task on the lane*login POS001\$user -> *") ([TestQuestion]::Asked)
		Check 'menu tool, lanes: No changes nothing' (& $isOld) ''
		Check 'menu tool, lanes: the lane that is off is named' (@($script:logged | Where-Object { $_ -like '*Lane 903*not reachable*nothing changed*' }).Count -eq 1) ($script:logged -join ' | ')
		[TestQuestion]::Answer = 'Yes'
		Rename_SQL_Users_To_Machine_Name -Target 'Lanes' -StoreNumber '001'
		Check 'menu tool, lanes: Yes renames' (-not (& $isOld) -and @($script:logged | Where-Object { $_ -like "?green?*Lane 902*login POS001\$user -> *" }).Count -eq 1) ($script:logged -join ' | ')
		& $oldAgain
		$script:logged = @()
		Rename_SQL_Users_To_Machine_Name -Target 'Server'
		Check 'menu tool, server: Yes renames' (-not (& $isOld)) ($script:logged -join ' | ')
		[TestQuestion]::Asked = ''; $script:logged = @()
		Rename_SQL_Users_To_Machine_Name -Target 'Server'
		Check 'menu tool, server: nothing left, no question' (-not [TestQuestion]::Asked -and @($script:logged | Where-Object { $_ -like '*already match*' }).Count -eq 1) ($script:logged -join ' | ')

		# The background loop: a lane on the File protocol gets its 4:15 task from the helper process
		$script:logged = @()
		$script:SetupFiles = Join-Path $env:TEMP "tbs-setup-$tag"
		$null = New-Item -ItemType Directory -Path $script:SetupFiles -Force
		Start_Lane_Protocol_Jobs -LaneNumToMachineName @{ '902' = $realName } -SqlModuleName ''
		$until = (Get-Date).AddSeconds(45)
		while ((Get-Date) -lt $until -and -not $script:logged.Count) { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 100 }
		$script:LaneProtocolStop = $true
		$script:protocolTimer.Stop()
		Check 'File lane: the 4:15 task is scheduled by the background check' (@($script:logged | Where-Object { $_ -like '?green?*Lane 902*SQL protocol enable scheduled for*' }).Count -eq 1) ($script:logged -join ' | ')
		$ErrorActionPreference = 'Continue'
		$xml = (& schtasks.exe /Query /TN 'Enable_SQL_Protocols_Lane_902' /XML 2>&1 | Out-String)
		$null = & schtasks.exe /Delete /TN 'Enable_SQL_Protocols_Lane_902' /F 2>&1
		$ErrorActionPreference = 'Stop'
		Check 'File lane: daily at 04:15 as SYSTEM' ($xml -match 'T04:15:00' -and $xml -match 'S-1-5-18' -and $xml -match 'ScheduleByDay') $xml
		Remove-Item -LiteralPath $script:SetupFiles -Recurse -Force -ErrorAction SilentlyContinue

		# Stored server name. LocalDB always reports its real name in @@SERVERNAME, so that one value is
		# given here; the statements that change it run for real
		$null = Query $master "EXEC sp_addserver @server = N'POS001', @local = 'local'"
		$asOldName = [scriptblock]::Create($RenameSqlWindowsLogins.ToString().Replace('@@SERVERNAME, ISNULL', "N'POS001', ISNULL"))
		$r = & $asOldName @($master) $realName $false
		Show $r
		$localEntry = [string](Query $master 'SELECT name FROM sys.servers WHERE server_id = 0')
		Check 'stored server name replaced' (@($r.Changes | Where-Object { $_ -like 'SQL server name POS001 -> *' }).Count -eq 1 -and $localEntry -eq [string](Query $master "SELECT CONVERT(nvarchar(256), SERVERPROPERTY('ServerName'))")) "$localEntry / $(@($r.Errors) -join ' | ')"
		$r = & $asOldName @($master) $realName $false
		Check 'before the SQL restart: a repeat run is quiet' (@($r.Changes).Count -eq 0 -and @($r.Errors).Count -eq 0 -and @($r.Notes | Where-Object { $_ -like '*next SQL restart*' }).Count -eq 1) (@($r.Errors) -join ' | ')
	}
}
catch { Check 'test ran to its end' $false ($_.Exception.Message + ' @ ' + $_.InvocationInfo.ScriptLineNumber) }
finally
{
	$ErrorActionPreference = 'Continue'
	$env:COMPUTERNAME = $realName
	if ($realPrefix) { $null = [AccountPrefix]::Set($realPrefix) }
	foreach ($u in @(& net.exe user) -join ' ' -split '\s+' | Where-Object { $_ -like "*$tag" }) { Remove-User $u }
	if ($LaneTask)
	{
		$null = & net.exe share Storeman /delete /y 2>&1
		if ($regInstances) { Remove-ItemProperty -Path $regInstances -Name 'TBSLANE' -ErrorAction SilentlyContinue }
		if ($regAlias) { Remove-ItemProperty -Path $regAlias -Name '.\TBSLANE' -ErrorAction SilentlyContinue }
		if ($localDb)
		{
			$null = & $localDb.FullName stop TbsLane -k 2>&1
			$null = & $localDb.FullName delete TbsLane 2>&1
		}
	}
}

Write-Host ''
Write-Host "Passed: $pass  Failed: $fail" -ForegroundColor $(if ($fail) { 'Red' } else { 'Green' })
if ($fail) { exit 1 }
exit 0
