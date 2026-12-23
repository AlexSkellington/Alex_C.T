# ---------------------------------------------------------------------------------------------------
# Lane SQL login rename - the script a one-time SYSTEM task runs on a lane whose SQL this server
#   cannot reach (SQL File protocol). Embedded at build time into Invoke_SQL_Login_Rename, after the
#   param() line ([switch]$Apply) and Sql_Login_Rename.ps1 ($RenameSqlWindowsLogins).
#   Runs the rename against every SQL instance of the lane over a local connection, writes
#   <script name>.result.txt next to itself for the server to read, then deletes its task (named
#   like the script) and itself. Without -Apply it only reports what would change.
#   PowerShell 2.0 / .NET 2.0 only (POSReady 2009 lanes).
#
#   Result file: one line per entry, C|<change>  N|<note>  E|<error>, last line END.
# ---------------------------------------------------------------------------------------------------
$ErrorActionPreference = 'Continue'
$ScriptPath = $MyInvocation.MyCommand.Path	# $PSCommandPath is empty before PowerShell 3.0
$TaskName = [System.IO.Path]::GetFileNameWithoutExtension($ScriptPath)
$ResultPath = [System.IO.Path]::ChangeExtension($ScriptPath, '.result.txt')
$lines = New-Object System.Collections.Generic.List[string]

try
{
	$instances = @{ }
	foreach ($root in @('SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL', 'SOFTWARE\Wow6432Node\Microsoft\Microsoft SQL Server\Instance Names\SQL'))
	{
		$k = [Microsoft.Win32.Registry]::LocalMachine.OpenSubKey($root)
		if ($k)
		{
			foreach ($n in $k.GetValueNames()) { $instances[$n] = $true }
			$k.Close()
		}
	}
	if ($instances.Count -eq 0) { $lines.Add('E|no SQL Server instance found on the lane') }
	foreach ($name in $instances.Keys)
	{
		$server = '.'
		if ($name -ne 'MSSQLSERVER') { $server = ".\$name" }
		$options = ';Database=master;Integrated Security=True;Connect Timeout=10;Application Name=TBS_Maintenance_Script'
		$r = & $RenameSqlWindowsLogins @(("Server=lpc:$server" + $options), ("Server=$server" + $options)) $env:COMPUTERNAME (-not $Apply)
		$tag = ''
		if ($instances.Count -gt 1) { $tag = "$name - " }
		foreach ($t in $r.Changes) { $lines.Add("C|$tag$t") }
		foreach ($t in $r.Notes) { $lines.Add("N|$tag$t") }
		foreach ($t in $r.Errors) { $lines.Add("E|$tag$t") }
	}
}
catch { $lines.Add('E|' + $_.Exception.Message) }
$lines.Add('END')

try { [System.IO.File]::WriteAllLines($ResultPath, $lines.ToArray()) }
catch { }
try { $null = & schtasks.exe /Delete /TN $TaskName /F }
catch { }
try { Remove-Item -LiteralPath $ScriptPath -Force -ErrorAction Stop }
catch { }
