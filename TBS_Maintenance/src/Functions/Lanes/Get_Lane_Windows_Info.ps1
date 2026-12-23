# ===================================================================================================
#                                FUNCTION: Get_Lane_Windows_Info
# ---------------------------------------------------------------------------------------------------
# Description:
#   Tells which kind of Windows a lane runs, as far as scheduling a task on it is concerned.
#   Lanes older than Windows Vista (XP Embedded, POSReady 2009, Server 2003: version 5.x) need the
#   old task format and may have no PowerShell, or only 1.0 / 2.0.
#   Reads the version of kernel32.dll over the admin share, then the remote registry. A lane that
#   does not answer on TCP 445 within 1.5 s is reported Reachable = $false right away.
#
# Parameters:
#   - MachineName [string]: lane machine name (required)
#
# Returns:
#   [pscustomobject] Reachable   the lane answers on the file sharing port
#                    NtMajor     Windows version, major part (5 = XP / 2003, 6 = Vista - 8.1, 10; 0 = unknown)
#                    OldWindows  $true when it is known to be older than Vista
#                    PowerShell  only looked up for OldWindows: 'None', '1.0', '2.0', ... or '' (unknown)
#
# Notes:
#   - Self-contained: it is also shipped into helper processes and background jobs.
# ===================================================================================================

function Get_Lane_Windows_Info
{
	param (
		[Parameter(Mandatory = $true)]
		[string]$MachineName
	)

	$info = [pscustomobject]@{ Reachable = $false; NtMajor = 0; OldWindows = $false; PowerShell = '' }

	$tcp = New-Object System.Net.Sockets.TcpClient
	try
	{
		$pending = $tcp.BeginConnect($MachineName, 445, $null, $null)
		if ($pending.AsyncWaitHandle.WaitOne(1500)) { $tcp.EndConnect($pending); $info.Reachable = $true }
	}
	catch { }
	finally { $tcp.Close() }
	if (-not $info.Reachable) { return $info }

	$system32 = "\\$MachineName\admin$\System32"
	$haveShare = $false
	try
	{
		$haveShare = Test-Path -LiteralPath "$system32\kernel32.dll" -ErrorAction Stop
		if ($haveShare) { $info.NtMajor = [System.Diagnostics.FileVersionInfo]::GetVersionInfo("$system32\kernel32.dll").FileMajorPart }
	}
	catch { $haveShare = $false }

	# Newer lanes need nothing else
	if ($info.NtMajor -ge 6) { return $info }

	$hklm = $null
	try
	{
		$hklm = [Microsoft.Win32.RegistryKey]::OpenRemoteBaseKey('LocalMachine', $MachineName)
		if ($info.NtMajor -eq 0)
		{
			$k = $hklm.OpenSubKey('SOFTWARE\Microsoft\Windows NT\CurrentVersion')
			if ($k)
			{
				$parts = ([string]$k.GetValue('CurrentVersion', '')).Split('.')
				if ($parts[0] -match '^\d+$') { $info.NtMajor = [int]$parts[0] }
				$k.Close()
			}
		}
		$k = $hklm.OpenSubKey('SOFTWARE\Microsoft\PowerShell\1\PowerShellEngine')
		if ($k)
		{
			$info.PowerShell = [string]$k.GetValue('PowerShellVersion', '')
			$k.Close()
		}
	}
	catch { }
	finally { if ($hklm) { $hklm.Close() } }

	$info.OldWindows = ($info.NtMajor -gt 0 -and $info.NtMajor -lt 6)
	if ($info.OldWindows -and $haveShare)
	{
		try { if (-not (Test-Path -LiteralPath "$system32\WindowsPowerShell\v1.0\powershell.exe" -ErrorAction Stop)) { $info.PowerShell = 'None' } }
		catch { }
	}
	return $info
}
