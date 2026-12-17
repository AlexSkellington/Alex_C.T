# ===================================================================================================
# FUNCTION: New_Tax_Hidden_Launcher
# Write the windowless, synchronous Windows Script Host launcher in the protected job folder.
# Returns its path; the process exit code is propagated to Task Scheduler.
# ===================================================================================================

function New_Tax_Hidden_Launcher
{
	param ([string]$Root)
	$ErrorActionPreference = 'Stop'
	$launcherPath = Join-Path $Root 'Tax_Deployment_Hidden.vbs'
	$launcher = @'
Option Explicit
Dim shell, command, exitCode
If WScript.Arguments.Count <> 2 Then WScript.Quit 87
Set shell = CreateObject("WScript.Shell")
command = Chr(34) & WScript.Arguments(0) & Chr(34) & " -NoProfile -NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File " & Chr(34) & WScript.Arguments(1) & Chr(34)
exitCode = shell.Run(command, 0, True)
WScript.Quit exitCode
'@
	$launcherStage = $launcherPath + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
	$launcherSwap = $launcherStage + '.bak'
	try
	{
		[System.IO.File]::WriteAllText($launcherStage, $launcher, [System.Text.Encoding]::ASCII)
		if ([System.IO.File]::Exists($launcherPath)) { [System.IO.File]::Replace($launcherStage, $launcherPath, $launcherSwap) }
		else { [System.IO.File]::Move($launcherStage, $launcherPath) }
	}
	finally
	{
		foreach ($file in @($launcherStage,$launcherSwap)) { if ([System.IO.File]::Exists($file)) { [System.IO.File]::Delete($file) } }
	}
	return $launcherPath
}
