# ===================================================================================================
#                                FUNCTION: New_Lane_System_Task
# ---------------------------------------------------------------------------------------------------
# Description:
#   Creates (or replaces) a scheduled task on a lane that runs as the lane's SYSTEM account, whatever
#   Windows the lane and this server run. The one place for every remote "schtasks /Create /S".
#
#   A lane older than Windows Vista (XP Embedded, POSReady 2009) only understands the old task format.
#   Without /V1 its Task Scheduler answers "Unable to establish existence of the account specified"
#   for SYSTEM, or takes a task it never runs (Microsoft KB 2027483). So: a lane known to be old gets
#   /V1; any other lane gets a normal task and, when that is refused, the full account name and /V1.
#
# Parameters:
#   - MachineName [string]: lane machine name (required)
#   - TaskName    [string]: task name (required)
#   - TaskRun     [string]: the /TR command; quote paths as \"path\" (required)
#   - Schedule    [string[]]: schedule arguments, e.g. @('/SC', 'DAILY', '/ST', '04:15') (required)
#   - OldWindows  [bool]: the lane is known to be older than Vista (Get_Lane_Windows_Info)
#
# Returns:
#   [pscustomobject] Ok         task created
#                    OldFormat  created with /V1
#                    Message    schtasks' own answer to the first try when it failed ('' when Ok)
#
# Notes:
#   - Self-contained: it is also shipped into helper processes and background jobs.
#   - /RL is left out with /V1: run levels do not exist before Vista.
# ===================================================================================================

function New_Lane_System_Task
{
	param (
		[Parameter(Mandatory = $true)]
		[string]$MachineName,
		[Parameter(Mandatory = $true)]
		[string]$TaskName,
		[Parameter(Mandatory = $true)]
		[string]$TaskRun,
		[Parameter(Mandatory = $true)]
		[string[]]$Schedule,
		[bool]$OldWindows = $false
	)

	# schtasks writes errors to stderr: with Stop, 2>&1 would throw instead of returning them
	$ErrorActionPreference = 'Continue'

	$oldFormat = @(
		[pscustomobject]@{ OldFormat = $true; Extra = @('/RU', 'SYSTEM', '/V1') },
		[pscustomobject]@{ OldFormat = $true; Extra = @('/RU', 'NT AUTHORITY\SYSTEM', '/V1') }
	)
	$attempts = $oldFormat
	if (-not $OldWindows)
	{
		$attempts = @(
			[pscustomobject]@{ OldFormat = $false; Extra = @('/RU', 'SYSTEM', '/RL', 'HIGHEST') },
			[pscustomobject]@{ OldFormat = $false; Extra = @('/RU', 'NT AUTHORITY\SYSTEM', '/RL', 'HIGHEST') }
		) + $oldFormat
	}

	$firstMessage = ''
	foreach ($a in $attempts)
	{
		$createArgs = @('/Create', '/S', $MachineName, '/TN', $TaskName, '/TR', $TaskRun) + $Schedule + $a.Extra + @('/F')
		$started = Get-Date
		$output = & schtasks.exe @createArgs 2>&1
		$code = $LASTEXITCODE
		if ($code -eq 0) { return [pscustomobject]@{ Ok = $true; OldFormat = $a.OldFormat; Message = '' } }
		if (-not $firstMessage)
		{
			# [string] of an error record is schtasks' plain text, without the PowerShell error decoration
			$firstMessage = (@($output | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ -and $_ -notlike 'System.Management.Automation.*' }) -join ' ')
			if (-not $firstMessage) { $firstMessage = "schtasks exit code $code" }
		}
		# A lane that does not answer times out slowly: the other forms would only repeat the wait
		if (((Get-Date) - $started).TotalSeconds -gt 10) { break }
	}
	return [pscustomobject]@{ Ok = $false; OldFormat = $false; Message = $firstMessage }
}
