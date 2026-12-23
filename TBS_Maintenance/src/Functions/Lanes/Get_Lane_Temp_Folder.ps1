# ===================================================================================================
#                                FUNCTION: Get_Lane_Temp_Folder
# ---------------------------------------------------------------------------------------------------
# Description:
#   Finds the lane's Storeman\Temp folder: the network path this server writes to and the local path
#   the same folder has on the lane (a task on the lane needs the local one).
#     - Through \\lane\Storeman: a marker file written there is looked for on the c$ / d$ / e$ / f$
#       admin shares, which tells the drive.
#     - Without that share: the admin share of the drive that holds Storeman. Storeman itself is
#       never created, only its Temp subfolder.
#
# Parameters:
#   - MachineName [string]: lane machine name (required)
#
# Returns:
#   [pscustomobject] Share (network path), Local (path on the lane), Note ('' or a remark for the log);
#   $null when no Storeman\Temp folder can be written.
#
# Notes:
#   - Self-contained: it is also shipped into helper processes.
# ===================================================================================================

function Get_Lane_Temp_Folder
{
	param (
		[Parameter(Mandatory = $true)]
		[string]$MachineName
	)

	$marker = '_tbs_probe_{0}.tmp' -f [guid]::NewGuid().ToString('N')
	try
	{
		if (Test-Path -LiteralPath "\\$MachineName\Storeman")
		{
			$temp = "\\$MachineName\Storeman\Temp"
			if (-not (Test-Path -LiteralPath $temp)) { $null = New-Item -Path $temp -ItemType Directory -Force -ErrorAction Stop }
			Set-Content -LiteralPath (Join-Path $temp $marker) -Value 'probe' -Encoding ASCII -Force -ErrorAction Stop
			$local = $null
			foreach ($d in @('C', 'D', 'E', 'F'))
			{
				if (Test-Path -LiteralPath "\\$MachineName\$d`$\Storeman\Temp\$marker") { $local = "${d}:\Storeman\Temp"; break }
			}
			Remove-Item -LiteralPath (Join-Path $temp $marker) -Force -ErrorAction SilentlyContinue
			if ($local) { return [pscustomobject]@{ Share = $temp; Local = $local; Note = '' } }
			return [pscustomobject]@{ Share = $temp; Local = 'C:\Storeman\Temp'; Note = ' (admin shares not reachable - assumed Storeman is on C:)' }
		}
	}
	catch { }

	foreach ($d in @('C', 'D', 'E', 'F'))
	{
		$root = "\\$MachineName\$d`$\Storeman"
		try
		{
			if (-not (Test-Path -LiteralPath $root)) { continue }
			$temp = "$root\Temp"
			if (-not (Test-Path -LiteralPath $temp)) { $null = New-Item -Path $temp -ItemType Directory -Force -ErrorAction Stop }
			$probe = Join-Path $temp $marker
			Set-Content -LiteralPath $probe -Value 'probe' -Encoding ASCII -Force -ErrorAction Stop
			Remove-Item -LiteralPath $probe -Force -ErrorAction SilentlyContinue
			return [pscustomobject]@{ Share = $temp; Local = "${d}:\Storeman\Temp"; Note = '' }
		}
		catch { }
	}
	return $null
}
