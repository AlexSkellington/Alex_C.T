# ===================================================================================================
#                              FUNCTION: Invoke_Tax_Deployment_Job
# ---------------------------------------------------------------------------------------------------
# Description:
#   Unattended tax job worker. Uses the same SQL client conventions as Pump_Tables. It journals
#   each target's original values before any write, updates only selected fields in a serializable
#   transaction, regenerates each master load file, and checks for intervening edits. Offline SQL
#   targets remain pending. No unverified SMS file-only fallback is sent for timed tax changes.
# ===================================================================================================

function Invoke_Tax_Deployment_Job
{
	param (
		[Parameter(Mandatory = $true)]
		[string]$Root
	)
	$ErrorActionPreference = 'Stop'
	$allowed = @('F3061', 'F3062', 'F3063', 'F3064', 'F3065', 'F3066', 'F3067', 'F3068', 'F3069', 'F3070')
	$lock = $null
	$log = {
		param ([string]$Message)
		Add-Content -LiteralPath (Join-Path $Root 'Tax_Deployment.log') -Value ((Get-Date).ToString('o') + ' ' + $Message) -Encoding UTF8
	}
	$convert = {
		param ($Value, [type]$Type)
		if ($null -eq $Value -or ([string]$Value).Length -eq 0) { return $null }
		if ($Type -eq [bool])
		{
			if ([string]$Value -eq '1') { return $true }
			if ([string]$Value -eq '0') { return $false }
			throw 'Boolean fields accept 0, 1 or blank only.'
		}
		if ($Type -notin @([string], [decimal], [double], [single], [byte], [int16], [int32], [int64])) { throw 'Unsupported editable SQL column type.' }
		return [Convert]::ChangeType([string]$Value, $Type, [System.Globalization.CultureInfo]::InvariantCulture)
	}
	try
	{
		$lock = [System.IO.File]::Open((Join-Path $Root 'queue.lock'), 'OpenOrCreate', 'ReadWrite', 'None')
	}
	catch [System.IO.IOException] { return }
	try
	{
		foreach ($jobFile in @(Get-ChildItem -LiteralPath (Join-Path $Root 'Jobs') -Filter '*.xml' -File | Sort-Object Name))
		{
			$plan = Import-Clixml -LiteralPath $jobFile.FullName
			if ($plan.Status -ne 'Pending') { continue }
			$phase = Get_Tax_Deployment_Phase -Plan $plan
			if ($phase -eq 'Wait') { continue }

			# A single active plan is supported. Masters must succeed before their lanes.
			foreach ($target in @($plan.Targets | Sort-Object @{ Expression = { if ($_.LoadPath) { 0 } else { 1 } } }))
			{
				$phase = Get_Tax_Deployment_Phase -Plan $plan
				if ($target.State -in @('Done', 'Skipped', 'Conflict')) { continue }
				if ($phase -eq 'Activate' -and $target.State -eq 'Activated') { continue }
				if ($phase -eq 'Original' -and $target.State -eq 'Pending')
				{
					# A target never touched by activation has nothing to restore.
					$target.State = 'Skipped'
					Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
					continue
				}
				if (-not $target.LoadPath)
				{
					$master = @($plan.Targets | Where-Object { $_.LoadPath -and $_.Store -eq $target.Store })
					if ($master.Count -ne 1) { throw 'A lane must have exactly one selected master.' }
					$required = if ($phase -eq 'Activate' -and $plan.EndUtc) { 'Activated' } else { 'Done' }
					if ($master[0].State -ne $required) { continue }
				}

				$conn = $null
				$tx = $null
				$stage = $null
				$swap = $null
				$fileBackup = $null
				$fileChanged = $false
				$committed = $false
				$conflict = $false
				try
				{
					# Recheck remote store identity at execution, including scheduled restoration.
					if ($target.PSObject.Properties['IdentityPath'] -and $target.IdentityPath)
					{
						$identity = @{}
						foreach ($line in [System.IO.File]::ReadAllLines($target.IdentityPath))
						{
							if ($line -match '^\s*(STORE|TER|DBNAME|DBSERVER)\s*=\s*(.*?)\s*
					$builder = New-Object System.Data.SqlClient.SqlConnectionStringBuilder($target.ConnectionString)
					if (-not $builder.IntegratedSecurity -or $builder.Password -or -not $builder.InitialCatalog -or -not $builder.DataSource) { throw 'Only explicit Windows-authenticated SQL targets are supported.' }
					$builder.PSBase.ConnectTimeout = 5
					$conn = New-Object System.Data.SqlClient.SqlConnection($builder.ConnectionString)
					$conn.Open()
					$tx = $conn.BeginTransaction([System.Data.IsolationLevel]::Serializable)
					$data = Get_Tax_Deployment_Data -Connection $conn -Transaction $tx
					$index = @{}
					foreach ($row in $data.Rows) { $index[[string]$row.F3060] = $row }

					# Save a full per-attempt SQL snapshot and master file BEFORE any mutation.
					$backupRoot = Join-Path (Join-Path $Root 'Backups') ([string]$plan.Id)
					$backupRoot = Join-Path $backupRoot ($target.Name -replace '[^A-Za-z0-9_-]', '_')
					$null = New-Item -Path $backupRoot -ItemType Directory -Force
					$attempt = Join-Path $backupRoot ([guid]::NewGuid().ToString('N'))
					$null = New-Item -Path $attempt -ItemType Directory
					Export-Clixml -InputObject $data.Rows -LiteralPath (Join-Path $attempt 'TAX_DET.xml') -Depth 6
					$template = $null
					if ($target.LoadPath)
					{
						if (-not [System.IO.File]::Exists($target.LoadPath)) { throw 'Master Tax_Det_Load.sql is missing.' }
						$fileBackup = Join-Path $attempt 'Tax_Det_Load.sql'
						[System.IO.File]::Copy($target.LoadPath, $fileBackup, $false)
						$template = [System.IO.File]::ReadAllText($fileBackup, [System.Text.Encoding]::GetEncoding(1252))
						# Validate the native format before touching SQL.
						$null = ConvertTo_Tax_Det_Load -Rows $data.Rows -Template $template
					}

					if ($target.State -eq 'Pending')
					{
						$snapshot = @()
						foreach ($change in $plan.Changes)
						{
							$field = [string]$change.Field
							$key = [string]$change.Id
							if ($field -notin $allowed -or -not $index.ContainsKey($key)) { throw "Missing tax ID or unsupported field: $key / $field." }
							$before = $index[$key].$field
							$after = & $convert $change.Value $data.Types[$field]
							$later = if ($plan.RestoreMode -eq 'Custom') { & $convert $change.Later $data.Types[$field] } else { $before }
							# Local preview changes must not silently overwrite a subsequent manual edit.
							if ($target.IsSource -and -not [object]::Equals($before, (& $convert $change.Expected $data.Types[$field])))
							{
								$conflict = $true
								throw "Tax $key / $field changed since the preview."
							}
							$snapshot += [pscustomobject]@{ Id = $key; Field = $field; Before = $before; After = $after; Later = $later }
						}
						$target.Original = $snapshot
						$target.State = 'Captured'
						Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
					}

					# Validate every changed field before issuing any UPDATE. The captured state allows
					# safe replay after a crash; an already activated target must match its activation.
					foreach ($entry in $target.Original)
					{
						$field = [string]$entry.Field
						$key = [string]$entry.Id
						if ($field -notin $allowed -or -not $index.ContainsKey($key)) { throw 'Saved tax field or key no longer exists.' }
						$current = $index[$key].$field
						$desired = if ($phase -eq 'Activate') { $entry.After } elseif ($phase -eq 'Original') { $entry.Before } else { $entry.Later }
						$expected = if ($target.State -eq 'Activated') { $entry.After } else { $entry.Before }
						$matchesExpected = [object]::Equals($current, $expected) -or [object]::Equals($current, $desired)
						if ($target.State -eq 'Captured' -and $phase -ne 'Activate') { $matchesExpected = $matchesExpected -or [object]::Equals($current, $entry.After) }
						if (-not $matchesExpected)
						{
							$conflict = $true
							throw "Concurrent edit detected for tax $key / $field; no automatic overwrite."
						}
					}
					# Never begin an obsolete activation after its follow-up became effective.
					if ((Get_Tax_Deployment_Phase -Plan $plan) -ne $phase) { throw 'Effective phase changed during preparation; retrying next pass.' }

					foreach ($entry in $target.Original)
					{
						$field = [string]$entry.Field
						$key = [string]$entry.Id
						$desired = if ($phase -eq 'Activate') { $entry.After } elseif ($phase -eq 'Original') { $entry.Before } else { $entry.Later }
						if ([object]::Equals($index[$key].$field, $desired)) { continue }
						$cmd = $conn.CreateCommand()
						try
						{
							$cmd.Transaction = $tx
							$cmd.CommandTimeout = 30
							$cmd.CommandText = 'UPDATE dbo.TAX_DET SET [' + $field + ']=@value,F253=GETDATE() WHERE F3060=@id'
							$null = $cmd.Parameters.AddWithValue('@id', $index[$key].F3060)
							$null = $cmd.Parameters.AddWithValue('@value', $(if ($null -eq $desired) { [DBNull]::Value } else { $desired }))
							if ($cmd.ExecuteNonQuery() -ne 1) { throw 'Tax update did not affect exactly one row.' }
						}
						finally { $cmd.Dispose() }
					}
					$verified = Get_Tax_Deployment_Data -Connection $conn -Transaction $tx
					$afterIndex = @{}
					foreach ($row in $verified.Rows) { $afterIndex[[string]$row.F3060] = $row }
					foreach ($entry in $target.Original)
					{
						$desired = if ($phase -eq 'Activate') { $entry.After } elseif ($phase -eq 'Original') { $entry.Before } else { $entry.Later }
						if (-not [object]::Equals($afterIndex[[string]$entry.Id].($entry.Field), $desired)) { throw 'SQL verification failed (possible conversion or rounding).' }
					}
					if ((Get_Tax_Deployment_Phase -Plan $plan) -ne $phase) { throw 'Effective phase changed before commit; rolling back.' }

					if ($target.LoadPath)
					{
						$content = ConvertTo_Tax_Det_Load -Rows $verified.Rows -Template $template
						$stage = $target.LoadPath + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
						$swap = $stage + '.bak'
						Write_Sms_File -Path $stage -Content $content
						[System.IO.File]::SetAttributes($target.LoadPath, [System.IO.FileAttributes]::Normal)
						[System.IO.File]::Replace($stage, $target.LoadPath, $swap)
						$fileChanged = $true
						[System.IO.File]::SetAttributes($target.LoadPath, [System.IO.FileAttributes]::Normal)
					}
					$tx.Commit()
					$committed = $true
					$target.State = if ($phase -eq 'Activate' -and $plan.EndUtc) { 'Activated' } else { 'Done' }
					$target.LastError = ''
					Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
					& $log ($plan.Id + ' ' + $target.Name + ' ' + $phase + ': SQL verified and committed.')
				}
				catch
				{
					$message = $_.Exception.Message
					if (-not $committed)
					{
						if ($tx) { try { $tx.Rollback() } catch { } }
						if ($fileChanged -and $fileBackup)
						{
							try
							{
								[System.IO.File]::SetAttributes($target.LoadPath, [System.IO.FileAttributes]::Normal)
								[System.IO.File]::Copy($fileBackup, $target.LoadPath, $true)
							}
							catch { $message += ' MASTER FILE RECOVERY FAILED: ' + $_.Exception.Message; $conflict = $true }
						}
					}
					$target.LastError = $message
					if ($conflict) { $target.State = 'Conflict' }
					Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
					& $log ($plan.Id + ' ' + $target.Name + ': ' + $message)
				}
				finally
				{
					if ($tx) { $tx.Dispose() }
					if ($conn) { $conn.Dispose() }
					foreach ($temp in @($stage, $swap))
					{
						if ($temp -and [System.IO.File]::Exists($temp)) { try { [System.IO.File]::Delete($temp) } catch { } }
					}
				}
			}

			# A conflict must not prevent other activated targets from being restored on time.
			$finalPhase = Get_Tax_Deployment_Phase -Plan $plan
			if (-not $plan.EndUtc -or $finalPhase -ne 'Activate')
			{
				# Lanes blocked by a permanently conflicting master require manual attention.
				foreach ($target in @($plan.Targets | Where-Object { -not $_.LoadPath -and $_.State -notin @('Done', 'Skipped', 'Conflict') }))
				{
					$master = @($plan.Targets | Where-Object { $_.LoadPath -and $_.Store -eq $target.Store })
					if ($master.Count -eq 1 -and $master[0].State -in @('Conflict', 'Skipped'))
					{
						$target.State = 'Conflict'
						$target.LastError = 'Master did not reach the required phase; lane requires review.'
					}
				}
				$unfinished = @($plan.Targets | Where-Object { $_.State -notin @('Done', 'Skipped', 'Conflict') })
				if ($unfinished.Count -eq 0)
				{
					$plan.Status = if (@($plan.Targets | Where-Object { $_.State -eq 'Conflict' }).Count) { 'Attention' } else { 'Completed' }
				}
			}
			Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
			break
		}
	}
	finally { $lock.Dispose() }
}
)
							{
								$key = $Matches[1].ToUpperInvariant()
								if ($identity.ContainsKey($key)) { throw 'Duplicate remote identity field.' }
								$identity[$key] = $Matches[2]
							}
						}
						if ($identity['STORE'] -notmatch '^\d{1,4}
					$builder = New-Object System.Data.SqlClient.SqlConnectionStringBuilder($target.ConnectionString)
					if (-not $builder.IntegratedSecurity -or $builder.Password -or -not $builder.InitialCatalog -or -not $builder.DataSource) { throw 'Only explicit Windows-authenticated SQL targets are supported.' }
					$builder.PSBase.ConnectTimeout = 5
					$conn = New-Object System.Data.SqlClient.SqlConnection($builder.ConnectionString)
					$conn.Open()
					$tx = $conn.BeginTransaction([System.Data.IsolationLevel]::Serializable)
					$data = Get_Tax_Deployment_Data -Connection $conn -Transaction $tx
					$index = @{}
					foreach ($row in $data.Rows) { $index[[string]$row.F3060] = $row }

					# Save a full per-attempt SQL snapshot and master file BEFORE any mutation.
					$backupRoot = Join-Path (Join-Path $Root 'Backups') ([string]$plan.Id)
					$backupRoot = Join-Path $backupRoot ($target.Name -replace '[^A-Za-z0-9_-]', '_')
					$null = New-Item -Path $backupRoot -ItemType Directory -Force
					$attempt = Join-Path $backupRoot ([guid]::NewGuid().ToString('N'))
					$null = New-Item -Path $attempt -ItemType Directory
					Export-Clixml -InputObject $data.Rows -LiteralPath (Join-Path $attempt 'TAX_DET.xml') -Depth 6
					$template = $null
					if ($target.LoadPath)
					{
						if (-not [System.IO.File]::Exists($target.LoadPath)) { throw 'Master Tax_Det_Load.sql is missing.' }
						$fileBackup = Join-Path $attempt 'Tax_Det_Load.sql'
						[System.IO.File]::Copy($target.LoadPath, $fileBackup, $false)
						$template = [System.IO.File]::ReadAllText($fileBackup, [System.Text.Encoding]::GetEncoding(1252))
						# Validate the native format before touching SQL.
						$null = ConvertTo_Tax_Det_Load -Rows $data.Rows -Template $template
					}

					if ($target.State -eq 'Pending')
					{
						$snapshot = @()
						foreach ($change in $plan.Changes)
						{
							$field = [string]$change.Field
							$key = [string]$change.Id
							if ($field -notin $allowed -or -not $index.ContainsKey($key)) { throw "Missing tax ID or unsupported field: $key / $field." }
							$before = $index[$key].$field
							$after = & $convert $change.Value $data.Types[$field]
							$later = if ($plan.RestoreMode -eq 'Custom') { & $convert $change.Later $data.Types[$field] } else { $before }
							# Local preview changes must not silently overwrite a subsequent manual edit.
							if ($target.IsSource -and -not [object]::Equals($before, (& $convert $change.Expected $data.Types[$field])))
							{
								$conflict = $true
								throw "Tax $key / $field changed since the preview."
							}
							$snapshot += [pscustomobject]@{ Id = $key; Field = $field; Before = $before; After = $after; Later = $later }
						}
						$target.Original = $snapshot
						$target.State = 'Captured'
						Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
					}

					# Validate every changed field before issuing any UPDATE. The captured state allows
					# safe replay after a crash; an already activated target must match its activation.
					foreach ($entry in $target.Original)
					{
						$field = [string]$entry.Field
						$key = [string]$entry.Id
						if ($field -notin $allowed -or -not $index.ContainsKey($key)) { throw 'Saved tax field or key no longer exists.' }
						$current = $index[$key].$field
						$desired = if ($phase -eq 'Activate') { $entry.After } elseif ($phase -eq 'Original') { $entry.Before } else { $entry.Later }
						$expected = if ($target.State -eq 'Activated') { $entry.After } else { $entry.Before }
						$matchesExpected = [object]::Equals($current, $expected) -or [object]::Equals($current, $desired)
						if ($target.State -eq 'Captured' -and $phase -ne 'Activate') { $matchesExpected = $matchesExpected -or [object]::Equals($current, $entry.After) }
						if (-not $matchesExpected)
						{
							$conflict = $true
							throw "Concurrent edit detected for tax $key / $field; no automatic overwrite."
						}
					}
					# Never begin an obsolete activation after its follow-up became effective.
					if ((Get_Tax_Deployment_Phase -Plan $plan) -ne $phase) { throw 'Effective phase changed during preparation; retrying next pass.' }

					foreach ($entry in $target.Original)
					{
						$field = [string]$entry.Field
						$key = [string]$entry.Id
						$desired = if ($phase -eq 'Activate') { $entry.After } elseif ($phase -eq 'Original') { $entry.Before } else { $entry.Later }
						if ([object]::Equals($index[$key].$field, $desired)) { continue }
						$cmd = $conn.CreateCommand()
						try
						{
							$cmd.Transaction = $tx
							$cmd.CommandTimeout = 30
							$cmd.CommandText = 'UPDATE dbo.TAX_DET SET [' + $field + ']=@value,F253=GETDATE() WHERE F3060=@id'
							$null = $cmd.Parameters.AddWithValue('@id', $index[$key].F3060)
							$null = $cmd.Parameters.AddWithValue('@value', $(if ($null -eq $desired) { [DBNull]::Value } else { $desired }))
							if ($cmd.ExecuteNonQuery() -ne 1) { throw 'Tax update did not affect exactly one row.' }
						}
						finally { $cmd.Dispose() }
					}
					$verified = Get_Tax_Deployment_Data -Connection $conn -Transaction $tx
					$afterIndex = @{}
					foreach ($row in $verified.Rows) { $afterIndex[[string]$row.F3060] = $row }
					foreach ($entry in $target.Original)
					{
						$desired = if ($phase -eq 'Activate') { $entry.After } elseif ($phase -eq 'Original') { $entry.Before } else { $entry.Later }
						if (-not [object]::Equals($afterIndex[[string]$entry.Id].($entry.Field), $desired)) { throw 'SQL verification failed (possible conversion or rounding).' }
					}
					if ((Get_Tax_Deployment_Phase -Plan $plan) -ne $phase) { throw 'Effective phase changed before commit; rolling back.' }

					if ($target.LoadPath)
					{
						$content = ConvertTo_Tax_Det_Load -Rows $verified.Rows -Template $template
						$stage = $target.LoadPath + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
						$swap = $stage + '.bak'
						Write_Sms_File -Path $stage -Content $content
						[System.IO.File]::SetAttributes($target.LoadPath, [System.IO.FileAttributes]::Normal)
						[System.IO.File]::Replace($stage, $target.LoadPath, $swap)
						$fileChanged = $true
						[System.IO.File]::SetAttributes($target.LoadPath, [System.IO.FileAttributes]::Normal)
					}
					$tx.Commit()
					$committed = $true
					$target.State = if ($phase -eq 'Activate' -and $plan.EndUtc) { 'Activated' } else { 'Done' }
					$target.LastError = ''
					Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
					& $log ($plan.Id + ' ' + $target.Name + ' ' + $phase + ': SQL verified and committed.')
				}
				catch
				{
					$message = $_.Exception.Message
					if (-not $committed)
					{
						if ($tx) { try { $tx.Rollback() } catch { } }
						if ($fileChanged -and $fileBackup)
						{
							try
							{
								[System.IO.File]::SetAttributes($target.LoadPath, [System.IO.FileAttributes]::Normal)
								[System.IO.File]::Copy($fileBackup, $target.LoadPath, $true)
							}
							catch { $message += ' MASTER FILE RECOVERY FAILED: ' + $_.Exception.Message; $conflict = $true }
						}
					}
					$target.LastError = $message
					if ($conflict) { $target.State = 'Conflict' }
					Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
					& $log ($plan.Id + ' ' + $target.Name + ': ' + $message)
				}
				finally
				{
					if ($tx) { $tx.Dispose() }
					if ($conn) { $conn.Dispose() }
					foreach ($temp in @($stage, $swap))
					{
						if ($temp -and [System.IO.File]::Exists($temp)) { try { [System.IO.File]::Delete($temp) } catch { } }
					}
				}
			}

			# A conflict must not prevent other activated targets from being restored on time.
			$finalPhase = Get_Tax_Deployment_Phase -Plan $plan
			if (-not $plan.EndUtc -or $finalPhase -ne 'Activate')
			{
				# Lanes blocked by a permanently conflicting master require manual attention.
				foreach ($target in @($plan.Targets | Where-Object { -not $_.LoadPath -and $_.State -notin @('Done', 'Skipped', 'Conflict') }))
				{
					$master = @($plan.Targets | Where-Object { $_.LoadPath -and $_.Store -eq $target.Store })
					if ($master.Count -eq 1 -and $master[0].State -in @('Conflict', 'Skipped'))
					{
						$target.State = 'Conflict'
						$target.LastError = 'Master did not reach the required phase; lane requires review.'
					}
				}
				$unfinished = @($plan.Targets | Where-Object { $_.State -notin @('Done', 'Skipped', 'Conflict') })
				if ($unfinished.Count -eq 0)
				{
					$plan.Status = if (@($plan.Targets | Where-Object { $_.State -eq 'Conflict' }).Count) { 'Attention' } else { 'Completed' }
				}
			}
			Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
			break
		}
	}
	finally { $lock.Dispose() }
}
 -or ([int]$identity['STORE']).ToString('000') -ne $target.Store -or $identity['TER'] -notmatch '^0*901
					$builder = New-Object System.Data.SqlClient.SqlConnectionStringBuilder($target.ConnectionString)
					if (-not $builder.IntegratedSecurity -or $builder.Password -or -not $builder.InitialCatalog -or -not $builder.DataSource) { throw 'Only explicit Windows-authenticated SQL targets are supported.' }
					$builder.PSBase.ConnectTimeout = 5
					$conn = New-Object System.Data.SqlClient.SqlConnection($builder.ConnectionString)
					$conn.Open()
					$tx = $conn.BeginTransaction([System.Data.IsolationLevel]::Serializable)
					$data = Get_Tax_Deployment_Data -Connection $conn -Transaction $tx
					$index = @{}
					foreach ($row in $data.Rows) { $index[[string]$row.F3060] = $row }

					# Save a full per-attempt SQL snapshot and master file BEFORE any mutation.
					$backupRoot = Join-Path (Join-Path $Root 'Backups') ([string]$plan.Id)
					$backupRoot = Join-Path $backupRoot ($target.Name -replace '[^A-Za-z0-9_-]', '_')
					$null = New-Item -Path $backupRoot -ItemType Directory -Force
					$attempt = Join-Path $backupRoot ([guid]::NewGuid().ToString('N'))
					$null = New-Item -Path $attempt -ItemType Directory
					Export-Clixml -InputObject $data.Rows -LiteralPath (Join-Path $attempt 'TAX_DET.xml') -Depth 6
					$template = $null
					if ($target.LoadPath)
					{
						if (-not [System.IO.File]::Exists($target.LoadPath)) { throw 'Master Tax_Det_Load.sql is missing.' }
						$fileBackup = Join-Path $attempt 'Tax_Det_Load.sql'
						[System.IO.File]::Copy($target.LoadPath, $fileBackup, $false)
						$template = [System.IO.File]::ReadAllText($fileBackup, [System.Text.Encoding]::GetEncoding(1252))
						# Validate the native format before touching SQL.
						$null = ConvertTo_Tax_Det_Load -Rows $data.Rows -Template $template
					}

					if ($target.State -eq 'Pending')
					{
						$snapshot = @()
						foreach ($change in $plan.Changes)
						{
							$field = [string]$change.Field
							$key = [string]$change.Id
							if ($field -notin $allowed -or -not $index.ContainsKey($key)) { throw "Missing tax ID or unsupported field: $key / $field." }
							$before = $index[$key].$field
							$after = & $convert $change.Value $data.Types[$field]
							$later = if ($plan.RestoreMode -eq 'Custom') { & $convert $change.Later $data.Types[$field] } else { $before }
							# Local preview changes must not silently overwrite a subsequent manual edit.
							if ($target.IsSource -and -not [object]::Equals($before, (& $convert $change.Expected $data.Types[$field])))
							{
								$conflict = $true
								throw "Tax $key / $field changed since the preview."
							}
							$snapshot += [pscustomobject]@{ Id = $key; Field = $field; Before = $before; After = $after; Later = $later }
						}
						$target.Original = $snapshot
						$target.State = 'Captured'
						Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
					}

					# Validate every changed field before issuing any UPDATE. The captured state allows
					# safe replay after a crash; an already activated target must match its activation.
					foreach ($entry in $target.Original)
					{
						$field = [string]$entry.Field
						$key = [string]$entry.Id
						if ($field -notin $allowed -or -not $index.ContainsKey($key)) { throw 'Saved tax field or key no longer exists.' }
						$current = $index[$key].$field
						$desired = if ($phase -eq 'Activate') { $entry.After } elseif ($phase -eq 'Original') { $entry.Before } else { $entry.Later }
						$expected = if ($target.State -eq 'Activated') { $entry.After } else { $entry.Before }
						$matchesExpected = [object]::Equals($current, $expected) -or [object]::Equals($current, $desired)
						if ($target.State -eq 'Captured' -and $phase -ne 'Activate') { $matchesExpected = $matchesExpected -or [object]::Equals($current, $entry.After) }
						if (-not $matchesExpected)
						{
							$conflict = $true
							throw "Concurrent edit detected for tax $key / $field; no automatic overwrite."
						}
					}
					# Never begin an obsolete activation after its follow-up became effective.
					if ((Get_Tax_Deployment_Phase -Plan $plan) -ne $phase) { throw 'Effective phase changed during preparation; retrying next pass.' }

					foreach ($entry in $target.Original)
					{
						$field = [string]$entry.Field
						$key = [string]$entry.Id
						$desired = if ($phase -eq 'Activate') { $entry.After } elseif ($phase -eq 'Original') { $entry.Before } else { $entry.Later }
						if ([object]::Equals($index[$key].$field, $desired)) { continue }
						$cmd = $conn.CreateCommand()
						try
						{
							$cmd.Transaction = $tx
							$cmd.CommandTimeout = 30
							$cmd.CommandText = 'UPDATE dbo.TAX_DET SET [' + $field + ']=@value,F253=GETDATE() WHERE F3060=@id'
							$null = $cmd.Parameters.AddWithValue('@id', $index[$key].F3060)
							$null = $cmd.Parameters.AddWithValue('@value', $(if ($null -eq $desired) { [DBNull]::Value } else { $desired }))
							if ($cmd.ExecuteNonQuery() -ne 1) { throw 'Tax update did not affect exactly one row.' }
						}
						finally { $cmd.Dispose() }
					}
					$verified = Get_Tax_Deployment_Data -Connection $conn -Transaction $tx
					$afterIndex = @{}
					foreach ($row in $verified.Rows) { $afterIndex[[string]$row.F3060] = $row }
					foreach ($entry in $target.Original)
					{
						$desired = if ($phase -eq 'Activate') { $entry.After } elseif ($phase -eq 'Original') { $entry.Before } else { $entry.Later }
						if (-not [object]::Equals($afterIndex[[string]$entry.Id].($entry.Field), $desired)) { throw 'SQL verification failed (possible conversion or rounding).' }
					}
					if ((Get_Tax_Deployment_Phase -Plan $plan) -ne $phase) { throw 'Effective phase changed before commit; rolling back.' }

					if ($target.LoadPath)
					{
						$content = ConvertTo_Tax_Det_Load -Rows $verified.Rows -Template $template
						$stage = $target.LoadPath + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
						$swap = $stage + '.bak'
						Write_Sms_File -Path $stage -Content $content
						[System.IO.File]::SetAttributes($target.LoadPath, [System.IO.FileAttributes]::Normal)
						[System.IO.File]::Replace($stage, $target.LoadPath, $swap)
						$fileChanged = $true
						[System.IO.File]::SetAttributes($target.LoadPath, [System.IO.FileAttributes]::Normal)
					}
					$tx.Commit()
					$committed = $true
					$target.State = if ($phase -eq 'Activate' -and $plan.EndUtc) { 'Activated' } else { 'Done' }
					$target.LastError = ''
					Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
					& $log ($plan.Id + ' ' + $target.Name + ' ' + $phase + ': SQL verified and committed.')
				}
				catch
				{
					$message = $_.Exception.Message
					if (-not $committed)
					{
						if ($tx) { try { $tx.Rollback() } catch { } }
						if ($fileChanged -and $fileBackup)
						{
							try
							{
								[System.IO.File]::SetAttributes($target.LoadPath, [System.IO.FileAttributes]::Normal)
								[System.IO.File]::Copy($fileBackup, $target.LoadPath, $true)
							}
							catch { $message += ' MASTER FILE RECOVERY FAILED: ' + $_.Exception.Message; $conflict = $true }
						}
					}
					$target.LastError = $message
					if ($conflict) { $target.State = 'Conflict' }
					Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
					& $log ($plan.Id + ' ' + $target.Name + ': ' + $message)
				}
				finally
				{
					if ($tx) { $tx.Dispose() }
					if ($conn) { $conn.Dispose() }
					foreach ($temp in @($stage, $swap))
					{
						if ($temp -and [System.IO.File]::Exists($temp)) { try { [System.IO.File]::Delete($temp) } catch { } }
					}
				}
			}

			# A conflict must not prevent other activated targets from being restored on time.
			$finalPhase = Get_Tax_Deployment_Phase -Plan $plan
			if (-not $plan.EndUtc -or $finalPhase -ne 'Activate')
			{
				# Lanes blocked by a permanently conflicting master require manual attention.
				foreach ($target in @($plan.Targets | Where-Object { -not $_.LoadPath -and $_.State -notin @('Done', 'Skipped', 'Conflict') }))
				{
					$master = @($plan.Targets | Where-Object { $_.LoadPath -and $_.Store -eq $target.Store })
					if ($master.Count -eq 1 -and $master[0].State -in @('Conflict', 'Skipped'))
					{
						$target.State = 'Conflict'
						$target.LastError = 'Master did not reach the required phase; lane requires review.'
					}
				}
				$unfinished = @($plan.Targets | Where-Object { $_.State -notin @('Done', 'Skipped', 'Conflict') })
				if ($unfinished.Count -eq 0)
				{
					$plan.Status = if (@($plan.Targets | Where-Object { $_.State -eq 'Conflict' }).Count) { 'Attention' } else { 'Completed' }
				}
			}
			Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
			break
		}
	}
	finally { $lock.Dispose() }
}
 -or $identity['DBNAME'] -ne 'STORESQL' -or $identity['DBSERVER'] -ne $target.IdentityServer) { throw 'Remote store identity or SQL route changed; refusing deployment.' }
					}
					# Check the actual route again instead of falling through to a different database.
					$builder = New-Object System.Data.SqlClient.SqlConnectionStringBuilder($target.ConnectionString)
					if (-not $builder.IntegratedSecurity -or $builder.Password -or -not $builder.InitialCatalog -or -not $builder.DataSource) { throw 'Only explicit Windows-authenticated SQL targets are supported.' }
					$builder.PSBase.ConnectTimeout = 5
					$conn = New-Object System.Data.SqlClient.SqlConnection($builder.ConnectionString)
					$conn.Open()
					$tx = $conn.BeginTransaction([System.Data.IsolationLevel]::Serializable)
					$data = Get_Tax_Deployment_Data -Connection $conn -Transaction $tx
					$index = @{}
					foreach ($row in $data.Rows) { $index[[string]$row.F3060] = $row }

					# Save a full per-attempt SQL snapshot and master file BEFORE any mutation.
					$backupRoot = Join-Path (Join-Path $Root 'Backups') ([string]$plan.Id)
					$backupRoot = Join-Path $backupRoot ($target.Name -replace '[^A-Za-z0-9_-]', '_')
					$null = New-Item -Path $backupRoot -ItemType Directory -Force
					$attempt = Join-Path $backupRoot ([guid]::NewGuid().ToString('N'))
					$null = New-Item -Path $attempt -ItemType Directory
					Export-Clixml -InputObject $data.Rows -LiteralPath (Join-Path $attempt 'TAX_DET.xml') -Depth 6
					$template = $null
					if ($target.LoadPath)
					{
						if (-not [System.IO.File]::Exists($target.LoadPath)) { throw 'Master Tax_Det_Load.sql is missing.' }
						$fileBackup = Join-Path $attempt 'Tax_Det_Load.sql'
						[System.IO.File]::Copy($target.LoadPath, $fileBackup, $false)
						$template = [System.IO.File]::ReadAllText($fileBackup, [System.Text.Encoding]::GetEncoding(1252))
						# Validate the native format before touching SQL.
						$null = ConvertTo_Tax_Det_Load -Rows $data.Rows -Template $template
					}

					if ($target.State -eq 'Pending')
					{
						$snapshot = @()
						foreach ($change in $plan.Changes)
						{
							$field = [string]$change.Field
							$key = [string]$change.Id
							if ($field -notin $allowed -or -not $index.ContainsKey($key)) { throw "Missing tax ID or unsupported field: $key / $field." }
							$before = $index[$key].$field
							$after = & $convert $change.Value $data.Types[$field]
							$later = if ($plan.RestoreMode -eq 'Custom') { & $convert $change.Later $data.Types[$field] } else { $before }
							# Local preview changes must not silently overwrite a subsequent manual edit.
							if ($target.IsSource -and -not [object]::Equals($before, (& $convert $change.Expected $data.Types[$field])))
							{
								$conflict = $true
								throw "Tax $key / $field changed since the preview."
							}
							$snapshot += [pscustomobject]@{ Id = $key; Field = $field; Before = $before; After = $after; Later = $later }
						}
						$target.Original = $snapshot
						$target.State = 'Captured'
						Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
					}

					# Validate every changed field before issuing any UPDATE. The captured state allows
					# safe replay after a crash; an already activated target must match its activation.
					foreach ($entry in $target.Original)
					{
						$field = [string]$entry.Field
						$key = [string]$entry.Id
						if ($field -notin $allowed -or -not $index.ContainsKey($key)) { throw 'Saved tax field or key no longer exists.' }
						$current = $index[$key].$field
						$desired = if ($phase -eq 'Activate') { $entry.After } elseif ($phase -eq 'Original') { $entry.Before } else { $entry.Later }
						$expected = if ($target.State -eq 'Activated') { $entry.After } else { $entry.Before }
						$matchesExpected = [object]::Equals($current, $expected) -or [object]::Equals($current, $desired)
						if ($target.State -eq 'Captured' -and $phase -ne 'Activate') { $matchesExpected = $matchesExpected -or [object]::Equals($current, $entry.After) }
						if (-not $matchesExpected)
						{
							$conflict = $true
							throw "Concurrent edit detected for tax $key / $field; no automatic overwrite."
						}
					}
					# Never begin an obsolete activation after its follow-up became effective.
					if ((Get_Tax_Deployment_Phase -Plan $plan) -ne $phase) { throw 'Effective phase changed during preparation; retrying next pass.' }

					foreach ($entry in $target.Original)
					{
						$field = [string]$entry.Field
						$key = [string]$entry.Id
						$desired = if ($phase -eq 'Activate') { $entry.After } elseif ($phase -eq 'Original') { $entry.Before } else { $entry.Later }
						if ([object]::Equals($index[$key].$field, $desired)) { continue }
						$cmd = $conn.CreateCommand()
						try
						{
							$cmd.Transaction = $tx
							$cmd.CommandTimeout = 30
							$cmd.CommandText = 'UPDATE dbo.TAX_DET SET [' + $field + ']=@value,F253=GETDATE() WHERE F3060=@id'
							$null = $cmd.Parameters.AddWithValue('@id', $index[$key].F3060)
							$null = $cmd.Parameters.AddWithValue('@value', $(if ($null -eq $desired) { [DBNull]::Value } else { $desired }))
							if ($cmd.ExecuteNonQuery() -ne 1) { throw 'Tax update did not affect exactly one row.' }
						}
						finally { $cmd.Dispose() }
					}
					$verified = Get_Tax_Deployment_Data -Connection $conn -Transaction $tx
					$afterIndex = @{}
					foreach ($row in $verified.Rows) { $afterIndex[[string]$row.F3060] = $row }
					foreach ($entry in $target.Original)
					{
						$desired = if ($phase -eq 'Activate') { $entry.After } elseif ($phase -eq 'Original') { $entry.Before } else { $entry.Later }
						if (-not [object]::Equals($afterIndex[[string]$entry.Id].($entry.Field), $desired)) { throw 'SQL verification failed (possible conversion or rounding).' }
					}
					if ((Get_Tax_Deployment_Phase -Plan $plan) -ne $phase) { throw 'Effective phase changed before commit; rolling back.' }

					if ($target.LoadPath)
					{
						$content = ConvertTo_Tax_Det_Load -Rows $verified.Rows -Template $template
						$stage = $target.LoadPath + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
						$swap = $stage + '.bak'
						Write_Sms_File -Path $stage -Content $content
						[System.IO.File]::SetAttributes($target.LoadPath, [System.IO.FileAttributes]::Normal)
						[System.IO.File]::Replace($stage, $target.LoadPath, $swap)
						$fileChanged = $true
						[System.IO.File]::SetAttributes($target.LoadPath, [System.IO.FileAttributes]::Normal)
					}
					$tx.Commit()
					$committed = $true
					$target.State = if ($phase -eq 'Activate' -and $plan.EndUtc) { 'Activated' } else { 'Done' }
					$target.LastError = ''
					Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
					& $log ($plan.Id + ' ' + $target.Name + ' ' + $phase + ': SQL verified and committed.')
				}
				catch
				{
					$message = $_.Exception.Message
					if (-not $committed)
					{
						if ($tx) { try { $tx.Rollback() } catch { } }
						if ($fileChanged -and $fileBackup)
						{
							try
							{
								[System.IO.File]::SetAttributes($target.LoadPath, [System.IO.FileAttributes]::Normal)
								[System.IO.File]::Copy($fileBackup, $target.LoadPath, $true)
							}
							catch { $message += ' MASTER FILE RECOVERY FAILED: ' + $_.Exception.Message; $conflict = $true }
						}
					}
					$target.LastError = $message
					if ($conflict) { $target.State = 'Conflict' }
					Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
					& $log ($plan.Id + ' ' + $target.Name + ': ' + $message)
				}
				finally
				{
					if ($tx) { $tx.Dispose() }
					if ($conn) { $conn.Dispose() }
					foreach ($temp in @($stage, $swap))
					{
						if ($temp -and [System.IO.File]::Exists($temp)) { try { [System.IO.File]::Delete($temp) } catch { } }
					}
				}
			}

			# A conflict must not prevent other activated targets from being restored on time.
			$finalPhase = Get_Tax_Deployment_Phase -Plan $plan
			if (-not $plan.EndUtc -or $finalPhase -ne 'Activate')
			{
				# Lanes blocked by a permanently conflicting master require manual attention.
				foreach ($target in @($plan.Targets | Where-Object { -not $_.LoadPath -and $_.State -notin @('Done', 'Skipped', 'Conflict') }))
				{
					$master = @($plan.Targets | Where-Object { $_.LoadPath -and $_.Store -eq $target.Store })
					if ($master.Count -eq 1 -and $master[0].State -in @('Conflict', 'Skipped'))
					{
						$target.State = 'Conflict'
						$target.LastError = 'Master did not reach the required phase; lane requires review.'
					}
				}
				$unfinished = @($plan.Targets | Where-Object { $_.State -notin @('Done', 'Skipped', 'Conflict') })
				if ($unfinished.Count -eq 0)
				{
					$plan.Status = if (@($plan.Targets | Where-Object { $_.State -eq 'Conflict' }).Count) { 'Attention' } else { 'Completed' }
				}
			}
			Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
			break
		}
	}
	finally { $lock.Dispose() }
}
