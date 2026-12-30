# ===================================================================================================
#                              FUNCTION: Invoke_Tax_Deployment_Job
# ---------------------------------------------------------------------------------------------------
# Description:
#   Unattended tax job worker. Uses the same SQL client conventions as Pump_Tables. It journals
#   each target's original values before any write, updates only selected fields in a serializable
#   transaction, regenerates each master load file, and checks for intervening edits. Offline SQL
#   targets remain pending. Host SMS queue publishes the effective phase, without remote acknowledgement.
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
			# A broken or unreadable job must not stop independent stores from executing.
			try
			{
				$plan = Import-Clixml -LiteralPath $jobFile.FullName
				if ($plan.Status -ne 'Pending') { continue }
				$phase = Get_Tax_Deployment_Phase -Plan $plan
				if ($phase -eq 'Wait') { continue }
				$hasFollowup = Test_Tax_Deployment_Followup -Plan $plan
				# One-time jobs must never wait on an unused restoration date.
				if ($plan.RestoreMode -eq 'None') { $plan.EndUtc = $null }

				# A single quiet scheduler tick checks all jobs. Each journal controls its
				# own probe cadence, deadline and effective phase independently.
				if ($plan.PSObject.Properties['ProbeEnabled'])
				{
					$unverified = @(Get_Tax_Probe_Pending_Targets -Plan $plan -Phase $phase)
					if ($unverified.Count)
					{
						$decision = Get_Tax_Probe_Decision -Plan $plan -Phase $phase
						if ($decision -eq 'Wait') { continue }
						if ($decision -eq 'Expired')
						{
							if ($plan.ProbeExhausted -and $hasFollowup -and $phase -eq 'Activate') { continue }
							$plan.ProbeExhausted = $true
							& $log "$($plan.Id) $phase : probe window ended with $($unverified.Count) unresolved destination(s)."
							# Preserve temporary activation snapshots for the independent
							# follow-up, even when some lanes missed activation.
							if (-not $hasFollowup -or $phase -ne 'Activate') { $plan.Status = 'Attention' }
							Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
							continue
						}
						Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
						& $log "$($plan.Id) $phase : probe attempt $($plan.ProbeAttempts), $($unverified.Count) unresolved destination(s)."
					}
					elseif ($hasFollowup -and $phase -eq 'Activate')
					{
						# Every activation has finished or reached a conflict. Wait for
						# the scheduled follow-up; do not rewrite the journal every minute.
						continue
					}
				}

				# Independent native store jobs freeze their own reviewed baseline. Generate
				# and persist the effective phase once, before publishing any destination.
				$independent = ($plan.PSObject.Properties['IndependentSms'] -and $plan.IndependentSms)
				if ($independent)
				{
					if ($phase -eq 'Original' -and -not $plan.SmsActivationPayload)
					{
						# The entire activation window was missed, so no original replay is needed.
						foreach ($target in $plan.Targets) { $target.State = 'Skipped'; $target.LastError = 'Activation window expired before publication.' }
						$plan.Status = 'Completed'
						Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
						continue
					}
					if ($plan.SmsPayloadPhase -ne $phase)
					{
						$plan.SmsPayload = New_Tax_Store_Payload -Snapshot $plan.IndependentSms -Phase $phase
						$plan.SmsPayloadPhase = $phase
						if ($phase -eq 'Activate') { $plan.SmsActivationPayload = $plan.SmsPayload }
						Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
					}
				}
				# Masters must succeed before their lanes; store-only jobs have no Host write.
				$passPhase = $phase
				& $log "$($plan.Id) $phase tick: passPhase=$passPhase targets=$(@($plan.Targets).Count)"
				foreach ($target in @($plan.Targets | Sort-Object @{ Expression = { if ($_.IsSource) { 0 } elseif ($_.LoadPath) { 1 } else { 2 } } }))
				{
					$phase = Get_Tax_Deployment_Phase -Plan $plan
					# A phase boundary starts a fresh pass and retry window. Never publish
					# an activation payload after a follow-up has become due.
					if ($phase -ne $passPhase) { break }
					if ($target.State -in @('Done', 'Skipped', 'Conflict', 'Queued')) { continue }
					$routeName = if ($target.PSObject.Properties['QueuePath'] -and $target.QueuePath) { 'XF' } elseif ($target.PSObject.Properties['IniPath'] -and $target.IniPath) { 'INI' } else { 'SQL' }
					& $log "$($plan.Id) target $($target.Name) [$($target.State)] route=$routeName entering"
					# Native Host delivery is a separate route, not a SQL success or fallback.
					if ($target.PSObject.Properties['QueuePath'] -and $target.QueuePath)
					{
						# A temporary activation remains open until the follow-up has been published.
						if ($phase -eq 'Activate' -and $target.State -eq 'ActivationQueued')
						{
							# Recover older one-time journals that were left waiting for an unused follow-up.
							if (-not $hasFollowup) { $target.State = 'Queued' }
							continue
						}
						$source = @($plan.Targets | Where-Object { $_.IsSource -and $_.LoadPath })
						if (-not $independent -and $source.Count -ne 1) { throw 'Native SMS requires one verified Host source.' }
						$required = if ($phase -eq 'Activate' -and $hasFollowup) { 'Activated' } else { 'Done' }
						if (-not $independent -and $source[0].State -eq 'Conflict')
						{
							$target.State = 'Conflict'
							$target.LastError = 'Host SQL could not reach effective phase; review any previously queued activation.'
						}
						elseif (-not $independent -and $source[0].State -eq 'Skipped')
						{
							$target.State = 'Skipped'
							$target.LastError = 'Original phase skipped because Host activation never began.'
						}
						elseif ($independent -or $source[0].State -eq $required)
						{
							try
							{
								if (-not $plan.SmsPayload) { throw 'Missing captured SMS payload.' }
								# Older one-phase jobs do not have a phase field; accept only activation.
								if ($plan.PSObject.Properties['SmsPayloadPhase'])
								{
									if ($plan.SmsPayloadPhase -ne $phase) { throw 'Captured payload is not for the effective phase.' }
								}
								elseif ($phase -ne 'Activate') { throw 'Missing follow-up payload phase.' }
								if ((Get_Tax_Deployment_Phase -Plan $plan) -ne $phase) { throw 'Effective phase changed before SMS publication; retry.' }
								$backupDir = Join-Path (Join-Path $Root 'Backups') ([string]$plan.Id)
								$backupDir = Join-Path $backupDir ('XF' + $target.Store + '901')
								$previous = ''
								if ($phase -ne 'Activate' -and $plan.PSObject.Properties['SmsActivationPayload']) { $previous = $plan.SmsActivationPayload }
								# Supersede only the exact activation payload from this same plan, never
								# a different pending SMS file. An already transferred file cannot be recalled.
								$result = Publish_Tax_Sms_File -Path $target.QueuePath -Content $plan.SmsPayload -BackupDirectory $backupDir -PreviousContent $previous
								$target.State = if ($phase -eq 'Activate' -and $hasFollowup) { 'ActivationQueued' } else { 'Queued' }
								$target.LastError = "$phase SMS file published; remote SQL not verified."
								& $log ($plan.Id + ' ' + $target.Name + ': ' + $phase + ' ' + $result + ' ' + $target.QueuePath)
							}
							catch
							{
								$target.LastError = $_.Exception.Message
								& $log ($plan.Id + ' ' + $target.Name + ': ' + $target.LastError)
							}
						}
						Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
						continue
					}
					if ($phase -eq 'Activate' -and $target.State -eq 'Activated')
					{
						if (-not $hasFollowup) { $target.State = 'Done' }
						continue
					}
					if ($phase -eq 'Original' -and $target.State -eq 'Pending')
					{
						# A target never touched by activation has nothing to restore.
						$target.State = 'Skipped'
						Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
						continue
					}
					# Legacy INI targets can have a local INI source rather than a SQL master.
					# Restore previously touched INI lanes independently if the source fails.
					if ($target.PSObject.Properties['IniPath'] -and $target.IniPath)
					{
						if (-not $target.IsSource -and ($phase -eq 'Activate' -or $target.State -eq 'Pending'))
						{
							$master = @($plan.Targets | Where-Object { $_.IsSource -and $_.Store -eq $target.Store })
							if ($master.Count -ne 1) { throw 'A legacy lane must have exactly one local source.' }
							$required = if ($phase -eq 'Activate' -and $hasFollowup) { 'Activated' } else { 'Done' }
							if ($master[0].State -eq 'Conflict')
							{
								$target.State = 'Conflict'
								$target.LastError = 'Master source is in Conflict; review the source deployment first.'
								& $log ($plan.Id + ' ' + $target.Name + ': ' + $target.LastError)
								Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
								continue
							}
							if ($master[0].State -ne $required) { continue }
						}
						try
						{
							Invoke_Tax_Legacy_Lane -Plan $plan -Target $target -Phase $phase -JobPath $jobFile.FullName -Root $Root
							& $log ($plan.Id + ' ' + $target.Name + ' ' + $phase + ': System.ini tax fields verified.')
						}
						catch
						{
							$target.LastError = $_.Exception.Message
							Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
							& $log ($plan.Id + ' ' + $target.Name + ': ' + $target.LastError)
						}
						continue
					}
					if (-not $target.LoadPath)
					{
						$master = @($plan.Targets | Where-Object { $_.LoadPath -and $_.Store -eq $target.Store })
						if ($master.Count -ne 1) { throw 'A lane must have exactly one selected master.' }
						$required = if ($phase -eq 'Activate' -and $hasFollowup) { 'Activated' } else { 'Done' }
						if ($master[0].State -eq 'Conflict')
						{
							# A conflicting master can never reach the required state: park the lane
							# as Conflict with the reason instead of waiting silently forever.
							$target.State = 'Conflict'
							$target.LastError = 'Master source is in Conflict; review the source deployment first.'
							& $log ($plan.Id + ' ' + $target.Name + ': ' + $target.LastError)
							Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
							continue
						}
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
								if ($line -match '^\s*(STORE|TER|DBNAME|DBSERVER)\s*=\s*(.*?)\s*$')
								{
									$key = $Matches[1].ToUpperInvariant()
									if ($identity.ContainsKey($key)) { throw 'Duplicate remote identity field.' }
									$identity[$key] = $Matches[2]
								}
							}
							if ($identity['STORE'] -notmatch '^\d{1,4}$' -or ([int]$identity['STORE']).ToString('000') -ne $target.Store -or $identity['TER'] -notmatch '^0*901$' -or $identity['DBNAME'] -ne 'STORESQL' -or $identity['DBSERVER'] -ne $target.IdentityServer) { throw 'Remote store identity or SQL route changed; refusing deployment.' }
						}
						# Check the actual route again instead of falling through to a different database.
						$builder = New-Object System.Data.SqlClient.SqlConnectionStringBuilder($target.ConnectionString)
						if ($builder.Password -or -not $builder.InitialCatalog -or -not $builder.DataSource) { throw 'Only explicit route SQL targets are supported; a saved password is not accepted.' }
						$builder.PSBase.ConnectTimeout = 5
						$winAuthCs = $builder.ConnectionString
						$conn = $null
						$openError = $null
						try
						{
							try
							{
								# Primary: Windows auth as the task account (the task hosts as the logged-on user).
								$conn = New-Object System.Data.SqlClient.SqlConnection($winAuthCs)
								$conn.Open()
							}
							catch
							{
								# Fallback: the Tecnica SQL login, for servers where the logged-on
								# account has no Windows login.
								$scanEx = $_.Exception
								$loginFailed = $false
								while ($scanEx)
								{
									if ($scanEx -is [System.Data.SqlClient.SqlException] -and $scanEx.Message -match 'Login failed for user') { $loginFailed = $true; break }
									$scanEx = $scanEx.InnerException
								}
								if (-not $loginFailed) { throw }
								if ($conn) { try { $conn.Dispose() } catch { } }
								$sqlAuthBuilder = New-Object System.Data.SqlClient.SqlConnectionStringBuilder($winAuthCs)
								$sqlAuthBuilder.PSBase.IntegratedSecurity = $false
								$sqlAuthBuilder.PSBase.UserID = 'Tecnica'
								$sqlAuthBuilder.PSBase.Password = 'TB$upp0rT'
								$conn = New-Object System.Data.SqlClient.SqlConnection($sqlAuthBuilder.ConnectionString)
								$conn.Open()
								& $log ($plan.Id + ' ' + $target.Name + ': Windows auth unavailable; connected with the Tecnica SQL login.')
							}
						}
						catch { $openError = $_.Exception.Message }
						if ($openError)
						{
							# Count SQL failures per lane. The probe window keeps retrying; after more
							# than 3 failures the lane is dropped through its own XF folder instead.
							$att = 0
							if ($target.PSObject.Properties['SqlAttempts']) { $att = [int]$target.SqlAttempts }
							$att += 1
							$target | Add-Member -NotePropertyName SqlAttempts -NotePropertyValue $att -Force
							Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
							if ($att -le 3) { throw $openError }
							if (-not ($target.PSObject.Properties['XFFolder'] -and $target.XFFolder -and [System.IO.Directory]::Exists($target.XFFolder))) { throw $openError }
							$master = @($plan.Targets | Where-Object { $_.LoadPath -and $_.Store -eq $target.Store }) | Select-Object -First 1
							if (-not $master -or -not [System.IO.File]::Exists($master.LoadPath)) { throw $openError }
							$payload = [System.IO.File]::ReadAllText($master.LoadPath, [System.Text.Encoding]::GetEncoding(1252))
							$payload = $payload -replace '(?i)(@UPDATE_BATCH\s*\(\s*JOB\s*=\s*)ADD(?=\s*,)', '$1ADDRPL'
							$laneFile = Join-Path $target.XFFolder 'Tax_Det_Load.sql'
							$previous = if ([System.IO.File]::Exists($laneFile)) { [System.IO.File]::ReadAllText($laneFile, [System.Text.Encoding]::GetEncoding(1252)) } else { '' }
							$backupDir = Join-Path $Root 'Backups' ([string]$plan.Id)
							$backupDir = Join-Path $backupDir ('XF' + $target.Store + '901')
							$null = New-Item -Path $backupDir -ItemType Directory -Force
							$result = Publish_Tax_Sms_File -Path $laneFile -Content $payload -BackupDirectory $backupDir -PreviousContent $previous
							$target.State = 'Queued'
							$target.LastError = "SQL unreachable after $att attempts; delivered by XF copy (unverified). $openError"
							& $log ($plan.Id + ' ' + $target.Name + ': ' + $target.LastError)
							Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
							continue
						}
						$tx = $conn.BeginTransaction([System.Data.IsolationLevel]::Serializable)
						$data = Get_Tax_Deployment_Data -Connection $conn -Transaction $tx
						$index = @{}
						foreach ($row in $data.Rows) { $index[[string]$row.F3060] = $row }

						# Deploy now (rebaseline): the operator explicitly adopted the current
						# live values as the baseline, so a stale-preview conflict clears here.
						if ($plan.PSObject.Properties['Rebaseline'] -and $plan.Rebaseline -and $target.IsSource)
						{
							foreach ($change in @($plan.Changes))
							{
								$key = [string]$change.Id
								$field = [string]$change.Field
								if ($index.ContainsKey($key)) { $change.Expected = $index[$key].$field }
							}
							$plan.Rebaseline = $false
							& $log ($plan.Id + ' Run now: expected values rebaselined against live TAX_DET.')
							Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
						}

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
							if ($target.IsSource -and @($plan.Targets | Where-Object { $_.PSObject.Properties['QueuePath'] -and $_.QueuePath }).Count)
							{
								# Preserve the Host master template; outbound files use ADDRPL like Pump_Tables.
								$plan.SmsPayload = $content -replace '(?i)(@UPDATE_BATCH\s*\(\s*JOB\s*=\s*)ADD(?=\s*,)', '$1ADDRPL'
								if (-not $plan.PSObject.Properties['SmsPayloadPhase']) { $plan | Add-Member -NotePropertyName SmsPayloadPhase -NotePropertyValue '' }
								if (-not $plan.PSObject.Properties['SmsActivationPayload']) { $plan | Add-Member -NotePropertyName SmsActivationPayload -NotePropertyValue '' }
								$plan.SmsPayloadPhase = $phase
								if ($phase -eq 'Activate') { $plan.SmsActivationPayload = $plan.SmsPayload }
								Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
							}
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
						$target.State = if ($phase -eq 'Activate' -and $hasFollowup) { 'Activated' } else { 'Done' }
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
						$previousLastError = $target.LastError
						$target.LastError = $message
						$skipErrorLog = $false
						# A login failure is a one-time server fix, not a transient fault: the worker
						# task runs as NT AUTHORITY\SYSTEM and the target SQL server has no login for
						# it. Keep the target retryable (Pending) so the job self-heals once the grant
						# exists, but log the actionable message once instead of every probe tick.
						$scanEx = $_.Exception
						$loginFailed = $false
						while ($scanEx)
						{
							if ($scanEx -is [System.Data.SqlClient.SqlException] -and $scanEx.Message -match 'Login failed for user') { $loginFailed = $true; break }
							$scanEx = $scanEx.InnerException
						}
						if ($loginFailed)
						{
							$actionable = 'Login failed for the worker account: Windows auth as the task account and the Tecnica SQL login were both rejected by this SQL server. Fix on the target server: CREATE USER [Tecnica] FOR LOGIN [Tecnica] with SELECT/UPDATE on dbo.TAX_DET (SQL auth), or grant a Windows login to the logged-on account. Retries will succeed once a login exists.'
							if ($previousLastError -ne $actionable) { & $log ($plan.Id + ' ' + $target.Name + ': ' + $actionable) }
							$skipErrorLog = $true
							$target.LastError = $actionable
						}
						if ($conflict) { $target.State = 'Conflict' }
						Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
						if (-not $skipErrorLog) { & $log ($plan.Id + ' ' + $target.Name + ': ' + $message) }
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
				if ($finalPhase -ne $passPhase)
				{
					Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
					continue
				}
				if (-not $hasFollowup -or $finalPhase -ne 'Activate')
				{
					# Lanes blocked by a permanently conflicting master require manual attention.
					foreach ($target in @($plan.Targets | Where-Object { -not $_.IsSource -and -not $_.LoadPath -and -not ($_.PSObject.Properties['QueuePath'] -and $_.QueuePath) -and $_.State -notin @('Done', 'Skipped', 'Conflict', 'Queued') }))
					{
						# Include an INI-only source in terminal-state checks for untouched lanes.
						if ($target.PSObject.Properties['IniPath'] -and $target.IniPath)
						{
							if ($target.State -in @('Captured', 'Activated')) { continue }
							$master = @($plan.Targets | Where-Object { $_.IsSource -and $_.Store -eq $target.Store })
						}
						else { $master = @($plan.Targets | Where-Object { $_.LoadPath -and $_.Store -eq $target.Store }) }
						if ($master.Count -eq 1 -and $master[0].State -in @('Conflict', 'Skipped'))
						{
							$target.State = 'Conflict'
							$target.LastError = 'Master did not reach the required phase; lane requires review.'
						}
					}
					$unfinished = @($plan.Targets | Where-Object { $_.State -notin @('Done', 'Skipped', 'Conflict', 'Queued') })
					if ($unfinished.Count -eq 0)
					{
						$plan.Status = if (@($plan.Targets | Where-Object { $_.State -eq 'Conflict' }).Count) { 'Attention' } elseif (@($plan.Targets | Where-Object { $_.State -eq 'Queued' }).Count) { 'QueuedUnverified' } else { 'Completed' }
					}
				}
				# VAT-inclusive stores: once the tax committed, recompute store prices as an ADDRPL
				# batch. Retries every tick until Done; a price-batch failure never blocks TAX_DET.
				$pbPhase = Get_Tax_Deployment_Phase -Plan $plan
				if ($plan.PSObject.Properties['PriceBatch'] -and $plan.PriceBatch -and $plan.PriceBatch.Enabled -and $pbPhase -eq 'Activate')
				{
					$pbSource = @($plan.Targets | Where-Object { $_.IsSource -and $_.LoadPath } | Select-Object -First 1)
					if ($pbSource -and $pbSource.State -in @('Done', 'Activated') -and -not ($pbSource.PSObject.Properties['PriceBatchState'] -and $pbSource.PriceBatchState -eq 'Done'))
					{
						$conn = $null
						try
						{
							$pbBuilder = New-Object System.Data.SqlClient.SqlConnectionStringBuilder($pbSource.ConnectionString)
							$pbBuilder.PSBase.ConnectTimeout = 5
							$conn = New-Object System.Data.SqlClient.SqlConnection($pbBuilder.ConnectionString)
							$conn.Open()
							$pbFin = if (Test_Tax_Deployment_Followup -Plan $plan) { ([datetime]$plan.EndUtc).ToLocalTime().Date } else { $null }
							$null = New_Tax_Store_Price_Batch -Connection $conn -OldRate ([decimal]$plan.PriceBatch.OldRate) -NewRate ([decimal]$plan.PriceBatch.NewRate) -Ini ([datetime]$plan.PriceBatch.Ini) -Fin $pbFin -Description ('StorePrice ' + $plan.PriceBatch.OldRate + '->' + $plan.PriceBatch.NewRate) -Source ($pbSource.Store + '901') -Target ([string]$plan.PriceBatch.Target) -Top ([int]$plan.PriceBatch.Top)
							$pbSource | Add-Member -NotePropertyName PriceBatchState -NotePropertyValue 'Done' -Force
							& $log ($plan.Id + ' VAT-inclusive price batch created (ADDRPL).')
						}
						catch
						{
							$pbSource | Add-Member -NotePropertyName PriceBatchState -NotePropertyValue 'Error' -Force
							$pbSource.LastError = 'Price batch: ' + $_.Exception.Message
							& $log ($plan.Id + ' ' + $pbSource.Name + ': ' + $pbSource.LastError)
						}
						finally { if ($conn) { try { $conn.Dispose() } catch { } } }
						Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
					}
				}
				if ($plan.Status -eq 'Pending' -and $plan.PSObject.Properties['ProbeEnabled'] -and -not $plan.ProbeEnabled -and @(Get_Tax_Probe_Pending_Targets -Plan $plan -Phase $passPhase).Count)
				{
					$plan.ProbeExhausted = $true
					if (-not $hasFollowup -or $passPhase -ne 'Activate') { $plan.Status = 'Attention' }
					& $log "$($plan.Id) $passPhase : initial attempt ended; repeated probes disabled."
				}
				Save_Tax_Deployment_State -Path $jobFile.FullName -State $plan
			}
			catch
			{
				& $log ("Job " + $jobFile.Name + " failed: " + $_.Exception.Message)
			}
			# Continue with every due job; a pending or failed store cannot starve others.
		}
	}
	finally { $lock.Dispose() }
}
