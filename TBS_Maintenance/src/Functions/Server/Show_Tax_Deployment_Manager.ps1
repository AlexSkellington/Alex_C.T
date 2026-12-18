# ===================================================================================================
# FUNCTION: Show_Tax_Deployment_Manager
# Opens a tax editor in Host or Store mode; native SMS routing remains unvalidated.
# ===================================================================================================

function Show_Tax_Deployment_Manager
{
	param ($EditSelection)
	$ErrorActionPreference = 'Stop'
	$conn = $null
	$dialog = $null
	$lock = $null
	try
	{
		$store = [string]$script:FunctionResults['StoreNumber']
		$role = Get_Tax_Server_Role -StoreNumber $store -Terminal $script:FunctionResults['Terminal'] -Database $script:FunctionResults['DBNAME']
		if ($role -eq 'Unsupported') { throw 'Tax deployment requires a Host or Store Server on terminal 901.' }
		$store = ([int]$store).ToString('000')
		$cs = Normalize_Sql_ConnectionString -RawConnectionString $script:FunctionResults['ConnectionString']
		$builder = New-Object System.Data.SqlClient.SqlConnectionStringBuilder($cs)
		if (-not $builder.IntegratedSecurity -or $builder.InitialCatalog -ne $script:FunctionResults['DBNAME']) { throw 'Windows authentication and a matching database identity are required.' }
		$conn = New-Object System.Data.SqlClient.SqlConnection($cs)
		$conn.Open()
		$legacyOnly = $false
		$localIni = Join-Path $script:OfficePath 'System.ini'
		try
		{
			$data = Get_Tax_Deployment_Data -Connection $conn
		}
		catch
		{
			# SQL error 208 is "invalid object name". Fall back only for the known
			# missing TAX_DET table on a Store Server, not permissions/network errors.
			$ex = $_.Exception
			$missingTable = $false
			while ($ex)
			{
				if ($ex -is [System.Data.SqlClient.SqlException] -and $ex.Number -eq 208 -and $ex.Message -match 'dbo\.TAX_DET') { $missingTable = $true; break }
				$ex = $ex.InnerException
			}
			if ($role -ne 'Store' -or -not $missingTable)
			{
				# Unreachable server / auth problem: report it as a clear message, not a raw stack dump.
				$sqlEx = $null
				$scanEx = $_.Exception
				while ($scanEx)
				{
					if ($scanEx -is [System.Data.SqlClient.SqlException]) { $sqlEx = $scanEx; break }
					$scanEx = $scanEx.InnerException
				}
				if ($sqlEx) { throw "SQL Server is unreachable from this machine: $($sqlEx.Message). The SMSStart/Startup.ini instance name for this store may not resolve here; fix the ini or the host alias, then retry." }
				throw
			}
			$legacyOnly = $true
			$iniText = [System.Text.Encoding]::GetEncoding(28591).GetString([System.IO.File]::ReadAllBytes($localIni))
			$data = Get_Tax_Legacy_Data -Text $iniText
			Write_Log 'Legacy SMS detected: TAX_DET is absent. Using local System.ini as the tax source.' 'yellow'
		}
		finally
		{
			$conn.Dispose()
			$conn = $null
		}
		$root = Join-Path $script:ScriptsFolder 'Tax_Deployment'
		$jobs = Join-Path $root 'Jobs'
		$editing = ($null -ne $EditSelection)
		$oldPlan = if ($editing) { $EditSelection.Plan } else { $null }
		if ($editing -and $EditSelection.EditMode -eq 'FollowUp')
		{
			Show_Tax_Active_Followup_Editor -Selection $EditSelection -Root $root -Types $data.Types
			return
		}
		if ($editing -and $oldPlan.PSObject.Properties['IndependentSms'] -and $oldPlan.IndependentSms)
		{
			# Keep the reviewed native baseline on an edit; live SQL supplies column types.
			$data = [pscustomobject]@{ Rows=$oldPlan.IndependentSms.Rows; Types=$data.Types }
		}
		$dialog = New-Object System.Windows.Forms.Form
		$dialog.Text = if ($legacyOnly) { "Tax Deployment Manager - Legacy Store ($store)" } else { "Tax Deployment Manager - $role mode ($store)" }
		if ($editing) { $dialog.Text = 'Edit scheduled deployment - ' + $oldPlan.Id }
		$dialog.StartPosition = 'CenterScreen'
		$dialog.ClientSize = [System.Drawing.Size]::new(1000, 686)
		$dialog.FormBorderStyle = 'FixedDialog'
		$dialog.MaximizeBox = $false
		$dialog.Font = [System.Drawing.Font]::new('Segoe UI', 10)
		$label = New-Object System.Windows.Forms.Label
		$label.Text = if ($legacyOnly) { 'Legacy System.ini | Edit existing tax sections. Blank means empty value.' } else { 'Tax configuration | Edit existing records. Blank means SQL NULL.' }
		$label.Font = [System.Drawing.Font]::new('Segoe UI', 14, [System.Drawing.FontStyle]::Bold)
		$label.SetBounds(16, 12, 960, 34)
		$dialog.Controls.Add($label)
		$grid = New-Object System.Windows.Forms.DataGridView
		$grid.SetBounds(16, 55, 968, 305)
		$grid.AllowUserToAddRows = $false
		$grid.AllowUserToDeleteRows = $false
		$grid.RowHeadersVisible = $false
		$grid.AutoSizeColumnsMode = 'Fill'
		$fields = [ordered]@{ F3060 = 'Tax ID'; F3061 = 'Description'; F3062 = 'Rate'; F3063 = 'Start'; F3064 = 'Round'; F3065 = 'ByLine'; F3066 = 'VAT'; F3067 = 'Addon'; F3068 = 'Taxable TLZ'; F3069 = 'Tax TLZ'; F3070 = 'Exempt TLZ' }
		# Legacy sources expose only mapped fields; section names are read-only.
		if ($legacyOnly)
		{
			$fields.Remove('F3065')
			$fields.Remove('F3070')
			$fields['F3061'] = 'INI section'
		}
		foreach ($field in $fields.Keys)
		{
			$i = $grid.Columns.Add($field, $fields[$field])
			$grid.Columns[$i].ReadOnly = ($field -eq 'F3060' -or ($legacyOnly -and $field -eq 'F3061'))
		}
		$culture = [System.Globalization.CultureInfo]::InvariantCulture
		foreach ($row in $data.Rows)
		{
			$values = @()
			foreach ($field in $fields.Keys)
			{
				$v = $row.$field
				$values += $(if ($null -eq $v) { '' } elseif ($v -is [bool]) { if ($v) { '1' } else { '0' } } elseif ($v -is [System.IFormattable]) { $v.ToString($null, $culture) } else { [string]$v })
			}
			$i = $grid.Rows.Add([object[]]$values)
			$grid.Rows[$i].Tag = $values
		}
		$dialog.Controls.Add($grid)
		$mode = New-Object System.Windows.Forms.ComboBox
		$mode.DropDownStyle = 'DropDownList'
		$mode.Items.AddRange(@('Deploy now', 'Deploy later', 'Deploy now and follow up', 'Deploy later and follow up'))
		$mode.SelectedIndex = 0
		$mode.SetBounds(16, 375, 310, 30)
		$dialog.Controls.Add($mode)
		$startPicker = New-Object System.Windows.Forms.DateTimePicker
		$startPicker.Format = 'Custom'
		$startPicker.CustomFormat = 'yyyy-MM-dd HH:mm:ss'
		$startPicker.Value = (Get-Date).AddHours(1)
		$startPicker.SetBounds(340, 375, 250, 30)
		$dialog.Controls.Add($startPicker)
		$restore = New-Object System.Windows.Forms.ComboBox
		$restore.DropDownStyle = 'DropDownList'
		$restore.Items.AddRange(@('Restore original fields', 'Apply custom follow-up values'))
		$restore.SelectedIndex = 0
		$restore.SetBounds(16, 415, 310, 30)
		$dialog.Controls.Add($restore)
		$endPicker = New-Object System.Windows.Forms.DateTimePicker
		$endPicker.Format = 'Custom'
		$endPicker.CustomFormat = 'yyyy-MM-dd HH:mm:ss'
		$endPicker.Value = (Get-Date).AddDays(1)
		$endPicker.SetBounds(340, 415, 250, 30)
		$dialog.Controls.Add($endPicker)
		$lanes = New-Object System.Windows.Forms.CheckBox
		$lanes.Text = if ($role -eq 'Host') { 'Deploy to selected stores' } else { 'Include selected lanes' }
		$lanes.SetBounds(610, 375, 360, 30)
		$dialog.Controls.Add($lanes)
		$routeMode = New-Object System.Windows.Forms.ComboBox
		$routeMode.DropDownStyle = 'DropDownList'
		if ($role -eq 'Host') { $routeMode.Items.AddRange(@('SMS XF folders (full Host load)', 'Direct SQL (per-store snapshot)')) }
		elseif ($legacyOnly) { $routeMode.Items.Add('Legacy System.ini (sales/receiving tax)') | Out-Null }
		else { $routeMode.Items.AddRange(@('Direct SQL (LANESQL)', 'Legacy System.ini (sales/receiving tax)')) }
		$routeMode.SelectedIndex = 0
		$routeMode.SetBounds(610, 415, 360, 30)
		$routeMode.Visible = $true
		# Host scheduling defaults to selected stores, never an implicit Host write.
		if ($legacyOnly -or $role -eq 'Host') { $lanes.Checked = $true }
		$routeMode.Enabled = ($lanes.Checked -and -not $legacyOnly)
		$lanes.Add_CheckedChanged({ $routeMode.Enabled = ($lanes.Checked -and -not $legacyOnly) })
		$dialog.Controls.Add($routeMode)
		# Host store-specific jobs must not implicitly change the shared Host tax table.
		$includeHost = New-Object System.Windows.Forms.CheckBox
		$includeHost.Text = 'Update Host SQL and master load'
		$includeHost.SetBounds(610, 447, 365, 24)
		$includeHost.Visible = ($role -eq 'Host')
		$includeHost.Enabled = ($role -eq 'Host')
		$includeHost.Checked = $false
		# Both destinations are independent. For Host-only, explicitly tick Host
		# and untick stores; unticking stores alone must not write the Host.
		$dialog.Controls.Add($includeHost)
		$priorStores = @()
		$priorLanes = @()
		if ($editing)
		{
			foreach ($change in $oldPlan.Changes)
			{
				$matching = @($grid.Rows | Where-Object { [string]$_.Cells[0].Value -eq [string]$change.Id })
				if ($matching.Count -ne 1 -or -not $grid.Columns.Contains([string]$change.Field) -or $grid.Columns[[string]$change.Field].ReadOnly) { throw 'A saved tax field is no longer editable.' }
				$matching[0].Cells[[string]$change.Field].Value = [string]$change.Value
			}
			$startPicker.Value = ([datetime]$oldPlan.StartUtc).ToLocalTime()
			if (Test_Tax_Deployment_Followup -Plan $oldPlan)
			{
				$endPicker.Value = ([datetime]$oldPlan.EndUtc).ToLocalTime()
				$mode.SelectedIndex = if ($startPicker.Value -gt (Get-Date)) { 3 } else { 2 }
				$restore.SelectedIndex = if ($oldPlan.RestoreMode -eq 'Custom') { 1 } else { 0 }
			}
			else { $mode.SelectedIndex = if ($startPicker.Value -gt (Get-Date)) { 1 } else { 0 } }
			$remote = @($oldPlan.Targets | Where-Object { -not $_.IsSource })
			$lanes.Checked = ($remote.Count -gt 0)
			if ($role -eq 'Host')
			{
				$includeHost.Checked = (@($oldPlan.Targets | Where-Object { $_.IsSource }).Count -gt 0)
				$priorStores = @($remote | ForEach-Object { [string]$_.Store })
				if ($remote.Count -and -not @($remote | Where-Object { $_.QueuePath }).Count) { $routeMode.SelectedIndex = 1 }
			}
			else
			{
				$priorLanes = @($remote | ForEach-Object { if ($_.Lane) { [string]$_.Lane } elseif ($_.Name -match '(\d{3})$') { $Matches[1] } })
				if (-not $legacyOnly -and @($remote | Where-Object { $_.IniPath }).Count) { $routeMode.SelectedIndex = 1 }
			}
		}
		# A separate optional retry policy applies to every effective deployment phase.
		$probeControls = New_Tax_Probe_Controls -Form $dialog -X 16 -Y 478 -Plan $oldPlan
		# VAT-inclusive stores carry the rate only for display; a rate change must also rescale
		# stored prices as an ADDRPL batch. Remembered per store in Setup_Files.
		$vatMem = $null
		try { if (Test-Path -LiteralPath (Join-Path $script:SetupFiles 'Tax_VatInclusive.json')) { $vatMem = Get-Content -LiteralPath (Join-Path $script:SetupFiles 'Tax_VatInclusive.json') -Raw | ConvertFrom-Json } } catch { $vatMem = $null }
		$vatStoreKey = ([string]$script:FunctionResults['StoreNumber'])
		$vatCheck = New-Object System.Windows.Forms.CheckBox
		$vatCheck.Text = 'VAT-inclusive store: recompute store prices (old rate -> new rate)'
		$vatCheck.SetBounds(16, 514, 360, 30)
		if ($oldPlan -and $oldPlan.PSObject.Properties['PriceBatch'] -and $oldPlan.PriceBatch -and $oldPlan.PriceBatch.Enabled) { $vatCheck.Checked = $true }
		elseif ($vatMem -and $vatMem.PSObject.Properties[$vatStoreKey]) { $vatCheck.Checked = [bool]$vatMem.$vatStoreKey }
		$dialog.Controls.Add($vatCheck)
		$vatOldLbl = New-Object System.Windows.Forms.Label
		$vatOldLbl.Text = 'Old'
		$vatOldLbl.SetBounds(382, 518, 28, 20)
		$dialog.Controls.Add($vatOldLbl)
		$vatOld = New-Object System.Windows.Forms.TextBox
		$vatOld.SetBounds(412, 515, 60, 26)
		if ($oldPlan -and $oldPlan.PSObject.Properties['PriceBatch'] -and $oldPlan.PriceBatch) { $vatOld.Text = [string]$oldPlan.PriceBatch.OldRate }
		$dialog.Controls.Add($vatOld)
		$vatArrow = New-Object System.Windows.Forms.Label
		$vatArrow.Text = '->'
		$vatArrow.SetBounds(476, 518, 16, 20)
		$dialog.Controls.Add($vatArrow)
		$vatNewLbl = New-Object System.Windows.Forms.Label
		$vatNewLbl.Text = 'New'
		$vatNewLbl.SetBounds(494, 518, 28, 20)
		$dialog.Controls.Add($vatNewLbl)
		$vatNew = New-Object System.Windows.Forms.TextBox
		$vatNew.SetBounds(524, 515, 60, 26)
		if ($oldPlan -and $oldPlan.PSObject.Properties['PriceBatch'] -and $oldPlan.PriceBatch) { $vatNew.Text = [string]$oldPlan.PriceBatch.NewRate }
		$dialog.Controls.Add($vatNew)
		$vatDeptLbl = New-Object System.Windows.Forms.Label
		$vatDeptLbl.Text = 'Dept (blank = most used)'
		$vatDeptLbl.SetBounds(592, 518, 112, 20)
		$dialog.Controls.Add($vatDeptLbl)
		$vatDept = New-Object System.Windows.Forms.TextBox
		$vatDept.SetBounds(706, 515, 70, 26)
		$dialog.Controls.Add($vatDept)
		$vatTopLbl = New-Object System.Windows.Forms.Label
		$vatTopLbl.Text = 'Test top'
		$vatTopLbl.SetBounds(784, 518, 52, 20)
		$dialog.Controls.Add($vatTopLbl)
		$vatTop = New-Object System.Windows.Forms.NumericUpDown
		$vatTop.Minimum = 0
		$vatTop.Maximum = 100000
		$vatTop.Value = 0
		$vatTop.SetBounds(838, 515, 50, 26)
		$dialog.Controls.Add($vatTop)
		$status = New-Object System.Windows.Forms.TextBox
		$status.Multiline = $true
		$status.ReadOnly = $true
		$status.ScrollBars = 'Vertical'
		$status.SetBounds(16, 516, 968, 105)
		$dialog.Controls.Add($status)
		# Default to the same active set as Manage deployments. The optional history
		# view is read-only; cancelled and completed journals remain available for audit.
		$showHistory = New-Object System.Windows.Forms.CheckBox
		$showHistory.Text = 'Show history'
		$showHistory.SetBounds(440, 636, 175, 34)
		$showHistory.Checked = $false
		$dialog.Controls.Add($showHistory)
		$refresh = {
			$lines = @()
			if (Test-Path -LiteralPath $jobs)
			{
				foreach ($job in @(Get-ChildItem -LiteralPath $jobs -Filter '*.xml' -File | Sort-Object LastWriteTime -Descending))
				{
					try
					{
						$p = Import-Clixml -LiteralPath $job.FullName
						$lines += @(Get_Tax_Deployment_Display_Lines -Plan $p -IncludeHistory:$showHistory.Checked)
					}
					catch { $lines += "Unreadable job: $($job.Name)" }
				}
			}
			if (-not $lines.Count)
			{
				$lines = if ($showHistory.Checked) { @('No deployment history.') } else { @('No active deployments.') }
			}
			# Do not reset the selection or scrollbar when a timer finds no change.
			$newText = $lines -join [Environment]::NewLine
			if ($status.Text -cne $newText) { $status.Text = $newText }
		}
		$showHistory.Add_CheckedChanged({ & $refresh })
		& $refresh
		$refreshButton = New-Object System.Windows.Forms.Button
		$refreshButton.Text = 'Refresh status'
		$refreshButton.SetBounds(16, 636, 155, 34)
		$refreshButton.Add_Click({ & $refresh })
		$dialog.Controls.Add($refreshButton)
		# The WinForms timer runs on the UI thread and never launches another worker.
		$statusTimer = New-Object System.Windows.Forms.Timer
		$statusTimer.Interval = 5000
		$statusTimer.Add_Tick({ & $refresh })
		$statusTimer.Start()
		$editButton = New-Object System.Windows.Forms.Button
		$editButton.Text = 'Manage deployments'
		$editButton.SetBounds(182, 636, 245, 34)
		$editButton.DialogResult = 'Retry'
		$editButton.Visible = -not $editing
		$dialog.Controls.Add($editButton)
		$cancel = New-Object System.Windows.Forms.Button
		$cancel.Text = 'Close'
		$cancel.DialogResult = 'Cancel'
		$cancel.SetBounds(824, 636, 160, 34)
		$dialog.CancelButton = $cancel
		$dialog.Controls.Add($cancel)
		$submit = New-Object System.Windows.Forms.Button
		$submit.Text = if ($editing) { 'Review changes' } else { 'Review deployment' }
		$submit.DialogResult = 'OK'
		$submit.SetBounds(628, 636, 186, 34)
		$dialog.Controls.Add($submit)
		$sync = {
			$startPicker.Enabled = ($mode.SelectedIndex -in @(1, 3))
			$restore.Enabled = ($mode.SelectedIndex -in @(2, 3))
			$endPicker.Enabled = $restore.Enabled
			# Hide disabled dates to avoid the appearance of a scheduled follow-up.
			$startPicker.Visible = $startPicker.Enabled
			$restore.Visible = $restore.Enabled
			$endPicker.Visible = $endPicker.Enabled
		}
		$mode.Add_SelectedIndexChanged({ & $sync })
		& $sync
		if ($Apply_Modern_Popup_Style) { & $Apply_Modern_Popup_Style $dialog }
		$dialogResult = $dialog.ShowDialog()
		$statusTimer.Stop()
		if ($dialogResult -eq 'Retry' -and -not $editing)
		{
			$selectedEdit = Select_Tax_Deployment_Edit -Jobs $jobs -Root $root
			if ($selectedEdit) { Show_Tax_Deployment_Manager -EditSelection $selectedEdit }
			return
		}
		if ($dialogResult -ne 'OK') { return }
		[void]$grid.EndEdit()
		if ($role -eq 'Host' -and -not $lanes.Checked -and -not $includeHost.Checked)
		{
			[void][System.Windows.Forms.MessageBox]::Show('No deployment destinations selected. Reopen the manager and select stores, Host SQL, or both. Nothing was scheduled.', 'Select destinations', 'OK', 'Information')
			return
		}
		$changes = @()
		foreach ($row in $grid.Rows)
		{
			for ($i = 1; $i -lt $grid.Columns.Count; $i++)
			{
				$v = [string]$row.Cells[$i].Value
				$old = [string]$row.Tag[$i]
				if ($v -ceq $old) { continue }
				$changes += [pscustomobject]@{ Id = [string]$row.Cells[0].Value; Field = $grid.Columns[$i].Name; Expected = $old; Value = $v; Later = $old }
			}
		}
		if (-not $changes.Count) { throw 'No tax fields were changed.' }
		# Disabled controls cannot accidentally supply dates or restoration values.
		$schedule = New_Tax_Deployment_Schedule -Mode $mode.SelectedIndex -Start $startPicker.Value -End $endPicker.Value -FollowupMode $restore.SelectedIndex
		$startUtc = $schedule.StartUtc
		$endUtc = $schedule.EndUtc
		$restoreMode = $schedule.RestoreMode
		$probePolicy = New_Tax_Probe_Policy -Enabled $probeControls.Enabled.Checked -IntervalMinutes ([int]$probeControls.Interval.Value) -DurationHours $probeControls.Hours.Value
		if ($restoreMode -eq 'None') { foreach ($c in $changes) { $c.Later = $null } }
		if (Test_Tax_Deployment_Followup -Plan $schedule)
		{
			if ($restoreMode -eq 'Custom')
			{
				$follow = New-Object System.Windows.Forms.Form
				$follow.Text = 'Custom follow-up values'
				$follow.StartPosition = 'CenterScreen'
				$follow.ClientSize = [System.Drawing.Size]::new(700, 350)
				$fg = New-Object System.Windows.Forms.DataGridView
				$fg.Dock = 'Top'
				$fg.Height = 290
				$fg.AllowUserToAddRows = $false
				$fg.AllowUserToDeleteRows = $false
				$fg.AutoSizeColumnsMode = 'Fill'
				foreach ($name in @('Tax ID', 'Field', 'Activation', 'Follow-up')) { [void]$fg.Columns.Add($name, $name) }
				foreach ($i in 0..2) { $fg.Columns[$i].ReadOnly = $true }
				foreach ($c in $changes)
				{
					$previous = @()
					if ($editing -and $oldPlan.RestoreMode -eq 'Custom') { $previous = @($oldPlan.Changes | Where-Object { $_.Id -eq $c.Id -and $_.Field -eq $c.Field }) }
					$laterValue = if ($previous.Count -eq 1) { $previous[0].Later } else { $c.Expected }
					[void]$fg.Rows.Add([object[]]@($c.Id, $fields[$c.Field], $c.Value, $laterValue))
				}
				$follow.Controls.Add($fg)
				$ok = New-Object System.Windows.Forms.Button
				$ok.Text = 'Use follow-up values'
				$ok.DialogResult = 'OK'
				$ok.SetBounds(480, 305, 200, 32)
				$follow.Controls.Add($ok)
				# Escape and Cancel both abandon the follow-up without creating a plan.
				$followCancel = New-Object System.Windows.Forms.Button
				$followCancel.Text = 'Cancel'
				$followCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
				$followCancel.SetBounds(350, 305, 120, 32)
				$follow.CancelButton = $followCancel
				$follow.Controls.Add($followCancel)
				try
				{
					if ($Apply_Modern_Popup_Style) { & $Apply_Modern_Popup_Style $follow }
					if ($follow.ShowDialog() -ne 'OK') { return }
					[void]$fg.EndEdit()
					for ($i = 0; $i -lt $changes.Count; $i++) { $changes[$i].Later = [string]$fg.Rows[$i].Cells[3].Value }
				}
				finally { $follow.Dispose() }
			}
		}
		# Reject invalid values before creating the job; the worker rechecks live types.
		foreach ($c in $changes)
		{
			foreach ($v in @($c.Value, $c.Later))
			{
				if ($c.Field -in @('F3065', 'F3066') -and $v -notin @('', '0', '1')) { throw 'ByLine and VAT accept blank, 0 or 1.' }
				if ($c.Field -ne 'F3061' -and $v -and $v -notmatch '^[+-]?\d+(?:\.\d+)?$') { throw "Invalid numeric value: $($c.Field)." }
			}
		}
		$independentSms = $null
		# A legacy Store has no SQL tax table or required master tax load. Its local
		# System.ini is the source and first target; selected lanes use their own snapshots.
		if ($legacyOnly)
		{
			foreach ($change in $changes) { $null = Get_Tax_Legacy_Field -Id $change.Id -Field $change.Field }
			$targets = @([pscustomobject]@{ Name = "Legacy Store $store server"; Store = $store; IsSource = $true; ConnectionString = ''; LoadPath = ''; IniPath = $localIni; LocalIni = $true; OfficePath = $script:OfficePath; Lane = '901'; State = 'Pending'; Original = @(); LastError = '' })
		}
		else
		{
			$load = Join-Path $script:OfficePath 'Load\Tax_Det_Load.sql'
			$null = ConvertTo_Tax_Det_Load -Rows $data.Rows -Template ([System.IO.File]::ReadAllText($load, [System.Text.Encoding]::GetEncoding(1252)))
			$targets = @([pscustomobject]@{ Name = "$role $store server"; Store = $store; IsSource = $true; ConnectionString = $cs; LoadPath = $load; State = 'Pending'; Original = @(); LastError = '' })
		}
		if ($lanes.Checked -and $role -eq 'Host')
		{
			$native = ($routeMode.SelectedIndex -eq 0)
			# A cancelled store picker must exit before confirmation or task registration.
			$remoteTargets = @(Select_Tax_Host_Stores -ConnectionString $cs -HostStore $store -SmsFile:$native -OfficePath $script:OfficePath -SelectedStores $priorStores | Where-Object { $null -ne $_ })
			if (-not $remoteTargets.Count) { return }
			$targets += $remoteTargets
			if (-not $includeHost.Checked)
			{
				# A store-only deployment reserves only the selected stores. Native mode
				# snapshots the reviewed Host rows; direct SQL snapshots each remote store.
				$targets = @($remoteTargets)
				if ($native)
				{
					$template = [System.IO.File]::ReadAllText($load, [System.Text.Encoding]::GetEncoding(1252))
					$independentSms = New_Tax_Store_Snapshot -Data $data -Changes $changes -Template $template -RestoreMode $restoreMode
					# Validate both payloads now, before registering any scheduled job.
					$null = New_Tax_Store_Payload -Snapshot $independentSms -Phase Activate
					if ($endUtc) { $null = New_Tax_Store_Payload -Snapshot $independentSms -Phase $restoreMode }
				}
			}
		}
		elseif ($lanes.Checked -and ($legacyOnly -or $routeMode.SelectedIndex -eq 1))
		{
			# Validate all selected fields before choosing lanes or registering a job.
			# Unknown SQL fields must not be silently dropped from legacy deployment.
			foreach ($change in $changes) { $null = Get_Tax_Legacy_Field -Id $change.Id -Field $change.Field }
			$terPath = Join-Path $script:OfficePath 'Load\Ter_Load.sql'
			$legacy = @(Get_Tax_Legacy_Lanes -Text ([System.IO.File]::ReadAllText($terPath, [System.Text.Encoding]::Default)) -StoreNumber $store)
			if (-not $legacy.Count) { throw 'No valid legacy lane mappings in Ter_Load.sql.' }
			$choices = @{}
			foreach ($node in $legacy) { $choices["$($node.Lane) | $($node.Machine)"] = $node }
			$prechecked = @($choices.Keys | Where-Object { $choices[$_].Lane -in $priorLanes })
			$selected = Show_CheckList_Form -Title 'Legacy tax - Select lanes' -Prompt 'Select lanes for System.ini tax deployment.' -Items @($choices.Keys | Sort-Object) -CheckedItems $prechecked
			$nodes = @(Resolve_Tax_Host_Selection -Selection $selected -Choices $choices)
			if (-not $nodes.Count) { return }
			foreach ($node in $nodes)
			{
				$targets += [pscustomobject]@{ Name = "Legacy lane $($node.Lane)"; Store = $store; IsSource = $false; ConnectionString = ''; LoadPath = ''; IniPath = $node.IniPath; TerPath = $terPath; Lane = $node.Lane; State = 'Pending'; Original = @(); LastError = '' }
			}
		}
		elseif ($lanes.Checked)
		{
			$selection = Show_Node_Selection_Form -StoreNumber $store -NodeTypes 'Lane' -SelectedLanes $priorLanes
			if (-not $selection -or -not $selection.Lanes) { return }
			foreach ($lane in $selection.Lanes)
			{
				$laneProto = if ($script:LaneProtocols -and $script:LaneProtocols.ContainsKey($lane)) { [string]$script:LaneProtocols[$lane] } else { '' }
				if ($laneProto -eq 'TCP' -or $laneProto -eq 'Named Pipes')
				{
					$info = Get_All_Lanes_Database_Info -LaneNumber $lane
					if (-not $info -or $info.DBName -ne 'LANESQL') { throw "Lane $lane has no verified LANESQL route." }
					$route = if ($laneProto -eq 'Named Pipes') { $info.NamedPipesConnStr } else { $info.TcpConnStr }
					if (-not $route) { throw "Lane $lane has no SQL route." }
					$targets += [pscustomobject]@{ Name = "Lane $lane"; Store = $store; IsSource = $false; ConnectionString = $route; LoadPath = ''; XFFolder = (Join-Path $script:OfficePath ("XF{0}{1}" -f $store, ([int]$lane).ToString('000'))); State = 'Pending'; Original = @(); LastError = '' }
				}
				else
				{
					# SQL File / Offline / unknown protocol: no direct SQL route today. Fall back to
					# the native SMS copy into the lane's OWN outbound folder (Office\XF<store><lane>):
					# XF<store>901 is the server-processing folder and never reaches a lane, so only
					# the lane-numbered folder delivers. Fire-and-forget, delivery not verified.
					$laneNum = ([int]$lane).ToString('000')
					$laneFolder = Join-Path $script:OfficePath ("XF{0}{1}" -f $store, $laneNum)
					if (-not [System.IO.Directory]::Exists($laneFolder)) { throw "Lane $lane has no XF folder ($laneFolder); the native SMS copy cannot be routed." }
					$targets += [pscustomobject]@{ Name = "Lane $lane via XF copy"; Store = $store; IsSource = $false; ConnectionString = ''; LoadPath = ''; QueuePath = (Join-Path $laneFolder 'Tax_Det_Load.sql'); State = 'Pending'; Original = @(); LastError = '' }
				}
			}
		}
		# Check reservations before showing the final confirmation. Repeat this
		# check under the queue lock below to protect against concurrent scheduling.
		if (Test-Path -LiteralPath $jobs)
		{
			foreach ($job in @(Get-ChildItem -LiteralPath $jobs -Filter '*.xml' -File))
			{
				$existing = Import-Clixml -LiteralPath $job.FullName
				if ($editing -and $job.FullName -ieq $EditSelection.Path) { continue }
				$reason = Get_Tax_Deployment_Conflict -Targets $targets -Existing $existing -Role $role
				if ($reason)
				{
					[void][System.Windows.Forms.MessageBox]::Show($reason, 'Deployment destination reserved', 'OK', 'Information')
					return
				}
			}
		}
		$preview = @(Get_Tax_Deployment_Preview -Schedule $schedule -Targets $targets -Changes $changes -Fields $fields)
		if ($probePolicy.ProbeEnabled)
		{
			$preview += '', "Repeated probes: every $($probePolicy.ProbeIntervalMinutes) minute(s), for $($probePolicy.ProbeDurationMinutes / 60) hour(s) per phase. Only unresolved destinations are retried. Runs hidden."
		}
		else { $preview += '', 'Repeated probes disabled: one attempt per phase. Runs hidden.' }
		$queueTargets = @($targets | Where-Object { $_.PSObject.Properties['QueuePath'] -and $_.QueuePath })
		if ($queueTargets.Count)
		{
			$preview += '', 'Native SMS: full Host TAX_DET load with ADDRPL will be queued; existing matching store rows may be replaced. Delivery is not verified remotely.'
			if (@($queueTargets | Where-Object { $_.Name -match 'via XF copy' }).Count)
			{
				$preview += 'Selected lane(s) are on the SQL File/Offline protocol: they receive the tax through this XF copy instead of direct SQL. Unverified and cannot be recalled once consumed.'
			}
			if ($independentSms)
			{
				$preview += 'Store-only schedule: Host SQL and master load remain unchanged. The full payload uses the Host values reviewed now.'
				if (Test_Tax_Deployment_Followup -Plan $schedule) { $preview += 'Original restoration uses those reviewed Host values, not the receiving store values.' }
			}
			if ($endUtc)
			{
				$preview += 'Follow-up: publish the effective Host load at the second date. Restore original means original Host values, not individual store values. SMS transport may delay remote application.'
			}
			foreach ($t in $queueTargets) { $preview += $t.QueuePath }
		}
		else
		{
			$legacyTargets = @($targets | Where-Object { $_.PSObject.Properties['IniPath'] -and $_.IniPath })
			if ($legacyTargets.Count)
			{
				if ($legacyOnly)
				{
					$preview += '', 'Legacy-only: update local server System.ini and selected lane System.ini files. No TAX_DET SQL or master tax load is used.'
				}
				else
				{
					$preview += '', 'Legacy lane route: local server SQL and master load are updated; selected lanes receive mapped TAX/RECTAX keys in System.ini.'
				}
				$preview += 'Each INI target has its own original snapshot. Blank values remain empty. The task runs as the logged-on administrator. No lane SQL update or XF file is sent.'
				foreach ($t in $legacyTargets) { $preview += $t.IniPath }
			}
			else
			{
				$preview += '', 'Direct SQL: selected targets are updated with per-target snapshots.'
				if ($role -eq 'Host' -and -not @($targets | Where-Object { $_.IsSource }).Count) { $preview += 'Store-only schedule: Host SQL and master load remain unchanged.' }
			}
		}
		# VAT-inclusive price batch settings (validated here, not at the controls)
		$priceBatch = $null
		if ($vatCheck.Checked)
		{
			$rateField = ''
			foreach ($c in @($changes)) { if ($c.Field -in @('F3062', 'F3066')) { $rateField = [string]$c.Field; break } }
			$oldRateTxt = $vatOld.Text.Trim()
			$newRateTxt = $vatNew.Text.Trim()
			if (-not $oldRateTxt -and $rateField -and $data)
			{
				$srcRow = @($data.Rows | Where-Object { [string]$_.F3060 -eq [string](@($changes | Where-Object { $_.Field -eq $rateField }) | Select-Object -First 1).Id } | Select-Object -First 1)
				if ($srcRow) { $oldRateTxt = [string]$srcRow[0].$rateField }
			}
			if (-not $newRateTxt -and $rateField)
			{
				$chg = @($changes | Where-Object { $_.Field -eq $rateField }) | Select-Object -First 1
				if ($chg) { $newRateTxt = [string]$chg.After }
			}
			$oldRateDec = 0d
			$newRateDec = 0d
			if (-not [decimal]::TryParse($oldRateTxt, [ref]$oldRateDec) -or $oldRateDec -le 0) { throw 'VAT-inclusive price batch: enter a valid old rate (> 0).' }
			if (-not [decimal]::TryParse($newRateTxt, [ref]$newRateDec) -or $newRateDec -le 0) { throw 'VAT-inclusive price batch: enter a valid new rate (> 0).' }
			$pbIni = ([datetime]$startUtc).ToLocalTime().Date
			$pbFin = if (Test_Tax_Deployment_Followup -Plan $schedule) { ([datetime]$endUtc).ToLocalTime().Date } else { $null }
			$priceBatch = @{ Enabled = $true; OldRate = $oldRateDec; NewRate = $newRateDec; Ini = $pbIni; Target = $vatDept.Text.Trim(); Top = [int]$vatTop.Value }
			$winTxt = if ($pbFin) { " until $pbFin" } else { ' (open-ended)' }
			$preview += '', "VAT-inclusive price batch: old $oldRateDec -> new $newRateDec, window from $pbIni$winTxt."
			try
			{
				$pbPrev = New_Tax_Store_Price_Batch -Connection $conn -OldRate $oldRateDec -NewRate $newRateDec -Ini $pbIni -Fin $pbFin -Description ('StorePrice ' + $oldRateDec + '->' + $newRateDec) -Source ($store + '901') -Target $priceBatch.Target -Top $priceBatch.Top -Preview
				$sampleTxt = if ($pbPrev.Sample) { '; first: ' + $pbPrev.Sample } else { '' }
				$preview += "  preview: $($pbPrev.Count) item(s)$sampleTxt."
			}
			catch { $preview += "  price batch preview failed: $($_.Exception.Message)" }
		}
		if ([System.Windows.Forms.MessageBox]::Show(($preview -join [Environment]::NewLine), 'Confirm production tax deployment', 'YesNo', 'Warning') -ne 'Yes') { return }

		# Restrict SYSTEM worker inputs to administrators and SYSTEM.
		$null = New-Item -Path $root -ItemType Directory -Force
		$acl = Get-Acl -LiteralPath $root
		$acl.SetAccessRuleProtection($true, $false)
		foreach ($rule in @($acl.Access)) { $acl.RemoveAccessRuleAll($rule) }
		foreach ($sid in @('S-1-5-18', 'S-1-5-32-544'))
		{
			$identity = New-Object System.Security.Principal.SecurityIdentifier($sid)
			$rule = New-Object System.Security.AccessControl.FileSystemAccessRule($identity, 'FullControl', 'ContainerInherit,ObjectInherit', 'None', 'Allow')
			$acl.AddAccessRule($rule)
		}
		Set-Acl -LiteralPath $root -AclObject $acl
		foreach ($dir in @($jobs, (Join-Path $root 'Backups'))) { $null = New-Item -Path $dir -ItemType Directory -Force }
		$lock = [System.IO.File]::Open((Join-Path $root 'queue.lock'), 'OpenOrCreate', 'ReadWrite', 'None')
		foreach ($job in @(Get-ChildItem -LiteralPath $jobs -Filter '*.xml' -File))
		{
			$p = Import-Clixml -LiteralPath $job.FullName
			if ($editing -and $job.FullName -ieq $EditSelection.Path) { continue }
			$reason = Get_Tax_Deployment_Conflict -Targets $targets -Existing $p -Role $role
			if ($reason) { throw $reason }
		}
		# Recheck the journal before changing worker or task configuration.
		if ($editing)
		{
			if ((Get-FileHash -LiteralPath $EditSelection.Path -Algorithm SHA256).Hash -ne $EditSelection.Hash -or (Get_Tax_Deployment_Edit_Mode -Plan (Import-Clixml -LiteralPath $EditSelection.Path)) -ne 'Full') { throw 'Deployment changed while editing. Reopen it; no edits were saved.' }
		}
		try
		{
			$memPath = Join-Path $script:SetupFiles 'Tax_VatInclusive.json'
			$mem = $null
			if (Test-Path -LiteralPath $memPath) { try { $mem = Get-Content -LiteralPath $memPath -Raw | ConvertFrom-Json } catch { $mem = $null } }
			if (-not $mem) { $mem = New-Object PSObject }
			$mem | Add-Member -NotePropertyName $vatStoreKey -NotePropertyValue ([bool]$vatCheck.Checked) -Force
			($mem | ConvertTo-Json -Depth 4) | Set-Content -LiteralPath $memPath -Encoding UTF8
		}
		catch { }
		Register_Tax_Deployment_Worker -Root $root -Targets $targets
		$taskName = 'TBS Tax Deployment Manager'
		$jobId = if ($editing) { $oldPlan.Id } else { [guid]::NewGuid().ToString('N') }
		$plan = [pscustomobject]@{ Id = $jobId; StartUtc = $startUtc; EndUtc = $endUtc; RestoreMode = $restoreMode; Changes = $changes; Targets = $targets; Status = 'Pending'; SmsPayload = ''; SmsPayloadPhase = ''; SmsActivationPayload = ''; IndependentSms = $independentSms; ProbeEnabled = $probePolicy.ProbeEnabled; ProbeIntervalMinutes = $probePolicy.ProbeIntervalMinutes; ProbeDurationMinutes = $probePolicy.ProbeDurationMinutes; ProbePhase = ''; ProbeFirstUtc = $null; ProbeNextUtc = $null; ProbeDeadlineUtc = $null; ProbeExhausted = $false; ProbeAttempts = 0; PriceBatch = $priceBatch }
		if ($editing)
		{
			Save_Tax_Deployment_Edit -Path $EditSelection.Path -ExpectedHash $EditSelection.Hash -Plan $plan -EditMode Full -Root $root
		}
		else { Save_Tax_Deployment_State -Path (Join-Path $jobs ($plan.Id + '.xml')) -State $plan }
		$lock.Dispose()
		$lock = $null
		$verb = if ($editing) { 'updated' } else { 'queued' }
		Write_Log "Tax deployment $($plan.Id) $verb. The schedule is saved; destination changes are not yet verified." 'green'
		try { Start-ScheduledTask -TaskName $taskName -ErrorAction Stop }
		catch
		{
			Write_Log "Schedule saved, but the worker could not start: $($_.Exception.Message). Use Manage deployments to retry." 'red'
			[void][System.Windows.Forms.MessageBox]::Show('The schedule was saved, but the worker could not start. Use Manage deployments > Retry due work. Do not create a duplicate job.', 'Worker start failed', 'OK', 'Warning')
		}
	}
	catch
	{
		Write_Log "Tax deployment: $($_.Exception.Message)" 'red'
		# Log the script stack (not connection strings or SQL contents) for future diagnostics.
		if ($_.ScriptStackTrace) { Write_Log "Tax deployment stack: $($_.ScriptStackTrace)" 'red' }
		[void][System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Tax Deployment Manager', 'OK', 'Warning')
	}
	finally
	{
		if ($lock) { $lock.Dispose() }
		if ($conn) { $conn.Dispose() }
		if ($statusTimer) { $statusTimer.Stop(); $statusTimer.Dispose() }
		if ($dialog) { $dialog.Dispose() }
	}
}
