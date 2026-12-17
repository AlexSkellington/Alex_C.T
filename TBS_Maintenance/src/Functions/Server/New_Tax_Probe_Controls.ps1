# ===================================================================================================
# FUNCTION: New_Tax_Probe_Controls
# Optional repeat-probe controls shared by creation and editing. Default: 5 min / 6 h.
# ===================================================================================================

function New_Tax_Probe_Controls
{
	param ($Form, [int]$X, [int]$Y, $Plan)
	$enabled = New-Object System.Windows.Forms.CheckBox
	$enabled.Text = 'Repeat unsuccessful deployments'
	$enabled.SetBounds($X, $Y, 280, 30)
	$enabled.Checked = $true
	$Form.Controls.Add($enabled)

	$every = New-Object System.Windows.Forms.Label
	$every.Text = 'Every'
	$every.SetBounds(($X + 286), ($Y + 5), 55, 25)
	$Form.Controls.Add($every)
	$interval = New-Object System.Windows.Forms.NumericUpDown
	$interval.Minimum = 1
	$interval.Maximum = 1440
	$interval.Value = 5
	$interval.SetBounds(($X + 345), ($Y + 2), 75, 28)
	$Form.Controls.Add($interval)
	$minutes = New-Object System.Windows.Forms.Label
	$minutes.Text = 'minutes'
	$minutes.SetBounds(($X + 425), ($Y + 5), 65, 25)
	$Form.Controls.Add($minutes)

	$for = New-Object System.Windows.Forms.Label
	$for.Text = 'For'
	$for.SetBounds(($X + 502), ($Y + 5), 35, 25)
	$Form.Controls.Add($for)
	$hours = New-Object System.Windows.Forms.NumericUpDown
	$hours.DecimalPlaces = 2
	$hours.Minimum = [decimal]0.25
	$hours.Maximum = 168
	$hours.Increment = [decimal]0.25
	$hours.Value = 6
	$hours.SetBounds(($X + 540), ($Y + 2), 85, 28)
	$Form.Controls.Add($hours)
	$units = New-Object System.Windows.Forms.Label
	$units.Text = 'hours (per phase)'
	$units.SetBounds(($X + 630), ($Y + 5), 145, 25)
	$Form.Controls.Add($units)

	# An existing explicit policy is prepopulated; older journals can opt in here.
	if ($Plan -and $Plan.PSObject.Properties['ProbeEnabled'])
	{
		$enabled.Checked = [bool]$Plan.ProbeEnabled
		$interval.Value = [decimal]$Plan.ProbeIntervalMinutes
		$hours.Value = [decimal]$Plan.ProbeDurationMinutes / 60
	}
	$interval.Enabled = $enabled.Checked
	$hours.Enabled = $enabled.Checked
	# Store controls on the sender instead of depending on a departed function scope.
	$enabled.Tag = @($interval, $hours)
	$enabled.Add_CheckedChanged({
		param ($sender, $eventArgs)
		foreach ($control in $sender.Tag) { $control.Enabled = $sender.Checked }
	})
	[pscustomobject]@{ Enabled=$enabled; Interval=$interval; Hours=$hours }
}
