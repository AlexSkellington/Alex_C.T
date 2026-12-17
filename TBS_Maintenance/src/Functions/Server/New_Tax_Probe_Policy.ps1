# ===================================================================================================
# FUNCTION: New_Tax_Probe_Policy
# Validate user cadence and duration; save whole minutes for deterministic UTC arithmetic.
# ===================================================================================================

function New_Tax_Probe_Policy
{
	param ([bool]$Enabled = $true, [ValidateRange(1,1440)][int]$IntervalMinutes = 5, [ValidateRange(0.25,168)][decimal]$DurationHours = 6)
	$duration = [int][math]::Round(([double]$DurationHours * 60), 0, [MidpointRounding]::AwayFromZero)
	if ($Enabled -and $IntervalMinutes -gt $duration) { throw 'Probe interval must not exceed the total retry duration.' }
	[pscustomobject]@{ ProbeEnabled=$Enabled; ProbeIntervalMinutes=$IntervalMinutes; ProbeDurationMinutes=$duration }
}
