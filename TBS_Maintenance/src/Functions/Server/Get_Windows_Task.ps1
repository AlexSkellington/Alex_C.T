# ===================================================================================================
#                                   FUNCTION: Get_Windows_Task
# ---------------------------------------------------------------------------------------------------
# Description:
#   Returns one scheduled task of this computer through the Task Scheduler COM interface, which is
#   the same on every Windows since Vista / Server 2008. The ScheduledTasks cmdlets are not: they do
#   not exist before Windows 8 / Server 2012, and Server 2012 rejects parameter combinations that
#   newer versions accept. Throws when the task does not exist.
#
# Parameters:
#   - Name [string]: task name in the root folder (required)
#
# Returns:
#   the IRegisteredTask object: .State (1 disabled, 2 queued, 3 ready, 4 running), .LastRunTime,
#   .LastTaskResult, .NextRunTime, .Definition.Principal.UserId, .Run($null)
# ===================================================================================================

function Get_Windows_Task
{
	param (
		[Parameter(Mandatory = $true)]
		[string]$Name
	)

	$service = New-Object -ComObject 'Schedule.Service'
	$service.Connect()
	return $service.GetFolder('\').GetTask($Name)
}
