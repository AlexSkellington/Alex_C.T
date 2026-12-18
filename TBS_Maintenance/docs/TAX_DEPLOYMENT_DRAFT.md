# Tax Deployment Manager (draft, not for production)
 
Server Tools > Schedule > Tax Deployment Manager. Supports editing existing TAX_DET fields on a store server or Host (HOSTSQL or legacy store 999 / STORESQL), immediate or scheduled activation, and optional original/custom follow-up. State, worker, backups and logs live under Scripts/Tax_Deployment. Multiple independent Host store plans; Store Server mode retains one pending plan. A SYSTEM task checks every minute. The original snapshot is per target, captured at activation. SQL targets are verified after update; master load template is preserved.

## Release blockers

- Verify actual TAX_DET schema, F253 type and native SMS parsing against a test store.
- Validate Windows SYSTEM SQL permissions for local and remote lanes; the interactive connection is not proof of SYSTEM access.
- Host mode defaults to native SMS file publication into existing Office/XF<store>901 folders (e.g. XF014901). The full Host master payload is sent with ADDRPL and the archive bit cleared; remote consumption is not verified. Supports immediate or scheduled activation and original Host/custom follow-up. A follow-up can supersede its exact earlier pending activation at the same XF path. Direct SQL remains an alternative for per-store original/custom follow-up. Native delivery cannot recall a file already in transit or guarantee remote application time. Native SMS delivery ordering, remote master load regeneration and remote lane propagation still require a live test.
- File-only lane deployment deliberately disabled: stale activation files must not be processed after a restoration. Design and test expiry/ordering and acknowledgement using SMS.
- Add cancellation, retry controls and standalone restoration from history; editing untouched schedules and fully activated follow-ups is supported.
- Test failures at every SQL/file/journal commit boundary, including a process crash, SQL commit acknowledgement loss and master file replacement failure.
- Verify runtime target identity, ACL inheritance, task repetition and time-zone/DST handling before release.
- Run Windows PowerShell 5.1 CI, sandbox UI screenshots and SQL LocalDB tests. Do not merge or release until reviewed.

## File/Offline lane fallback

Store Server mode with the Direct SQL (LANESQL) route: a selected lane whose current protocol
is not TCP or Named Pipes (SQL File, Offline or unknown) has no direct SQL route today, so it
is delivered through the native SMS mechanism instead: the regenerated ADDRPL master load is
published into that lane's OWN outbound folder (Office\XF<store><lane>) after the store source
verifies, and the target stays Queued/unverified. XF<store>901 is the server-processing folder
(XF<store>999 the Host), so a 901 copy never reaches a lane; only the lane-numbered folder
delivers. This is fire-and-forget: no remote acknowledgement, cannot be recalled once the lane
consumed it, and remote lane propagation remains unverified. TCP/Named-Pipes lanes keep direct
SQL.

## Legacy lane option

Store Server mode offers Legacy System.ini (sales/receiving tax) as an explicit alternative to LANESQL. It uses local Ter_Load.sql to resolve selected lane UNC paths, edits selected mapped keys in TAX1..7 and RECTAX1..6, snapshots each lane's original values at activation, and supports original/custom follow-up. Local server SQL and master load still update first. The legacy plan uses the current interactive administrator (no password, no execution while logged off), with minute retries and logon catch-up rather than the BAT's hourly 24-hour reassertion. Other modes retain SYSTEM. No lane SQL write or XF publication is performed. Verify actual TER layout, SMB access, System.ini read-back and SMS runtime reload behavior on a test lane.

Legacy field mapping: F3062 Rate, F3063 Start, F3064 Round, F3066 VAT, F3067 AddOn, F3068 TlzTxb, F3069 TlzTax. Sales IDs 1..7 map to TAX1..7; receiving IDs 11..16 map to RECTAX1..6 based on the supplied examples. Description, ByLine and Exempt TLZ are SQL-only until an INI equivalent is verified. Unmapped selections are rejected before scheduling. Existing blank values remain distinct from missing keys. Unrelated tax-table breakpoint settings are preserved.

On a Store Server where SQL specifically reports missing dbo.TAX_DET (208), the manager uses existing local System.ini tax sections for its preview and updates that local INI plus any selected lane INIs. No tax table or master tax load is required in this mode. Other SQL failures still stop rather than silently changing routes. Existing SQL and Host behavior are unchanged.

## Independent Host store schedules

When selected stores are included, the new Also update Host SQL and master load checkbox is off by default. Store-only native jobs freeze the complete reviewed Host TAX_DET baseline and typed edits in their own journal; each phase generates a timestamped ADDRPL payload independently. Original follow-up uses that reviewed baseline, not a remote store snapshot. Direct SQL store-only jobs capture each store's original values. Distinct stores may have pending jobs concurrently, including while an earlier Host-mutating job is pending. A pending/attention job reserves its selected stores and any shared Host write; overlapping reservations are rejected even if planned dates differ. Existing jobs retain their original behavior. The worker processes all due jobs and isolates job errors. Existing pending jobs can be edited using Edit scheduled deployment. Untouched jobs can change dates, tax fields, destination selection and route; fully activated jobs can edit or remove the remaining follow-up. Partially applied and terminal jobs remain read-only. Remote SMS consumption still needs live validation.

Host destination controls default to Deploy to selected stores checked and Update Host SQL and master load unchecked. Host-only requires selecting the Host checkbox explicitly. With neither selected no job is registered. Reservation messages distinguish Host and store collisions; checks run before confirmation and again under the queue lock.

Schedule edits preserve the ID, back up the prior journal under Backups/<ID>/Schedule_Revisions, exclude the edited job from destination reservation checks and verify its SHA256 under the worker lock before saving. Original snapshots remain intact after activation. Existing pending destinations are preselected in the pickers. Fully activated jobs can change the remaining date, mode and values for existing fields or remove the follow-up entirely. A partially applied or failed job remains read-only to protect recovery data.

## One-time deployment and management

Deploy now and Deploy later explicitly store RestoreMode=None and EndUtc=null. Disabled date controls are hidden and the confirmation never lists restoration values. Worker phase logic ignores stray old end dates in one-time jobs and marks them terminal after successful delivery. Manage deployments lists per-target status/errors plus task account, last result and next run; Retry due work reinstalls the current worker and runs only due jobs. Cancel an untouched job or explicitly stop a one-time job after manually verifying all affected destinations. Stopping never rolls back completed changes or recalls native SMS files; the full journal and prior revision are retained. Active or partially applied temporary jobs cannot be stopped through this action because doing so could abandon their restoration. Store Server retains a single-plan reservation while pending or attention.

## Optional repeated delivery probes

New deployments default to enabled, every 5 minutes for 6 hours per effective phase. Edit the interval (1-1440 minutes) and duration (0.25-168 hours), or disable for one attempt per phase. Retry windows start at the first actual attempt; only unresolved destinations are retried, never verified SQL/INI targets, conflicts or already queued native SMS files. A follow-up preempts activation and starts its own window. Exhausted final/one-time jobs enter Attention and retain their errors/reservations; exhausted temporary activation waits for its follow-up. Manage deployments can open a fresh retry window for unresolved due work without overwriting conflicts. Older journals keep previous behavior until explicitly edited. The task uses wscript.exe with a synchronous hidden launcher (window style 0, batch mode); the existing interactive administrator policy remains for legacy UNC access. The SQL worker uses Windows auth as the logged-on account first and falls back to the Tecnica SQL login when that account has no SQL login; the task hosts as the logged-on interactive user; SYSTEM is not used because store SQL servers have no login for it. Windows Script Host must be enabled. Native publication remains unverified remotely and cannot confirm receipt at a downstream lane.

The main status panel defaults to active Pending/Attention jobs only, matching Manage deployments. Show history displays closed jobs explicitly as historical with no further execution, including cancelled target labels without altering the original journal. The status refreshes every five seconds while the main dialog is open. No journal or backup is deleted.
