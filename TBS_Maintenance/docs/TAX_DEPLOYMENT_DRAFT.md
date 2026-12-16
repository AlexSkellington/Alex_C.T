# Tax Deployment Manager (draft, not for production)
 
Server Tools > Tax Deployment Manager. Supports editing existing TAX_DET fields on a store server or Host (HOSTSQL or legacy store 999 / STORESQL), immediate or scheduled activation, and optional original/custom follow-up. State, worker, backups and logs live under Scripts/Tax_Deployment. One pending plan at a time. A SYSTEM task checks every minute. The original snapshot is per target, captured at activation. SQL targets are verified after update; master load template is preserved.

## Release blockers

- Verify actual TAX_DET schema, F253 type and native SMS parsing against a test store.
- Validate Windows SYSTEM SQL permissions for local and remote lanes; the interactive connection is not proof of SYSTEM access.
- Host mode defaults to native SMS file publication into existing Office/XF<store>901 folders (e.g. XF014901). The full Host master payload is sent with ADDRPL and the archive bit cleared; remote consumption is not verified. Supports immediate or scheduled activation and original Host/custom follow-up. A follow-up can supersede its exact earlier pending activation at the same XF path. Direct SQL remains an alternative for per-store original/custom follow-up. Native delivery cannot recall a file already in transit or guarantee remote application time. Native SMS delivery ordering, remote master load regeneration and remote lane propagation still require a live test.
- File-only lane deployment deliberately disabled: stale activation files must not be processed after a restoration. Design and test expiry/ordering and acknowledgement using SMS.
- Add cancellation, retry controls and standalone restoration from history; the current history is read-only.
- Test failures at every SQL/file/journal commit boundary, including a process crash, SQL commit acknowledgement loss and master file replacement failure.
- Verify runtime target identity, ACL inheritance, task repetition and time-zone/DST handling before release.
- Run Windows PowerShell 5.1 CI, sandbox UI screenshots and SQL LocalDB tests. Do not merge or release until reviewed.
