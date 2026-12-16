# Tax Deployment Manager (draft, not for production)
 
Server Tools > Tax Deployment Manager. Supports editing existing TAX_DET fields on a store server or Host (HOSTSQL or legacy store 999 / STORESQL), immediate or scheduled activation, and optional original/custom follow-up. State, worker, backups and logs live under Scripts/Tax_Deployment. One pending plan at a time. A SYSTEM task checks every minute. The original snapshot is per target, captured at activation. SQL targets are verified after update; master load template is preserved.

## Release blockers

- Verify actual TAX_DET schema, F253 type and native SMS parsing against a test store.
- Validate Windows SYSTEM SQL permissions for local and remote lanes; the interactive connection is not proof of SYSTEM access.
- Experimental Host mode supports direct SQL to explicitly selected active store servers with matching TER_TAB / Startup.ini identity and accessible master load files. Native SMS Host routing, LNK_TAB distribution and remote store lanes are not implemented; verify direct SQL and SMB permissions under SYSTEM.
- File-only lane deployment deliberately disabled: stale activation files must not be processed after a restoration. Design and test expiry/ordering and acknowledgement using SMS.
- Add cancellation, retry controls and standalone restoration from history; the current history is read-only.
- Test failures at every SQL/file/journal commit boundary, including a process crash, SQL commit acknowledgement loss and master file replacement failure.
- Verify runtime target identity, ACL inheritance, task repetition and time-zone/DST handling before release.
- Run Windows PowerShell 5.1 CI, sandbox UI screenshots and SQL LocalDB tests. Do not merge or release until reviewed.
