$ErrorActionPreference='Continue'
function T($n){ "`n===== $n" }
T 'V1 with RL'
$a=@('/Create','/RU','SYSTEM','/RL','HIGHEST','/SC','DAILY','/ST','04:15','/TN','PbV1RL','/TR','powershell.exe -NoProfile -File \"C:\Storeman\Temp\x.ps1\" -TcpPort 1433','/V1','/F'); & schtasks.exe @a 2>&1 | % {[string]$_}; "exit $LASTEXITCODE"
T 'V1 no RL'
$a=@('/Create','/RU','SYSTEM','/SC','DAILY','/ST','04:15','/TN','PbV1','/TR','powershell.exe -NoProfile -File \"C:\Storeman\Temp\x.ps1\" -TcpPort 1433','/V1','/F'); & schtasks.exe @a 2>&1 | % {[string]$_}; "exit $LASTEXITCODE"
& schtasks.exe /Query /TN PbV1 /XML 2>&1 | % {[string]$_}
& schtasks.exe /Query /TN PbV1 /V /FO CSV 2>&1 | % {[string]$_}
T 'V1 once'
$a=@('/Create','/RU','SYSTEM','/SC','ONCE','/ST','23:58','/TN','PbV1o','/TR','cmd.exe /c echo hi','/V1','/F'); & schtasks.exe @a 2>&1 | % {[string]$_}; "exit $LASTEXITCODE"
T 'NT AUTHORITY full'
$a=@('/Create','/RU','NT AUTHORITY\SYSTEM','/RL','HIGHEST','/SC','DAILY','/ST','04:15','/TN','PbFull','/TR','cmd.exe /c echo','/F'); & schtasks.exe @a 2>&1 | % {[string]$_}; "exit $LASTEXITCODE"
T 'minute task xml'
$a=@('/Create','/RU','SYSTEM','/SC','MINUTE','/MO','1','/TN','PbMin','/TR','cmd.exe /c echo','/F'); & schtasks.exe @a 2>&1 | % {[string]$_}
& schtasks.exe /Query /TN PbMin /XML 2>&1 | % {[string]$_}
T 'COM interactive'
$me=[Security.Principal.WindowsIdentity]::GetCurrent().Name; $me
$xml=@"
<Task version="1.2" xmlns="http://schemas.microsoft.com/windows/2004/02/mit/task"><Triggers><TimeTrigger><Repetition><Interval>PT1M</Interval><StopAtDurationEnd>false</StopAtDurationEnd></Repetition><StartBoundary>$((Get-Date).AddMinutes(1).ToString('yyyy-MM-ddTHH:mm:ss'))</StartBoundary><Enabled>true</Enabled></TimeTrigger><LogonTrigger><Enabled>true</Enabled><UserId>$me</UserId></LogonTrigger></Triggers><Principals><Principal id="Author"><UserId>$me</UserId><LogonType>InteractiveToken</LogonType><RunLevel>HighestAvailable</RunLevel></Principal></Principals><Settings><MultipleInstancesPolicy>IgnoreNew</MultipleInstancesPolicy><DisallowStartIfOnBatteries>true</DisallowStartIfOnBatteries><StopIfGoingOnBatteries>true</StopIfGoingOnBatteries><StartWhenAvailable>true</StartWhenAvailable><ExecutionTimeLimit>PT10M</ExecutionTimeLimit></Settings><Actions Context="Author"><Exec><Command>cmd.exe</Command><Arguments>/c echo hi &gt; C:\com.txt</Arguments></Exec></Actions></Task>
"@
try { $s=New-Object -ComObject Schedule.Service; $s.Connect(); $t=$s.GetFolder('\').RegisterTask('PbCom',$xml,6,$null,$null,3); "state $($t.State)"; $null=$t.Run($null); Start-Sleep 5; $t=$s.GetFolder('\').GetTask('PbCom'); "state $($t.State) last $($t.LastRunTime) res $($t.LastTaskResult) next $($t.NextRunTime) user $($t.Definition.Principal.UserId)"; Test-Path C:\com.txt } catch { "ERR $($_.Exception.Message)" }
(Export-ScheduledTask -TaskName PbCom)
T 'what the current code makes'
$trg = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval (New-TimeSpan -Minutes 1)
$set = New-ScheduledTaskSettingsSet -MultipleInstances IgnoreNew -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Minutes 10)
$act = New-ScheduledTaskAction -Execute 'wscript.exe' -Argument 'x'
$null = Register-ScheduledTask -TaskName PbOld -Action $act -Trigger @($trg,(New-ScheduledTaskTrigger -AtLogOn -User $me)) -Settings $set -Principal (New-ScheduledTaskPrincipal -UserId $me -LogonType Interactive -RunLevel Highest) -Force
(Export-ScheduledTask -TaskName PbOld)
T 'function named schtasks.exe'
function schtasks.exe { $global:LASTEXITCODE = 7; "fake $args" }
& schtasks.exe /x; $LASTEXITCODE
Remove-Item function:\schtasks.exe
T 'SQL'
$l=@(gci "$env:ProgramFiles\Microsoft SQL Server\*\Tools\Binn\SqlLocalDB.exe" | sort FullName -desc)[0].FullName; $l
& $l start MSSQLLocalDB
$cn=New-Object System.Data.SqlClient.SqlConnection 'Server=(localdb)\MSSQLLocalDB;Integrated Security=True;Connect Timeout=60'; $cn.Open()
function Q($q){ $c=$cn.CreateCommand(); $c.CommandText=$q; try { $r=$c.ExecuteReader(); while($r.Read()){ $o=@(); for($i=0;$i -lt $r.FieldCount;$i++){ $v=$r.GetValue($i); $o+= $r.GetName($i)+'='+$(if($v -is [DBNull]){'<NULL>'}else{$v}) }; $o -join ' | ' }; $r.Close() } catch { "SQLERR $($_.Exception.Message)" } }
Q "select @@version v, @@SERVERNAME sn, serverproperty('ServerName') p, serverproperty('MachineName') m, serverproperty('ComputerNamePhysicalNetBIOS') pn"
Q "select server_id,name from sys.servers"
$m=$env:COMPUTERNAME.ToUpper(); $pw='Mg!abcd1234a1'
net user pbold $pw /add; net user pbgone $pw /add; net user pbnolog $pw /add
Q "create login [$m\pbold] from windows; create login [$m\pbgone] from windows"
Q "select name, suser_sname(sid) s from sys.server_principals where name like '%\pb%'"
Rename-LocalUser pbold pbnew; net user pbgone /delete
Q "select name, suser_sname(sid) s from sys.server_principals where name like '%\pb%'"
Q "select suser_sid(N'$m\pbnolog') a, suser_sid(N'$m\pbnew') b, suser_sid(N'$m\nobody_x') c, suser_sid(N'$m\nobody_x',0) d, suser_sid(N'$m\pbnolog',0) e"
Q "exec sp_validatelogins"
Q "select has_perms_by_name(null,null,'ALTER ANY LOGIN') p, is_srvrolemember('sysadmin') s"
Q "exec sp_dropserver @server=@@SERVERNAME; select 1 x"
Q "select server_id,name from sys.servers; "
Q "select @@SERVERNAME s"
exit 0
