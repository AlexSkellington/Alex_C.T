$ErrorActionPreference='Continue'
$w="$PWD\TBS_Maintenance\src\Resources\Workers"
$d='C:\Storeman\Temp'; md $d -Force | out-null
$t="param([string]`$TcpPort = '1433')`r`n"+[IO.File]::ReadAllText("$w\Sql_Protocol_Settings.ps1")+"`r`n"+[IO.File]::ReadAllText("$w\Enable_SQL_Protocols_Worker.ps1")
$ps="$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
foreach($v in '2','5.1'){
 [IO.File]::WriteAllText("$d\Enable_SQL_Protocols_Lane_002.ps1",$t)
 "===== PS $v"
 & $ps -Version $v -NoProfile -ExecutionPolicy Bypass -File "$d\Enable_SQL_Protocols_Lane_002.ps1" -TcpPort 1433 2>&1 | % {[string]$_}
 "exit $LASTEXITCODE"; dir $d | select Name,Length | ft -auto | out-string
 gc "$d\Enable_SQL_Protocols_Lane_002.result.txt" -ea 0
 del "$d\*" -Force -ea 0
}
"===== PS2 through Task Scheduler as SYSTEM"
[IO.File]::WriteAllText("$d\Enable_SQL_Protocols_Lane_002.ps1",$t)
$a=@('/Create','/RU','SYSTEM','/RL','HIGHEST','/SC','DAILY','/ST','04:15','/TN','Pb2','/TR',"powershell.exe -Version 2 -NoProfile -ExecutionPolicy Bypass -File \`"$d\Enable_SQL_Protocols_Lane_002.ps1\`" -TcpPort 1433",'/F'); & schtasks.exe @a 2>&1 | % {[string]$_}
schtasks /run /tn Pb2; sleep 15
schtasks /query /tn Pb2 /v /fo csv | ConvertFrom-Csv | select 'Status','Last Run Time','Last Result' | fl
dir $d | select Name,Length | ft -auto | out-string
"===== PS2 quirks"
[IO.File]::WriteAllText("$d\q.ps1",'$x=[pscustomobject]@{A=1}; $x.GetType().FullName; try{[string]::IsNullOrWhiteSpace("a")}catch{"NOWS: "+$_.Exception.Message}; "MI=" + $MyInvocation.MyCommand.Path; $l=New-Object System.Collections.Generic.List[string]; $l.Add("z"); $r=@("a","b")+$l; $r.Count; "cmd=$PSCommandPath|root=$PSScriptRoot|"')
& $ps -Version 2 -NoProfile -ExecutionPolicy Bypass -File "$d\q.ps1"
exit 0
