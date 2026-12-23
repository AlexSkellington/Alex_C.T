$ErrorActionPreference='Continue'
Add-Type @"
using System; using System.Runtime.InteropServices;
public static class LsaDom {
 [StructLayout(LayoutKind.Sequential)] struct US { public ushort Length; public ushort Max; public IntPtr Buf; }
 [StructLayout(LayoutKind.Sequential)] struct OA { public int Length; public IntPtr Root; public IntPtr Name; public int Attr; public IntPtr Sd; public IntPtr Qos; }
 [StructLayout(LayoutKind.Sequential)] struct ADI { public US Name; public IntPtr Sid; }
 [DllImport("advapi32")] static extern uint LsaOpenPolicy(IntPtr sys, ref OA oa, uint access, out IntPtr h);
 [DllImport("advapi32")] static extern uint LsaQueryInformationPolicy(IntPtr h, int c, out IntPtr b);
 [DllImport("advapi32")] static extern uint LsaSetInformationPolicy(IntPtr h, int c, IntPtr b);
 [DllImport("advapi32")] static extern uint LsaClose(IntPtr h);
 public static string Set(string name) {
  OA oa = new OA(); oa.Length = Marshal.SizeOf(typeof(OA)); IntPtr h; uint r = LsaOpenPolicy(IntPtr.Zero, ref oa, 0xF0FFF, out h); if (r!=0) return "open "+r.ToString("x");
  IntPtr b; r = LsaQueryInformationPolicy(h, 5, out b); if (r!=0) return "query "+r.ToString("x");
  ADI a = (ADI)Marshal.PtrToStructure(b, typeof(ADI)); string old = Marshal.PtrToStringUni(a.Name.Buf, a.Name.Length/2);
  a.Name.Buf = Marshal.StringToHGlobalUni(name); a.Name.Length=(ushort)(name.Length*2); a.Name.Max=(ushort)(name.Length*2+2);
  IntPtr n = Marshal.AllocHGlobal(Marshal.SizeOf(typeof(ADI))); Marshal.StructureToPtr(a, n, false);
  r = LsaSetInformationPolicy(h, 5, n); LsaClose(h); return old+" -> "+name+" "+r.ToString("x"); }
}
"@
function SetName($n){ [LsaDom]::Set($n); Set-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\ComputerName\ActiveComputerName' ComputerName $n; $env:COMPUTERNAME=$n; cmd /c "hostname & echo %COMPUTERNAME%"; "MachineName: "+[Environment]::MachineName }
$l=@(gci "$env:ProgramFiles\Microsoft SQL Server\*\Tools\Binn\SqlLocalDB.exe" | sort FullName -desc)[0].FullName
function Q($q,$db='master'){ $cn=New-Object System.Data.SqlClient.SqlConnection "Server=(localdb)\Ren;Database=$db;Integrated Security=True;Connect Timeout=60"; try{ $cn.Open(); $c=$cn.CreateCommand(); $c.CommandText=$q; $r=$c.ExecuteReader(); while($r.Read()){ $o=@(); for($i=0;$i -lt $r.FieldCount;$i++){ $v=$r.GetValue($i); $o+= $r.GetName($i)+'='+$(if($v -is [DBNull]){'<NULL>'}else{$v}) }; $o -join ' | ' }; $r.Close() } catch { "SQLERR $($_.Exception.Message)" } finally {$cn.Dispose()} }
"===== as POS001"; SetName 'POS001'
$pw='Mg!abcd1234a1'; net user operator1 $pw /add
(New-Object Security.Principal.NTAccount('POS001\operator1')).Translate([Security.Principal.SecurityIdentifier]).Translate([Security.Principal.NTAccount]).Value
& $l create Ren -s
Q "select @@SERVERNAME a, serverproperty('ServerName') b, serverproperty('MachineName') c"
Q "create login [POS001\operator1] from windows; create database RenDb"
Q "create user [POS001\operator1] for login [POS001\operator1]" RenDb
Q "select name from sys.server_principals where type in ('U','G')"
"===== as POS005"; SetName 'POS005'
& $l stop Ren; & $l start Ren
Q "select @@SERVERNAME a, serverproperty('ServerName') b, serverproperty('MachineName') c"
Q "select name, suser_sname(sid) s, case when suser_sid(N'POS005\operator1')=sid then 1 else 0 end same from sys.server_principals where type in ('U','G') and name like '%operator1'"
Q "select suser_sid(N'POS001\operator1') oldn"
Q "exec sp_validatelogins"
Q "alter login [POS001\operator1] with name=[POS005\operator1]"
Q "select name from sys.server_principals where type in ('U','G')"
"===== sp_addserver"
Q "select server_id,name from sys.servers"
Q "exec sp_addserver @server='POS001', @local='local'"
Q "select server_id,name from sys.servers"
& $l stop Ren; & $l start Ren
Q "select @@SERVERNAME a, serverproperty('ServerName') b"
Q "exec sp_dropserver @server=N'POS001'; exec sp_addserver @server='POS005', @local='local'"
Q "select @@SERVERNAME a; "
Q "select server_id,name from sys.servers"
exit 0
