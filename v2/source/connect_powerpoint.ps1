# Resolve Microsoft's native application object without trusting WPS-overridden COM registration.
if (-not ('MicrosoftPptWindow' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
public static class MicrosoftPptWindow {
 public delegate bool EnumProc(IntPtr hwnd, IntPtr param);
 [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr hwnd, EnumProc cb, IntPtr param);
 [DllImport("user32.dll",CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr hwnd,StringBuilder text,int size);
 [DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr hwnd,uint id,ref Guid iid,[MarshalAs(UnmanagedType.Interface)] out object obj);
 public static object Find(IntPtr parent) {
  object result=null;
  EnumChildWindows(parent,(h,p)=>{
   var name=new StringBuilder(256);GetClassName(h,name,256);
   if(name.ToString()!="mdiClass")return true;
   var iid=new Guid("00020400-0000-0000-C000-000000000046");object value;
   if(AccessibleObjectFromWindow(h,0xFFFFFFF0,ref iid,out value)==0){result=value;return false;}
   return true;
  },IntPtr.Zero);
  return result;
 }
}
'@
}
function Connect-MicrosoftPowerPoint([string]$SourceFile) {
    $exe=Join-Path $env:ProgramFiles 'Microsoft Office\root\Office16\POWERPNT.EXE'
    if (-not (Test-Path -LiteralPath $exe)) { throw 'Microsoft PowerPoint 16 executable was not found.' }
    for ($attempt=0; $attempt -lt 120; $attempt++) {
        try {
            $running=[Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
            if ($running.Version -eq '16.0' -and $running.Path -like '*Microsoft Office*') {
                return $running
            }
        } catch {}
        foreach ($process in @(Get-Process POWERPNT -ErrorAction SilentlyContinue)) {
            if ($process.Path -ne $exe) { continue }
            $window=[MicrosoftPptWindow]::Find($process.MainWindowHandle)
            if ($window -ne $null) {
                $application=$window.Application
                if ($application.Version -eq '16.0' -and $application.Path -like '*Microsoft Office*') {
                    return $application
                }
            }
        }
        if ($attempt -eq 0) {
            [void](Start-Process -FilePath $exe -ArgumentList '/x', ('"'+$SourceFile+'"') -PassThru)
        }
        Start-Sleep -Milliseconds 200
    }
    throw 'Microsoft PowerPoint could not be reached through its native window.'
}
