Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

[StructLayout(LayoutKind.Sequential, Pack=4)]
public struct PROPERTYKEY { public Guid fmtid; public uint pid; }

[StructLayout(LayoutKind.Sequential)]
public struct PROPVARIANT {
    public short vt;
    public short wReserved1;
    public short wReserved2;
    public short wReserved3;
    public IntPtr ptr;
    public int intVal;
}

[ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99")]
public interface IPropertyStore {
    void GetCount(out uint cProps);
    void GetAt(uint iProp, out PROPERTYKEY pkey);
    void GetValue(ref PROPERTYKEY key, out PROPVARIANT pv);
    void SetValue(ref PROPERTYKEY key, ref PROPVARIANT pv);
    void Commit();
}

public static class PropSys {
    [DllImport("propsys.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
    public static extern void PSGetNameFromPropertyKey(ref PROPERTYKEY propkey, out IntPtr ppszName);

    [DllImport("propsys.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
    public static extern void PSGetPropertyKeyFromName(string pszName, out PROPERTYKEY pkey);

    [DllImport("propsys.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
    public static extern void InitPropVariantFromString([MarshalAs(UnmanagedType.LPWStr)] string psz, out PROPVARIANT propvar);

    [DllImport("ole32.dll", PreserveSig = false)]
    public static extern void PropVariantClear(ref PROPVARIANT pvar);

    [DllImport("shell32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
    public static extern void SHGetPropertyStoreFromParsingName(string pszPath, IntPtr zero, int flags, ref Guid riid, out IPropertyStore propertyStore);
}
'@

$path = 'D:\Books\A. American\Avenging Home.m4b'
$guid = [Guid]::Parse('886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99')
$store = $null
[PropSys]::SHGetPropertyStoreFromParsingName($path, [IntPtr]::Zero, 0, [ref]$guid, [ref]$store)
$count = 0
$store.GetCount([ref]$count)
Write-Output "count=$count"
for ($i=0; $i -lt $count; $i++) {
    $pk = New-Object PROPERTYKEY
    $store.GetAt([uint32]$i, [ref]$pk)
    $namePtr = [IntPtr]::Zero
    try {
        [PropSys]::PSGetNameFromPropertyKey([ref]$pk, [ref]$namePtr)
        $name = [Runtime.InteropServices.Marshal]::PtrToStringUni($namePtr)
        [Runtime.InteropServices.Marshal]::FreeCoTaskMem($namePtr)
    } catch {
        $name = "<unknown>"
    }
    Write-Output "$i`t$($pk.fmtid)`t$($pk.pid)`t$name"
}
