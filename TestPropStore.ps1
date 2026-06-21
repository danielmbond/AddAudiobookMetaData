Add-Type -Namespace PropSys -Name Native -MemberDefinition @'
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
try {
    [PropSys.Native]::SHGetPropertyStoreFromParsingName($path, [IntPtr]::Zero, 0, [ref]$guid, [ref]$store)
    Write-Output "Got store: $($store -ne $null)"
    $pk = New-Object PropSys.Native+PROPERTYKEY
    [PropSys.Native]::PSGetPropertyKeyFromName('System.Publisher', [ref]$pk)
    Write-Output "Publisher key: $($pk.fmtid) $($pk.pid)"
    $pv = New-Object PropSys.Native+PROPVARIANT
    [PropSys.Native]::InitPropVariantFromString('Test Publisher', [ref]$pv)
    $store.SetValue([ref]$pk, [ref]$pv)
    $store.Commit()
    [PropSys.Native]::PropVariantClear([ref]$pv)
    Write-Output 'Committed'
} catch {
    Write-Output "Error: $($_.Exception.Message)"
}
