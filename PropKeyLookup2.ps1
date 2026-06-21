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

$names = @(
    'System.Comment',
    'System.Media.Year',
    'System.ISRC',
    'System.Music.ISRC',
    'System.Genre',
    'System.Music.Genre',
    'System.Media.Subtitle',
    'System.Item.Subtitle',
    'System.Document.URL',
    'System.Item.Url',
    'System.Link.TargetParsingPath',
    'System.Music.Publisher',
    'System.Publisher',
    'System.Title',
    'System.ItemNameDisplay',
    'System.ContributingArtists'
)

foreach ($name in $names) {
    try {
        $pk = New-Object PROPERTYKEY
        [PropSys]::PSGetPropertyKeyFromName($name, [ref]$pk)
        Write-Output "$name -> $($pk.fmtid) $($pk.pid)"
    } catch {
        Write-Output "$name -> ERROR: $($_.Exception.Message)"
    }
}
