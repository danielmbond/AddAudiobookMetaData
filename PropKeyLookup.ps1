Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;

[StructLayout(LayoutKind.Sequential, Pack=4)]
public struct PROPERTYKEY { public Guid fmtid; public uint pid; }

public static class PropSys {
    [DllImport("propsys.dll", CharSet=CharSet.Unicode, PreserveSig=false)]
    public static extern void PSGetPropertyKeyFromName(string pszName, out PROPERTYKEY pkey);
}
'@

$names = @(
    'System.Publisher',
    'System.Genre',
    'System.Comment',
    'System.Media.Year',
    'System.ISRC',
    'System.Item.Subtitle',
    'System.Document.URL',
    'System.Media.Subtitle',
    'System.Music.Publisher',
    'System.Item.Url',
    'System.Music.ISRC'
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
