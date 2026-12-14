# wpd_copy.ps1 — copy files to/from the Switch 2 over standard MTP (WPD).
#
# No driver swap, no installs: it uses the Windows Portable Devices API that
# already talks to the console through Explorer's own driver, but with 64-bit
# object sizes, so files larger than 4 GiB work.
#
# Usage:
#   .\wpd_copy.ps1 -list                      # show MTP devices
#   .\wpd_copy.ps1 -ls  "/"                   # list a folder on the console
#   .\wpd_copy.ps1 -get "/roms/nups/game.nup" "D:\Downloads"
#   .\wpd_copy.ps1 -put "D:\file.nup"         "/roms/nups"
#   .\wpd_copy.ps1 -bench 60                  # throughput test (needs -put too)
#
# Sources are relative to the SD root: "/roms/nups", "/switch/_transfer", ...

param(
    [switch]$list,
    [string]$ls,
    [string]$get,
    [string]$put,
    [string]$to,
    [string]$dst,
    [long]$expectSize = -1
)

$ErrorActionPreference = 'Stop'

if (-not ('WpdTool' -as [type])) {
Add-Type -Language CSharp @"
using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;

[StructLayout(LayoutKind.Sequential, Pack = 4)]
public struct PROPERTYKEY { public Guid fmtid; public uint pid; }

[ComImport, Guid("a1567595-4c2f-4574-a6fa-ecefb854c8ca"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IPortableDeviceManager
{
    void GetDevices([In, Out] IntPtr[] devices, ref uint count);
    void RefreshDeviceList();
    [PreserveSig] int GetDeviceFriendlyName([MarshalAs(UnmanagedType.LPWStr)] string id, IntPtr name, ref uint size);
    void GetDeviceDescription([MarshalAs(UnmanagedType.LPWStr)] string id, IntPtr desc, ref uint size);
    void GetDeviceManufacturer([MarshalAs(UnmanagedType.LPWStr)] string id, IntPtr man, ref uint size);
    void GetDeviceProperty([MarshalAs(UnmanagedType.LPWStr)] string id, [MarshalAs(UnmanagedType.LPWStr)] string name, IntPtr value, ref uint size);
    void GetDeviceIcon([MarshalAs(UnmanagedType.LPWStr)] string id, IntPtr icon, ref uint size, uint flags);
}

[ComImport, Guid("625e2df8-6392-4cf0-9ad1-3cfa5f17775c"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IPortableDevice
{
    void Open([MarshalAs(UnmanagedType.LPWStr)] string id, IPortableDeviceValues clientInfo);
    void Close();
    void SendCommand(uint command, IPortableDeviceValues parameters, out IPortableDeviceValues results);
    void Content(out IPortableDeviceContent content);
    void Capabilities(out IntPtr caps);
    void Cancel();
}

[ComImport, Guid("6a96ed84-7c73-4480-9938-bf5af477d426"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IPortableDeviceContent
{
    void EnumObjects(uint flags, [MarshalAs(UnmanagedType.LPWStr)] string parentId, out IEnumPortableDeviceObjectIDs objects);
    void Properties(out IPortableDeviceProperties properties);
    void Transfer(out IPortableDeviceResources resources);
    void CreateObjectWithPropertiesOnly(IPortableDeviceValues values, [MarshalAs(UnmanagedType.LPWStr)] ref string objectId);
    void CreateObjectWithPropertiesAndData(IPortableDeviceValues values, out IStream data, ref uint optimalWriteSize, [MarshalAs(UnmanagedType.LPWStr)] out string objectId);
    void Delete(uint options, IPortableDevicePropVariantCollection ids);
}

[ComImport, Guid("fd8878ac-d841-4d17-891c-e6829cdb694c"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IPortableDeviceResources
{
    void GetSupportedResources([MarshalAs(UnmanagedType.LPWStr)] string objectId, out IPortableDeviceKeyCollection keys);
    void GetResourceAttributes([MarshalAs(UnmanagedType.LPWStr)] string objectId, ref PROPERTYKEY key, out IPortableDeviceValues values);
    void GetStream([MarshalAs(UnmanagedType.LPWStr)] string objectId, ref PROPERTYKEY key, ref uint optimalReadSize, out IStream data);
    void Delete([MarshalAs(UnmanagedType.LPWStr)] string objectId, ref PROPERTYKEY key);
    void Cancel();
}

[ComImport, Guid("7f6e540d-5732-4722-ae2b-4ab7f8ae3f5a"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IPortableDeviceProperties
{
    void GetSupportedProperties([MarshalAs(UnmanagedType.LPWStr)] string objectId, out IPortableDeviceKeyCollection keys);
    void GetPropertyAttributes([MarshalAs(UnmanagedType.LPWStr)] string objectId, ref PROPERTYKEY key, out IPortableDeviceValues attributes);
    void GetValues([MarshalAs(UnmanagedType.LPWStr)] string objectId, IPortableDeviceKeyCollection keys, out IPortableDeviceValues values);
    void SetValues([MarshalAs(UnmanagedType.LPWStr)] string objectId, IPortableDeviceValues values);
    void Delete([MarshalAs(UnmanagedType.LPWStr)] string objectId);
    void Cancel();
}

[ComImport, Guid("89b2e422-4f1b-4316-bcef-a44afea83eb3"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IPortableDeviceValues
{
    void GetCount(ref uint count);
    void GetAt(uint index, out PROPERTYKEY key, IntPtr value);
    void GetValue(ref PROPERTYKEY key, IntPtr value);
    void SetValue(ref PROPERTYKEY key, IntPtr value);
    void GetStringValue(ref PROPERTYKEY key, out IntPtr value);
    void SetStringValue(ref PROPERTYKEY key, [MarshalAs(UnmanagedType.LPWStr)] string value);
    void GetUnsignedIntegerValue(ref PROPERTYKEY key, out uint value);
    void SetUnsignedIntegerValue(ref PROPERTYKEY key, uint value);
    void GetSignedIntegerValue(ref PROPERTYKEY key, out int value);
    void SetSignedIntegerValue(ref PROPERTYKEY key, int value);
    void GetUnsignedLargeIntegerValue(ref PROPERTYKEY key, out ulong value);
    void SetUnsignedLargeIntegerValue(ref PROPERTYKEY key, ulong value);
    void GetBoolValue(ref PROPERTYKEY key, out bool value);
    void SetBoolValue(ref PROPERTYKEY key, bool value);
    void GetGuidValue(ref PROPERTYKEY key, out Guid value);
    void SetGuidValue(ref PROPERTYKEY key, ref Guid value);
    void SetKeyCollectionValue(ref PROPERTYKEY key, IPortableDeviceKeyCollection value);
    void Clear();
}

[ComImport, Guid("6279c845-4148-4ace-ab99-6bcf9bb0835b"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IPortableDeviceKeyCollection
{
    void GetCount(ref uint count);
    void GetAt(uint index, ref PROPERTYKEY key);
    void Add(ref PROPERTYKEY key);
    void Clear();
}

[ComImport, Guid("89b2e422-4f1b-4316-bcef-a44afea83eb3"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IPortableDevicePropVariantCollection
{
    void GetCount(ref uint count);
    void GetAt(uint index, IntPtr value);
    void Add(IntPtr value);
    void Clear();
}

[ComImport, Guid("10ece60a-75b2-4104-9faf-63f6df7aa1b5"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IEnumPortableDeviceObjectIDs
{
    void Next(uint count, [MarshalAs(UnmanagedType.LPWStr)] string[] ids, out uint fetched);
    void Skip(uint count);
    void Reset();
    void Clone(out IEnumPortableDeviceObjectIDs clone);
}

public static class WpdTool
{
    static PROPERTYKEY Key(uint pid) { PROPERTYKEY k; k.fmtid = new Guid("EF6B490D-5CD8-437A-AFFC-DA8B60EE4A3C"); k.pid = pid; return k; }
    static PROPERTYKEY KeyFmt(Guid g, uint pid) { PROPERTYKEY k; k.fmtid = g; k.pid = pid; return k; }

    static readonly Guid WPD_FOLDER = new Guid("27E516F4-00A6-4B6A-9C4F-705C4E2F4C6F"); // placeholder replaced below

    public static string[] Devices()
    {
        var mgr = (IPortableDeviceManager)Activator.CreateInstance(Type.GetTypeFromProgID("PortableDeviceApiLib.PortableDeviceManager"));
        uint count = 0;
        mgr.GetDevices(null, ref count);
        var ptrs = new IntPtr[count];
        mgr.GetDevices(ptrs, ref count);
        var list = new List<string>();
        for (int i = 0; i < count; i++)
        {
            string id = Marshal.PtrToStringUni(ptrs[i]);
            if (id != null) list.Add(id);
        }
        return list.ToArray();
    }

    public static string Friendly(string id)
    {
        var mgr = (IPortableDeviceManager)Activator.CreateInstance(Type.GetTypeFromProgID("PortableDeviceApiLib.PortableDeviceManager"));
        uint size = 0;
        mgr.GetDeviceFriendlyName(id, IntPtr.Zero, ref size);
        IntPtr buf = Marshal.AllocHGlobal((int)size * 2 + 2);
        try { mgr.GetDeviceFriendlyName(id, buf, ref size); return Marshal.PtrToStringUni(buf); }
        finally { Marshal.FreeHGlobal(buf); }
    }

    static IPortableDevice Open(string deviceId)
    {
        var dev = (IPortableDevice)Activator.CreateInstance(Type.GetTypeFromProgID("PortableDeviceApiLib.PortableDevice"));
        var clientInfo = (IPortableDeviceValues)Activator.CreateInstance(Type.GetTypeFromProgID("PortableDeviceApiLib.PortableDeviceValues"));
        dev.Open(deviceId, clientInfo);
        return dev;
    }

    static string ChildFolderId(IPortableDeviceContent content, string parentId, string name)
    {
        IEnumPortableDeviceObjectIDs e;
        content.EnumObjects(0, parentId, out e);
        var ids = new string[64];
        uint fetched;
        while (true)
        {
            e.Next((uint)ids.Length, ids, out fetched);
            if (fetched == 0) break;
            for (uint i = 0; i < fetched; i++)
            {
                IPortableDeviceProperties props;
                content.Properties(out props);
                var keys = (IPortableDeviceKeyCollection)Activator.CreateInstance(Type.GetTypeFromProgID("PortableDeviceApiLib.PortableDeviceKeyCollection"));
                var nameKey = Key(4);
                var typeKey = Key(7);
                keys.Add(ref nameKey);
                keys.Add(ref typeKey);
                IPortableDeviceValues values;
                props.GetValues(ids[i], keys, out values);
                IntPtr p;
                values.GetStringValue(ref nameKey, out p);
                string n = p == IntPtr.Zero ? null : Marshal.PtrToStringUni(p);
                if (n != null && string.Equals(n, name, StringComparison.OrdinalIgnoreCase)) return ids[i];
            }
        }
        return null;
    }

    public static string Resolve(IPortableDevice dev, string path)
    {
        IPortableDeviceContent content;
        dev.Content(out content);
        var segs = path.Split(new[] { '/', '\\' }, StringSplitOptions.RemoveEmptyEntries);
        string current = "DEVICE";
        foreach (var s in segs)
        {
            string next = ChildFolderId(content, current, s);
            if (next == null) throw new Exception("not found: " + s + " under " + current);
            current = next;
        }
        return current;
    }

    public static void List(string deviceId, string path)
    {
        var dev = Open(deviceId);
        try
        {
            IPortableDeviceContent content;
            dev.Content(out content);
            string parent = string.IsNullOrEmpty(path) || path == "/" ? "DEVICE" : Resolve(dev, path);
            IEnumPortableDeviceObjectIDs e;
            content.EnumObjects(0, parent, out e);
            var ids = new string[64];
            uint fetched;
            IPortableDeviceProperties props;
            content.Properties(out props);
            while (true)
            {
                e.Next((uint)ids.Length, ids, out fetched);
                if (fetched == 0) break;
                for (uint i = 0; i < fetched; i++)
                {
                    var keys = (IPortableDeviceKeyCollection)Activator.CreateInstance(Type.GetTypeFromProgID("PortableDeviceApiLib.PortableDeviceKeyCollection"));
                    var nameKey = Key(4); var sizeKey = Key(11); var typeKey = Key(7);
                    keys.Add(ref nameKey); keys.Add(ref sizeKey); keys.Add(ref typeKey);
                    IPortableDeviceValues v;
                    props.GetValues(ids[i], keys, out v);
                    IntPtr pn; v.GetStringValue(ref nameKey, out pn);
                    string name = pn == IntPtr.Zero ? "?" : Marshal.PtrToStringUni(pn);
                    ulong size = 0; v.GetUnsignedLargeIntegerValue(ref sizeKey, out size);
                    Console.WriteLine(string.Format("{0,14:N0}  {1}", size, name));
                }
            }
        }
        finally { dev.Close(); }
    }

    public static void Get(string deviceId, string remotePath, string localDir)
    {
        var dev = Open(deviceId);
        try
        {
            IPortableDeviceContent content;
            dev.Content(out content);
            int slash = remotePath.LastIndexOfAny(new[] { '/', '\\' });
            string parentPath = slash <= 0 ? "/" : remotePath.Substring(0, slash);
            string name = remotePath.Substring(slash + 1);
            string parentId = parentPath == "/" ? "DEVICE" : Resolve(dev, parentPath);
            string objId = ChildFolderId(content, parentId, name);
            if (objId == null) throw new Exception("not found: " + remotePath);

            IPortableDeviceProperties props;
            content.Properties(out props);
            var keys = (IPortableDeviceKeyCollection)Activator.CreateInstance(Type.GetTypeFromProgID("PortableDeviceApiLib.PortableDeviceKeyCollection"));
            var sizeKey = Key(11);
            keys.Add(ref sizeKey);
            IPortableDeviceValues v;
            props.GetValues(objId, keys, out v);
            ulong size = 0;
            v.GetUnsignedLargeIntegerValue(ref sizeKey, out size);

            IPortableDeviceResources resources;
            content.Transfer(out resources);
            var resKey = KeyFmt(new Guid("E81E79BE-34F0-41BF-B53F-F0F1A06A5300"), 0);
            uint optimal = 0;
            IStream stream;
            resources.GetStream(objId, ref resKey, ref optimal, out stream);

            Directory.CreateDirectory(localDir);
            string dest = Path.Combine(localDir, name);
            int chunk = (int)Math.Max(optimal, 1u << 20);
            byte[] buf = new byte[chunk];
            IntPtr readPtr = Marshal.AllocHGlobal(4);
            var sw = System.Diagnostics.Stopwatch.StartNew();
            long total = 0;
            try
            {
                using (var fs = new FileStream(dest, FileMode.Create, FileAccess.Write, FileShare.None))
                {
                    while (true)
                    {
                        stream.Read(buf, chunk, readPtr);
                        int got = Marshal.ReadInt32(readPtr);
                        if (got <= 0) break;
                        fs.Write(buf, 0, got);
                        total += got;
                        double mbps = total / 1048576.0 / Math.Max(sw.Elapsed.TotalSeconds, 1e-6);
                        Console.Write("\r  {0:N1} / {1:N1} MB   {2,6:F1} MiB/s", total / 1048576.0, size / 1048576.0, mbps);
                    }
                }
            }
            finally { Marshal.FreeHGlobal(readPtr); Marshal.ReleaseComObject(stream); }
            Console.WriteLine("\n  done: {0} ({1:N0} bytes) in {2:F1}s", dest, total, sw.Elapsed.TotalSeconds);
        }
        finally { dev.Close(); }
    }
    public static void Put(string deviceId, string localFile, string remoteDir)
    {
        var dev = Open(deviceId);
        try
        {
            IPortableDeviceContent content;
            dev.Content(out content);
            string parent = string.IsNullOrEmpty(remoteDir) || remoteDir == "/" ? "DEVICE" : Resolve(dev, remoteDir);

            var values = (IPortableDeviceValues)Activator.CreateInstance(Type.GetTypeFromProgID("PortableDeviceApiLib.PortableDeviceValues"));
            var parentKey = Key(3);
            var nameKey = Key(4);
            var sizeKey = Key(11);
            var origKey = Key(12);
            var folderType = new Guid("27E516F4-00A6-4B6A-9C4F-705C4E2F4C6F");
            var typeKey = Key(7);

            string baseName = Path.GetFileName(localFile);
            var fi = new FileInfo(localFile);
            values.SetStringValue(ref parentKey, parent);
            values.SetStringValue(ref nameKey, baseName);
            values.SetStringValue(ref origKey, baseName);
            values.SetUnsignedLargeIntegerValue(ref sizeKey, (ulong)fi.Length);
            var contentType = new Guid("D0D82E0F-2B5A-4B0F-9F4B-2D6B3D9A9A11");
            values.SetGuidValue(ref typeKey, ref contentType);

            IStream stream;
            uint optimal = 0;
            string objectId;
            content.CreateObjectWithPropertiesAndData(values, out stream, ref optimal, out objectId);

            long total = fi.Length, sent = 0;
            byte[] buffer = new byte[Math.Max(optimal, 1u << 20)];
            var sw = System.Diagnostics.Stopwatch.StartNew();
            using (var fs = fi.OpenRead())
            {
                int n;
                while ((n = fs.Read(buffer, 0, buffer.Length)) > 0)
                {
                    stream.Write(buffer, n, IntPtr.Zero);
                    sent += n;
                    double mbps = sent / 1048576.0 / Math.Max(sw.Elapsed.TotalSeconds, 1e-6);
                    Console.Write("\r  {0:N1} MB / {1:N1} MB   {2,6:F1} MiB/s", sent / 1048576.0, total / 1048576.0, mbps);
                }
            }
            stream.Commit(0);
            Marshal.ReleaseComObject(stream);
            Console.WriteLine("\n  done: {0} in {1:F1}s", baseName, sw.Elapsed.TotalSeconds);
        }
        finally { dev.Close(); }
    }
}
"@
}

function Get-ConsoleDevice {
    $ids = [WpdTool]::Devices()
    if (-not $ids -or $ids.Count -eq 0) { throw "No MTP device found. Enable USB mode (Y) and plug the console in." }
    foreach ($id in $ids) {
        $name = [WpdTool]::Friendly($id)
        if ($name -match 'Nintendo|Switch') { return $id }
    }
    throw "No Nintendo MTP device found (saw: $($ids.Count) device(s))."
}

if ($list) {
    $ids = [WpdTool]::Devices()
    foreach ($id in $ids) { "{0}`n    {1}" -f [WpdTool]::Friendly($id), $id }
    return
}
if ($ls) { [WpdTool]::List((Get-ConsoleDevice), $ls); return }
if ($put) {
    if (-not $to) { throw "Use -put <localFile> -to <remoteFolder>" }
    [WpdTool]::Put((Get-ConsoleDevice), $put, $to); return
}
if ($get) {
    if (-not $dst) { throw "Use -get <remotePath> -dst <localFolder>" }
    [WpdTool]::Get((Get-ConsoleDevice), $get, $dst); return
}
Write-Host "Nothing to do. Use -list, -ls, -put -to, or -get -dst."
