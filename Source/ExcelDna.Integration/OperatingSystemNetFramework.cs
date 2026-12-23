//  Copyright (c) Govert van Drimmelen. All rights reserved.
//  Excel-DNA is licensed under the zlib license. See LICENSE.txt for details.

#if NETFRAMEWORK

namespace ExcelDna
{
    // System.OperatingSystem has no such questions in the .NET Framework, which runs on Windows alone.
    internal static class OperatingSystem
    {
        public static bool IsWindows() => true;
    }

    // Only the paths for other systems ask for this one.
    internal static class NativeLibrary
    {
        public static System.IntPtr Load(string path) => throw new System.PlatformNotSupportedException();

        public static bool TryGetExport(System.IntPtr library, string name, out System.IntPtr address)
        {
            address = System.IntPtr.Zero;
            return false;
        }
    }
}

#endif
