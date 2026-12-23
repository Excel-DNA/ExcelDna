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
}

#endif
